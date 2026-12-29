/**
 * Zoho POS Item Scanner — Multi-Device Google Sheets Sync
 * Paste this into Extensions -> Apps Script inside your Google Sheet.
 *
 * Deploy steps:
 * 1. Change SHOP_PIN below to your private 4-8 digit/word team PIN.
 * 2. Click Deploy -> New deployment -> Web app.
 * 3. Execute as: Me | Who has access: Anyone.
 * 4. Copy the Web App URL (https://script.google.com/macros/s/.../exec)
 *    and paste it into each staff phone's Settings -> Google Sheets Live Sync.
 */

const SHOP_PIN = '1234'; // <-- CHANGE THIS to your team's private PIN

const RAW_SHEET_NAME = 'RawScans';
const SUMMARY_SHEET_NAME = 'MasterSummary';

const RAW_HEADERS = [
  'Timestamp', 'Staff', 'Device ID', 'Aisle / Rack', 'Status',
  'SKU', 'EAN', 'UPC', 'Item Name', 'Group Name', 'Unit',
  'Rate', 'Purchase Rate', 'Prev Stock', 'Counted Qty', 'Delta',
  'HSN/SAC', 'Tax Percentage', 'Vendor Name', 'Item Type'
];

const SUMMARY_HEADERS = [
  'Item Name', 'SKU', 'EAN', 'UPC', 'Item Type', 'Unit', 'Group Name',
  'Rate', 'Purchase Rate', 'Opening Stock', 'Stock On Hand', 'Reorder Level',
  'HSN/SAC', 'Tax Percentage', 'Taxable', 'Vendor Name',
  'Total Scans', 'Staff / Aisles', 'Last Updated'
];

function ensureSheets_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let raw = ss.getSheetByName(RAW_SHEET_NAME);
  if (!raw) {
    raw = ss.insertSheet(RAW_SHEET_NAME);
    raw.appendRow(RAW_HEADERS);
    raw.getRange(1, 1, 1, RAW_HEADERS.length).setFontWeight('bold').setBackground('#e2e8f0');
    raw.setFrozenRows(1);
  }
  let summary = ss.getSheetByName(SUMMARY_SHEET_NAME);
  if (!summary) {
    summary = ss.insertSheet(SUMMARY_SHEET_NAME);
    summary.appendRow(SUMMARY_HEADERS);
    summary.getRange(1, 1, 1, SUMMARY_HEADERS.length).setFontWeight('bold').setBackground('#dcfce7');
    summary.setFrozenRows(1);
  }
  return { raw, summary };
}

function jsonOut_(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

// Health check / ping (also used by "Test Connection" button)
function doGet(e) {
  const pin = (e && e.parameter && e.parameter.pin) ? String(e.parameter.pin).trim() : '';
  if (pin !== SHOP_PIN) {
    return jsonOut_({ ok: false, error: 'Invalid Shop PIN' });
  }
  if (e.parameter.hsn) return jsonOut_(suggestHsn_(String(e.parameter.hsn)));
  if (e.parameter.lookup) return jsonOut_(lookupWeb_(String(e.parameter.lookup)));
  const { raw, summary } = ensureSheets_();
  return jsonOut_({
    ok: true,
    rawRows: Math.max(0, raw.getLastRow() - 1),
    summaryItems: Math.max(0, summary.getLastRow() - 1),
    message: 'Connected to Google Sheet'
  });
}

// Receives scan batches from staff phones (text/plain JSON avoids CORS preflight)
function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(15000);
    const body = JSON.parse((e && e.postData && e.postData.contents) ? e.postData.contents : '{}');
    if (String(body.pin || '').trim() !== SHOP_PIN) {
      return jsonOut_({ ok: false, error: 'Invalid Shop PIN' });
    }
    const items = Array.isArray(body.items) ? body.items : (body.item ? [body.item] : []);
    if (!items.length) {
      return jsonOut_({ ok: false, error: 'No items received' });
    }

    const { raw, summary } = ensureSheets_();
    const now = new Date();
    const rawRowsToAdd = [];

    for (const it of items) {
      const prev = Number(it.stock_on_hand || 0);
      const counted = Number(it.new_stock || 0);
      const delta = it.is_new ? counted : Number((counted - prev).toFixed(3));
      rawRowsToAdd.push([
        it.updated_at || now.toISOString(),
        String(it.staff_name || body.staff_name || 'Staff'),
        String(it.device_id || body.device_id || ''),
        String(it.aisle || body.aisle || ''),
        it.is_new ? 'New' : 'Updated',
        String(it.sku || ''),
        String(it.ean || ''),
        String(it.upc || ''),
        String(it.name || ''),
        String(it.group_name || ''),
        String(it.unit || 'pcs'),
        Number(it.rate || 0),
        Number(it.purchase_rate || 0),
        prev,
        counted,
        delta,
        String(it.hsn_or_sac || ''),
        Number(it.tax_percentage || 0),
        String(it.vendor_name || ''),
        String(it.item_type || 'inventory')
      ]);
    }

    if (rawRowsToAdd.length) {
      raw.getRange(raw.getLastRow() + 1, 1, rawRowsToAdd.length, RAW_HEADERS.length).setValues(rawRowsToAdd);
    }

    rebuildSummary_(raw, summary);

    return jsonOut_({
      ok: true,
      received: rawRowsToAdd.length,
      summaryItems: Math.max(0, summary.getLastRow() - 1)
    });
  } catch (err) {
    return jsonOut_({ ok: false, error: String(err) });
  } finally {
    try { lock.releaseLock(); } catch (_) {}
  }
}

// Rebuilds MasterSummary by summing counted delta quantities per SKU/EAN across all phones
function rebuildSummary_(raw, summary) {
  const lastRow = raw.getLastRow();
  if (lastRow <= 1) return;
  const data = raw.getRange(2, 1, lastRow - 1, RAW_HEADERS.length).getValues();
  const map = new Map();

  for (const r of data) {
    const [ts, staff, device, aisle, status, sku, ean, upc, name, group, unit,
           rate, pRate, prevStock, countedQty, delta, hsn, tax, vendor, itemType] = r;
    const key = String(sku || ean || name).trim().toLowerCase();
    if (!key) continue;
    const tag = [staff, aisle].filter(Boolean).join('@') || device || 'Staff';

    if (!map.has(key)) {
      map.set(key, {
        name, sku, ean, upc, itemType: itemType || 'inventory', unit: unit || 'pcs',
        group, rate: Number(rate || 0), pRate: Number(pRate || 0),
        isNew: status === 'New',
        baseStock: status === 'New' ? 0 : Number(prevStock || 0),
        totalDelta: Number(delta || 0),
        reorder: 5,
        hsn: String(hsn || ''), tax: Number(tax || 0), vendor: String(vendor || ''),
        scans: 1, tags: new Set([tag]), lastTs: ts
      });
    } else {
      const m = map.get(key);
      m.totalDelta = Number((m.totalDelta + Number(delta || 0)).toFixed(3));
      m.scans += 1;
      m.tags.add(tag);
      if (name) m.name = name;
      if (Number(rate || 0) > 0) m.rate = Number(rate || 0);
      if (Number(pRate || 0) > 0) m.pRate = Number(pRate || 0);
      if (hsn) m.hsn = String(hsn);
      if (tax !== '' && tax !== null) m.tax = Number(tax);
      if (vendor) m.vendor = String(vendor);
      m.lastTs = ts;
    }
  }

  const outRows = [];
  map.forEach((m) => {
    const finalStock = Number((m.baseStock + m.totalDelta).toFixed(3));
    outRows.push([
      m.name, m.sku, m.ean, m.upc, m.itemType, m.unit, m.group,
      m.rate.toFixed(2), m.pRate.toFixed(2),
      m.isNew ? finalStock : '',
      finalStock,
      m.reorder,
      m.hsn,
      m.tax,
      m.tax > 0 ? 'true' : 'false',
      m.vendor,
      m.scans,
      Array.from(m.tags).join(', '),
      m.lastTs
    ]);
  });

  if (summary.getLastRow() > 1) {
    summary.getRange(2, 1, summary.getLastRow() - 1, SUMMARY_HEADERS.length).clearContent();
  }
  if (outRows.length) {
    summary.getRange(2, 1, outRows.length, SUMMARY_HEADERS.length).setValues(outRows);
  }
}


// Web-search lookup for barcodes the free databases don't have.
// Put your key in Project Settings -> Script Properties as GEMINI_KEY (never in index.html).
const LOOKUP_MODEL = 'gemini-3.5-flash-lite';
const LOOKUP_DAILY_LIMIT = 150;

function lookupWeb_(code) {
  if (!/^\d{8,14}$/.test(code)) return { ok: false, error: 'Not a product barcode' };
  const cache = CacheService.getScriptCache();
  const hit = cache.get('bc_' + code);
  if (hit) return { ok: true, name: hit };
  const props = PropertiesService.getScriptProperties();
  const key = props.getProperty('GEMINI_KEY');
  if (!key) return { ok: false, error: 'GEMINI_KEY not set' };
  const day = 'n_' + Utilities.formatDate(new Date(), 'Asia/Kolkata', 'yyyyMMdd');
  const used = Number(props.getProperty(day) || 0);
  if (used >= LOOKUP_DAILY_LIMIT) return { ok: false, error: 'Daily lookup limit reached' };
  props.setProperty(day, String(used + 1));

  const res = UrlFetchApp.fetch('https://generativelanguage.googleapis.com/v1beta/models/' + LOOKUP_MODEL + ':generateContent', {
    method: 'post',
    contentType: 'application/json',
    headers: { 'x-goog-api-key': key },
    muteHttpExceptions: true,
    payload: JSON.stringify({
      contents: [{ parts: [{ text: 'Search the web for the retail product with barcode ' + code +
        ' (sold in India). Reply with ONLY the product name with brand and pack size, on one line. ' +
        'Only answer if a search result shows this exact barcode. Otherwise reply NOT_FOUND. Never guess.' }] }],
      tools: [{ google_search: {} }]
    })
  });
  if (res.getResponseCode() !== 200) return { ok: false, error: 'Gemini error ' + res.getResponseCode() };
  const c = (JSON.parse(res.getContentText()).candidates || [])[0] || {};
  const name = ((c.content && c.content.parts) || []).map(function (p) { return p.text || ''; }).join('').trim();
  const searched = c.groundingMetadata && (c.groundingMetadata.groundingChunks || []).length;
  if (!searched || !name || /NOT_FOUND/i.test(name) || name.length > 120 || name.indexOf('\n') >= 0) {
    return { ok: false, error: 'Not found on the web' };
  }
  cache.put('bc_' + code, name, 21600);
  return { ok: true, name: name };
}

// AI HSN suggestion when the app's own list has no match
function suggestHsn_(item) {
  item = item.trim().slice(0, 100);
  const cache = CacheService.getScriptCache();
  const ck = 'h_' + Utilities.base64EncodeWebSafe(item.toLowerCase(), Utilities.Charset.UTF_8).slice(0, 240);
  const hit = cache.get(ck);
  if (hit) return JSON.parse(hit);
  const props = PropertiesService.getScriptProperties();
  const key = props.getProperty('GEMINI_KEY');
  if (!key) return { ok: false, error: 'GEMINI_KEY not set' };
  const day = 'n_' + Utilities.formatDate(new Date(), 'Asia/Kolkata', 'yyyyMMdd');
  const used = Number(props.getProperty(day) || 0);
  if (used >= LOOKUP_DAILY_LIMIT) return { ok: false, error: 'Daily lookup limit reached' };
  props.setProperty(day, String(used + 1));
  const res = UrlFetchApp.fetch('https://generativelanguage.googleapis.com/v1beta/models/' + LOOKUP_MODEL + ':generateContent', {
    method: 'post', contentType: 'application/json', headers: { 'x-goog-api-key': key }, muteHttpExceptions: true,
    payload: JSON.stringify({
      contents: [{ parts: [{ text: 'Indian GST (rates from 22 September 2025: 0, 5, 18 or 40; the 12 and 28 slabs no longer apply to most goods). ' +
        'For the retail item "' + item + '", reply only JSON {"hsn":"4 digit code","gst":number}. If unsure, reply {"hsn":""}.' }] }],
      generationConfig: { responseMimeType: 'application/json' }
    })
  });
  if (res.getResponseCode() !== 200) return { ok: false, error: 'Gemini error ' + res.getResponseCode() };
  try {
    const d = JSON.parse(JSON.parse(res.getContentText()).candidates[0].content.parts[0].text);
    if (!/^\d{4,8}$/.test(d.hsn) || [0, 5, 18, 40].indexOf(d.gst) < 0) return { ok: false };
    const out = { ok: true, hsn: d.hsn, gst: d.gst };
    cache.put(ck, JSON.stringify(out), 21600);
    return out;
  } catch (err) {
    return { ok: false };
  }
}
