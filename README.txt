Zoho POS Item Scanner — Multi-Device Android PWA Package
========================================================

Files included:
- index.html             (Updated app with Live Camera, GST 2.0 HSN/GST, Open Facts lookup, Google Sheets Live Sync)
- google_sheets_sync.gs  (Paste into your Google Sheet -> Extensions -> Apps Script)
- manifest.json          (PWA install manifest)
- sw.js                  (Offline app-shell service worker)
- icon-192.png / 512.png (App icons)

Google Sheets Multi-Device Setup (one time, ~3 minutes):
1. Create a new Google Sheet (e.g. "Shop Stocktake").
2. Open Extensions -> Apps Script, delete the starter code, and paste google_sheets_sync.gs.
3. Change SHOP_PIN = '1234' to your own private team PIN.
4. Click Deploy -> New deployment -> Select type: Web app.
   - Execute as: Me
   - Who has access: Anyone
   - Click Deploy and copy the Web App URL (ends with /exec).
5. On GitHub Pages, upload the updated index.html (replacing the old one).
6. On each staff phone's Settings tab -> Google Sheets Live Sync:
   - Paste the Web App URL and Shop PIN
   - Set Staff Name & Default Aisle
   - Tap Save Sync Settings -> Test Connection.
Every scan now merges into MasterSummary inside ONE Google Sheet, ready to download as CSV for Zoho POS!
