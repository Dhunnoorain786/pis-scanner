Zoho POS Item Scanner — Android PWA Package
============================================

Files included:
- index.html      (Full app with live camera, snap-photo fallback, GST 2.0 HSN suggestions, CSV/API export)
- manifest.json   (Android Chrome installable PWA manifest)
- sw.js           (Offline app-shell service worker)
- icon-192.png    (App icon 192x192)
- icon-512.png    (App icon 512x512)

How to deploy & install on Android (takes ~2 minutes):
1. Extract this ZIP into a single folder.
2. Open https://app.netlify.com/drop in your browser (laptop or phone) and drop the extracted folder.
   (Alternatively, push these files to a GitHub repository and enable GitHub Pages.)
3. Open the generated https:// URL in Chrome on your Android phone.
4. Tap the 3-dot menu (⋮) -> "Install app" or "Add to Home screen".
5. Launch "POS Scanner" from your home screen and tap "Start Camera" to allow live barcode scanning!

Optional: To turn the live HTTPS URL into a standalone .apk file, paste the URL into https://www.pwabuilder.com
