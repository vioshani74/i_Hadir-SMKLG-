PANDUAN PEMASANGAN i-HADIR SMKLG2 (PWA + APPS SCRIPT)
======================================================

Kandungan fail dalam ZIP ini:
1. Code.gs       -> Tampal ke dalam editor Google Apps Script (backend Google Sheets).
2. index.html    -> Muat naik ke GitHub Pages (antaramuka PWA).
3. manifest.json -> Muat naik ke GitHub Pages (tetapan install app di telefon).
4. sw.js         -> Muat naik ke GitHub Pages (Service Worker PWA).

Langkah Ringkas:
1. Di Google Apps Script, kemas kini Code.gs dengan fail yang disediakan, kemudian Deploy > Manage deployments > Edit > Version: New version > Deploy.
2. Di GitHub Pages, muat naik index.html, manifest.json, sw.js serta dua ikon PNG sekolah (icon-192.png & icon-512.png).
3. Aktifkan GitHub Pages (Settings > Pages > Branch: main / root).
4. Buka pautan GitHub Pages di Google Chrome telefon pintar dan tekan "Install app".
