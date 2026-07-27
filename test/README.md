# Dev Verification Scripts

Folder ini berisi skrip Node.js untuk memverifikasi modul logika murni
(`utils.js`, `mapping.js`, `analysis.js`) selama development.

Jalankan satu per satu:

    node test/utils.test.mjs
    node test/mapping.test.mjs
    node test/analysis.test.mjs

Skrip ini BUKAN bagian dari aplikasi yang di-ship ke user — aplikasi utama
(index.html) berjalan murni di browser tanpa Node.js atau npm install.
