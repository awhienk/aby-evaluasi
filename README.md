# Evaluasi ABY — Bahasa Arab SMP & SMA

Aplikasi evaluasi pembelajaran Bahasa Arab berbasis metode **Al-Arabiyyah Baina Yadaik (ABY)** untuk jenjang SMP & SMA, dengan backend **Google Apps Script + Google Sheets** dan analisis otomatis **Gemini AI**.

## Struktur Proyek
- `index.html` — Frontend PWA & Web App (dipublish ke Vercel)
- `vercel.json` — Konfigurasi deployment statis Vercel
- `gas/Code.gs` — Backend Google Apps Script (HTML Service + JSON REST API `doPost`/`doGet`)
- `gas/Index.html` — Antarmuka yang disajikan langsung oleh GAS Web App
- `gas/appsscript.json` — Manifest Google Apps Script (`Asia/Makassar`, `ANYONE_ANONYMOUS`)
- `.clasp.json` — Konfigurasi `clasp` menuju folder `gas/`

## Kredensial & Setup Awal Google Apps Script
1. Buka editor Google Apps Script (atau Google Sheet terkait) dan jalankan fungsi **`setupDatabase()`** satu kali untuk memberi izin akses `SpreadsheetApp` & `UrlFetchApp` sekaligus membuat sheet `Users`, `Evaluations`, dan `AI_Reports`.
2. Pastikan Web App di-deploy dengan akses **Siapa saja (`Anyone`)** agar dapat diakses guru tanpa login Google serta dari frontend Vercel.
3. Login Admin default:
   - **Username:** `admin`
   - **Password:** `admin2026` *(segera ubah di sheet `Users` setelah login pertama)*
4. Masuk ke tab **Pengaturan & API** untuk menyimpan **Gemini API Key** di `ScriptProperties` (server-side).

## Update Deployment GAS
```bash
clasp push --force
clasp deploy -i <DEPLOYMENT_ID> --description "Update"
```
