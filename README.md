# AbsenKu — Hybrid Architecture (Vercel + Google Apps Script)

Aplikasi presensi dan kalkulator gaji/TPP dengan arsitektur hybrid:
- **Frontend**: Statis (`frontend/`) di-host di Vercel
- **Proxy API**: Vercel Serverless Function (`api/proxy.mjs`) untuk menangani CORS & redirect `302` Google
- **Backend & Database**: Google Apps Script (`backend/Code.gs`) sebagai JSON API murni di atas Google Sheets

---

## Struktur Direktori

```text
.
├── frontend/
│   ├── index.html
│   ├── css/
│   │   └── style.css
│   └── js/
│       └── main.js
├── icons/
├── backend/
│   ├── Code.gs
│   └── appsscript.json
├── api/
│   └── proxy.mjs
├── vercel.json
└── README.md
```

---

## 1. Deploy Backend di Google Apps Script (`backend/`)

1. Buka Google Sheets database AbsenKu Anda, lalu masuk ke **Extensions → Apps Script** (atau buat project Apps Script baru dan isi Script Property `SPREADSHEET_ID` dengan ID Spreadsheet Anda).
2. Salin isi `backend/Code.gs` ke editor `Code.gs` di Apps Script.
3. Aktifkan tampilan file manifest di **Project Settings → Show "appsscript.json" manifest file in editor**, lalu ganti isinya dengan `backend/appsscript.json`.
4. Klik **Deploy → New deployment**:
   - Type: **Web app**
   - Execute as: **Me** (`USER_DEPLOYING`)
   - Who has access: **Anyone** (`ANYONE_ANONYMOUS` / `Anyone`) — *wajib agar dapat diakses oleh Vercel Proxy tanpa login interaktif.*
5. Salin **Web app URL** yang berakhiran `/exec`.

> **Catatan Penting:** Setiap kali Anda mengubah kode di `Code.gs`, wajib membuat **New version** melalui **Deploy → Manage deployments → Edit (ikon pensil) → Version: New version → Deploy** agar perubahan aktif di URL `/exec`.

---

## 2. Hubungkan Repository GitHub ke Vercel

1. Push seluruh struktur project ini ke repository GitHub Anda.
2. Buka [Vercel Dashboard](https://vercel.com/dashboard) → **Add New... → Project**.
3. Import repository GitHub tersebut.
4. Pada pengaturan Build & Output, biarkan default (**Framework Preset: Other**), karena routing sudah diatur oleh `vercel.json`.

---

## 3. Tambahkan Environment Variable di Vercel

1. Di project Vercel Anda, buka **Settings → Environment Variables**.
2. Tambahkan variabel baru:
   - **Name**: `GAS_WEBAPP_URL`
   - **Value**: URL `/exec` hasil deployment Google Apps Script pada langkah 1.
   - **Environment**: Centang **Production**, **Preview**, dan **Development**.
3. Lakukan **Redeploy** agar environment variable aktif.

---

## 4. Pengujian Lokal dengan `vercel dev`

1. Install Vercel CLI secara global (jika belum):
   ```bash
   npm i -g vercel
   ```
2. Login dan hubungkan folder proyek ke Vercel:
   ```bash
   vercel login
   vercel link
   ```
3. Tarik environment variable atau buat file `.env.local` di root proyek:
   ```env
   GAS_WEBAPP_URL="https://script.google.com/macros/s/DEPLOYMENT_ID/exec"
   ```
4. Jalankan server pengembangan lokal:
   ```bash
   vercel dev
   ```
5. Buka `http://localhost:3000` di browser untuk menguji tampilan frontend, `/api/proxy`, dan koneksi ke Google Apps Script.
