# Sistem Pengawasan IKU Tagihan

Aplikasi penghitung IKU Penguji (2HK & 5HK), IKU Peneliti (3HK), dan IKU Kepala
Subbag Perbendaharaan. 100% berjalan di browser (client-side) — tidak ada
server, database, atau API key yang dibutuhkan.

## Menjalankan secara lokal

```bash
npm install
npm run dev
```

Buka `http://localhost:5173`.

## Deploy ke GitHub + Vercel

1. **Buat repo baru di GitHub**, lalu upload/push seluruh isi folder ini
   (kecuali `node_modules`, sudah diabaikan lewat `.gitignore`).

   ```bash
   git init
   git add .
   git commit -m "Sistem Pengawasan IKU Tagihan"
   git branch -M main
   git remote add origin https://github.com/<username>/<nama-repo>.git
   git push -u origin main
   ```

2. **Buka [vercel.com](https://vercel.com)** → New Project → Import repo
   GitHub yang baru dibuat.

3. Vercel akan otomatis mendeteksi ini sebagai project **Vite**. Pengaturan
   default sudah benar:
   - Build Command: `npm run build` (atau `vite build`)
   - Output Directory: `dist`
   - Install Command: `npm install`

4. Klik **Deploy**. Setelah selesai, aplikasi bisa diakses lewat URL
   `https://<nama-project>.vercel.app`.

5. **Update berikutnya**: setiap kali ada revisi (`git push` ke `main`),
   Vercel otomatis build ulang dan deploy versi terbaru — tidak perlu setting
   apa pun lagi.

## Struktur project

```
├── index.html
├── package.json
├── vite.config.js
├── tailwind.config.js
├── postcss.config.js
└── src/
    ├── main.jsx      # entry point
    ├── App.jsx       # seluruh logika & UI aplikasi
    └── index.css     # Tailwind directives
```

## Catatan

- Semua pemrosesan file (Excel, PDF) terjadi di browser pengguna — tidak ada
  data yang dikirim ke server manapun, termasuk ke Vercel.
- Font diambil dari Google Fonts (IBM Plex Serif/Sans/Mono) via CDN saat
  aplikasi dibuka — butuh koneksi internet untuk tampilan optimal, tapi
  aplikasi tetap berfungsi tanpa font tersebut (fallback ke font sistem).
