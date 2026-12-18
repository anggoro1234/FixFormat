# AngkaFix — Indonesian Excel Locale Normalizer

Aplikasi web 100% *client-side* untuk menormalisasi format angka Indonesia pada file Excel (`.xlsx`, `.xls`) dan `.csv` menjadi angka standar internasional yang aman untuk rumus (`SUM`, `AVERAGE`, `SUMIFS`).

## Menjalankan di Lokal

**Prasyarat:** Node.js

```bash
npm install
npm run dev
```

Buka http://localhost:3000 di browser.

## Deploy ke Vercel

Aplikasi ini tidak membutuhkan API key atau environment variable wajib.

- **Framework Preset:** Vite
- **Build Command:** `npm run build`
- **Output Directory:** `dist`
- **Environment Variables:** Kosongkan (opsional: tambahkan variabel berawalan `VITE_` jika dibutuhkan di kemudian hari)
