# POSMIFY 23.22.10.8.32.3-V1 — Vercel + Google Apps Script

**Kandidat rilis staging.** Berasal dari POSM-v23.22.10.8.32.3.zip, bukan cabang Blogger atau workflow dinamis. Tidak perlu Blogger, Cloudflare Worker, MySQL, atau database baru.

- `public/`: frontend HTML/JS, satu adapter API.
- `api/rpc.js`: Vercel Node.js Function, jalur POST `/api/rpc`.
- `apps-script/Code.gs`: backend lama beserta transport Vercel.
- `apps-script/Index.html`: halaman GAS asli, fallback.
- `RPC-MANIFEST.json`: 56 fungsi bisnis lama + health endpoint.
- `tests/`, `tools/`: uji dan verifikasi build.
- `PANDUAN-POSMIFY-VERCEL.md`: langkah staging, GitHub, Vercel, uji penerimaan, rollback.
- `AUDIT-UJI-POSMIFY-VERCEL.md`: hasil audit, matriks pengujian, batasan.

Baca panduan dan hasil audit sebelum mengganti deployment. **Jangan gunakan akun produksi untuk pengujian transaksi.** Semua kunci provider dan ID basis data tetap server-side. Jangan upload file .env, Script Properties asli, atau salinan database ke GitHub.

```sh
npm ci
npm run build
npm test
```

Pengembangan lokal Node 22.x direkomendasikan; build hanya mengeluarkan folder public. Konfigurasi runtime ada di Vercel. Uji lokal dilakukan dengan mock, bukan Google Sheets/Drive/NotivGo/WA sesungguhnya.
