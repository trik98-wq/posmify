# Panduan Migrasi POSMIFY ke Supabase (Siap Pakai)

Paket ini sudah dilengkapi **Hybrid Router** di `api/rpc.js` sehingga aplikasi tetap berjalan normal lewat Google Apps Script sementara fitur dipindahkan bertahap ke Supabase.

## Perubahan yang Sudah Disiapkan
1. `supabase/schema.sql` — Skema PostgreSQL lengkap untuk 8 tabel utama (`Users`, `Items`, `Transactions`, `Config`, `Assets`, `Asset_Transactions`, `Audits`, `Audit_Responses`) + `posm_sessions` + `posm_system_logs` + seed `Config`.
2. `api/_supabase.js` — Klien Supabase, manajemen sesi token 72 karakter, dan verifikasi password PBKDF2-SHA256 (600.000 putaran) yang **100% kompatibel** dengan hash password bawaan `Code.gs`.
3. `api/_handlers/auth.js` & `api/_handlers/index.js` — Handler siap pakai untuk `vercelHealth`, `loginOptions`, `resetContact`, `posmLogin`, `resumePosm`, `changePosmPassword`, dan `kpiEndSession`.
4. `api/rpc.js` — Hybrid Router (otomatis mengarahkan metode yang sudah aktif ke Supabase, sisanya tetap ke GAS).
5. `package.json` & `.env.example` — Sudah ditambahkan `@supabase/supabase-js` dan template variabel environment.

## Langkah Deploy
1. **Jalankan SQL di Supabase**
   - Buka **Supabase Dashboard → SQL Editor → New query**.
   - Salin dan jalankan seluruh isi file `supabase/schema.sql`.
2. **Tambahkan Environment Variables di Vercel**
   - Buka **Vercel → Project `posmify` → Settings → Environment Variables**.
   - Tambahkan:
     - `SUPABASE_URL` = Project URL Supabase Anda
     - `SUPABASE_SERVICE_ROLE_KEY` = Kunci `service_role` (Secret) Supabase Anda
     - `SUPABASE_ENABLE_AUTH` = `false` (biarkan `false` dulu sebelum data `Users` diimpor)
   - Biarkan `GAS_URL`, `POSM_VERCEL_RPC_SECRET`, dan `POSM_ALLOWED_ORIGINS` tetap terpasang.
3. **Upload / Push ke GitHub & Redeploy di Vercel**
   - Vercel akan otomatis menjalankan `npm install` (menginstal `@supabase/supabase-js`) dan `npm run build`.
   - Setelah deploy selesai, endpoint `vercelHealth` otomatis terhubung ke Supabase.
4. **Aktifkan Login Supabase**
   - Ekspor tab `Users` dari Google Sheets ke CSV, lalu impor ke tabel `posm_users` di Supabase (password hash dari `Code.gs` langsung bisa dipakai tanpa reset password).
   - Ubah `SUPABASE_ENABLE_AUTH` di Vercel menjadi `true`, lalu **Redeploy**.
