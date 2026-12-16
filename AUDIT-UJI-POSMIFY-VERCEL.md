# Audit dan hasil uji POSMIFY 23.22.10.8.32.3-V1

Tanggal: 16 Desember 2026 WIB. Status: **STAGING — belum disetujui produksi**.

## Sumber dan ruang lingkup

Sumber asli: POSM-v23.22.10.8.32.3.zip. SHA-256:
`c67714fade2f538d1bbe3d09d2734683b150adb1681c645020a44789572539c5`.

- Code.gs asli diperiksa melalui inventaris fungsi (292), syntax, kontrak endpoint, jalur doPost, session/RBAC, penyimpanan, WA dan QRIS. Source bisnis lama dipertahankan; handler doPost lama hanya diganti nama internal dan dipanggil oleh router baru.
- Index.html asli tetap menjadi fallback Apps Script. Frontend Vercel menggunakan source Index yang sama, mengganti 13 referensi google.script.run, menyederhanakan penghubung kpiServer, mempertahankan modul, menu, tampilan, session dan progress lama, menambah progress transfer.
- 56 endpoint bisnis lama terpetakan ke 1 kontrak manifest dan transport baru. 1 endpoint health tambahan. Hanya metode allowlist dipanggil, bukan eval/dynamic arbitrary function. Metode khusus setup/cleanup tidak terdaftar.
- Tidak mengambil basis kode RC workflow, cabang Blogger, atau Worker. Tidak ada perubahan struktur sheet, database, Drive permanen, approval bisnis, integrasi provider, nominal pembayaran, atau rekonsiliasi pada backend asli.
- Audit statis meliputi seluruh parsing source, pemetaan RPC, dan tinjauan area berdampak perubahan. Bukan klaim audit penetrasi lengkap atau setiap cabang bisnis telah diuji dengan layanan aktual.

## Perubahan dan risiko

| Area | Temuan/keputusan | Status |
|---|---|---|
| UI | Transfer frontend keluar dari HTMLService; tidak ada banner Google pada URL Vercel | Implementasi |
| API | Same-origin POST, fixed GAS URL, secret antarserver, allowlist/arg count, sesi asli, tanpa retry perubahan | Uji lokal lulus |
| Upload/download | Payload dipisah, token tidak disimpan pada file bagian; akses owner-only; commit sekali; respons besar | Uji lokal lulus |
| RBAC | Hak akses dan scope modul asli tidak diganti. Endpoint 50+ dilindungi sesi sesuai manifest. | Uji fungsi contoh lulus; matriks seluruh action wajib staging |
| Webhook | Routing marker transport dipisah dari handler existing (order.paid dan gateway HMAC), tidak mengubah event routing | Uji lokal lulus |
| QRIS | CashUniqueAmount_ asli diuji collision, exhausted, canceled dan review; provider validation dan reconciliation gate asli | Uji lokal lulus |
| XSS lama | 126+ penulisan innerHTML dan banyak inline handler; konten data tertentu belum escape. Frontend V1 mengamankan 38 interpolasi text node, 49 argumen event dan helper escapeStr lama (22 pemakaian argumen preescaped). | Sebagian diperbaiki; **BLOCKER produksi**: audit template, DOM render, atribut, URL dan uji stored/DOM XSS menyeluruh. CSP tidak ketat pada script karena banyak handler inline/CDN. |
| CDN | Tailwind, SweetAlert2, SheetJS, Chart.js dan aset eksternal tetap dari source asli; beberapa tidak terkunci per versi. | Risiko supply chain/availability; pin dan self-host setelah uji kompatibilitas |
| sesi | Token lama tersimpan di browser; origin baru perlu login lagi. XSS bisa berdampak pada token. | UAT dan mitigasi XSS wajib |
| Penyimpanan | Folder sementara privat; trash bukan penghapusan fisik. TTL 30 menit dan trigger pembersihan 15 menit; cleanup metadata terbatas. | Periksa kuota dan retensi admin |
| Kinerja | Banyak panggilan dan payload besar dapat lebih lambat dibanding GAS native. Timeout 270 detik gateway; batas GAS berlaku. | Uji beban nyata dan volume data |
| Abuse | Allowlist origin bukan autentikasi (header bisa dibuat oleh nonbrowser). Secret server, validasi sesi dan rate limiter asli tetap, tetapi spam publik/login transfer perlu monitoring dan rate-limit eksternal sesuai kebutuhan. | Belum uji beban/abuse produksi |
| Keutuhan transfer | ID, sesi dan panjang/urutan diperiksa; commit dikonsumsi sekali, bukan idempotensi universal. Provider/commit yang timeout berstatus belum pasti. | Jangan retry otomatis atau menekan dua kali setelah kegagalan |

## Pengujian yang benar-benar dilakukan

Lingkungan Node.js 24.24.0 tersedia di workspace, konfigurasi Vercel Node 22.x (belum menjalankan build di runtime aktual Vercel). Tidak ada dependensi npm eksternal pada gateway atau tes.

```sh
npm run build
npm test
```

| Grup | Lingkup | Hasil |
|---|---|---|
| Build | Syntax full Code.gs, 20 script inline aktif, module gateway/adapter, 57 kontrak, 1 doPost, tidak ada google.script.run di frontend publik | PASS |
| Kontrak | 56 mapping, parameter/session index, fungsi tidak boleh diakses, secret salah, health | PASS |
| Webhook & unique code | Routing handler lama, format unsigned ditolak, collision 998 kode, kode habis, canceled/review, nominal invalid | PASS |
| Integrasi simulasi | Adapter browser VM → Vercel handler nyata → GAS VM, callback lama, Excel 9 MiB byte-for-byte base64 (bukan workbook Excel valid; handler upload dimock), foto 3 MiB payload mock, respons besar Unicode, token absen dari file transfer, escape helper | PASS |
| Transfer isolation | Lintas user/token termasuk token lain user sama, urutan, incomplete commit, commit rekursif/ganda ditolak, folder nonprivate, TTL cleanup, tidak ada nested lock | PASS |
| Gateway | Origin, method, content type, 413, invalid session, redirect host, secret tidak ikut redirect, upstream HTML/error, URL palsu dan tanpa retry | PASS |
| RBAC | Fungsi lama icRequire_, cashRequire_, cashTeamScope_, moduleGuard_ dengan pengaturan simulasi; Sales vs Finance, read/off | PASS |
| NotivGo | Fungsi asli cashNotivGoWebhook_ dan cashProviderValidate_ dengan sheet dan lookup provider simulasi: nominal salah, arah keluar, pending, paid review, duplicate event | PASS |

Total tes Node: **7 grup lulus, 0 gagal**; build lulus. Output mentah tersedia di HASIL-UJI.txt.

## Belum diuji
- Deploy live GAS/Vercel, GUI browser desktop/mobile, actual login, upload workbook XLSX valid dan foto nyata, semua skenario approval, WhatsApp Wamify/Fonnte, NotivGo dan uang nyata, status trigger, backup/restore aktual dan batas kuota.
- Tidak tersedia browser Chromium fungsional di workspace untuk uji visual end-to-end; mock VM bukan pengganti browser.
- Semua data provider/Sheets/Drive dalam uji otomatis disimulasikan. Tidak ada WA yang dikirim, QRIS nyata yang dibuat, pembayaran yang terjadi, atau data produksi yang diubah.
- Uji keamanan UI dan hak akses setiap action harus dilakukan sebelum penggunaan produksi. Ini adalah kandidat staging, bukan jaminan bahwa semua modul bebas bug.

## Perintah verifikasi
Ekstrak ZIP; jalankan di root dengan Node 22.x:
`npm ci && npm run build && npm test`.
Ikuti matriks penerimaan di PANDUAN-POSMIFY-VERCEL.md. Jangan menerbitkan production sampai semua gerbang lolos.
