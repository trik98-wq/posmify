# Panduan deployment POSMIFY ke Vercel
**Versi 23.22.10.8.32.3-V1 | 16 Desember 2026 | WIB**

## 1. Arsitektur final

```text
Pengguna / Browser (HTTPS)
    | POST /api/rpc — domain yang sama
Vercel (public/index.html + Node.js Function)
    | secret server-to-server + token sesi asli
Google Apps Script /exec
    | fungsi bisnis lama | RBAC | LockService | Script Properties
    + Google Sheets (database yang sama)
    + Google Drive (file privat yang sama)
    + Wamify / Fonnte (WA)
    + NotivGo (QRIS dan verifikasi provider)
NotivGo / gateway notifikasi lama --> GAS /exec (webhook lama, langsung)
```

UI keluar dari wadah HTMLService Google; halaman Vercel tidak menampilkan banner bawaan Apps Script. Backend tetap dijalankan oleh Apps Script. Tidak ada iframe, Blogger, atau Cloudflare Worker. URL /exec GAS tetap dapat digunakan sebagai fallback sementara, dan URL webhook tidak perlu berubah jika deployment yang sama diperbarui.

## 2. Backup dan staging — wajib

1. Simpan Code.gs, Index.html, Apps Script manifest, ID deployment, versi deployment terakhir, daftar trigger dan konfigurasi Script Properties secara privat.
2. Buat salinan Google Sheets beserta folder/file Drive yang memang diperlukan untuk staging. Jangan menjalankan transaksi uji di database produksi. Jangan hanya mengganti SPREADSHEET_ID pada project produksi. Untuk staging gunakan project GAS terpisah dengan akun, folder, dan database uji; referensi Drive harus menunjuk file uji yang dimiliki akun eksekusi. Gunakan fitur backup/pemulihan yang tersedia dan verifikasi silang referensi, tidak sekadar menyalin sel berisi ID.
3. Jangan menyalin secret produksi/nomor tujuan WA produksi; gunakan integrasi uji, penerima yang memberi izin, dan tagihan kecil dari lingkungan uji.
4. Catat saldo stok, jumlah data, daftar pengguna, tagihan, payment orders, riwayat dan rekonsiliasi sebagai pembanding.
5. Jangan aktifkan trigger penagihan/WA otomatis staging pada data produksi. Dynamic Approval & Notification Workflow tetap dibatalkan seperti versi dasar.

## 3. Siapkan Google Apps Script

1. Di project staging, ganti Code.gs dengan `apps-script/Code.gs`. Isi Index.html dengan `apps-script/Index.html` bila belum identik. Jangan tempel `public/index.html` sebagai template GAS.
2. Project Settings → Script Properties:
   - Pertahankan `SPREADSHEET_ID` sesuai database yang dituju.
   - Pertahankan konfigurasi dan properti aplikasi lama (termasuk POSM_STORAGE_ROOT, konfigurasi RBAC, WA, NotivGo, dan webhook) sesuai lingkungan.
   - Tambahkan **POSM_VERCEL_RPC_SECRET**, dengan nilai acak minimal 32 karakter, disarankan 64 karakter heksadesimal.
   - Contoh membuat secret lokal: `openssl rand -hex 32` atau `node -e "console.log(require('crypto').randomBytes(32).toString('hex'))"`. Jangan paste hasilnya ke source atau chat publik.
   - Jangan isi POSM_VERCEL_TRANSFER_FOLDER_ID sendiri. Fungsi setup membuat folder khusus.
3. Sebagai pemilik project, jalankan **setupVercelTransport_** sekali dari editor (fungsi private dengan akhiran underscore; bila pemilih fungsi editor tidak menampilkan, buat sementara fungsi `function setupVercelTransport(){setupVercelTransport_();}`, jalankan, lalu hapus wrapper sebelum deploy). Berikan otorisasi Drive dan trigger.
4. Verifikasi Drive *My Drive* akun eksekusi berisi folder **POSMIFY_VERCEL_TRANSFERS**, tidak dibagikan dengan siapa pun, serta Script Property **POSM_VERCEL_TRANSFER_FOLDER_ID** tersedia. Di Triggers pastikan hanya satu **posmVercelCleanup_**, setiap 15 menit. Jangan mengubah folder penyimpanan permanen POSM.
5. Deploy → New deployment → Web app untuk project staging. Pilih Execute as **Me** (pemilik berwenang) dan Who has access **Anyone** bila diizinkan kebijakan Google Workspace. Backend tetap memvalidasi secret transport dan sesi/RBAC; webhook menjalankan validasi lamanya. Jika pilihan akses publik dinonaktifkan organisasi, jangan melonggarkan kebijakan; konsultasikan dengan admin Workspace.
6. Salin URL deployment Web app yang berakhiran `/exec`, bukan `/dev`, editor URL, atau URL redirect googleusercontent. Buka /exec di browser: fallback GAS asli seharusnya tampil.

Untuk production setelah lolos staging: pada project produksi **Manage deployments → Edit → New version** untuk deployment lama, bukan membuat deployment baru tanpa sengaja. Ini mempertahankan URL webhook. Backup dulu, isi Script Property tambahan, jalankan setup dan publikasikan versi baru. Jangan ubah SPREADSHEET_ID atau secret provider existing. Jangan menghapus trigger bisnis lama.

## 4. Siapkan GitHub

1. Ekstrak ZIP. Buka folder POSMIFY-VERCEL; root harus berisi package.json, vercel.json, public/, api/, apps-script/, tools/, tests/.
2. Buat repository GitHub **Private**, misalnya posmify-vercel. Jangan inisialisasi README jika akan push paket yang sudah berisi README.
3. Pastikan file `.gitignore` ikut, dan tidak ada file credential atau data real. Gunakan .env.example hanya sebagai contoh.
4. Cara Git melalui terminal di folder POSMIFY-VERCEL:

```sh
git init
git add .
git commit -m "POSMIFY 23.22.10.8.32.3 Vercel V1"
git branch -M main
git remote add origin https://github.com/USERNAME/posmify-vercel.git
git push -u origin main
```

Ganti USERNAME dengan akun sendiri. Alternatif GitHub web: Add file → Upload files, unggah isi folder, bukan ZIP. Pastikan hidden file .gitignore ikut. Repo privat penting karena backend ada di folder apps-script, walaupun Vercel hanya memublikasikan public dan endpoint api.

## 5. Vercel

1. Masuk https://vercel.com/new → Import Git Repository → pilih repository privat. Hubungkan GitHub jika belum terhubung.
2. Nama proyek misalnya posmify-staging. Framework Preset **Other**. Root Directory **.** (root berisi vercel.json). Node.js **22.x**. Build command `npm run build`. Output Directory `public`. Install command default/npm ci.
3. Di Environment Variables, isi nilai nyata (bukan placeholder):

| Nama | Nilai |
|---|---|
| GAS_URL | https://script.google.com/macros/s/DEPLOYMENT_ID/exec |
| POSM_VERCEL_RPC_SECRET | Nilai secret identik dengan di GAS |
| POSM_ALLOWED_ORIGINS | https://NAMA-PROYEK.vercel.app |

   Contoh apabila domain adalah posmify-staging.vercel.app: nilai POSM_ALLOWED_ORIGINS tepat `https://posmify-staging.vercel.app` (tanpa slash akhir). Untuk domain custom tambahkan dengan koma, tanpa wildcard. Jangan menambahkan domain tak tepercaya. Origin harus sama dengan URL halaman yang dibuka. Setelah deploy pertama jika URL aktual berbeda, edit env lalu **redeploy**. Preview deployment dengan URL berbeda perlu allowlist origin spesifik dan lingkungan Preview terpisah.
4. Deploy. Pastikan log mencetak Build OK. Function memiliki maxDuration 300 detik; timeout gateway 270 detik. Lihat paket Vercel yang mendukung durasi tersebut. Untuk penggunaan operasional bisnis, gunakan paket yang sesuai ketentuan (Hobby untuk personal/nonkomersial; jangan asumsikan gratis).
5. Tes endpoint di terminal (ganti domain):

```sh
curl -X POST 'https://posmify-staging.vercel.app/api/rpc' \
  -H 'Origin: https://posmify-staging.vercel.app' \
  -H 'Content-Type: application/json' \
  -d '{"op":"call","method":"vercelHealth","args":[]}'
```

Hasil ekspektasi (format dapat berbeda):

```json
{"ok":true,"result":{"service":"POSMIFY","transport":"posmify.vercel.v1","version":"23.22.10.8.32.3-V1","transferConfigured":true}}
```

Health hanya memeriksa jalur transport dan konfigurasi property folder, bukan kesiapan nyata seluruh database, role, atau provider. Jika false, periksa setup folder. Jika 403, cek origin. Jika 503, cek URL/secret. Jika 502, cek deployment /exec, akses, dan log GAS. Jika response error Akses transport ditolak, samakan kedua secret. Tidak ada secret di curl atau browser.

6. Buka domain Vercel, login menggunakan user staging yang telah tersedia. Pengguna harus login ulang satu kali saat berpindah origin/dari URL Apps Script ke Vercel; session storage lokal domain berbeda. Setelah itu uji refresh pada menu berjalan. Jangan mengandalkan sesi dari domain lama.

## 6. Upload, download dan QRIS

Gateway sengaja memakai envelope maksimum 3,8 MB di bawah batas fungsi Vercel 4,5 MB. Permintaan sampai 2,8 MB dikirim langsung, sisanya dibagi maksimum 1 juta karakter per bagian. Balasan GAS besar dikirim dalam bagian. Batas agregat 32 juta karakter JSON (bukan 32 MB file mentah), maksimum 40 bagian. File sementara hanya di folder privat milik akun eksekusi, metadata di Script Properties, terikat token sesi dan actor, 60 transfer total / 8 per actor. Folder sementara di-trash setelah selesai atau cleanup (TTL 30 menit, trigger 15 menit); ini bukan penyimpanan permanen atau penghapusan fisik dari Trash. Pantau kuota Drive dan Script Properties. Komit tidak diulang otomatis; bila jaringan error setelah commit, cek riwayat sebelum mencoba lagi.

- Excel: tetap batas lama 9 MiB data mentah, penggunaan preview/commit, validasi workbook dan duplikasi. Uji Excel valid, invalid, mendekati batas, jaringan putus. File 9 MiB menghasilkan Base64 sekitar 12 MiB.
- Foto dan bukti inventaris/kas/stock: validasi MIME, ukuran asli dan hak akses lama dipertahankan (umumnya 3 MiB); kamera melalui HTTPS dan izin browser. Uji kompresi, upload, preview, baca kembali, hapus/ganti, dan akses user lain.
- PDF/dokumen: batas per jenis tetap dari source lama (mis. penyimpanan PDF 5 MiB); uji cetak, download, popup, BAST.
- WhatsApp: panggilan provider tetap dari GAS melalui UrlFetchApp. Key tidak ditambahkan ke frontend Vercel.
- NotivGo: pengaturan lama tetap. Endpoint webhook **langsung ke URL GAS /exec** (bukan /api/rpc). Jangan mengganti handler dengan appendRow contoh. `order.paid` harus cocok order_ref, amount, event_id, serta diverifikasi pada provider. Webhook berulang tidak boleh mencatat dua kali; status paid belum otomatis mengesahkan kas tanpa rekonsiliasi admin.
- Kode unik: 1–999 dialokasikan oleh cashUniqueAmount_ di bawah lock transaksi asli. Misal pokok Rp100.000 + 137 = Rp100.137 (kode hanya ilustrasi; tidak dipilih pengguna). Nominal total harus sama pada QRIS, order provider, webhook dan mutasi rekening. Pokok/kode tersimpan terpisah; nominal masuk dicatat sesuai aturan lama. Jangan mengubah order historis.

## 7. Checklist penerimaan staging (isi PASS/FAIL)

| Skenario | Ekspektasi |
|---|---|
| Login, daftar, OTP, ubah/reset password | User aktif dapat masuk, user nonaktif ditolak, kredensial salah/expired ditolak; OTP ke nomor uji |
| Refresh/login/logout | Menu aktif dipulihkan saat sesi valid; logout membatalkan token |
| RBAC seluruh role | Admin Utama, Supervisor, Admin Gudang, Sales, Finance Area, Kurir, Manager dan role kustom; tiap submenu dan pemanggilan langsung harus sesuai izin |
| POSM | Buat permintaan termasuk role selain Sales sesuai RBAC, approval/penolakan, pengembalian dari Sales, mutasi, master dan stock, stok opname; perubahan stok satu kali, nomor lama sesuai |
| Inventaris dan aset | Serah terima, BAST, kamera, pemeriksaan Finance, upload/revisi/verifikasi, jadwal, foto tidak publik |
| KPI sales | Target, bulk target, preview & commit Excel, dashboard total tim SPV dan laporan |
| Kas | Team, tagihan, pengajuan, approval, mutasi, status, rekonsiliasi, riwayat |
| WA | Pemilihan Wamify/Fonnte, template, test provider, follow-up cooldown, pengembalian POSM notifikasi, OTP dan reminder sesuai role |
| NotivGo | Cek koneksi, buat QRIS, pastikan nominal unik, cek/cancel, webhook valid, nominal salah, event duplikat, provider gagal, review dan rekonsiliasi |
| Pengaturan | Branding, role/jabatan, template, setting WA, log, backup/restore staging, status modul off/hide/read melarang operasi |
| Tombol dan tampilan | Semua menu/aksi, progress saat klik, responsive HP, desktop, popup, cetak, load CDN tanpa error |
| Transport | File 3 MiB, Excel 9 MiB valid, respons besar, cross-session transfer, link bukti, cleanup, jaringan putus, periksa tidak ada duplikasi |
| Keamanan | Uji stored/DOM XSS pada seluruh form dan template, akses akun di luar scope, kebocoran data/token/API key, rate limit, audit authorization semua action; lakukan dengan data uji |

**Gerbang produksi:** semua uji di atas lolos, audit XSS dan hak akses selesai, backup dan rollback sudah diuji. Uji lokal dalam paket bukan pengganti UAT ini.

## 8. Troubleshooting dan rollback

| Gejala | Tindakan |
|---|---|
| Login tidak merespons | DevTools Network → /api/rpc, cek health, status HTTP/JSON dan Executions GAS |
| 403 origin | Pastikan URL asal tepat, env ditetapkan dan redeploy |
| JSON tidak valid | GAS salah URL, belum deploy versi baru, redirect login Google, atau error Apps Script |
| File gagal | Pastikan folder transfer privat, trigger, sesi masih valid, ukuran dan MIME; jangan klik ulang setelah commit tanpa cek riwayat |
| Waktu tunggu habis | Periksa Executions dan status data langsung; jangan retry mutasi otomatis |
| WA tidak terkirim | Uji provider di GAS, key/sender dan nomor tujuan, template, audit log |
| Webhook tidak masuk | Cek URL /exec yang tepat, event_id/order_ref/amount, log NotivGo dan GAS, jangan arahkan ke RPC |
| Tampilan berantakan | Periksa pemuatan Tailwind/Font Awesome/SheetJS/Chart.js/SweetAlert CDN melalui HTTPS, Console, cache, dan perangkat; UI visual belum diverifikasi live |

Rollback Vercel: gunakan Redeploy/rollback ke deployment terakhir yang diketahui baik, atau gunakan URL GAS fallback. Rollback GAS: Manage deployments pilih versi lama yang telah dibackup. **Jika masih ada transaksi pembayaran dan file aktif, jangan restore database lama secara otomatis**; rekonsiliasi perubahan setelah cutover dulu. Matikan trigger cleanup baru jika rollback permanen, verifikasi tidak ada transfer berjalan, lalu rapikan hanya folder sementara yang dibuat oleh V1. Jangan hapus folder/file bisnis atau event historis.

## Referensi resmi
- Vercel Git import: https://vercel.com/docs/git
- Vercel Node.js runtime: https://vercel.com/docs/functions/runtimes/node-js
- Batas fungsi: https://vercel.com/docs/functions/limitations
- Project configuration: https://vercel.com/docs/project-configuration
- Apps Script Web Apps: https://developers.google.com/apps-script/guides/web
- Kuota Apps Script: https://developers.google.com/apps-script/guides/services/quotas
