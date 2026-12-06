# SEMAR online (gratis) di Streamlit Community Cloud

Panduan ini memasang SEMAR (Dashboard, Semar, Pemeriksaan Barang) di internet dengan alamat `https://nama-pilihan.streamlit.app`.
HTTPS membuat kamera ponsel bisa dipakai langsung dari halaman Pemeriksaan Barang.

## Yang perlu disiapkan
- Akun GitHub (gratis): github.com
- API key DeepSeek yang saldonya sudah terisi (DEEPSEEK_API_KEY, diawali `sk-`)
- NIP (18 digit) orang yang akan menjadi admin aplikasi

## Langkah

### 1. Buat repositori PRIVAT di GitHub
Di github.com: New repository, beri nama `semar`, pilih **Private**, lalu Create.
Repositori harus privat karena berisi file data Anda (Database Pengetahuan dan data dashboard).

### 2. Unggah isi folder ini ke repositori
Cara termudah: **GitHub Desktop** (desktop.github.com), pilih Add local repository ke folder ini, lalu Commit dan Publish repository (centang Keep this code private).

Cara lewat web: di repositori klik Add file, Upload files, lalu seret semua berkas. Folder berawalan titik kadang terlewat saat diseret.
Pastikan ada `.streamlit/config.toml` dan `_komponen_sheet/index.html`. Bila hilang, buat lewat Add file, Create new file, ketik nama lengkap dengan foldernya, lalu tempel isinya.

Jangan unggah file `.env` atau `secrets.toml` yang berisi nilai asli.

### 3. Pasang di Streamlit Community Cloud
1. Buka share.streamlit.io lalu masuk dengan akun GitHub (izinkan akses ke repositori privat bila diminta).
2. Klik Create app, pilih repositori `semar`, branch `main`, dan **Main file path: `app_web.py`**.
3. Pilih subdomain, misalnya `semar-kppbc`.
4. Buka **Advanced settings**: Python version `3.12`, dan pada kolom **Secrets** tempel (nilai diganti dengan yang asli):

```toml
DEEPSEEK_API_KEY = "sk-..."
DATABASE_URL = "postgresql://...   (dari Neon, lihat langkah 4)"
SEMAR_ADMIN_NIP = "NIP-admin-18-digit"
```

5. Klik Deploy. Pemasangan pertama memakan beberapa menit.

### 4. Uji
- Buka alamat aplikasi, masukkan kata sandi.
- Dashboard tampil; coba halaman Pemeriksaan Barang dengan satu dokumen.
- Di HP: buka alamat yang sama, di slot foto aktifkan Buka kamera.

### 4. Database untuk foto dokumentasi 7 hari (Neon, gratis)
Foto dan file yang diunggah di halaman Pemeriksaan Barang disimpan 7 hari dan muncul di kolom U **file dokumentasi** pada sheet (tombol Lihat dan Unduh).
Di server, file lokal hilang setiap aplikasi restart, jadi diperlukan database di luar server:

1. Buka neon.com, daftar (boleh dengan akun GitHub atau Google), lalu **Create project**. Pilih region terdekat (mis. Singapore).
2. Di dashboard proyek klik **Connect**, lalu salin **connection string** (diawali `postgresql://`).
3. Tempel sebagai `DATABASE_URL` pada Secrets (di dalam tanda kutip), lalu simpan dan muat ulang aplikasi.
4. Buka halaman Pemeriksaan Barang, buka kotak **Penyimpanan 7 hari**, lalu klik **Periksa penyimpanan**. Harus muncul "Tersambung".

**Nama dan ukuran file dokumentasi.** Saat disimpan, nama file otomatis diawali nomor pendaftaran dokumen (6 angka), misalnya `label plywood.jpg` menjadi `019285 - label plywood.jpg`. Bila nomor pendaftaran dikoreksi di tab Koreksi, awalan nama file ikut diganti. Foto dikompres sampai ukurannya paling besar 75% dari aslinya (sisi terpanjang paling besar 2400 piksel). PDF dimampatkan sebisanya: PDF berisi foto/scan bisa mengecil, PDF yang hanya berisi teks hampir tidak berubah. Jenis file lain (doc, xls, zip, dan sejenisnya) disimpan apa adanya. Hanya file yang disimpan ke dokumentasi yang dikompres; file yang dibaca OCR tetap yang asli.

**Mengunduh dokumentasi dari sheet.** Klik sel kolom U (file dokumentasi) pada baris mana pun untuk mengunduh semua file di sel itu, satu per satu sebagai file terpisah (bukan zip), dengan jeda sekitar 0,6 detik. Tombol Lihat dan Unduh pada tiap file tetap bisa dipakai untuk satu file. Pada unduhan pertama, Chrome dan Edge dapat menampilkan pertanyaan "Izinkan mengunduh beberapa file?"; pilih **Izinkan** agar semua file turun. Izin ini diingat peramban.

Tabel dibuat otomatis (`semar_baris` dan `semar_berkas`). Database lama diperbarui otomatis: kolom `pemilik` (NIP pembuat baris) ditambahkan, dan baris lama diberi pemilik dari data pembuatnya. Baris lama yang tidak punya data pembuat hanya terlihat oleh admin.

**Data per akun.** Sheet Pemeriksaan Barang menampilkan baris yang dibuat akun yang sedang masuk. Tombol Kosongkan pada pegawai hanya menghapus barisnya sendiri; pada admin menghapus semua baris milik semua pegawai. Admin melihat data terbaru pegawai setelah memuat ulang halaman (data dimuat saat sesi dimulai). Peran admin yang dicabut berlaku pada pemuatan data berikutnya, paling lambat satu menit. Baris dan file yang lebih tua dari 7 hari dihapus otomatis setiap ada sesi baru.
Tanpa `DATABASE_URL`, aplikasi memakai file lokal `data_semar/` (cukup untuk komputer sendiri, tidak untuk server).

## Memperbarui
- Ubah kode atau Database Pengetahuan: commit ke GitHub, aplikasi otomatis diperbarui.
- Ganti sandi atau API key: share.streamlit.io, menu titik tiga di aplikasi, Settings, Secrets.

## Login dan akun pengguna
Setiap orang punya akun sendiri, dengan tiga jenis akun:

| Jenis akun | Halaman yang bisa dibuka | Masuk dengan | Data pendaftaran |
|---|---|---|---|
| **Admin** | Semua halaman, tanpa batas (termasuk Pengguna) | NIP (18 digit) | seperti Pegawai BC |
| **Pegawai BC** | Dashboard, Semar (chat), Pemeriksaan Barang | NIP (18 digit) | Nama, NIP, Jabatan, Satker, Seksi, **nomor WhatsApp**, kata sandi |
| **Pengguna Jasa** | Semar (chat) saja | NIK (16 digit, karena tidak punya NIP) | Nama, NIK, **nomor WhatsApp**, kata sandi |

Di halaman pendaftaran, pilih dulu **Daftar sebagai** Pegawai BC atau Pengguna Jasa. Nomor WhatsApp wajib dan harus nomor seluler Indonesia (mis. `081234567890`, `+62 812-3456-7890`); disimpan dalam bentuk `62812...`.
Pengguna Jasa tidak bisa membuka Dashboard maupun Pemeriksaan Barang, dan chat Semar mereka hanya menjawab dari Database Pengetahuan dan website (perintah dashboard tidak berlaku). Pembatasan dijaga di sisi server, bukan hanya dengan menyembunyikan menu.
Akun lama otomatis menjadi Pegawai BC; nomor WhatsApp-nya bisa diisi lewat tombol **Nomor WhatsApp** di sidebar. Admin mengubah jenis akun di halaman **Pengguna**, bagian Kelola akun.
- **Pendaftar baru menunggu persetujuan admin.** Admin menyetujui, menolak, menonaktifkan, mengubah jenis akun, mereset kata sandi, atau menghapus akun di halaman **Pengguna** (hanya tampil untuk admin).
- **Admin pertama:** orang yang mendaftar sebagai Pegawai BC dengan NIP yang sama dengan `SEMAR_ADMIN_NIP` otomatis menjadi admin dan langsung aktif. Daftarlah dengan NIP itu terlebih dahulu.
- Di server, tanpa `SEMAR_ADMIN_NIP` pendaftaran ditutup. Tanpa `DATABASE_URL`, akun hilang saat aplikasi restart, jadi isi database dulu (langkah 4).
- **Tetap masuk setelah refresh, batas diam 2 jam.** Setelah masuk, peramban menyimpan kunci acak (cookie `semar_sesi`) dan database menyimpan hash-nya (tabel `semar_sesi`, dibuat otomatis). Refresh halaman, tab baru, atau sambungan yang terputus tidak meminta masuk lagi selama pengguna tidak diam lebih dari 2 jam; setelah itu harus masuk lagi. Batas ini bisa diubah lewat `IDLE_MENIT` di `akun.py`. Tombol **Keluar**, menonaktifkan akun, menghapus akun, dan reset kata sandi oleh admin langsung mengakhiri sesinya.
- Kata sandi disimpan sebagai hash (tidak bisa dibaca siapa pun, termasuk admin). 5 kali salah berturut-turut mengunci akun 15 menit.
- Lupa kata sandi: minta admin mereset (kata sandi sementara), lalu ganti lewat tombol **Ganti kata sandi** di sidebar.
- **Admin lupa kata sandi:** buka Neon, SQL Editor, jalankan `DELETE FROM semar_pengguna WHERE nip = 'NIP-admin';`, lalu daftar ulang dengan NIP itu (otomatis admin lagi).
- Di komputer sendiri, orang yang mendaftar pertama menjadi admin. Untuk melewati login saat pengembangan lokal, atur `SEMAR_TANPA_LOGIN=1` pada file `.env` (diabaikan di server).

## Pembagian Tim (sub halaman Pemeriksaan Barang)
Di halaman Pemeriksaan Barang ada dua sub halaman: **Pemeriksaan** (seperti biasa) dan **Pembagian Tim**.
- Masukan: unggah foto/PDF, buka kamera, tempel screenshot (Ctrl+V), atau unggah Excel/CSV yang memuat kolom Jenis Dok dan Nama PU.
- Foto/PDF dibaca OCR dan SEMAR (DeepSeek, sama seperti Pemeriksaan); jumlah dokumen per perusahaan dihitung oleh program, bukan oleh AI. Excel/CSV dibaca langsung tanpa AI.
- Sheet 1: perusahaan x BC25, BC27, BC41, BC261, BC262, dan kolom Tim (dropdown Tim 1 / Tim 2). Pembagian awal dibuat seimbang; bisa diubah.
- Sheet 2: hasil pembagian per tim, berubah seketika saat Tim dipilih. Tombol **Cetak**, **Kirim foto ke WhatsApp**, dan **Unduh foto**.
- Berkas baru yang harus ikut diunggah ke GitHub: `halaman_tim.py` dan `pembagian_tim.py`. Folder `_komponen_tempel/` dibuat otomatis seperti `_komponen_sheet/`.
- Data Pembagian Tim hanya ada selama sesi (tidak masuk database) dan hilang bila halaman dimuat ulang.
- Kirim ke WhatsApp: di HP membuka lembar bagikan; di komputer foto disalin ke clipboard lalu ditempel (Ctrl+V) di chat WhatsApp Web, atau diunduh bila peramban tidak mengizinkan.

## Yang perlu Anda ketahui
- **Tidur otomatis.** Aplikasi tanpa kunjungan 12 jam akan tidur. Buka alamatnya dan klik "Yes, get this app back up!" (sekitar satu menit).
- **Batas sumber daya dan tanpa jaminan.** Layanan gratis ini punya batas CPU/RAM (dokumentasi Streamlit menyebut sekitar 2,7 GB RAM; bisa berubah tanpa pemberitahuan) dan tidak ada SLA.
- **Sheet disimpan 7 hari.** Dengan `DATABASE_URL` terisi, baris sheet dan foto dokumentasi tetap ada setelah refresh atau aplikasi tidur, lalu dihapus otomatis setelah 7 hari. **Setiap pegawai hanya melihat baris sheet dan file dokumentasi hasil generate akunnya sendiri; hanya admin yang melihat semua data.** Tetap **unduh .xlsx** untuk arsip, karena data di sheet dan database hilang setelah 7 hari.
- **Kapasitas database gratis terbatas** (cek halaman harga Neon). Foto disimpan maksimal 2400 piksel pada sisi terpanjang dan file di atas 20 MB tidak disimpan.
- **Admin mengendalikan akses.** Akun yang dinonaktifkan atau dihapus admin tertutup paling lambat dalam satu menit, tetapi baris sheet dan foto dokumentasi yang sudah dibuat tetap tersimpan sampai 7 hari dan tetap terlihat oleh admin.
- **Dokumen keluar dari instansi.** Dokumen dan foto dikirim ke DeepSeek (seperti sekarang) dan diproses di server hosting di luar negeri. Pastikan kebijakan instansi Anda mengizinkan.
- **Website sumber pengetahuan.** Sebagian situs bisa menolak akses dari server. Periksa lewat tombol Lihat isi basis pengetahuan.
- **Suara.** Bila suara pria dari server tidak jalan, tambahkan `SEMAR_MESIN = "peramban"` pada Secrets.
- **Akses lebih ketat (opsional).** Pengaturan Sharing di Streamlit bisa membatasi penonton ke email tertentu. Menurut forum Streamlit, aplikasi privat gratis dibatasi jumlahnya; kebijakan ini bisa berubah.

## Gambar latar
Latar aplikasi berwarna putih bergradasi dengan gambar Semar berseragam Bea Cukai (transparan 20%).
Untuk memakai gambar sendiri, simpan satu berkas bernama `latar_semar.png` (atau `.webp` / `.jpg`) di folder aplikasi, sejajar dengan `app_web.py`, lalu unggah ke GitHub dan restart aplikasi.
Gambar itu otomatis dibuat transparan 20% dan diperkecil. Gambar yang berlatar transparan (PNG) paling bagus hasilnya. Hapus berkasnya untuk kembali ke gambar bawaan.

## Dipakai di komputer sendiri
`jalankan_semar_web.bat` tetap bisa dipakai seperti biasa. Halaman login juga tampil di komputer sendiri; orang yang mendaftar pertama menjadi admin. Untuk melewati login saat dipakai sendiri, tulis `SEMAR_TANPA_LOGIN=1` di file `.env`.
