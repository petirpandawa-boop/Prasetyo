# Database Personil

Aplikasi web Flask untuk mengelola data personil dengan fitur CRUD, login admin, pencarian, filter satuan, pagination, upload foto, dan export CSV, Excel, serta PDF.

## Fitur Utama

- CRUD data personil
- Login berbasis session Flask dengan cookie aman untuk production
- Password admin disimpan dengan hashing
- Akun default/bootstrap tidak aktif secara default; buat akun awal melalui variabel `.env` hanya saat inisialisasi pertama.
- Pagination daftar personil, 10 data per halaman
- Pencarian berdasarkan nama, NRP, atau jabatan
- Filter berdasarkan satuan
- Upload foto dengan validasi jenis file dan batas ukuran 2 MB
- Fallback ke foto default bila upload kosong atau file lama tidak ditemukan
- Export data sesuai hasil filter aktif ke CSV, Excel, dan PDF
- Export PDF detail per personil dengan layout formal gaya kutipan riwayat hidup
- Fondasi data riwayat hidup diperluas dengan tabel relasi untuk pendidikan, bahasa, pangkat, dan jabatan
- Helper field dinamis untuk usia, masa dinas, pangkat aktif, dan jabatan aktif
- Halaman admin terpisah untuk mengelola data berulang per personil
- Halaman detail personil lebih lengkap dan siap menjadi dasar export PDF riwayat hidup
- Export PDF detail personil dirapikan agar mengikuti susunan resmi “Kutipan Riwayat Hidup”
- Sistem akun sekarang mendukung role `super_admin`, `operator_disminpers`, `admin`, `pimpinan`, dan `user`
- Dashboard terpisah untuk `super_admin`, `operator_disminpers`, `admin`, `pimpinan`, dan `user` setelah login
- Statistik dashboard admin untuk jenis kelamin, agama, pangkat aktif, kelompok usia, dan lama jabatan > 2 tahun
- Halaman edit personil kini menjadi workspace terpadu berbasis tab untuk kebutuhan kerja Admin Personil
- Status kesehatan dan riwayat samapta kini dapat dikelola langsung dari halaman edit personil
- Halaman tambah personil kini memakai workspace terpadu yang konsisten dengan halaman edit
- Aplikasi kini mendukung dua jenis personil: `militer` dan `pns`
- Form, detail, pencarian, dashboard user, dan export kini menyesuaikan NRP/NIP secara aman
- Personil militer strata `Bintara` dan `Tamtama` kini mendukung field `asal_lulusan` untuk kebutuhan monitoring pembinaan Koarmada III
- `Profesi` kini menjadi field langsung pada identitas utama, dan `Tanda Jasa` dikelola sebagai riwayat relasional yang sederhana

## Struktur Project

- `app.py`
- `config.py`
- `models.py`
- `personil_utils.py`
- `wsgi.py`
- `requirements.txt`
- `templates/`
- `static/img/`
- `private_uploads/`
- `static/uploads/` legacy kosong untuk kompatibilitas lama
- `instance/`

## Cara Menjalankan di Windows CMD

1. Masuk ke folder project:

```bat
cd "C:\Users\user\OneDrive\Documents\New project\personil_app"
```

2. Buat virtual environment:

```bat
python -m venv .venv
```

3. Aktifkan virtual environment:

```bat
.venv\Scripts\activate
```

4. Install dependensi:

```bat
pip install -r requirements.txt
```

5. Jalankan aplikasi:

```bat
python app.py
```

6. Buka browser:

```text
http://127.0.0.1:5000
```

## Opsi Konfigurasi

- `PUBLIC_PERSONIL_PAGES=true`
  - `true`: halaman daftar dan detail tetap bisa diakses tanpa login
  - `false`: halaman daftar dan detail ikut wajib login
- `DETAIL_PDF_REQUIRES_LOGIN=true`
  - `true`: export PDF detail hanya untuk admin login
  - `false`: export PDF detail bisa diakses tanpa login
- `PERSONIL_PER_PAGE=10`
- `SECRET_KEY`
- `DATABASE_URL`
- `DEFAULT_ADMIN_USERNAME`
- `DEFAULT_ADMIN_PASSWORD`
- `DEFAULT_SUPER_ADMIN_USERNAME`
- `DEFAULT_SUPER_ADMIN_PASSWORD`
- `USER_CAN_EXPORT_OWN_PDF`
- `DETAIL_PDF_HEADER_LINE_1`
- `DETAIL_PDF_HEADER_LINE_2`
- `DETAIL_PDF_TITLE`

## Struktur Data Tahap 1

Tabel utama `personil` sekarang mendukung field tambahan berikut:

- `jenis_personil`
- `korps`
- `kelompok_militer` (dipakai sebagai penyimpanan internal untuk strata militer)
- `pangkat_militer`
- `asal_lulusan`
- `nip`
- `tmt_tni`
- `tmt_fiktif`
- `golongan_pns`
- `ruang_pns`
- `tmt_pns`
- `tempat_lahir`
- `tanggal_lahir`
- `jenis_kelamin`
- `suku`
- `agama`
- `alamat`
- `no_hp`
- `email`
- `profesi`

Tabel relasi baru:

- `pendidikan_umum`
- `pendidikan_militer`
- `bahasa_asing`
- `bahasa_daerah`
- `riwayat_pangkat`
- `riwayat_golongan_pns`
- `riwayat_jabatan`
- `status_kesehatan`
- `riwayat_samapta`
- `riwayat_tanda_jasa`
- `riwayat_pendidikan`
- `pengajuan_surat_izin_jalan`

Helper/properti dinamis pada model `Personil`:

- `pangkat_aktif`
- `jabatan_aktif`
- `jabatan_lengkap`
- `usia`
- `masa_dinas_prajurit`
- `masa_dinas_dalam_pangkat`
- `lama_jabatan`

Migrasi schema dilakukan ringan saat aplikasi start:

- kolom baru pada tabel `personil` ditambahkan jika belum ada
- tabel relasi baru dibuat jika belum ada
- data lama tanpa `jenis_personil` otomatis dianggap `militer`
- data lama tidak dihapus

## Dukungan Militer dan PNS

- `jenis_personil = militer`
  - memakai `NRP`
  - menampilkan field militer seperti `korps`, `tmt_tni`, `tmt_fiktif`, `strata militer`, dan `pangkat_militer`
  - `strata militer` didukung dengan pilihan `PATI`, `Perwira`, `Bintara`, dan `Tamtama`
  - pilihan `pangkat_militer` pada form utama otomatis difilter sesuai `strata militer`
  - jika strata militer adalah `Bintara` atau `Tamtama`, field `asal_lulusan` ditampilkan dengan pilihan `Kodiklatal` atau `Satdik III`
  - mendukung `riwayat_pangkat`, `pendidikan_militer`, dan `riwayat_samapta`
- `jenis_personil = pns`
  - memakai `NIP`
  - menampilkan field PNS seperti `golongan_pns`, `ruang_pns`, dan `tmt_pns`
- label tampilan `Ruang` di UI disederhanakan menjadi `Pangkat`
- `Master Formasi Jabatan` kini menjadi dasar pengisian jabatan aktif personil dan keterisian slot jabatan per satuan
- Select atau dropdown dengan lebih dari 5 opsi kini otomatis memiliki kolom pencarian agar input data lebih cepat

## Master Formasi Jabatan

- Master formasi jabatan dikelola per satuan dan setiap formasi mewakili satu slot jabatan resmi.
- Setiap formasi kini mendukung `Jenis Formasi`:
  - `Militer` dengan `Strata Jabatan`, `Pangkat Target`, dan `Kelas Jabatan`
  - `PNS` dengan `Golongan Target` dan `Kelas Jabatan`
- Untuk formasi `Militer`, field `Korps Target` kini mengikuti strata yang dipilih:
  - `Perwira`: `Pelaut`, `Teknik`, `Elektronika`, `Suplai`, `Marinir`, `Khusus`, `Hukum`, `PM`
  - `Bintara`: memakai daftar korps Bintara yang sudah ada di sistem
  - `Tamtama`: memakai daftar korps Tamtama yang sudah ada di sistem
- Saat input atau edit personil, admin memilih formasi jabatan aktif yang tersedia sesuai satuan.
- Nama formasi otomatis menjadi `Jabatan Aktif` personil.
- Satu formasi hanya boleh diisi satu personil aktif pada saat yang sama.
- Status `Kosong` atau `Terisi` dihitung otomatis dari ada atau tidaknya personil pengisi.
- Dashboard formasi jabatan membaca master formasi aktif secara langsung, sehingga slot kosong tetap ikut dihitung meskipun belum ada personil pengisi.
- Struktur data formasi juga sudah siap dipakai untuk filter seperti formasi kosong berdasarkan `Pangkat Target`, `Golongan Target`, dan `Kelas Jabatan`.
  - mendukung `riwayat_golongan_pns`
  - mendukung tab `Riwayat Pendidikan` dengan struktur sederhana `Tanggal Lulus` dan `Nama Pendidikan`
  - tab `riwayat_samapta` dan field militer tidak ditampilkan

Field universal yang tetap dipakai keduanya:

- `nama`
- `tempat_lahir`
- `tanggal_lahir`
- `jenis_kelamin`
- `suku`
- `agama`
- `alamat`
- `no_hp`
- `email`
- `foto`
- `jabatan`
- `satuan`
- `keterangan`
- `status_kesehatan`
- `riwayat_jabatan`
- `pendidikan_umum`
- `bahasa_asing`
- `bahasa_daerah`

Pencarian daftar personil sekarang mendukung `nama`, `NRP`, `NIP`, dan `jabatan`.
Export data umum sekarang menggunakan kolom `NRP / NIP`.
Export PDF detail tetap aman untuk personil PNS dan tetap tidak menampilkan status kesehatan maupun riwayat samapta.

## Master Korps

- Korps personil militer kini memakai master data terstruktur, bukan input teks bebas
- Master korps disediakan per strata:
  - `Perwira` dan otomatis dipakai juga untuk `PATI`
  - `Bintara`
  - `Tamtama`
- Form tambah/edit personil militer memfilter pilihan korps otomatis berdasarkan `Strata Militer`
- `super_admin` dapat mengelola master korps:
  - melihat daftar korps
  - menambah korps baru
  - mengedit korps
  - mengaktifkan / menonaktifkan korps
  - menghapus korps jika belum dipakai oleh data personil atau master formasi terkait
- Data lama tetap aman karena nilai `korps` di tabel `personil` tetap dipertahankan sebagai teks, sehingga record lama yang belum cocok dengan master masih bisa dibuka dan dibersihkan bertahap
- Dashboard admin kini menyiapkan statistik `Komposisi Korps Militer` untuk ringkasan persentase per korps

## Master Satuan

- Field `Satuan` pada data personil kini membaca dari master data satuan, bukan input teks bebas
- `super_admin` dapat mengelola master satuan:
  - melihat daftar satuan
  - menambah satuan baru
  - mengedit nama satuan
  - mengaktifkan / menonaktifkan satuan
  - mengatur urutan tampilan
  - menghapus satuan jika belum dipakai oleh data personil, master formasi, atau cakupan admin
- Dropdown `Satuan` pada form tambah/edit personil hanya menampilkan satuan aktif
- Data lama tetap aman karena nilai `personil.satuan` tetap dipertahankan sebagai teks; jika ada nilai lama yang belum ada di master, nilai itu tetap dapat dibuka dan dipilih sebagai data legacy

## Master Jabatan Aktif dan Admin Satuan

- Jabatan aktif sekarang dapat dikelola sebagai master per satuan melalui `Master Jabatan Aktif`
- Field `Jabatan Aktif` pada form tambah/edit personil kini memakai dropdown yang otomatis menyesuaikan `Satuan`
- `super_admin` dapat mengatur akun admin secara lebih fleksibel:
  - `Admin Penuh` untuk akses seluruh Koarmada III
  - `Admin Terbatas` dengan daftar satuan tanggung jawab
  - permission operasional seperti lihat data, tambah/edit/hapus, kelola riwayat, export dokumen, lihat dashboard, dan kelola master jabatan aktif
- UI `Manajemen Admin` kini dirapikan untuk `super_admin`:
  - daftar admin menampilkan status aktif/nonaktif, mode admin, jumlah satuan diampu, dan ringkasan permission
  - halaman pengaturan admin dibagi menjadi bagian `Informasi Akun`, `Mode Admin`, `Cakupan Satuan`, dan `Permission Operasional`
  - admin terbatas wajib memiliki minimal satu satuan dan permission agar konfigurasi tidak tersimpan tanpa makna
- Pembatasan admin terbatas diterapkan di backend untuk:
  - daftar personil
  - detail personil
  - edit/hapus personil
  - kelola riwayat
  - export data
  - dashboard admin
- Data lama tetap aman karena nilai `personil.jabatan` tetap disimpan sebagai teks; bila ada jabatan lama yang belum masuk master satuan, nilai tersebut tetap bisa dibuka sebagai data legacy dan dibersihkan bertahap
- `super_admin` juga dapat menghapus `Master Formasi Jabatan` jika formasi tersebut belum memiliki personil pengisi aktif
- Pada halaman `Manajemen Admin`, `super_admin` kini juga dapat menghapus akun yang aman dihapus; sistem akan menolak jika akun masih dipakai oleh relasi penting atau jika penghapusan berisiko menghilangkan satu-satunya akun `super_admin`

Validasi backend tambahan:

- jika `jenis_personil = militer`, `strata militer` wajib dipilih
- `pangkat_militer` wajib dipilih dan harus sesuai dengan strata `PATI/Perwira/Bintara/Tamtama`
- jika strata militer `Bintara` atau `Tamtama`, `asal_lulusan` wajib dipilih
- validasi yang sama juga diterapkan pada `riwayat_pangkat`

## Monitoring Dashboard Admin

- Dashboard admin tetap menampilkan total personil dan komposisi statistik utama
- Dashboard progres input per satuan kini tersedia untuk monitoring operasional:
  - menampilkan `Total Satuan`, `Sudah Mulai Input`, `Belum Mulai`, dan `Total Personil Terinput`
  - menampilkan tabel ranking satuan berdasarkan jumlah data personil yang sudah masuk
  - status progres sederhana:
    - `Belum Mulai` jika jumlah personil pada satuan = 0
    - `Sedang Berjalan` jika jumlah personil pada satuan > 0
  - `super_admin` melihat seluruh satuan
  - `admin` melihat progres sesuai scope dashboard-nya; admin penuh melihat seluruh satuan, admin terbatas melihat satuan yang menjadi tanggung jawabnya
- Monitoring pembinaan kini dibagi menjadi 3 kelompok:
  - Perwira dengan lama jabatan lebih dari 2 tahun
  - Bintara/Tamtama lulusan `Kodiklatal` dengan lama jabatan minimal 5 tahun
  - Bintara/Tamtama lulusan `Satdik III` dengan lama jabatan minimal 10 tahun
- Filtering dilakukan di backend menggunakan `riwayat_jabatan` terbaru sebagai dasar perhitungan `lama_jabatan`

## Alur Kelola Data Tahap 2

1. Tambahkan atau edit identitas utama personil melalui form utama.
2. Untuk data yang sudah ada, buka halaman edit personil.
3. Seluruh data dikelola dari satu workspace berbasis tab:
   - Riwayat Pangkat
   - Riwayat Jabatan
   - Status Kesehatan
   - Riwayat Samapta
   - Pendidikan Umum
   - Pendidikan Militer
   - Bahasa Asing
   - Bahasa Daerah
   - Tanda Jasa
4. Admin dapat menambah, mengedit, dan menghapus data berulang tanpa keluar dari halaman edit.
5. Halaman detail otomatis menampilkan ringkasan dinamis, status kesehatan, dan riwayat samapta 2 tahun terakhir.

## Profesi dan Tanda Jasa

- `Profesi`
  - tidak lagi memakai tab terpisah
  - sekarang menjadi field langsung pada `Identitas Utama`
  - ditampilkan juga di halaman detail personil
- `Riwayat Tanda Jasa`
  - kini menjadi fitur nyata, bukan placeholder
  - setiap personil dapat memiliki banyak data tanda jasa
  - field yang dipakai sengaja disederhanakan:
    - `Tanggal Tanda Jasa`
    - `Tanda Jasa Lengkap`
  - dapat ditambah, diedit, dan dihapus dari workspace edit yang sama

## Riwayat Pendidikan PNS

- Personil `PNS` kini memiliki tab khusus `Riwayat Pendidikan`
- Struktur field disamakan dengan pola `Pendidikan Militer` agar konsisten:
  - `Tanggal Lulus`
  - `Nama Pendidikan`
- Data dapat ditambah, diedit, dihapus dari workspace yang sama
- Riwayat ini juga tampil pada halaman detail personil PNS

## Pengajuan Surat Izin Jalan

- Modul baru `Pengajuan Surat Izin Jalan` mendukung role:
  - `user`: membuat pengajuan dan melihat pengajuan miliknya sendiri
  - `admin`: hanya dapat melihat atau memproses SIJ jika permission SIJ diberikan oleh `super_admin`
  - `super_admin`: mengakses seluruh pengajuan dan mengatur permission SIJ admin
- Permission SIJ untuk admin kini dipisahkan secara khusus:
  - `Lihat pengajuan SIJ`
  - `Buat SIJ`
  - `Proses SIJ`
  - `Approval SIJ`
  - `Generate dokumen SIJ`
- User tetap menjadi pihak yang mengajukan SIJ. Admin tidak otomatis mendapat akses ke modul SIJ.
- Menu SIJ untuk admin hanya tampil jika akun admin tersebut memiliki permission SIJ yang relevan.
- Backend memblokir admin tanpa permission SIJ untuk:
  - melihat daftar pengajuan SIJ
  - membuka detail pengajuan SIJ
  - memproses atau approval SIJ
  - mengunduh / generate dokumen Word SIJ
- Field utama pengajuan meliputi:
  - Nama
  - Pangkat / NRP
  - Jabatan / Kesatuan
  - Pengikut
  - Pergi Dari
  - Tempat Tujuan
  - Keperluan
  - Kendaraan
  - Berangkat Tanggal
  - Kembali Tanggal
  - Catatan
  - Jabatan Penandatangan
  - Nama Penandatangan
  - Upload Buku Permohonan
  - Nomor Surat
- Auto-fill untuk user yang login:
  - `Nama`
  - `Pangkat / NRP`
  - `Jabatan / Kesatuan`
  - `Pergi Dari` default `Sorong`
- Workflow status:
  - `Draft`
  - `Diajukan`
  - `Diproses Admin`
  - `Disetujui`
  - `Ditolak`
  - `Selesai`
- Admin mengetahui pengajuan baru melalui:
  - badge jumlah pending pada menu navbar
  - card `SIJ Menunggu Review` di dashboard admin
  - filter status pada daftar pengajuan admin
- Dokumen Word Surat Izin Jalan (`.docx`) digenerate terpisah dari PDF detail personil dan mendukung blok penandatangan dinamis:
  - `Panglima Koarmada III` tanpa `a.n.`, pangkat otomatis `Laksamana Muda`
  - `Kepala Staf`, `Ir Koarmada III`, `Kapoksahli Koarmada III` menggunakan `a.n. Panglima Koarmada III`, pangkat otomatis `Laksamana Pertama`
  - format nomor surat: `SIJ/<nomor_manual>/<bulan_romawi>/<tahun>` mengikuti bulan dan tahun saat dokumen digenerate
  - workflow SIJ mendukung status `Diajukan` -> `Diproses` -> `Disetujui` -> `Menunggu Upload SIJ Final` -> `Selesai`
  - jika ditolak, admin wajib mengisi `alasan_penolakan`
  - file SIJ final yang sudah ditandatangani di luar sistem dapat diunggah admin dan diunduh user terkait saat status `Selesai`

## Penyederhanaan Riwayat Jabatan

- Form `Riwayat Jabatan` kini disederhanakan menjadi 2 field saja:
  - `Tanggal Mulai Jabatan`
  - `Jabatan Lengkap`
- Field lama seperti `kotama`, `kewasgiatan`, `satker`, `sub_satker`, dan `jabatan` tidak lagi ditampilkan di UI input.
- Untuk kompatibilitas, data baru tetap disimpan ke struktur backend lama dengan memetakan `jabatan_lengkap` ke field `jabatan`.
- Data lama tetap aman: jika record lama masih memiliki rincian terpisah, aplikasi tetap menampilkan `jabatan_lengkap` hasil gabungan field lama tersebut.

## Revisi Workspace Tambah/Edit

- Halaman tambah dan edit sekarang menggunakan workspace yang konsisten
- Pada mode tambah:
  - semua tab sudah terlihat dalam 2 baris
  - tab selain `Identitas Utama` ditampilkan sebagai panduan namun belum aktif
  - setelah identitas utama disimpan, aplikasi langsung mengarahkan admin ke workspace edit yang sama dengan seluruh tab aktif
- Susunan tab dibagi menjadi 2 baris agar lebih rapi:
  - baris 1: `Identitas Utama`, `Riwayat Pangkat`, `Riwayat Jabatan`, `Pendidikan Umum`, `Pendidikan Militer`
  - baris 2: `Bahasa Asing`, `Bahasa Daerah`, `Profesi`, `Tanda Jasa`, `Status Kesehatan`, `Riwayat Samapta`

## Status Kesehatan dan Samapta

- `status_kesehatan`
  - field utama:
    - file hasil kesehatan
    - keterangan
    - status kesehatan (`Stakes 1`, `Stakes 1A`, `Stakes 2`, `Stakes 2A`, `Stakes 3`, `Stakes 3A`)
  - ditampilkan pada halaman detail personil
  - tidak ikut ditampilkan pada export PDF Kutipan Riwayat Hidup
- `riwayat_samapta`
  - data berulang berkala per personil
  - menyimpan hasil mentah tes dan nilai manual secara terpisah
  - hasil mentah yang didukung:
    - lari (`meter`)
    - pull up (`repetisi`)
    - push up (`repetisi`)
    - sit up (`repetisi`)
    - shuttle run (`detik`)
    - renang (`meter`)
  - nilai manual yang didukung:
    - `nilai_baterai_a`
    - `nilai_pull_up`
    - `nilai_push_up`
    - `nilai_sit_up`
    - `nilai_shuttle_run`
    - `nilai_baterai_c`
    - `nilai_baterai_b`
    - `nilai_total_samapta`
  - default ditampilkan hanya 2 tahun terakhir pada halaman edit dan detail
  - data yang lebih lama tetap tersimpan di database
  - tidak ikut ditampilkan pada export PDF Kutipan Riwayat Hidup

## Sistem Role dan Akses

- `super_admin`
  - akses penuh ke seluruh data personil
  - dapat mengelola akun user
  - diarahkan ke dashboard `/dashboard/super-admin`
- `operator_disminpers`
  - operator pusat Disminpers dengan dashboard dan fitur operasional khusus Disminpers
  - dapat memakai permission admin dan cakupan satuan seperti akun admin lain, tetapi dipisahkan sebagai role eksplisit
  - diarahkan ke dashboard `/dashboard/admin`
- `admin`
  - berfungsi sebagai admin satker biasa sesuai scope satuannya
  - tidak dapat mengelola akun user
  - diarahkan ke dashboard `/dashboard/admin`
- `pimpinan`
  - role baca penuh untuk dashboard strategis, filter jabatan kosong, filter data personel, dan export
  - tidak dapat mengubah data inti
  - diarahkan ke dashboard `/dashboard/pimpinan`
- `user`
  - hanya dapat melihat detail personil yang terhubung ke akunnya sendiri
  - tidak dapat membuka daftar seluruh personil
  - tidak dapat menambah, mengubah, atau menghapus data
  - diarahkan ke dashboard `/dashboard/user`

Manajemen akun tersedia di halaman `/akun` dan hanya dapat diakses oleh `super_admin`.

## Route Dashboard Baru

- `/dashboard`
  - redirect otomatis ke dashboard sesuai role akun yang sedang login
- `/dashboard/super-admin`
  - khusus `super_admin`
  - menampilkan ringkasan akun dan total personil
- `/dashboard/admin`
  - untuk `operator_disminpers` dan `admin`
  - menampilkan dashboard khusus operator pusat atau dashboard operasional admin satker sesuai role
- `/dashboard/pimpinan`
  - khusus `pimpinan`
  - menampilkan dashboard analitis read-only untuk sidang penempatan jabatan
- `/dashboard/user`
  - khusus `user`
  - menampilkan data personil milik akun yang sedang login

## Alur Redirect Setelah Login

- `super_admin` berhasil login:
  - diarahkan ke `/dashboard/super-admin`
- `operator_disminpers` berhasil login:
  - diarahkan ke `/dashboard/admin`
- `admin` berhasil login:
  - diarahkan ke `/dashboard/admin`
- `pimpinan` berhasil login:
  - diarahkan ke `/dashboard/pimpinan`
- `user` berhasil login:
  - diarahkan ke `/dashboard/user`
- jika parameter `next` aman tersedia, aplikasi tetap akan menghormati redirect tersebut

## Ringkasan Dashboard

- Dashboard `super_admin`
  - jumlah seluruh akun
  - jumlah role `super_admin`
  - jumlah role `admin`
  - jumlah role `user`
  - jumlah akun aktif
  - jumlah akun nonaktif
  - jumlah seluruh personil
  - shortcut ke manajemen user, data personil, dan logout
- Dashboard `admin`
  - total seluruh personil
  - persentase jenis kelamin
  - persentase agama
  - persentase pangkat aktif
  - persentase kelompok usia
  - daftar personil dengan lama jabatan lebih dari 2 tahun
  - shortcut ke daftar personil, tambah personil, dan logout
- Dashboard `user`
  - foto, nama, NRP, jabatan aktif, dan satuan milik user sendiri
  - tombol menuju detail personil sendiri
  - tombol export PDF sendiri jika `USER_CAN_EXPORT_OWN_PDF=true`
  - fallback aman bila relasi user ke personil tidak valid

## Riwayat Jabatan dan Status Kehadiran

- Tab `Riwayat Jabatan` sekarang menampung:
  - tanggal mulai
  - jabatan lengkap
- `BKO Keluar`, `Pendidikan`, dan `Tugas Operasi Luar Pangkalan` dipindahkan ke modul `Penugasan Khusus`
- Identitas personil mendukung pilihan `Definitif / BKO`
  - jika `BKO`, form akan menampilkan `Satuan Asal`, periode BKO, dasar surat, dan keterangan
- Informasi `BKO Masuk` tampil aman pada detail personil
- Detail personil menampilkan `Status Kehadiran Saat Ini` dari modul:
  - `Sakit`
  - `Izin`
  - `Cuti`
- Modul `Status Sakit / Izin / Cuti` hanya dapat diakses oleh `super_admin` dan admin `Disminpers`
- Akun admin lama berbasis username `disminpers` dimigrasikan aman menjadi role eksplisit `operator_disminpers`
- Status kehadiran aktif dihitung otomatis jika tanggal hari ini berada di antara `tanggal_mulai` dan `tanggal_selesai`
- Dashboard khusus operator `Disminpers` sekarang menampilkan ringkasan keterisian formasi jabatan, distribusi personel per admin penanggung jawab, status kehadiran aktif, dan penugasan aktif dengan fallback aman saat data belum lengkap
- Dashboard admin lain memakai versi operasional yang lebih ringkas: formasi jabatan, kekuatan personel, dan kondisi aktual dalam scope admin masing-masing
- Blok distribusi pada dashboard khusus operator `Disminpers` kini diringkas menjadi per admin penanggung jawab/kelompok satuan agar lebih padat dan mengurangi kebutuhan scroll
- Pada modul `SIJ`, `super_admin` selalu dapat mengambil alih seluruh pengelolaan pengajuan, termasuk melihat, memproses, approval, generate dokumen, upload SIJ final, dan menghapus permanen pengajuan yang loop, macet, atau salah input
- Role baru `pimpinan` tersedia sebagai role baca penuh tingkat strategis untuk dashboard pimpinan, filter jabatan kosong, filter data personel, kandidat penempatan awal, dan export hasil tanpa akses ubah data
- Role `pimpinan` tetap tidak dapat menambah, mengedit, menghapus, atau memproses modul operasional harian seperti master data, SIJ, status kehadiran, dan penugasan khusus

## Catatan Deploy Linux

- Gunakan environment variable `SECRET_KEY` untuk produksi.
- Folder `private_uploads/`, `logs/`, dan `backups/` harus dapat ditulis oleh proses web server.
- Aplikasi tetap bisa dijalankan di server Linux dengan Gunicorn:

```bash
gunicorn --bind 0.0.0.0:8000 wsgi:app
```
#   P e r s o n i l _ 1  
 #   A r m a d a _ I I I  
 #   P r a s e t y o  
 