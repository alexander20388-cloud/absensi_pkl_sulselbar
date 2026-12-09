# Panduan Singkat Absensi PKL

Aplikasi tetap berjalan di **Streamlit Cloud**. Tidak ada server sewaan (VPS). Paket ini hanya menambah file di sekitar `app.py`.

## 1. Yang harus Anda lakukan (3 langkah)

1. **Salin semua file dari zip ke folder repositori GitHub Anda** (timpa yang lama). Pastikan `template_absen.xlsx` tetap ada.
2. **Pastikan `requirements.txt` yang baru ikut ter-commit.** Ini penting: isinya membatasi OpenCV ke versi di bawah 5. Tanpa batas itu,
   verifikasi wajah bisa mati diam-diam.
3. **Commit dan push.** Selesai.

Setelah itu semuanya berjalan sendiri:
- Streamlit Cloud memperbarui aplikasi (HTTPS sudah otomatis dari Streamlit).
- GitHub menjalankan pengecekan otomatis (lihat tab **Actions**). Hasilnya centang hijau atau silang merah; tidak mengubah aplikasi.

Tidak ada yang perlu diubah di Settings > Secrets. Opsional: tambahkan `kontak_privasi` (mis. email Human Capital) agar tampil di pemberitahuan privasi.

## 2. Apa fungsi tiap file

| File | Fungsi | Perlu untuk Streamlit Cloud? |
|---|---|---|
| `app.py`, `proyek.py`, `ml_absensi.py`, `template_absen.xlsx`, `requirements.txt` | Aplikasi itu sendiri | **Wajib** |
| `.github/workflows/ci.yml`, `ruff.toml`, `requirements-dev.txt`, `test_*.py`, `conftest.py` | Pengecekan otomatis di GitHub (CI) | Tidak, jalan sendiri di GitHub |
| `Dockerfile`, `docker-compose.yml`, `.dockerignore`, `.env.example` | Menjalankan aplikasi lewat Docker di komputer sendiri | Tidak (opsional) |
| `api.py`, `jalankan_latih.py` | API dan skrip latih model | Tidak: **tidak bisa berjalan di Streamlit Cloud**, hanya di komputer sendiri/Docker |
| `.gitignore`, `.github/dependabot.yml` | Merapikan repositori dan menawarkan pembaruan pustaka | Tidak |

Tidak satu pun dari Docker maupun CI ada di dalam `app.py`; semuanya file terpisah. `app.py` tidak perlu diubah untuk keduanya.

## 3. CI (pengecekan otomatis), singkatnya

Setiap kali Anda push ke GitHub, robot GitHub menjalankan: pemeriksaan kode (ruff), semua tes, lalu membangun image Docker dan memastikan ia bisa hidup.
Kalau ada yang gagal, Anda diberi tahu sebelum masalahnya sampai ke pengguna.

## 4. Docker (opsional, hanya bila ingin menjalankan di laptop)

```
docker compose up --build
```
Web di http://localhost:8501 dan API di http://localhost:8000/docs. Tanpa file `.env`, aplikasi memakai database sementara (cukup untuk mencoba).
Untuk menambah database Postgres lokal: salin `.env.example` menjadi `.env`, isi `DB_PASSWORD`, lalu `docker compose --profile dbsendiri up --build`.

## 5. Yang tidak otomatis karena tanpa server

- **Latih ulang model:** manual, lewat Admin > Model > Prediksi > *Latih sekarang*.
- **Verifikasi jejak audit:** manual, lewat Admin > Proyek > Audit > *Verifikasi integritas rantai*.
  Catat hash puncak yang ditampilkan (mis. sebulan sekali) di tempat di luar aplikasi. Penghapusan catatan paling akhir tidak memutus rantai,
  tetapi mengubah hash puncak itu.
- **API:** hanya bila dijalankan sendiri (Docker atau `uvicorn api:api`).

## 6. Fitur baru dan aturannya

**Peran pengguna**

| Peran | Masuk lewat | Dapat melakukan |
|---|---|---|
| Peserta | PIN | absen, menulis dan memperbaiki logbook sendiri |
| Pembimbing | pilihan *Pembimbing* di layar masuk; PIN 6-8 angka | meninjau logbook dan mengelola paket kerja **hanya divisinya**; tidak melihat foto atau GPS |
| Admin | password | semuanya, termasuk membuat akun pembimbing (Proyek > Pembimbing) dan menetapkan anggaran |

Pembimbing tidak tersedia pada mode `?mode=pkl` (aplikasi Android peserta).

**Jejak audit.** Perubahan data penting dicatat dalam transaksi yang sama dengan perubahannya. PIN tidak pernah dicatat; rekening hanya 4 angka
terakhir. Tiap catatan terkait dengan catatan sebelumnya lewat hash, jadi mengubah atau menghapus catatan di tengah akan terdeteksi.

**Privasi.** Peserta menyetujui pemberitahuan privasi (GPS dan foto) sekali sebelum memakai aplikasi, dan lagi bila `VERSI_PRIVASI` dinaikkan.
Teks `TEKS_PRIVASI` di `app.py` adalah **draf**: sesuaikan dengan kebijakan instansi dan mintalah tinjauan unit hukum atau Human Capital.

**Izin (pilihan Cuti sudah dihapus).** Halaman absen peserta kini hanya Masuk, Pulang, dan Izin. Bila peserta tidak bisa datang sama sekali, cukup isi
Izin (tanggal hari ini sampai 30 hari ke depan, alasan wajib): tidak perlu absen, dan di Excel per peserta hari itu menjadi satu baris penuh
"Izin: alasan" (menggantikan tulisan lama "Tidak hadir (izin: ...)"). Bila peserta tetap datang, ia tetap absen masuk dan pulang; hari itu dihitung
hadir dan alasan izin ditulis di kolom Izin. Hari izin tanpa absen masuk tidak dihitung "Tidak Hadir". Catatan cuti yang sudah ada di database tetap
terbaca di rekap dan Excel ("Cuti: alasan"); kolom dan kartu Cuti di layar admin tetap ada tetapi akan terus 0 untuk data baru.

**Pulang awal.** Absen pulang langsung terbuka begitu peserta sudah absen masuk, sampai 18:00 WITA (`JAM_PULANG_BUKA` = jam buka absen masuk 06:00, `JAM_PULANG_TUTUP`). Pulang **sebelum 16:50** (`JAM_PULANG_NORMAL`) disebut
pulang awal: peserta wajib mengisi alasan (minimal 5 karakter, dicek di server), absennya tetap tercatat, tetapi uang makan hari itu Rp0 dan statusnya
*menunggu*. Admin memutuskan di menu **Rekap** (bagian *Pulang Awal Menunggu Persetujuan*; Beranda admin menampilkan peringatan bila ada yang menunggu):
**Setujui** mengisi uang makan Rp15.000, **Tolak** membiarkannya Rp0. Absennya tetap sah (hadir) apa pun keputusannya. Keputusan boleh diubah dan
tercatat di jejak audit (`absensi.tinjau_pulang_awal`). Mulai 16:50 pulang seperti biasa: tanpa alasan, uang makan langsung diberikan. Alasan disimpan di
kolom `alasan`, status di `tinjau_status` / `tinjau_oleh` / `tinjau_pada` (kolom baru, ditambahkan otomatis ke database lama). Pulang awal yang belum
diputuskan tidak ikut total uang makan maupun realisasi anggaran, jadi tinjau sebelum akhir bulan. Di Excel per peserta, pulang awal ditulis di kolom Izin
beserta statusnya. Deteksi absen mencurigakan (ML) tidak menghitung jam pulang awal sebagai keanehan.

**Anggaran uang makan.** Realisasi = uang makan yang tercatat saat absen pulang (pulang awal baru terhitung setelah disetujui), per divisi peserta *saat absen*. Proyeksi akhir bulan = realisasi
hari yang sudah selesai + rata-rata harian x hari kerja tersisa. Saran anggaran = peserta x hari kerja x tarif x tingkat kehadiran + cadangan 10%.

## 7. Batasan yang perlu diketahui

- **Pembatasan login:** 5 kali salah berturut-turut (dalam 15 menit) mengunci akun/peran itu selama 15 menit; penguncian tercatat di jejak audit. Konsekuensinya, orang lain bisa sengaja mengunci akun seseorang (termasuk admin) selama 15 menit dengan menebak sengaja; tunggu masa kunci habis.
- PIN peserta kini di-hash dengan scrypt. PIN lama (SHA-256) tetap bisa dipakai dan otomatis ditingkatkan saat peserta berhasil login. Karena PIN hanya 4-6 angka, tetap lebih aman bila database tidak bocor.
- **Akurasi GPS:** absen ditolak bila ketelitian lokasi perangkat lebih buruk dari 100 m (`MAKS_AKURASI_METER`). Toleransi jarak ke gedung tetap 200 m (`RADIUS_METER`).
- Password admin bawaan `admin123` hanya berlaku bila `MODE_LOKAL=1` diatur eksplisit DAN tidak ada database cloud (untuk mencoba di komputer sendiri). Di hosting (Streamlit Cloud/Render), isi `admin_password`; kalau tidak, login admin ditolak.
- **Hari libur nasional dan cuti bersama** sudah dikenali untuk 2026 dan 2027 (daftar `LIBUR_NASIONAL` dan `CUTI_BERSAMA` di `app.py`, sumber SKB 3 Menteri). Pada tanggal itu absen masuk, pulang, izin, dan cuti ditolak, logbook tidak bisa diisi, dan hari itu tidak dihitung sebagai hari kerja (rekap, anggaran, jadwal paket kerja).
  **Setiap tahun daftar harus ditambah manual** setelah SKB tahun berikutnya terbit (biasanya September). Tanpa itu, tahun 2028 dan seterusnya hanya mengenal Sabtu-Minggu. Cuti bersama bersifat fakultatif bagi swasta: bila PKL tetap masuk pada cuti bersama, ubah `IKUT_CUTI_BERSAMA = False`. Libur mendadak (mis. penetapan pemerintah di luar SKB) ditambahkan ke `LIBUR_NASIONAL`.
- **Keterangan tulisan di foto absen.** Foto yang tersimpan (masuk dan pulang) memuat tanggal-jam WITA dan alamat gedung di pojok kanan atas. Alamat diatur di `ALAMAT_FOTO` (`app.py`); saat ini Gedung A dan B memakai alamat yang sama, sesuaikan bila alamat Gedung B berbeda. Tulisan hanya ada pada foto yang disimpan, bukan pada tampilan kamera saat memotret, dan tidak ada pada foto lama.
- Tampilan kartu Logbook di Beranda memakai gaya yang sudah ada tetapi belum diperiksa secara visual di layar ponsel; mohon dicek.
- Model ML disimpan dengan joblib: versi scikit-learn saat memuat harus sama dengan saat melatih. `requirements.txt` menjaga itu.


## 7. Migrasi skema dan `VERSI_SKEMA_DB` (penting bila mengubah tabel/kolom)

Agar aplikasi yang baru hidup atau restart langsung siap (tidak menahan semua pengunjung dengan migrasi), `get_engine` hanya menjalankan
`_migrasi` bila angka `VERSI_SKEMA_DB` di `app.py` berbeda dengan angka yang tercatat di database (tabel `skema_versi`, dibuat otomatis).
**Setiap kali Anda menambah tabel, kolom, atau indeks, naikkan `VERSI_SKEMA_DB` (mis. 12 menjadi 13).** Tanpa itu perubahan skema tidak
diterapkan ke database yang sudah ada. Deploy pertama setelah pembaruan ini menjalankan migrasi sekali seperti biasa, lalu mencatat versinya.


## 8. Pemantau RAM/CPU, reset ringan, dan jadwal pemanasan

**Pemantau (`pemantau.py`).** Buka aplikasi dengan `?debug=1` (mis. `https://absensipklsulselbar.streamlit.app/?debug=1`): panel kuning di dasar layar menampilkan
persentase RAM dan CPU (batang hijau di bawah 60%, kuning 60-85%, merah di atas 85%), grafik beberapa jam terakhir, jumlah sesi aktif, pemakaian kolam
database, dan reset ringan terakhir. Angka dibaca dari cgroup container; batasnya diperkirakan 2,7 GB RAM dan 2 core (ubah `BATAS_RAM_MB` / `BATAS_CPU_CORE`
di `pemantau.py` bila Streamlit mengubahnya). CPU adalah rata-rata sekitar 5 detik terakhir, jadi lonjakan singkat tampak lebih kecil dari aslinya.
Riwayat hilang saat aplikasi di-reboot atau tidur.

Bagian RAM/CPU/pengunjung **diperbarui otomatis tiap 5 detik** (hanya potongan panel itu yang dijalankan ulang, tanpa kueri database; sekitar 5-15 ms CPU per pembaruan, jadi tutup tab `?debug=1` bila tidak dipakai). Rincian kueri ada di kotak kecil "kueri" di pojok kiri atas.

Panel juga menampilkan **jumlah tab terbuka** (puncak dan grafiknya) serta yang **aktif berinteraksi 5 menit terakhir** (per peran: peserta, admin, belum login; jumlah peserta berbeda; HP vs komputer). Ini dihitung per tab/sesi, bukan per perangkat: satu HP dengan dua tab dihitung dua kali, dan tab yang dibiarkan diam terhitung "terbuka" tetapi tidak "aktif". Jumlah tab memakai API internal Streamlit; bila versi Streamlit mengubahnya, panel menulis "tidak terbaca" dan sisanya tetap jalan.

**Reset ringan (`perawatan.py`).** Bukan reboot: menutup koneksi database yang menganggur, mengosongkan cache data, dan mengembalikan memori bebas ke sistem.
Sesi yang masih terbuka tidak dibuang, dan tidak ada peserta yang logout. Berjalan sekali pada eksekusi pertama sesudah 06.20 dan 16.20 WITA (paling lambat 30 menit
sesudahnya; lewat itu dilewati agar tidak jatuh di jam sibuk). Pemicunya robot GitHub di bawah; bila robot telat, peserta pertama yang datang menjadi cadangan.
Ubah jam di `JENDELA_RESET`.

**Jadwal robot (`.github/workflows/jaga-aktif.yml`).** Selain tiap 6 jam: 05.30 dan 16.00 WITA (pemanasan), 06.20 dan 16.20 WITA (pemicu reset ringan).
Jadwal GitHub sering telat beberapa menit. Reboot manual sekitar 05.45 tetap dianjurkan sampai pemantau menunjukkan hasilnya.


## 9. Memori yang menumpuk (RAM naik terus walau sepi)

**Gejala:** RAM proses naik dari sekitar 300 MB ke 700+ MB dalam beberapa jam dan tidak turun saat sepi; reset ringan hanya melepas belasan MB.

**Penyebab yang ditemukan di kode:** `app.py` dijalankan ulang tiap interaksi, dan dulu `MetaData()` serta 12 `Table()` didefinisikan langsung di dalamnya, sehingga
tiap interaksi membuat objek tabel baru. SQLAlchemy memakai objek tabel itu sebagai bagian dari kunci cache kueri (`engine._compiled_cache`), jadi (1) setiap
kueri dikompilasi ulang tiap interaksi, dan (2) cache menahan tabel lama beserta seluruh skemanya di memori. Karena itu memori tidak bisa dibebaskan oleh gc atau
reset ringan. Tabel sekarang ada di `skema_db.py` (diimpor sekali per proses). Ini dugaan kuat dari cara kerja SQLAlchemy, belum terbukti di server asli: buktikan
dengan diagnosa di bawah.

**Cara membuktikan:** buka `?debug=1&diag=1`, lalu buka kotak "kueri" di kiri atas. Baris "MetaData hidup" dan "Table hidup" normalnya 1 dan 12. Sebelum perbaikan
angkanya akan jauh lebih besar dan naik tiap interaksi (muat ulang beberapa kali dan lihat). Sesudah perbaikan harus 1 dan 12 dan tetap. Diagnosa ini mahal
(sekitar 0,2-0,5 detik), jadi hanya jalan saat `diag=1` dan hanya sekali per muat halaman.

**Menambah tabel baru:** tambahkan di `skema_db.py`, daftarkan namanya di blok `from skema_db import (...)` di `app.py`, lalu naikkan `VERSI_SKEMA_DB`.
Jangan menulis `Table(...)` di `app.py`.


## 10. RAM naik bertahap setelah jam sibuk dan tidak turun

Setelah perbaikan bagian 9, jumlah objek Python datar (sekitar 206 ribu, MetaData 3, Table 27, cache kueri di bawah 50) tetapi RAM proses masih naik
bertahap sesudah tiap jam sibuk (sekitar 410 -> 540 -> 666 MB) dan tidak turun. Itu bukan objek yang menumpuk: itu memori yang sudah dibebaskan program tetapi
masih ditahan alokator glibc (tiap sesi Streamlit memakai thread sendiri, tiap thread dapat tumpukan sendiri, dan serpihan buffer foto tertahan di dalamnya).
`perawatan.mulai_perawatan_memori()` membatasi jumlah tumpukan (`M_ARENA_MAX=2`), selalu memetakan blok >= 256 KB sendiri (`M_MMAP_THRESHOLD`), dan meminta
glibc mengembalikan memori bebas tiap 5 menit. Panel `?debug=1&diag=1` kini menampilkan "tumpukan malloc: dipakai X MB | bebas tapi tertahan Y MB": bila Y
besar, memori itu tertahan alokator (bisa dikembalikan); bila X besar, memang masih dipegang program.
