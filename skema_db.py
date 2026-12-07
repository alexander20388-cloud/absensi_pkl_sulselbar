"""Definisi tabel database (SQLAlchemy Core), dipisah dari app.py SUPAYA HANYA DIBUAT SEKALI per proses.

Streamlit menjalankan ulang seluruh app.py pada setiap interaksi. Dulu `metadata = MetaData()` dan semua Table() ada di app.py, jadi
setiap interaksi membuat objek tabel BARU. SQLAlchemy memakai objek tabel (bukan namanya) sebagai bagian dari kunci cache kueri
(engine._compiled_cache, hingga ratusan entri): akibatnya (1) tiap interaksi dianggap kueri baru yang harus dikompilasi ulang, dan
(2) entri cache menahan objek tabel lama beserta seluruh skema (MetaData -> 12 tabel -> kolom) di memori. Modul yang diimpor lewat
`import` disimpan di sys.modules dan tidak dieksekusi ulang tiap interaksi, sehingga objek ini cukup satu set.

Mengubah skema: edit di sini lalu naikkan VERSI_SKEMA_DB di app.py (lihat komentar di sana).
"""
from sqlalchemy import Column, Float, ForeignKey, Index, Integer, LargeBinary, MetaData, String, Table, Text, UniqueConstraint, text

metadata = MetaData()

peserta_t = Table(
    "peserta", metadata,
    Column("id", Integer, primary_key=True, autoincrement=True),
    Column("nama", String(100), nullable=False, unique=True),
    Column("gedung", String(10), nullable=False),                # "A", "B", atau kode lokasi lain (mis. "DUM")
    Column("divisi", String(100), nullable=False, default=""),
    Column("pin_hash", String(200), nullable=False),            # scrypt (baru) atau SHA-256 64 hex (lama; ditingkatkan saat login berhasil)
    Column("no_rekening", String(40)),
    Column("universitas", String(150)),
    Column("jurusan", String(150)),
    Column("kelas_semester", String(50)),
    Column("setuju_versi", String(20)),                         # versi pemberitahuan privasi yang disetujui
    Column("setuju_pada", String(19)),                          # YYYY-MM-DD HH:MM:SS (WITA)
    Column("mulai_pkl", String(10)),                            # YYYY-MM-DD; kosong = dihitung sejak awal (aturan lama)
    Column("selesai_pkl", String(10)),                          # YYYY-MM-DD; kosong = belum ada tanggal selesai
)

absensi_t = Table(
    "absensi", metadata,
    Column("id", Integer, primary_key=True, autoincrement=True),
    Column("peserta_id", Integer, ForeignKey("peserta.id", ondelete="SET NULL")),  # penghubung resmi ke peserta
    Column("divisi", String(100)),                              # divisi peserta SAAT absen (snapshot; anggaran per divisi tetap benar bila peserta pindah)
    Column("nama", String(100), nullable=False, index=True),
    Column("tanggal", String(10), nullable=False, index=True),  # YYYY-MM-DD
    Column("jam", String(8), nullable=False),                   # HH:MM:SS
    Column("jenis", String(10), nullable=False, default="masuk"),  # masuk / pulang / izin / cuti
    Column("lat", Float),
    Column("lon", Float),
    Column("akurasi", Float),
    Column("jarak", Float),
    Column("status", String(20), nullable=False),               # berhasil / gagal_lokasi / izin / cuti
    Column("uang_makan", Integer, nullable=False, default=0),
    Column("foto", LargeBinary),                                # foto di DB (cadangan / data lama)
    Column("foto_path", String(200)),                           # lokasi foto di Supabase Storage
    Column("alasan", String(300)),                              # alasan izin / cuti / pulang awal
    Column("tinjau_status", String(12)),                        # khusus pulang awal: menunggu / disetujui / ditolak (NULL = bukan pulang awal)
    Column("tinjau_oleh", String(100)),                         # admin yang memutuskan
    Column("tinjau_pada", String(19)),                          # waktu keputusan (WITA)
)

# Anti absen ganda DI TINGKAT DATABASE: satu catatan per (nama, tanggal, jenis) untuk masuk/pulang yang berhasil
# dan izin/cuti. Percobaan "gagal_lokasi" boleh berkali-kali. Ini menutup celah balapan (dua klik/dua perangkat
# bersamaan) yang tidak bisa dicegah oleh pengecekan sudah_berhasil() saja.
NAMA_INDEKS_UNIK = "uq_absensi_sekali"
NAMA_INDEKS_GABUNGAN = "ix_absensi_nama_tanggal"
Index(NAMA_INDEKS_UNIK, absensi_t.c.nama, absensi_t.c.tanggal, absensi_t.c.jenis, unique=True,
      sqlite_where=text("status <> 'gagal_lokasi'"), postgresql_where=text("status <> 'gagal_lokasi'"))
Index(NAMA_INDEKS_GABUNGAN, absensi_t.c.nama, absensi_t.c.tanggal)

# Tabel kecil untuk Supabase Realtime: setiap absen baru menambah 1 baris,
# dashboard admin berlangganan perubahannya. Tidak berisi data sensitif.
notifikasi_t = Table(
    "notifikasi", metadata,
    Column("id", Integer, primary_key=True, autoincrement=True),
    Column("jenis", String(20)),
    Column("dibuat", String(19)),                               # YYYY-MM-DD HH:MM:SS (WITA)
)


# Umpan balik peserta (hanya dikumpulkan lewat aplikasi Android). Rating terikat ke peserta supaya hanya bisa diberikan
# SEKALI. Ulasan/saran juga terikat ke peserta (peserta_id) supaya pemberinya bisa melihat status tindak lanjut dan
# catatan admin di menu Profil. Halaman admin dan ekspor CSV tetap hanya menampilkan divisi dan tanggal (tanpa nama
# atau peserta_id). Ulasan lama (sebelum kolom peserta_id ada) tidak bertaut ke siapa pun. Tidak masuk audit saat dibuat.
rating_aplikasi_t = Table(
    "rating_aplikasi", metadata,
    Column("id", Integer, primary_key=True, autoincrement=True),
    Column("peserta_id", Integer, ForeignKey("peserta.id", ondelete="SET NULL"), unique=True),
    Column("bintang", Integer, nullable=False),                 # 1-5
    Column("dibuat", String(10), nullable=False),               # YYYY-MM-DD
)

ulasan_t = Table(
    "ulasan", metadata,
    Column("id", Integer, primary_key=True, autoincrement=True),
    Column("peserta_id", Integer, ForeignKey("peserta.id", ondelete="SET NULL")),   # NULL: ulasan lama / peserta sudah dihapus
    Column("divisi", String(100)),
    Column("kategori", String(20), nullable=False),             # absen / logbook / tampilan / lainnya
    Column("isi", String(500), nullable=False),
    Column("dibuat", String(10), nullable=False, index=True),   # YYYY-MM-DD
    Column("status", String(12), nullable=False, default="baru"),   # baru / diproses / selesai (ditindaklanjuti admin)
    Column("catatan_admin", String(300)),
)


# Versi model ML (prediksi risiko terlambat). Artefak = model terlatih (joblib); metrik & baseline = JSON.
# Hanya satu versi per jenis yang aktif. Model anomali tidak disimpan: tanpa label, dilatih ulang tiap analisis.
model_versi_t = Table(
    "model_versi", metadata,
    Column("id", Integer, primary_key=True, autoincrement=True),
    Column("jenis", String(30), nullable=False, index=True),
    Column("dilatih", String(19), nullable=False),               # YYYY-MM-DD HH:MM:SS (WITA)
    Column("n_data", Integer, nullable=False, default=0),
    Column("tanggal_akhir", String(10)),                         # tanggal data terakhir yang ikut dilatih
    Column("metrik", Text),
    Column("baseline", Text),
    Column("artefak", LargeBinary),
    Column("aktif", Integer, nullable=False, default=0),
)


# Jejak perubahan (change log) berantai hash: tiap catatan memuat hash catatan sebelumnya, jadi mengubah atau menghapus
# catatan di tengah memutus rantai (lihat proyek.verifikasi_rantai). hash_prev unik = rantai tidak bisa bercabang.
audit_log_t = Table(
    "audit_log", metadata,
    Column("id", Integer, primary_key=True, autoincrement=True),
    Column("waktu", String(19), nullable=False, index=True),    # YYYY-MM-DD HH:MM:SS (WITA)
    Column("aktor", String(100), nullable=False),
    Column("peran", String(20), nullable=False),                # admin / pembimbing / peserta / sistem
    Column("aksi", String(40), nullable=False, index=True),     # mis. peserta.hapus, logbook.setuju
    Column("objek", String(200), nullable=False, default=""),
    Column("detail", Text, nullable=False, default="{}"),       # JSON
    Column("hash_prev", String(64), nullable=False, unique=True),
    Column("hash", String(64), nullable=False),
)

# Percobaan login gagal per akun/peran (kunci: "peserta:<nama>", "pembimbing:<nama>", "admin").
login_gagal_t = Table(
    "login_gagal", metadata,
    Column("kunci", String(150), primary_key=True),
    Column("gagal", Integer, nullable=False, default=0),
    Column("kunci_sampai", String(19)),                         # YYYY-MM-DD HH:MM:SS (WITA); kosong = tidak terkunci
    Column("terakhir", String(19), nullable=False),
)

# Pembimbing divisi (stakeholder yang menyetujui logbook dan mengelola paket kerja divisinya).
pembimbing_t = Table(
    "pembimbing", metadata,
    Column("id", Integer, primary_key=True, autoincrement=True),
    Column("nama", String(100), nullable=False, unique=True),
    Column("divisi", String(100), nullable=False),
    Column("pin_hash", String(200), nullable=False),            # scrypt dengan garam acak (proyek.hash_pin_kuat)
    Column("dibuat", String(19)),
)

# Paket kerja (WBS) per divisi: dasar jadwal dan progres logbook.
paket_kerja_t = Table(
    "paket_kerja", metadata,
    Column("id", Integer, primary_key=True, autoincrement=True),
    Column("divisi", String(100), nullable=False, index=True),
    Column("kode", String(20), nullable=False),                 # kode WBS: 1, 1.1, 2.3
    Column("nama", String(120), nullable=False),
    Column("mulai", String(10), nullable=False),                # YYYY-MM-DD
    Column("selesai", String(10), nullable=False),
    Column("estimasi_jam", Float, nullable=False),
    Column("ditutup", Integer, nullable=False, default=0),      # 1 = ditutup manual (dianggap selesai 100%)
    Column("dibuat_oleh", String(100)),
    UniqueConstraint("divisi", "kode", name="uq_paket_divisi_kode"),
)

# Logbook kegiatan harian peserta. divisi = snapshot saat dibuat (menentukan pembimbing yang berwenang).
logbook_t = Table(
    "logbook", metadata,
    Column("id", Integer, primary_key=True, autoincrement=True),
    Column("peserta_id", Integer, ForeignKey("peserta.id", ondelete="SET NULL")),
    Column("nama", String(100), nullable=False, index=True),
    Column("divisi", String(100), nullable=False, default="", index=True),
    Column("tanggal", String(10), nullable=False, index=True),
    Column("uraian", Text, nullable=False),
    Column("durasi_jam", Float, nullable=False),
    Column("paket_id", Integer, ForeignKey("paket_kerja.id", ondelete="SET NULL")),
    Column("status", String(12), nullable=False, default="diajukan", index=True),   # diajukan / disetujui / ditolak
    Column("catatan_peninjau", Text),
    Column("ditinjau_oleh", String(100)),
    Column("ditinjau_pada", String(19)),
    Column("dibuat", String(19), nullable=False),
    Column("diubah", String(19)),
)

# Anggaran uang makan per divisi per bulan (Rupiah).
anggaran_t = Table(
    "anggaran", metadata,
    Column("id", Integer, primary_key=True, autoincrement=True),
    Column("tahun", Integer, nullable=False),
    Column("bulan", Integer, nullable=False),
    Column("divisi", String(100), nullable=False),
    Column("jumlah", Integer, nullable=False),
    Column("catatan", String(300)),
    Column("diubah_oleh", String(100)),
    Column("diubah_pada", String(19)),
    UniqueConstraint("tahun", "bulan", "divisi", name="uq_anggaran"),
)
