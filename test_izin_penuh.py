"""Tes: pilihan Cuti dihapus dari halaman absen; izin mencakup tidak datang sama sekali. Pada tanggal izin tanpa absen
masuk, Excel menulis satu baris penuh "Izin: alasan" (seperti cuti dulu), dan hari itu bukan "Tidak Hadir".
Jalankan: pytest -q test_izin_penuh.py"""
import io
from datetime import date, datetime

import openpyxl
import pytest

import app as A


@pytest.fixture(autouse=True)
def _tanpa_deteksi_wajah(monkeypatch):
    monkeypatch.setattr(A, "periksa_wajah", lambda data: (True, "ok"))
    monkeypatch.setattr(A, "simpan_foto_storage", lambda path, data: False)
    monkeypatch.setattr(A, "kompres_foto", lambda data, keterangan=None: data)   # foto tes bukan gambar sungguhan; cap foto dites di test_libur_foto


def jam(tgl, h, m=0):
    return datetime(tgl.year, tgl.month, tgl.day, h, m, tzinfo=A.WITA)


@pytest.fixture
def data(eng_kosong):
    """P0: hadir Senin 9 Nov 2026, izin Selasa 10 Nov (tidak datang), izin Rabu 11 Nov tapi tetap absen masuk."""
    peserta = A.get_peserta(eng_kosong, "P0")
    lat, lon = A.GEDUNG_COORD[peserta["gedung"]]
    senin, selasa, rabu = date(2026, 11, 9), date(2026, 11, 10), date(2026, 11, 11)
    assert A.proses_absen(eng_kosong, "P0", peserta, "masuk", b"x", lat, lon, now=jam(senin, 7, 30))["level"] == "success"
    assert A.proses_tidak_hadir(eng_kosong, "P0", "izin", selasa, "sakit demam", now=jam(senin, 9))["level"] == "success"
    assert A.proses_tidak_hadir(eng_kosong, "P0", "izin", rabu, "ke kampus sebentar", now=jam(senin, 9))["level"] == "success"
    assert A.proses_absen(eng_kosong, "P0", peserta, "masuk", b"x", lat, lon, now=jam(rabu, 8, 5))["level"] == "success"
    return eng_kosong


def test_cuti_tidak_lagi_ditawarkan_di_halaman_absen():
    sumber = open(A.__file__, encoding="utf-8").read()
    assert '["Masuk", "Pulang", "Izin", "Cuti"]' not in sumber
    assert '["Masuk", "Pulang", "Izin"]' in sumber
    assert ("absen", "Absen / Izin", ":material/fingerprint:") in A.MENU_PESERTA


def test_izin_tetap_tidak_menghalangi_absen_masuk_di_tanggal_itu(data):
    sh = A.get_status_hari(data, "P0", "2026-11-11")
    assert sh["izin"] is not None and sh["masuk"] is not None            # datang walau sudah izin: tercatat hadir


def test_hari_izin_tanpa_masuk_bukan_tidak_hadir_dan_terhitung_izin(data):
    df = A.get_absensi_bulan(data, 2026, 11)
    r = A.rekap_peserta_bulan(data, df, 2026, 11, sekarang=datetime(2026, 11, 12, 18, 0, tzinfo=A.WITA))
    p0 = r[r["Nama"] == "P0"].iloc[0]
    assert p0["Izin"] == 1 and p0["Izin: Tidak Hadir"] == 1 and p0["Hari Hadir"] == 2
    tabel, ringkas = A.detail_absensi_peserta(df, "P0")
    # 11 Nov: izin sebentar (tetap hadir, dihitung Izin); 10 Nov: izin tanpa masuk (Izin: Tidak Hadir)
    assert ringkas["hadir"] == 2 and ringkas["izin"] == 1 and ringkas["izin_th"] == 1
    baris = tabel[tabel["_tgl"] == "2026-11-10"].iloc[0]
    assert baris["Status"] == "Izin: Tidak Hadir" and baris["Keterangan"] == "sakit demam"
    sebentar = tabel[tabel["_tgl"] == "2026-11-11"].iloc[0]
    assert sebentar["Status"] in ("Hadir", "Terlambat") and "ke kampus sebentar" in sebentar["Keterangan"]
    rekap, _ = A._susun_rekap_detail(df)
    assert int(rekap.loc[rekap["Nama"] == "P0", "Izin"].iloc[0]) == 1
    assert int(rekap.loc[rekap["Nama"] == "P0", "Izin: Tidak Hadir"].iloc[0]) == 1


def test_beranda_admin_izin_sebentar_dan_izin_tidak_hadir(data):
    r = A.ringkasan_hari_ini(data, sekarang=jam(date(2026, 11, 11), 10))
    assert r["izin"] == 1 and r["izin_th"] == 0 and r["terlambat"] == 1       # P0 izin tapi masuk 08:05
    assert "P0" in r["izin_sebentar"]
    r = A.ringkasan_hari_ini(data, sekarang=jam(date(2026, 11, 10), 10))
    assert r["izin"] == 0 and r["izin_th"] == 1 and r["status"]["P0"] == "izin_th"
    assert r["tepat"] + r["terlambat"] + r["izin_th"] + r["belum"] == r["aktif"]


@pytest.mark.skipif(not __import__("os").path.exists(A.TEMPLATE_PATH), reason="template_absen.xlsx tidak ada")
def test_excel_izin_tanpa_masuk_jadi_baris_penuh_seperti_cuti(data):
    df = A.get_absensi_bulan(data, 2026, 11)
    isi = A.excel_template_bytes(data, df, 2026, 11, ["P0"])
    ws = openpyxl.load_workbook(io.BytesIO(isi)).worksheets[0]
    baris = {ws[f"B{r}"].value.date(): r for r in range(8, 20) if isinstance(ws[f"B{r}"].value, datetime)}
    r_izin, r_datang = baris[date(2026, 11, 10)], baris[date(2026, 11, 11)]
    merged = {str(m) for m in ws.merged_cells.ranges}
    assert ws[f"C{r_izin}"].value == "Izin: sakit demam" and f"C{r_izin}:G{r_izin}" in merged
    assert "Tidak hadir" not in str(ws[f"C{r_izin}"].value)
    assert ws[f"F{r_datang}"].value == "ke kampus sebentar" and f"C{r_datang}:G{r_datang}" not in merged   # datang + izin: baris biasa


@pytest.mark.skipif(not __import__("os").path.exists(A.TEMPLATE_PATH), reason="template_absen.xlsx tidak ada")
def test_excel_warna_baris_izin_kuning_alpa_merah_hadir_putih(data):
    """Hadir (tepat waktu / terlambat) = putih; izin sebentar & izin tidak masuk = kuning; tidak ada kabar (alpa) = merah."""
    df = A.get_absensi_bulan(data, 2026, 11)
    isi = A.excel_template_bytes(data, df, 2026, 11, ["P0"])
    ws = openpyxl.load_workbook(io.BytesIO(isi)).worksheets[0]
    baris = {ws[f"B{r}"].value.date(): r for r in range(8, 40) if isinstance(ws[f"B{r}"].value, datetime)}

    def warna(tgl, kolom="C"):
        return ws[f"{kolom}{baris[tgl]}"].fill.start_color.rgb[-6:]

    assert ws[f"B{baris[date(2026, 11, 10)]}"].fill.fill_type is None   # kolom Tanggal tidak diwarnai
    assert warna(date(2026, 11, 14)) == "92D050"                 # Sabtu = libur = hijau
    assert warna(date(2026, 11, 9)) == "FFFFFF"                  # hadir tepat waktu
    assert warna(date(2026, 11, 10)) == "FFFF00"                 # izin tidak masuk
    assert warna(date(2026, 11, 11)) == "FFFF00"                 # izin sebentar (masuk 08:05, terlambat)
    assert warna(date(2026, 11, 11), "G") == "FFFF00"
    assert warna(date(2026, 11, 12)) == "FF0000"                 # tidak ada kabar
    assert ws[f"C{baris[date(2026, 11, 12)]}"].value == "Tidak hadir"
