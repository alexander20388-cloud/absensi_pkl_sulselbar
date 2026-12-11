"""Tes: izin dengan pilihan 'Izin sebentar' / 'Izin tidak masuk', wajib foto berwajah, tanpa cek radius gedung.
Jalankan: pytest -q test_izin_kategori.py"""
from datetime import date, datetime

import pytest

import app as A


@pytest.fixture(autouse=True)
def _tanpa_deteksi_wajah(monkeypatch):
    monkeypatch.setattr(A, "periksa_wajah", lambda data: (True, "ok"))
    monkeypatch.setattr(A, "simpan_foto_storage", lambda path, data: False)
    monkeypatch.setattr(A, "kompres_foto", lambda data, keterangan=None: data)


SENIN = date(2026, 11, 9)


def jam(h, m=0, tgl=SENIN):
    return datetime(tgl.year, tgl.month, tgl.day, h, m, tzinfo=A.WITA)


def masuk(eng):
    p = A.get_peserta(eng, "P0")
    lat, lon = A.GEDUNG_COORD[p["gedung"]]
    assert A.proses_absen(eng, "P0", p, "masuk", b"x", lat, lon, now=jam(7, 30))["level"] == "success"
    return p


def test_izin_sebentar_boleh_sebelum_absen_masuk(eng_kosong):
    """Aturan sekarang: izin sebentar boleh diajukan sebelum absen masuk (dulu wajib sudah absen masuk). Tetap hanya hari ini dan wajib foto."""
    h = A.proses_tidak_hadir(eng_kosong, "P0", "izin", SENIN, "ke kampus", now=jam(10), kategori="sebentar", foto_bytes=b"x")
    assert h["level"] == "success" and "Izin sebentar" in h["pesan"]
    baris = [r for r in A.get_absensi_hari_foto(eng_kosong, "2026-11-09") if r["jenis"] == "izin"]
    assert len(baris) == 1


def test_izin_sebentar_sebelum_masuk_tidak_menghalangi_absen_masuk(eng_kosong):
    """Izin sebentar yang diajukan lebih dulu tidak boleh membuat absen masuk setelahnya ditolak."""
    h = A.proses_tidak_hadir(eng_kosong, "P0", "izin", SENIN, "ke kampus", now=jam(7, 10), kategori="sebentar", foto_bytes=b"x")
    assert h["level"] == "success"
    masuk(eng_kosong)                                    # helper ini menegaskan proses_absen masuk berhasil


def test_izin_sebentar_sebelum_masuk_tetap_wajib_foto_dan_hanya_hari_ini(eng_kosong):
    tanpa_foto = A.proses_tidak_hadir(eng_kosong, "P0", "izin", SENIN, "ke kampus", now=jam(10), kategori="sebentar")
    assert tanpa_foto["level"] == "error" and "Foto" in tanpa_foto["pesan"]
    besok = A.proses_tidak_hadir(eng_kosong, "P0", "izin", date(2026, 11, 10), "ke kampus", now=jam(10), kategori="sebentar",
                                 foto_bytes=b"x")
    assert besok["level"] == "error" and "hari ini" in besok["pesan"]


def test_izin_sebentar_berhasil_di_luar_gedung_dan_foto_tersimpan(eng_kosong):
    masuk(eng_kosong)
    h = A.proses_tidak_hadir(eng_kosong, "P0", "izin", SENIN, "ke kampus bimbingan", now=jam(10), kategori="sebentar",
                             foto_bytes=b"foto", lat=-5.0, lon=119.0, akurasi=20, gedung="A")
    assert h["level"] == "success" and "Izin sebentar" in h["pesan"]       # lokasi jauh dari gedung tidak menolak
    baris = [r for r in A.get_absensi_hari_foto(eng_kosong, "2026-11-09") if r["jenis"] == "izin"]
    assert len(baris) == 1 and baris[0]["ada_foto_db"] and baris[0]["jarak"] is not None


def test_izin_sebentar_hanya_hari_ini_dan_belum_pulang(eng_kosong):
    p = masuk(eng_kosong)
    besok = date(2026, 11, 10)
    assert A.proses_tidak_hadir(eng_kosong, "P0", "izin", besok, "x" * 6, now=jam(10), kategori="sebentar",
                                foto_bytes=b"x")["level"] == "error"
    lat, lon = A.GEDUNG_COORD[p["gedung"]]
    assert A.proses_absen(eng_kosong, "P0", p, "pulang", b"x", lat, lon, now=jam(17), alasan=None)["level"] == "success"
    h = A.proses_tidak_hadir(eng_kosong, "P0", "izin", SENIN, "x" * 6, now=jam(17, 30), kategori="sebentar", foto_bytes=b"x")
    assert h["level"] == "warning" and "absen pulang" in h["pesan"]


def test_izin_tidak_masuk_besok_berhasil_tanpa_masuk(eng_kosong):
    h = A.proses_tidak_hadir(eng_kosong, "P0", "izin", date(2026, 11, 10), "sakit demam", now=jam(9), kategori="tidak_masuk",
                             foto_bytes=b"foto")
    assert h["level"] == "success" and "Izin tidak masuk" in h["pesan"]


def test_izin_tidak_masuk_ditolak_bila_sudah_masuk_hari_itu(eng_kosong):
    masuk(eng_kosong)
    h = A.proses_tidak_hadir(eng_kosong, "P0", "izin", SENIN, "sakit demam", now=jam(10), kategori="tidak_masuk", foto_bytes=b"x")
    assert h["level"] == "warning" and "Izin sebentar" in h["pesan"]


def test_foto_wajib_dan_wajah_diperiksa(eng_kosong, monkeypatch):
    h = A.proses_tidak_hadir(eng_kosong, "P0", "izin", date(2026, 11, 10), "sakit demam", now=jam(9), kategori="tidak_masuk")
    assert h["level"] == "error" and "Foto" in h["pesan"]
    monkeypatch.setattr(A, "periksa_wajah", lambda data: (False, "Wajah tidak terdeteksi."))
    h = A.proses_tidak_hadir(eng_kosong, "P0", "izin", date(2026, 11, 10), "sakit demam", now=jam(9), kategori="tidak_masuk",
                             foto_bytes=b"x")
    assert h["level"] == "error" and not A.ada_catatan(eng_kosong, "P0", "2026-11-10", "izin")


def test_izin_ganda_di_hari_yang_sama_ditolak(eng_kosong):
    masuk(eng_kosong)
    kw = dict(now=jam(10), kategori="sebentar", foto_bytes=b"x")
    assert A.proses_tidak_hadir(eng_kosong, "P0", "izin", SENIN, "ke kampus", **kw)["level"] == "success"
    assert A.proses_tidak_hadir(eng_kosong, "P0", "izin", SENIN, "ke kampus", **kw)["level"] == "warning"
