import app as A, pandas as pd
from sqlalchemy import update
def test_tabel_peserta_aktif(eng_kosong, monkeypatch):
    got = {}
    monkeypatch.setattr(A, "tabel_rapi", lambda d, **k: got.setdefault("d", d))
    monkeypatch.setattr(A.st, "markdown", lambda *a, **k: None)
    A._daftar_peserta_aktif(eng_kosong, "Peserta Aktif")
    d = got["d"]
    assert list(d.columns) == ["Nama", "Divisi", "Gedung", "No Rek", "Universitas/Sekolah", "Jurusan", "Kelas/Semester", "Mulai PKL", "Selesai PKL"]
    assert len(d) == len(A.list_peserta(eng_kosong))
    assert (d["Jurusan"] == "-").all() and (d["Mulai PKL"] == "-").all()     # belum diisi = garis datar
    assert not d.isna().any().any()


def test_format_no_rek_16_digit_diberi_strip():
    assert A.format_no_rek("1302100005460485") == "130-210-000546048-5"
    assert A.format_no_rek("130-210-000567317-9") == "130-210-000567317-9"      # sudah bertanda strip: tetap sama
    assert A.format_no_rek("12345") == "12345"                                  # panjang lain: tidak diubah
    assert A.format_no_rek(None) is None
