"""Tes diagnosa isi memori (diagnosa_memori.py)."""
import diagnosa_memori as D


def test_diagnosa_objek_dan_teks():
    class MetaData:           # nama kelas sama dengan SQLAlchemy: dihitung berdasarkan nama jenisnya
        pass

    simpan = [MetaData() for _ in range(3)]
    d = D.diagnosa_objek(eng=None, top=5)
    assert d["metadata"] >= 3 and d["cache_kueri"] is None and len(d["terbanyak"]) == 5 and d["total"] > 100
    teks = D.teks_diagnosa(d)
    assert "DIAGNOSA MEMORI" in teks and "MetaData hidup" in teks
    assert simpan                                     # tahan referensi sampai selesai


def test_diagnosa_membaca_ukuran_cache_engine():
    class Eng:
        _compiled_cache = {1: 1, 2: 2, 3: 3}

    assert D.diagnosa_objek(Eng())["cache_kueri"] == 3
