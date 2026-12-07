"""Tabel database harus didefinisikan SEKALI per proses (skema_db.py), bukan dibuat ulang tiap skrip app.py dijalankan."""
import importlib

import app as A
import skema_db


def test_tabel_dari_modul_yang_sama():
    assert A.metadata is skema_db.metadata
    assert A.absensi_t is skema_db.absensi_t and A.peserta_t is skema_db.peserta_t
    assert len(skema_db.metadata.tables) == 12


def test_impor_ulang_tidak_membuat_tabel_baru():
    """Meniru Streamlit menjalankan ulang app.py: `import skema_db` berikutnya mengembalikan modul yang sama (tersimpan di sys.modules)."""
    sebelum = id(skema_db.metadata)
    lagi = importlib.import_module("skema_db")
    assert lagi is skema_db and id(lagi.metadata) == sebelum


def test_app_tidak_mendefinisikan_tabel_sendiri():
    """Penjaga: bila ada yang memindahkan Table(...) kembali ke app.py, memori kembali menumpuk (lihat docstring skema_db.py)."""
    import inspect
    sumber = inspect.getsource(A)
    assert "MetaData()" not in sumber and ' Table(' not in sumber.replace("skema_db", "")
