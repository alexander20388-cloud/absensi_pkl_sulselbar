"""Migrasi skema hanya dijalankan saat versi skema di database berbeda (aplikasi yang restart tidak mengulang migrasi penuh)."""
from sqlalchemy import create_engine

import app as A


def _engine(tmp_path):
    return create_engine(f"sqlite:///{tmp_path / 'v.db'}")


def _pantau(monkeypatch):
    panggilan = []
    asli = A._migrasi

    def pantau(eng):
        panggilan.append(1)
        asli(eng)

    monkeypatch.setattr(A, "_migrasi", pantau)
    return panggilan


def test_migrasi_penuh_sekali_lalu_dilewati_saat_restart(tmp_path, monkeypatch):
    panggilan = _pantau(monkeypatch)
    eng = _engine(tmp_path)
    A._migrasi_jika_perlu(eng, 12)
    assert len(panggilan) == 1
    assert A._versi_skema_tercatat(eng) == 12

    eng2 = _engine(tmp_path)                 # engine baru pada database yang sama = proses aplikasi restart
    A._migrasi_jika_perlu(eng2, 12)
    assert len(panggilan) == 1               # tidak dimigrasi lagi
    assert eng2.indeks_unik_ok is True


def test_versi_skema_baru_memicu_migrasi_lagi(tmp_path, monkeypatch):
    panggilan = _pantau(monkeypatch)
    eng = _engine(tmp_path)
    A._migrasi_jika_perlu(eng, 12)
    A._migrasi_jika_perlu(_engine(tmp_path), 13)
    assert len(panggilan) == 2
    assert A._versi_skema_tercatat(eng) == 13


def test_versi_belum_ada_dianggap_perlu_migrasi(tmp_path):
    assert A._versi_skema_tercatat(_engine(tmp_path)) is None
