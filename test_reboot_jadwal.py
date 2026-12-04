"""Tes logika jadwal reboot (reboot_jadwal.py)."""
from datetime import datetime

import reboot_jadwal as rj

JAM = ["06:30", "16:30"]


def _t(j, m, d=0):
    return datetime(2026, 12, 5, j, m, d, tzinfo=rj.WITA)


def test_di_dalam_jendela():
    assert rj.harus_reboot(_t(6, 30), JAM, 3600)
    assert rj.harus_reboot(_t(6, 34, 59), JAM, 3600)
    assert rj.harus_reboot(_t(16, 31), JAM, 3600)


def test_di_luar_jendela():
    assert not rj.harus_reboot(_t(6, 29, 59), JAM, 3600)
    assert not rj.harus_reboot(_t(6, 35), JAM, 3600)
    assert not rj.harus_reboot(_t(12, 0), JAM, 3600)


def test_proses_baru_tidak_reboot_lagi():
    assert not rj.harus_reboot(_t(6, 31), JAM, 60)
    assert rj.harus_reboot(_t(6, 31), JAM, 601)


def test_mulai_hanya_sekali(monkeypatch):
    dipanggil = []
    monkeypatch.setattr(rj, "_dimulai", False)
    monkeypatch.setattr(rj.threading, "Thread", lambda **kw: type("T", (), {"start": lambda self: dipanggil.append(1)})())
    rj.mulai()
    rj.mulai()
    assert dipanggil == [1]
