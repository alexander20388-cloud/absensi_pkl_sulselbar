"""Tes reset ringan terjadwal (perawatan.py): jendela waktu, sekali per jendela, dan ketahanan terhadap galat."""
from datetime import datetime, timedelta, timezone

import pytest

import perawatan as R

WITA = timezone(timedelta(hours=8))


def t(jam, menit, detik=0, hari=5):
    return datetime(2026, 12, hari, jam, menit, detik, tzinfo=WITA)


@pytest.fixture(autouse=True)
def _bersih():
    R._status["jendela_terakhir"] = None
    R._riwayat.clear()
    yield
    R._status["jendela_terakhir"] = None
    R._riwayat.clear()


def test_jendela_pagi_dan_sore():
    assert R.jendela_kini(t(6, 19, 59)) is None
    assert R.jendela_kini(t(6, 20)) == t(6, 20)
    assert R.jendela_kini(t(6, 49, 59)) == t(6, 20)
    assert R.jendela_kini(t(6, 50)) is None                    # lewat 30 menit: dilewati (jangan di jam sibuk)
    assert R.jendela_kini(t(16, 20)) == t(16, 20)
    assert R.jendela_kini(t(16, 51)) is None
    assert R.jendela_kini(t(12, 0)) is None


def test_perlu_reset_sekali_per_jendela():
    assert R.perlu_reset(t(6, 25)) == t(6, 20)
    assert R.perlu_reset(t(6, 25), t(6, 20)) is None            # jendela itu sudah jalan
    assert R.perlu_reset(t(16, 25), t(6, 20)) == t(16, 20)      # jendela sore tetap jalan
    assert R.perlu_reset(t(6, 25, hari=6), t(6, 20)) == t(6, 20, hari=6)    # hari berikutnya jalan lagi


class Eng:
    def __init__(self, gagal=False):
        self.dipanggil = 0
        self.gagal = gagal

    def dispose(self):
        self.dipanggil += 1
        if self.gagal:
            raise RuntimeError("boom")


def test_jalan_sekali_lalu_dilewati():
    eng, cache = Eng(), []
    h = R.jalankan_jika_waktunya(t(6, 21), eng, bersihkan_cache=lambda: cache.append(1))
    assert h is not None and eng.dipanggil == 1 and cache == [1]
    assert h["langkah"]["koneksi_db"] and h["langkah"]["cache"] and h["jendela"] == t(6, 20)
    assert R.jalankan_jika_waktunya(t(6, 22), eng, bersihkan_cache=lambda: cache.append(1)) is None     # peserta berikutnya
    assert eng.dipanggil == 1 and len(R.riwayat_reset()) == 1


def test_di_luar_jendela_tidak_menyentuh_apa_pun():
    eng = Eng()
    assert R.jalankan_jika_waktunya(t(7, 30), eng, bersihkan_cache=lambda: 1 / 0) is None
    assert eng.dipanggil == 0


def test_galat_satu_langkah_tidak_menghentikan_lainnya_dan_tidak_diulang():
    eng = Eng(gagal=True)
    h = R.jalankan_jika_waktunya(t(16, 20), eng, bersihkan_cache=lambda: 1 / 0)
    assert h is not None and h["langkah"]["koneksi_db"] is False and h["langkah"]["cache"] is False
    assert "malloc_trim" in h["langkah"]
    assert R.jalankan_jika_waktunya(t(16, 21), eng) is None          # gagal pun tidak diulang tiap interaksi


def test_tanpa_engine_dan_cache():
    h = R.jalankan_jika_waktunya(t(6, 30))
    assert h is not None and "koneksi_db" not in h["langkah"]


def test_kunci_dipegang_sesi_lain_dilewati():
    R._kunci.acquire()
    try:
        assert R.jalankan_jika_waktunya(t(6, 21), Eng()) is None
        assert R._status["jendela_terakhir"] is None                  # belum ditandai: sesi pemegang kunci yang akan menjalankannya
    finally:
        R._kunci.release()


def test_setel_alokator_sekali_dan_aman(monkeypatch):
    monkeypatch.setattr(R, "_status", {"jendela_terakhir": None, "alokator": None, "trim_jalan": False})
    ok = R.setel_alokator()
    assert ok in (True, False)                       # True di glibc; False di tempat lain (mis. musl/Windows): tidak boleh melempar galat
    assert R.setel_alokator() == ok                  # panggilan kedua mengembalikan hasil yang sama tanpa menyetel ulang


def test_trim_berkala_hanya_satu_thread(monkeypatch):
    import threading
    monkeypatch.setattr(R, "_status", {"jendela_terakhir": None, "alokator": None, "trim_jalan": False})
    monkeypatch.setattr(R, "JEDA_TRIM_DETIK", 3600)
    sebelum = threading.active_count()
    assert R.mulai_trim_berkala() is True
    assert R.mulai_trim_berkala() is False
    assert threading.active_count() == sebelum + 1


def test_mulai_perawatan_memori_ringkasan(monkeypatch):
    monkeypatch.setattr(R, "_status", {"jendela_terakhir": None, "alokator": True, "trim_jalan": True})
    assert R.mulai_perawatan_memori() == {"alokator": True, "trim_berkala": False}
