"""Reset ringan terjadwal (BUKAN reboot): membersihkan memori dan koneksi tanpa mematikan aplikasi.

Yang dilakukan (urut):
1. engine.dispose(): koneksi database yang menganggur ditutup dan kolam dibuat baru. Koneksi yang sedang dipakai sesi lain TIDAK
   diputus; ia ditutup setelah selesai. Objek engine yang sama tetap dipakai, jadi migrasi skema tidak diulang.
2. Cache data Streamlit dikosongkan (foto yang di-cache, hasil anomali, dst.), dimuat ulang otomatis saat dibutuhkan.
   cache_resource SENGAJA tidak dikosongkan: itu membuang engine dan memicu pembuatan ulang + pemeriksaan skema di tengah pemakaian.
3. gc.collect() dan malloc_trim (Linux) supaya memori yang sudah bebas benar-benar dikembalikan ke sistem.

Yang TIDAK dilakukan: sesi pengunjung yang masih terbuka tidak dibuang (itu hanya terjadi pada reboot penuh).

Pemicu: pada eksekusi skrip pertama sesudah jam jendela (mis. 06.20 WITA). Robot GitHub (jaga-aktif.yml) membuka aplikasi tepat pada jam itu, dan
peserta pertama yang datang menjadi cadangan bila robot terlambat. Jendela hanya berlaku TELAT_MAKS_MENIT menit sesudah jamnya: lewat itu reset
dilewati untuk jendela tersebut (daripada berjalan di tengah jam sibuk).

Modul ini tidak mengimpor streamlit (diimpor sekali per proses, sehingga penanda "sudah jalan" bertahan antar-interaksi); app.py yang
memberi fungsi pembersih cache.
"""
from __future__ import annotations

import ctypes
import gc
import logging
import threading
from collections import deque
from datetime import datetime, timedelta

import pemantau

JENDELA_RESET = ((6, 20), (16, 20))     # (jam, menit) WITA
TELAT_MAKS_MENIT = 30

_log = logging.getLogger("absensi")
_kunci = threading.Lock()
_status = {"jendela_terakhir": None}
_riwayat: deque = deque(maxlen=20)


def jendela_kini(sekarang: datetime):
    """Awal jendela reset yang sedang berlaku untuk `sekarang` (datetime), atau None."""
    for jam, menit in JENDELA_RESET:
        awal = sekarang.replace(hour=jam, minute=menit, second=0, microsecond=0)
        if awal <= sekarang < awal + timedelta(minutes=TELAT_MAKS_MENIT):
            return awal
    return None


def perlu_reset(sekarang: datetime, jendela_terakhir=None):
    """Awal jendela yang harus dijalankan sekarang, atau None (di luar jendela, atau jendela itu sudah dijalankan)."""
    awal = jendela_kini(sekarang)
    return awal if awal is not None and awal != jendela_terakhir else None


def _malloc_trim():
    try:
        ctypes.CDLL("libc.so.6").malloc_trim(0)
        return True
    except Exception:
        return False


def reset_ringan(eng=None, bersihkan_cache=None):
    """Jalankan reset ringan sekarang. Mengembalikan dict hasil (RAM sebelum/sesudah, langkah yang berhasil)."""
    sebelum = pemantau.ukur()
    langkah = {}
    if eng is not None:
        try:
            eng.dispose()
            langkah["koneksi_db"] = True
        except Exception as e:
            langkah["koneksi_db"] = False
            _log.warning("Reset ringan: engine.dispose gagal: %s", e)
    if bersihkan_cache is not None:
        try:
            bersihkan_cache()
            langkah["cache"] = True
        except Exception as e:
            langkah["cache"] = False
            _log.warning("Reset ringan: membersihkan cache gagal: %s", e)
    gc.collect()
    langkah["malloc_trim"] = _malloc_trim()
    sesudah = pemantau.ukur()
    return {"ram_sebelum_mb": sebelum["ram_mb"], "ram_sesudah_mb": sesudah["ram_mb"],
            "rss_sebelum_mb": sebelum["rss_mb"], "rss_sesudah_mb": sesudah["rss_mb"], "langkah": langkah}


def jalankan_jika_waktunya(sekarang: datetime, eng=None, bersihkan_cache=None):
    """Dipanggil di awal tiap eksekusi skrip: menjalankan reset ringan sekali per jendela. Tidak pernah melempar galat.
    Mengembalikan dict hasil bila reset dijalankan, selain itu None."""
    try:
        if perlu_reset(sekarang, _status["jendela_terakhir"]) is None:
            return None
        if not _kunci.acquire(blocking=False):             # sesi lain sedang menjalankannya
            return None
        try:
            awal = perlu_reset(sekarang, _status["jendela_terakhir"])      # periksa ulang setelah memegang kunci
            if awal is None:
                return None
            _status["jendela_terakhir"] = awal               # ditandai DULU: gagal pun tidak diulang tiap interaksi
            hasil = reset_ringan(eng, bersihkan_cache)
            hasil["jendela"] = awal
            hasil["waktu"] = sekarang
            _riwayat.append(hasil)
            _log.info("Reset ringan %s: RAM container %s -> %s MB, langkah %s", awal.strftime("%H:%M"),
                      _fmt(hasil["ram_sebelum_mb"]), _fmt(hasil["ram_sesudah_mb"]), hasil["langkah"])
            return hasil
        finally:
            _kunci.release()
    except Exception as e:                                   # perawatan tidak boleh sampai merusak aplikasi
        _log.warning("Reset ringan dilewati karena galat: %s", e)
        return None


def _fmt(v):
    return "?" if v is None else f"{v:.0f}"


def riwayat_reset():
    """Daftar hasil reset terbaru (terlama dulu), untuk panel debug."""
    return list(_riwayat)
