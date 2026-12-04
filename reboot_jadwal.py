"""Reboot terjadwal: menghentikan proses aplikasi pada jam tertentu (WITA) supaya RAM/CPU kereset.

Setelah proses berhenti, Streamlit Cloud menyalakannya lagi (atau workflow jaga-aktif membangunkannya).
UNTUK MENGUJI: ubah JAM_REBOOT menjadi beberapa menit dari sekarang, push, lalu amati. Kembalikan setelah selesai.
"""
import logging
import os
import signal
import threading
import time
from datetime import datetime, timedelta, timezone

JAM_REBOOT = ["06:30", "18:40"]     # WITA, format "HH:MM"
JENDELA_MENIT = 5                   # reboot bila sekarang berada 0-5 menit setelah jam di atas
MIN_UMUR_DETIK = 600                # jangan reboot lagi bila proses baru hidup < 10 menit (cegah reboot berulang)
CEK_TIAP_DETIK = 20

WITA = timezone(timedelta(hours=8))
_log = logging.getLogger("reboot_jadwal")
_waktu_mulai = time.time()
_dimulai = False


def harus_reboot(sekarang, jam_list, umur_detik, jendela_menit=JENDELA_MENIT, min_umur=MIN_UMUR_DETIK):
    """True bila `sekarang` (datetime ber-zona) jatuh dalam jendela salah satu jam reboot dan proses sudah cukup tua."""
    if umur_detik < min_umur:
        return False
    for teks in jam_list:
        jam, menit = (int(x) for x in teks.split(":"))
        mulai = sekarang.replace(hour=jam, minute=menit, second=0, microsecond=0)
        if timedelta(0) <= sekarang - mulai < timedelta(minutes=jendela_menit):
            return True
    return False


def _hentikan():
    _log.warning("Reboot terjadwal: menghentikan proses aplikasi.")
    os.kill(os.getpid(), signal.SIGTERM)        # henti dengan rapi
    time.sleep(15)
    os._exit(0)                                 # bila SIGTERM tidak berhasil, paksa


def _pantau():
    while True:
        try:
            if harus_reboot(datetime.now(WITA), JAM_REBOOT, time.time() - _waktu_mulai):
                _hentikan()
        except Exception:                       # noqa: BLE001 - pemantau tidak boleh mati karena galat sepele
            _log.exception("Pemantau reboot error")
        time.sleep(CEK_TIAP_DETIK)


def mulai():
    """Menjalankan pemantau satu kali per proses (aman dipanggil berulang)."""
    global _dimulai
    if _dimulai:
        return
    _dimulai = True
    threading.Thread(target=_pantau, name="reboot-jadwal", daemon=True).start()
