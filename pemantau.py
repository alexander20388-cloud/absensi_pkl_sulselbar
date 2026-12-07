"""Pemantau RAM dan CPU aplikasi (dipakai panel ?debug=1).

Modul ini sengaja TIDAK mengimpor streamlit: ia diimpor sekali per proses (tersimpan di sys.modules), jadi riwayat pengukurannya
bertahan antar-interaksi, tidak ikut ter-reset tiap skrip app.py dijalankan ulang. Mudah diuji juga.

Sumber angka (urut prioritas):
- RAM: cgroup container (memory.current dikurangi cache berkas, seperti `docker stats`), lalu RSS proses dari /proc.
- CPU: cgroup container (cpu.stat usage_usec), lalu waktu CPU proses (time.process_time).
Persentase dihitung terhadap batas cgroup bila ada; bila tidak, terhadap perkiraan batas Streamlit Community Cloud
(BATAS_RAM_MB / BATAS_CPU_CORE di bawah; angka resmi bisa berubah, sesuaikan di sini).
"""
from __future__ import annotations

import os
import threading
import time
from collections import deque

BATAS_RAM_MB = 2700.0        # perkiraan batas maksimum Streamlit Community Cloud (Feb 2024; bisa berubah tanpa pemberitahuan)
BATAS_CPU_CORE = 2.0         # idem
JEDA_SAMPEL = 10             # detik antar pengukuran latar
MAKS_SAMPEL = 2160           # 2160 x 10 dtk = 6 jam riwayat
AMBANG_KUNING, AMBANG_MERAH = 60.0, 85.0

_CG = "/sys/fs/cgroup"
_KUNCI = threading.Lock()
_sampel: deque = deque(maxlen=MAKS_SAMPEL)      # (waktu_monotonic, waktu_jam, cpu_detik, ram_mb, rss_mb)
_pekerja = {"jalan": False}
_penghitung = {"fn": None}                      # fungsi tanpa argumen -> jumlah sesi terhubung (diberikan app.py, memakai Runtime Streamlit)
_sesi_terlihat: dict = {}                       # id_sesi -> {"t": monotonic, "peran": str, "nama": str, "hp": bool}
JENDELA_AKTIF = 300                             # detik: sesi dianggap "aktif berinteraksi" bila terakhir menjalankan skrip dalam rentang ini
SIMPAN_SESI = 1800                              # detik: catatan sesi yang lebih lama dibuang


def _baca(path):
    try:
        with open(path) as f:
            return f.read()
    except (OSError, ValueError):
        return None


def _angka(teks):
    try:
        return int(str(teks).strip())
    except (TypeError, ValueError):
        return None


def ram_container_mb():
    """(terpakai_mb, batas_mb_atau_None, sumber). Cache berkas tidak dihitung supaya mirip yang dilihat platform."""
    pakai = _angka(_baca(f"{_CG}/memory.current"))
    batas = _angka(_baca(f"{_CG}/memory.max"))
    stat = _baca(f"{_CG}/memory.stat")
    if pakai is None:                                       # cgroup v1
        pakai = _angka(_baca(f"{_CG}/memory/memory.usage_in_bytes"))
        batas = _angka(_baca(f"{_CG}/memory/memory.limit_in_bytes"))
        stat = _baca(f"{_CG}/memory/memory.stat")
    if pakai is None:
        return None, None, None
    if stat:
        for baris in stat.splitlines():
            bagian = baris.split()
            if len(bagian) == 2 and bagian[0] in ("inactive_file", "total_inactive_file"):
                nilai = _angka(bagian[1])
                if nilai is not None:
                    pakai = max(0, pakai - nilai)
                break
    if batas is not None and (batas <= 0 or batas > 1 << 40):      # "max" / tanpa batas / nilai bawaan v1 yang sangat besar
        batas = None
    return pakai / 1e6, (batas / 1e6 if batas else None), "cgroup"


def rss_proses_mb():
    """RAM proses Python ini (RSS), atau None bila tak terbaca."""
    teks = _baca("/proc/self/status")
    if teks:
        for baris in teks.splitlines():
            if baris.startswith("VmRSS:"):
                kb = _angka(baris.split()[1])
                if kb is not None:
                    return kb / 1024
    try:
        import resource
        kb = resource.getrusage(resource.RUSAGE_SELF).ru_maxrss          # puncak, bukan sekarang: cadangan terakhir
        return kb / 1024 if os.uname().sysname != "Darwin" else kb / 1e6
    except Exception:
        return None


def cpu_container_detik():
    """(detik_cpu_terpakai_sejak_container_hidup, batas_core_atau_None, sumber)."""
    teks = _baca(f"{_CG}/cpu.stat")
    detik = None
    if teks:
        for baris in teks.splitlines():
            if baris.startswith("usage_usec"):
                nilai = _angka(baris.split()[1])
                detik = None if nilai is None else nilai / 1e6
    if detik is None:                                       # cgroup v1
        ns = _angka(_baca(f"{_CG}/cpuacct/cpuacct.usage"))
        detik = None if ns is None else ns / 1e9
    batas = None
    cm = _baca(f"{_CG}/cpu.max")
    if cm:
        bagian = cm.split()
        if len(bagian) == 2 and bagian[0] != "max":
            kuota, periode = _angka(bagian[0]), _angka(bagian[1])
            if kuota and periode:
                batas = kuota / periode
    if detik is None:
        return time.process_time(), None, "proses"
    return detik, batas, "cgroup"


def atur_penghitung_sesi(fn):
    """Daftarkan fungsi yang mengembalikan jumlah sesi (tab/browser) yang sedang terhubung ke server."""
    _penghitung["fn"] = fn


def jumlah_sesi():
    """Jumlah sesi terhubung sekarang, atau None bila penghitung tidak ada / gagal."""
    fn = _penghitung["fn"]
    if fn is None:
        return None
    try:
        return int(fn())
    except Exception:
        return None


def catat_sesi(id_sesi, peran=None, nama=None, hp=False, sekarang=None):
    """Catat bahwa sesi `id_sesi` baru saja menjalankan skrip (dipanggil tiap eksekusi). Sesi yang diam tidak memanggil ini,
    jadi catatan ini berarti 'aktif berinteraksi', sedangkan jumlah_sesi() berarti 'tab terbuka'."""
    t = time.monotonic() if sekarang is None else sekarang
    with _KUNCI:
        _sesi_terlihat[id_sesi] = {"t": t, "peran": peran or "", "nama": nama or "", "hp": bool(hp)}
        if len(_sesi_terlihat) > 50:                                   # bersihkan catatan lama sesekali
            for k in [k for k, v in _sesi_terlihat.items() if t - v["t"] > SIMPAN_SESI]:
                del _sesi_terlihat[k]


def sesi_aktif(sekarang=None, jendela=None):
    """Ringkasan sesi yang berinteraksi dalam `jendela` detik terakhir: total, per peran, jumlah peserta unik, HP vs komputer."""
    t = time.monotonic() if sekarang is None else sekarang
    batas = JENDELA_AKTIF if jendela is None else jendela
    with _KUNCI:
        aktif = [v for v in _sesi_terlihat.values() if t - v["t"] <= batas]
    peran = {}
    for v in aktif:
        kunci = v["peran"] or "belum login"
        peran[kunci] = peran.get(kunci, 0) + 1
    peserta_unik = {v["nama"] for v in aktif if v["peran"] == "user" and v["nama"]}
    return {"total": len(aktif), "peran": peran, "peserta_unik": len(peserta_unik), "hp": sum(1 for v in aktif if v["hp"]),
            "komputer": sum(1 for v in aktif if not v["hp"]), "jendela_menit": batas / 60}


def ukur(sekarang=None):
    """Satu pengukuran: dict mentah (waktu, cpu_detik, ram_mb, rss_mb, batas_ram_mb, batas_cpu, sumber_ram, sumber_cpu)."""
    ram, batas_ram, sumber_ram = ram_container_mb()
    rss = rss_proses_mb()
    if ram is None:
        ram, sumber_ram = rss, "proses"
    cpu, batas_cpu, sumber_cpu = cpu_container_detik()
    return {"t": time.monotonic(), "jam": sekarang if sekarang is not None else time.time(), "cpu_detik": cpu, "ram_mb": ram,
            "rss_mb": rss, "batas_ram_mb": batas_ram, "batas_cpu": batas_cpu, "sumber_ram": sumber_ram, "sumber_cpu": sumber_cpu,
            "sesi": jumlah_sesi()}


def catat(sampel=None):
    """Tambahkan satu pengukuran ke riwayat (dan kembalikan)."""
    s = sampel or ukur()
    with _KUNCI:
        _sampel.append(s)
    return s


def _pekerja_loop():
    while True:
        try:
            catat()
        except Exception:
            pass
        time.sleep(JEDA_SAMPEL)


def mulai_sampler():
    """Mulai thread latar pengukur (sekali per proses; aman dipanggil berulang). Thread daemon: tidak menahan proses mati."""
    with _KUNCI:
        if _pekerja["jalan"]:
            return False
        _pekerja["jalan"] = True
    threading.Thread(target=_pekerja_loop, name="pemantau-sampler", daemon=True).start()
    return True


def riwayat():
    """Salinan riwayat pengukuran (tertua dulu)."""
    with _KUNCI:
        return list(_sampel)


def persen_cpu(a, b):
    """CPU (jumlah core terpakai) antara dua pengukuran a (lebih lama) dan b; None bila jeda terlalu pendek."""
    dt = b["t"] - a["t"]
    if dt < 0.5:
        return None
    return max(0.0, (b["cpu_detik"] - a["cpu_detik"]) / dt)


def deret_cpu(data, min_selang=5.0):
    """Daftar core terpakai per selang. Pengukuran yang berdekatan digabung sampai selangnya >= min_selang detik, supaya
    pengukuran ekstra (mis. tiap muat ulang panel) tidak menghasilkan puncak palsu dari selang yang sangat pendek."""
    hasil = []
    if not data:
        return hasil
    jangkar = data[0]
    for b in data[1:]:
        if b["t"] - jangkar["t"] >= min_selang:
            v = persen_cpu(jangkar, b)
            if v is not None:
                hasil.append(v)
            jangkar = b
    return hasil


def warna(persen):
    return "#2e9e4f" if persen < AMBANG_KUNING else ("#d99a00" if persen < AMBANG_MERAH else "#d33a2c")


def ringkasan(data=None):
    """Angka siap tampil dari riwayat (atau dari `data`). Mengambil satu pengukuran baru untuk 'sekarang' (tanpa menambahnya ke riwayat)."""
    data = list(riwayat() if data is None else data)
    kini = ukur()                        # tidak dicatat ke riwayat: pembaruan panel yang sering tidak boleh menyingkat riwayat 6 jam
    data.append(kini)
    batas_ram = kini["batas_ram_mb"] or BATAS_RAM_MB
    batas_cpu = kini["batas_cpu"] or BATAS_CPU_CORE
    cpu_seri = deret_cpu(data)
    lama = [d for d in data[:-1] if kini["t"] - d["t"] >= 5.0]        # "sekarang" = rata-rata sejak pengukuran >= 5 dtk lalu
    cpu_kini = persen_cpu(lama[-1], kini) if lama else None
    ram_seri = [d["ram_mb"] for d in data if d["ram_mb"] is not None]
    sesi_seri = [d["sesi"] for d in data if d.get("sesi") is not None]
    return {
        "ram_mb": kini["ram_mb"], "rss_mb": kini["rss_mb"], "batas_ram_mb": batas_ram,
        "ram_persen": None if kini["ram_mb"] is None else kini["ram_mb"] / batas_ram * 100,
        "ram_puncak_mb": max(ram_seri) if ram_seri else None,
        "ram_batas_pasti": kini["batas_ram_mb"] is not None,
        "cpu_core": cpu_kini, "batas_cpu": batas_cpu, "cpu_persen": None if cpu_kini is None else cpu_kini / batas_cpu * 100,
        "cpu_puncak_core": max(cpu_seri) if cpu_seri else None,
        "cpu_batas_pasti": kini["batas_cpu"] is not None,
        "sumber_ram": kini["sumber_ram"], "sumber_cpu": kini["sumber_cpu"],
        "ram_seri": ram_seri, "cpu_seri": cpu_seri, "lama_riwayat_menit": (data[-1]["t"] - data[0]["t"]) / 60 if len(data) > 1 else 0.0,
        "batas_ram_seri": batas_ram, "batas_cpu_seri": batas_cpu,
        "sesi_kini": kini.get("sesi"), "sesi_puncak": max(sesi_seri) if sesi_seri else None, "sesi_seri": sesi_seri,
    }


def garis_svg(nilai, maks, lebar=220, tinggi=34, warna_garis="#2563eb", maks_titik=110):
    """Sparkline SVG (teks) dari deret nilai; sumbu-y 0..maks. Deret panjang diratakan (rata-rata per kelompok) ke <= maks_titik titik."""
    if not nilai:
        return f'<svg width="{lebar}" height="{tinggi}"></svg>'
    if len(nilai) > maks_titik:
        k = -(-len(nilai) // maks_titik)
        nilai = [sum(nilai[i:i + k]) / len(nilai[i:i + k]) for i in range(0, len(nilai), k)]
    maks = max(maks, 1e-9)
    n = len(nilai)
    pts = []
    for i, v in enumerate(nilai):
        x = 0 if n == 1 else i * (lebar - 2) / (n - 1) + 1
        y = tinggi - 1 - min(max(v / maks, 0), 1) * (tinggi - 2)
        pts.append(f"{x:.1f},{y:.1f}")
    return (f'<svg width="{lebar}" height="{tinggi}" viewBox="0 0 {lebar} {tinggi}" style="background:#f3f4f6;border-radius:4px">'
            f'<polyline fill="none" stroke="{warna_garis}" stroke-width="1.6" points="{" ".join(pts)}"/></svg>')


def diagnosa_objek(eng=None, top=10):
    """Foto isi memori Python: jumlah objek per jenis, dan penanda kebocoran khas aplikasi ini (MetaData/Table SQLAlchemy yang
    menumpuk, ukuran cache kueri engine). MAHAL (~0,2-0,5 dtk, ratusan ribu objek): hanya dipanggil bila diminta (?debug=1&diag=1),
    satu kali per muat halaman, tidak pernah dari pembaruan otomatis. Hasil: dict; kunci 'metadata' dan 'table' idealnya 1 dan 12."""
    import collections
    import gc
    objek = gc.get_objects()
    hitung = collections.Counter(type(o).__name__ for o in objek)
    ukuran_cache = None
    try:
        ukuran_cache = len(eng._compiled_cache)
    except Exception:
        pass
    return {"total": len(objek), "metadata": hitung.get("MetaData", 0), "table": hitung.get("Table", 0),
            "cache_kueri": ukuran_cache, "terbanyak": hitung.most_common(top)}


def teks_diagnosa(d):
    """Diagnosa jadi teks untuk panel debug."""
    baris = ["== DIAGNOSA MEMORI (?diag=1) ==",
             f"objek Python hidup: {d['total']:,}".replace(",", "."),
             f"MetaData hidup: {d['metadata']} (normal 1)   Table hidup: {d['table']} (normal 12)   isi cache kueri engine: {d['cache_kueri']}",
             "jenis objek terbanyak: " + ", ".join(f"{n} {c:,}".replace(",", ".") for n, c in d["terbanyak"])]
    return "\n".join(baris)
