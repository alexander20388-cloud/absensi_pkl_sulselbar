"""Diagnosa isi memori Python (dipakai ?debug=1&diag=1).

Modul TERPISAH dari pemantau.py sengaja: modul yang sudah diimpor proses yang sedang hidup tidak dimuat ulang saat berkasnya berubah,
tetapi modul yang baru ditambahkan langsung bisa diimpor. Jadi diagnosa ini langsung jalan di aplikasi yang sudah menggembung, tanpa reboot
(reboot akan menghapus bukti yang mau diukur).
"""
def diagnosa_objek(eng=None, top=10):
    """Foto isi memori Python: jumlah objek per jenis, dan penanda kebocoran khas aplikasi ini (MetaData/Table SQLAlchemy yang
    menumpuk, ukuran cache kueri engine). MAHAL (~0,2-0,5 dtk, ratusan ribu objek): hanya dipanggil bila diminta (?debug=1&diag=1),
    satu kali per muat halaman, tidak pernah dari pembaruan otomatis. Hasil: dict; kunci 'metadata' dan 'table' idealnya 1 dan 12."""
    import collections
    import gc
    import sys
    objek = gc.get_objects()
    hitung = collections.Counter(type(o).__name__ for o in objek)
    ukuran_cache = None
    try:
        ukuran_cache = len(eng._compiled_cache)
    except Exception:
        pass
    return {"total": len(objek), "metadata": hitung.get("MetaData", 0), "table": hitung.get("Table", 0),
            "cache_kueri": ukuran_cache, "terbanyak": hitung.most_common(top),
            "blok_python": sys.getallocatedblocks(), "malloc": info_malloc()}


def teks_diagnosa(d):
    """Diagnosa jadi teks untuk panel debug."""
    baris = ["== DIAGNOSA MEMORI (?diag=1) ==",
             f"objek Python hidup: {d['total']:,}".replace(",", "."),
             f"MetaData hidup: {d['metadata']} (normal 1)   Table hidup: {d['table']} (normal 12)   isi cache kueri engine: {d['cache_kueri']}",
             "jenis objek terbanyak: " + ", ".join(f"{n} {c:,}".replace(",", ".") for n, c in d["terbanyak"])]
    if d.get("blok_python") is not None:
        baris.append(f"blok memori Python (semua objek termasuk teks/bytes): {d['blok_python']:,}".replace(",", "."))
    m = d.get("malloc")
    if m:
        baris.append(f"tumpukan malloc: dipakai {m['dipakai_mb']:.0f} MB | bebas tapi tertahan {m['bebas_tertahan_mb']:.0f} MB | mmap {m['mmap_mb']:.0f} MB")
    return "\n".join(baris)


def info_malloc():
    """Isi tumpukan memori glibc (mallinfo2) dalam MB, atau None bila tak tersedia (bukan glibc / glibc < 2.33).
    'dipakai' = masih dipegang program; 'bebas_tertahan' = sudah dibebaskan program tetapi masih ditahan alokator dan TIDAK dikembalikan ke
    sistem (inilah yang membuat RAM proses naik bertahap setelah jam sibuk dan tidak turun); 'mmap' = blok besar yang dipetakan langsung."""
    import ctypes

    class _Info(ctypes.Structure):
        _fields_ = [(n, ctypes.c_size_t) for n in ("arena", "ordblks", "smblks", "hblks", "hblkhd", "usmblks", "fsmblks", "uordblks",
                                                   "fordblks", "keepcost")]

    try:
        fn = ctypes.CDLL("libc.so.6").mallinfo2
        fn.restype = _Info
        i = fn()
    except Exception:
        return None
    return {"dipakai_mb": i.uordblks / 1e6, "bebas_tertahan_mb": i.fordblks / 1e6, "mmap_mb": i.hblkhd / 1e6, "tumpukan_mb": i.arena / 1e6}
