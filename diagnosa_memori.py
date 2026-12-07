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
