"""Tes pemantau RAM/CPU (pemantau.py): pembacaan cgroup, persen CPU, ringkasan, dan grafik."""
import pemantau as P


def _tulis(tmp_path, berkas):
    for nama, isi in berkas.items():
        jalur = tmp_path / nama
        jalur.parent.mkdir(parents=True, exist_ok=True)
        jalur.write_text(isi)


def test_ram_cgroup_v2_kurangi_cache(tmp_path, monkeypatch):
    _tulis(tmp_path, {"memory.current": "1000000000\n", "memory.max": "2700000000\n", "memory.stat": "anon 1\ninactive_file 200000000\n"})
    monkeypatch.setattr(P, "_CG", str(tmp_path))
    pakai, batas, sumber = P.ram_container_mb()
    assert round(pakai) == 800 and round(batas) == 2700 and sumber == "cgroup"


def test_ram_tanpa_batas_dan_nilai_v1_raksasa(tmp_path, monkeypatch):
    _tulis(tmp_path, {"memory.current": "500000000", "memory.max": "max"})
    monkeypatch.setattr(P, "_CG", str(tmp_path))
    pakai, batas, _ = P.ram_container_mb()
    assert round(pakai) == 500 and batas is None
    _tulis(tmp_path, {"memory.max": str(9223372036854771712)})
    assert P.ram_container_mb()[1] is None


def test_cgroup_tidak_ada_pakai_cadangan_proses(tmp_path, monkeypatch):
    monkeypatch.setattr(P, "_CG", str(tmp_path / "tidak-ada"))
    assert P.ram_container_mb() == (None, None, None)
    d = P.ukur()
    assert d["sumber_cpu"] == "proses" and d["sumber_ram"] == "proses"
    assert d["ram_mb"] is None or d["ram_mb"] > 0


def test_cpu_batas_dari_cpu_max(tmp_path, monkeypatch):
    _tulis(tmp_path, {"cpu.stat": "usage_usec 3500000\nuser_usec 1\n", "cpu.max": "150000 100000\n"})
    monkeypatch.setattr(P, "_CG", str(tmp_path))
    detik, batas, sumber = P.cpu_container_detik()
    assert detik == 3.5 and batas == 1.5 and sumber == "cgroup"
    _tulis(tmp_path, {"cpu.max": "max 100000\n"})
    assert P.cpu_container_detik()[1] is None


def _s(t, cpu, ram=100.0):
    return {"t": t, "jam": t, "cpu_detik": cpu, "ram_mb": ram, "rss_mb": 50.0, "batas_ram_mb": None, "batas_cpu": None,
            "sumber_ram": "cgroup", "sumber_cpu": "cgroup"}


def test_persen_cpu_dan_selang_pendek():
    assert P.persen_cpu(_s(0, 0), _s(10, 5)) == 0.5
    assert P.persen_cpu(_s(0, 0), _s(0.2, 5)) is None          # terlalu pendek: tidak dihitung
    assert P.persen_cpu(_s(0, 5), _s(10, 4)) == 0.0            # penghitung mundur (container baru) tidak jadi negatif


def test_deret_cpu_menggabung_selang_pendek():
    data = [_s(0, 0), _s(1, 0.9), _s(2, 1.8), _s(6, 2.0), _s(16, 12.0)]
    deret = P.deret_cpu(data)
    assert len(deret) == 2 and abs(deret[0] - 2.0 / 6) < 1e-9 and deret[1] == 1.0   # lonjakan 1 dtk tidak jadi puncak palsu


def test_ringkasan_pakai_batas_nominal(monkeypatch):
    monkeypatch.setattr(P, "ukur", lambda sekarang=None: {**_s(100, 40.0, ram=1350.0), "t": 100.0})
    data = [_s(80, 30.0, ram=900.0), _s(90, 35.0, ram=1000.0)]
    r = P.ringkasan(data)
    assert r["batas_ram_mb"] == P.BATAS_RAM_MB and not r["ram_batas_pasti"]
    assert round(r["ram_persen"]) == 50 and r["ram_puncak_mb"] == 1350.0
    assert abs(r["cpu_core"] - 0.5) < 1e-9 and round(r["cpu_persen"]) == 25      # rata-rata dari pengukuran >= 5 dtk lalu


def test_warna_ambang():
    assert P.warna(10) != P.warna(70) != P.warna(95)
    assert P.warna(59.9) == P.warna(0) and P.warna(85) == P.warna(100)


def test_garis_svg_aman():
    assert "polyline" not in P.garis_svg([], 10)
    svg = P.garis_svg([0, 5, 20], 10)                                     # nilai di atas maks dipotong ke tepi
    assert svg.count("polyline") == 1
    assert "nan" not in P.garis_svg(list(range(1000)), 1000).lower()
    assert P.garis_svg([3], 10).startswith("<svg")


def test_sampler_hanya_sekali(monkeypatch):
    monkeypatch.setattr(P, "_pekerja", {"jalan": True})
    assert P.mulai_sampler() is False


def test_sesi_aktif_per_peran_dan_perangkat(monkeypatch):
    monkeypatch.setattr(P, "_sesi_terlihat", {})
    P.catat_sesi("a", "user", "Budi", hp=True, sekarang=1000)
    P.catat_sesi("b", "user", "Budi", hp=False, sekarang=1000)       # Budi buka dua tab: 2 sesi, 1 peserta berbeda
    P.catat_sesi("c", "user", "Ani", hp=True, sekarang=1000)
    P.catat_sesi("d", None, None, hp=True, sekarang=1000)
    P.catat_sesi("e", "admin", "", hp=False, sekarang=1000)
    P.catat_sesi("lama", "user", "Cici", hp=True, sekarang=1000 - 3600)   # terlalu lama: tidak aktif
    r = P.sesi_aktif(sekarang=1100)
    assert r["total"] == 5 and r["peserta_unik"] == 2 and r["hp"] == 3 and r["komputer"] == 2
    assert r["peran"] == {"user": 3, "belum login": 1, "admin": 1}
    assert P.sesi_aktif(sekarang=1100 + 301)["total"] == 0            # semua lewat 5 menit


def test_catatan_sesi_lama_dibuang(monkeypatch):
    monkeypatch.setattr(P, "_sesi_terlihat", {})
    for i in range(60):
        P.catat_sesi(f"s{i}", "user", f"n{i}", sekarang=0)
    P.catat_sesi("baru", "user", "x", sekarang=P.SIMPAN_SESI + 10)
    assert list(P._sesi_terlihat) == ["baru"]


def test_jumlah_sesi_dan_ringkasan(monkeypatch):
    monkeypatch.setattr(P, "_penghitung", {"fn": None})
    assert P.jumlah_sesi() is None
    P.atur_penghitung_sesi(lambda: 37)
    assert P.jumlah_sesi() == 37
    P.atur_penghitung_sesi(lambda: 1 / 0)                              # penghitung rusak tidak boleh merusak pengukuran
    assert P.jumlah_sesi() is None
    P.atur_penghitung_sesi(lambda: 12)
    data = [{**_s(80, 30.0), "sesi": 30}, {**_s(90, 35.0), "sesi": 41}]
    monkeypatch.setattr(P, "ukur", lambda sekarang=None: {**_s(100, 40.0), "t": 100.0, "sesi": 12})
    r = P.ringkasan(data)
    assert r["sesi_kini"] == 12 and r["sesi_puncak"] == 41 and r["sesi_seri"] == [30, 41, 12]


def test_diagnosa_objek_dan_teks():
    class MetaData:           # nama kelas sama dengan SQLAlchemy: dihitung berdasarkan nama jenisnya
        pass

    simpan = [MetaData() for _ in range(3)]
    d = P.diagnosa_objek(eng=None, top=5)
    assert d["metadata"] >= 3 and d["cache_kueri"] is None and len(d["terbanyak"]) == 5 and d["total"] > 100
    teks = P.teks_diagnosa(d)
    assert "DIAGNOSA MEMORI" in teks and "MetaData hidup" in teks
    assert simpan                                     # tahan referensi sampai selesai


def test_diagnosa_membaca_ukuran_cache_engine():
    class Eng:
        _compiled_cache = {1: 1, 2: 2, 3: 3}

    assert P.diagnosa_objek(Eng())["cache_kueri"] == 3
