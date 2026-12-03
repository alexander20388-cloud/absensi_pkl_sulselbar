"""Rekap per hari (satu tanggal atau rentang) di halaman admin Rekap."""
from datetime import date, datetime

from test_ui import ui  # noqa: F401,F811  (fixture)

import pandas as pd

import app as A

KOL = ["nama", "tanggal", "jam", "jenis", "status", "jarak", "uang_makan", "alasan", "tinjau_status"]


def _df(*baris):
    return pd.DataFrame(list(baris), columns=KOL)


SENIN, SELASA, SABTU = date(2026, 11, 2), date(2026, 11, 3), date(2026, 11, 7)
LEWAT = datetime(2026, 11, 20, 12, 0, tzinfo=A.WITA)
TERDAFTAR = {"Andi", "Budi", "Citra"}


def test_status_per_hari_dan_hari_libur_dilewati():
    df = _df(
        ("Andi", "2026-11-02", "07:30:00", "masuk", "berhasil", 10.0, 0, None, None),
        ("Andi", "2026-11-02", "17:00:00", "pulang", "berhasil", 10.0, 25000, None, None),
        ("Budi", "2026-11-02", "08:30:00", "masuk", "berhasil", 5.0, 0, None, None),
        ("Budi", "2026-11-02", "09:00:00", "izin", "izin", None, 0, "ke dokter", None),
        ("Citra", "2026-11-02", "08:00:00", "izin", "izin", None, 0, "sakit", None),
    )
    h = A.rekap_harian(df, TERDAFTAR, {}, [SENIN, SABTU], sekarang=LEWAT)
    assert set(h["_tgl"]) == {"2026-11-02"}                       # Sabtu dilewati
    st = dict(zip(h["Nama"], h["Status"]))
    assert st == {"Andi": "Hadir", "Budi": "Terlambat", "Citra": "Izin: Tidak Hadir"}
    assert h.loc[h["Nama"] == "Andi", "Uang makan"].iloc[0] == 25000
    assert h.loc[h["Nama"] == "Budi", "Keterangan"].iloc[0] == "Izin: ke dokter"


def test_tidak_hadir_hanya_untuk_hari_lewat_dan_dalam_periode():
    df = _df(("Andi", "2026-11-03", "07:30:00", "masuk", "berhasil", 1.0, 0, None, None))
    periode = {"Budi": (date(2026, 11, 3), None)}                  # Budi baru mulai 3 Nov
    h = A.rekap_harian(df, TERDAFTAR, periode, [SENIN, SELASA], sekarang=LEWAT)
    senin = h[h["_tgl"] == "2026-11-02"]
    assert "Budi" not in set(senin["Nama"])
    assert dict(zip(senin["Nama"], senin["Status"])) == {"Andi": "Tidak Hadir", "Citra": "Tidak Hadir"}
    pagi = datetime(2026, 11, 3, 6, 0, tzinfo=A.WITA)              # hari ini, jendela absen belum tutup
    h2 = A.rekap_harian(df.iloc[0:0], TERDAFTAR, {}, [SELASA], sekarang=pagi)
    assert set(h2["Status"]) == {"Belum absen"}


def test_ringkas_harian_menjumlah_rentang():
    df = _df(
        ("Andi", "2026-11-02", "07:30:00", "masuk", "berhasil", 1.0, 0, None, None),
        ("Andi", "2026-11-02", "17:00:00", "pulang", "berhasil", 1.0, 25000, None, None),
        ("Andi", "2026-11-03", "08:30:00", "masuk", "berhasil", 1.0, 0, None, None),
    )
    r = A.ringkas_harian(A.rekap_harian(df, {"Andi"}, {}, [SENIN, SELASA], sekarang=LEWAT)).iloc[0]
    assert (r["Hadir"], r["Terlambat"], r["Tidak Hadir"], r["Uang makan"]) == (2, 1, 0, 25000)


def test_rentang_kosong_tidak_error_dan_excel_dibuat():
    h = A.rekap_harian(_df(), set(), {}, [SABTU], sekarang=LEWAT)
    assert h.empty and list(h.columns) == A.KOLOM_HARIAN
    assert A.ringkas_harian(h).empty
    h2 = A.rekap_harian(_df(), {"Andi"}, {}, [SENIN], sekarang=LEWAT)
    assert A._excel_harian(h2)[:2] == b"PK"


def test_halaman_rekap_mode_hari_satu_dan_rentang(ui):  # noqa: F811
    from test_ui import jalan, tanpa_error
    at = jalan(peran="admin", admin_ok=True, menu_admin="Rekap", rekap_mode="Hari",
               rekap_hari=(date(2026, 11, 2),))
    tanpa_error(at)
    assert at.date_input(key="rekap_hari")
    assert any("Senin, 2 November 2026" in e.label for e in at.expander)            # satu hari: tabel hari itu
    at = jalan(peran="admin", admin_ok=True, menu_admin="Rekap", rekap_mode="Hari",
               rekap_hari=(date(2026, 11, 2), date(2026, 11, 6)))
    tanpa_error(at)
    assert len(at.expander) >= 5 and any("Ringkasan per Peserta" in m.value for m in at.markdown)
    at = jalan(peran="admin", admin_ok=True, menu_admin="Rekap", rekap_mode="Hari",
               rekap_hari=(date(2026, 1, 1), date(2026, 12, 31)))
    tanpa_error(at)
    assert any("paling banyak" in w.value for w in at.warning)                      # rentang terlalu panjang ditolak
