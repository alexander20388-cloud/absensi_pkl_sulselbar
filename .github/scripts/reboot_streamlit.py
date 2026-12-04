"""Menekan 'Reboot app' di dashboard Streamlit Community Cloud memakai sesi login yang tersimpan.
Bila gagal, menyimpan tangkapan layar (gagal-N.png) dan keluar dengan kode 1 sehingga workflow merah."""
import json
import os
import re
import sys

from playwright.sync_api import sync_playwright

APP_URL = os.environ.get("APP_URL", "https://absensipklsulselbar.streamlit.app/")
SUBDOMAIN = re.sub(r"^https?://|\.streamlit\.app.*$", "", APP_URL)   # absensipklsulselbar


def klik_reboot(pg):
    """Mencari menu Reboot di halaman utama maupun semua iframe, lalu menekannya (termasuk konfirmasi)."""
    def cari(nama_peran, pola):
        for fr in pg.frames:
            el = fr.get_by_role(nama_peran, name=re.compile(pola, re.I))
            if el.count():
                return el.last
        return None

    item = None
    for _ in range(10):                            # menu bisa butuh waktu muncul
        item = cari("menuitem", r"reboot") or cari("button", r"^reboot") or cari("link", r"reboot")
        if item:
            break
        pg.wait_for_timeout(1_000)
    if not item:
        raise RuntimeError("Menu Reboot tidak ditemukan")
    item.click()
    pg.wait_for_timeout(2_000)
    konfirmasi = cari("button", r"^(reboot|yes|confirm)")
    if konfirmasi:
        konfirmasi.click()


def lewat_manage_app(ctx):
    """Cara 1: buka aplikasinya (sebagai pemilik), tekan 'Manage app', lalu menu titik tiga > Reboot app."""
    pg = ctx.new_page()
    pg.goto(APP_URL, wait_until="domcontentloaded", timeout=90_000)
    pg.get_by_role("button", name=re.compile(r"manage app", re.I)).first.wait_for(timeout=60_000)
    pg.get_by_role("button", name=re.compile(r"manage app", re.I)).first.click()
    pg.wait_for_timeout(3_000)
    for fr in pg.frames:                           # tombol titik tiga di panel
        tombol = fr.get_by_role("button", name=re.compile(r"more|menu|options|⋮", re.I))
        if tombol.count():
            tombol.last.click()
            break
    klik_reboot(pg)
    return pg


def lewat_dashboard(ctx):
    """Cara 2: dashboard share.streamlit.io, baris aplikasi > titik tiga > Reboot."""
    pg = ctx.new_page()
    pg.goto("https://share.streamlit.io/", wait_until="networkidle", timeout=90_000)
    if "login" in pg.url or "auth" in pg.url:
        raise RuntimeError("Sesi login kedaluwarsa: jalankan ulang simpan_login.py dan perbarui secret.")
    baris = pg.locator("div, tr, li").filter(has_text=re.compile(SUBDOMAIN, re.I)).last
    baris.wait_for(timeout=30_000)
    baris.get_by_role("button", name=re.compile(r"more|menu|options|⋮", re.I)).last.click()
    klik_reboot(pg)
    return pg


def reboot(ctx, nomor):
    galat = []
    for nama, cara in (("Manage app", lewat_manage_app), ("dashboard", lewat_dashboard)):
        try:
            pg = cara(ctx)
            pg.wait_for_timeout(8_000)
            pg.screenshot(path=f"hasil-{nomor}.png")
            print(f"Perintah reboot dikirim lewat {nama}.")
            return
        except Exception as e:                     # noqa: BLE001
            galat.append(f"{nama}: {e}")
            for p in ctx.pages:
                p.screenshot(path=f"gagal-{nomor}-{nama.split()[0].lower()}.png")
    raise RuntimeError(" | ".join(galat))


def main():
    state = json.loads(os.environ["STORAGE_STATE"])
    with sync_playwright() as p:
        browser = p.chromium.launch()
        ctx = browser.new_context(storage_state=state, viewport={"width": 1280, "height": 900})
        for i in range(1, 4):
            try:
                reboot(ctx, i)
                browser.close()
                return 0
            except Exception as e:                 # noqa: BLE001
                print(f"Percobaan {i} gagal: {e}")
                for pg in ctx.pages:
                    pg.screenshot(path=f"gagal-{i}.png")
        browser.close()
    return 1


if __name__ == "__main__":
    sys.exit(main())
