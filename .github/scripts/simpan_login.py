"""Dijalankan SEKALI di komputer Anda: buka browser, login ke Streamlit (GitHub), lalu simpan sesi ke login_streamlit.json.
Isi file itu ditempel ke GitHub Secret bernama STREAMLIT_STORAGE_STATE. Jangan di-commit."""
from playwright.sync_api import sync_playwright

with sync_playwright() as p:
    b = p.chromium.launch(headless=False)
    ctx = b.new_context()
    pg = ctx.new_page()
    pg.goto("https://share.streamlit.io/")
    input("Login sampai dashboard daftar aplikasi tampil, lalu tekan Enter di sini... ")
    ctx.storage_state(path="login_streamlit.json")
    b.close()
print("Tersimpan: login_streamlit.json (jangan di-commit!)")
