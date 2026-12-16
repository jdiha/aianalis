import streamlit as st
from google import genai
from google.genai import types
from dotenv import load_dotenv, set_key
from pypdf import PdfReader, PdfWriter
from docx import Document
from docx.shared import Pt
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
import sqlite3
from datetime import datetime
from concurrent.futures import ThreadPoolExecutor, as_completed
import tempfile
import os
import sys
import io
import re
import time
import json

# ==================== DETEKSI LINGKUNGAN (OFFLINE LOKAL VS STREAMLIT CLOUD) ====================
if getattr(sys, 'frozen', False):
    application_path = os.path.dirname(sys.executable)
else:
    application_path = os.path.dirname(os.path.abspath(__file__))

dotenv_path = os.path.join(application_path, '.env')
db_path = os.path.join(application_path, 'riwayat_hukum.db')

IS_CLOUD = False
cloud_api_key = ""
cloud_app_password = ""

try:
    if "GEMINI_API_KEY" in st.secrets:
        IS_CLOUD = True
        cloud_api_key = st.secrets["GEMINI_API_KEY"]
        cloud_app_password = st.secrets.get("APP_PASSWORD", "jdih2026")
except Exception:
    IS_CLOUD = False

if not IS_CLOUD:
    if not os.path.exists(dotenv_path):
        with open(dotenv_path, 'w') as f:
            f.write('GEMINI_API_KEY=""\nADMIN_PIN="123456"\n')
    load_dotenv(dotenv_path, override=True)

st.set_page_config(
    page_title="JDIH Kab Malang Dokumen Legal AI Analisis",
    page_icon="⚖️",
    layout="wide",
    initial_sidebar_state="expanded"
)

# ==================== CUSTOM CSS MODERN PROFESIONAL & KONTRAS TINGGI ====================
st.markdown("""
<style>
    @import url('https://fonts.googleapis.com/css2?family=Plus+Jakarta+Sans:wght@400;500;600;700;800&display=swap');

    :root {
        color-scheme: light !important;
    }

    html, body, .stApp, [class*="css"] {
        font-family: 'Plus Jakarta Sans', -apple-system, BlinkMacSystemFont, sans-serif !important;
        color: #0f172a !important;
    }

    /* Sembunyikan elemen bawaan */
    #MainMenu {visibility: hidden;}
    footer {visibility: hidden;}
    header[data-testid="stHeader"] {
        background: transparent !important;
    }

    /* Latar belakang halaman utama */
    .stApp {
        background-color: #f1f5f9 !important;
    }

    .block-container {
        padding-top: 1.4rem !important;
        padding-bottom: 2rem !important;
        max-width: 1380px;
    }

    /* Paksa teks gelap & tajam di semua elemen konten (anti Dark Mode HP) */
    .stMarkdown, .stMarkdown p, .stMarkdown li, .stMarkdown span, .stMarkdown div,
    .stText, label, .stCaption, [data-testid="stMarkdownContainer"] p,
    [data-testid="stMarkdownContainer"] li {
        color: #1e293b !important;
        line-height: 1.6;
    }

    [data-testid="stMarkdownContainer"] h1,
    [data-testid="stMarkdownContainer"] h2,
    [data-testid="stMarkdownContainer"] h3,
    [data-testid="stMarkdownContainer"] h4 {
        color: #0f172a !important;
        font-weight: 700 !important;
        margin-top: 1.15rem !important;
        margin-bottom: 0.55rem !important;
        padding-bottom: 0.35rem;
        border-bottom: 2px solid #e2e8f0;
    }

    [data-testid="stMarkdownContainer"] strong {
        color: #0f172a !important;
        font-weight: 700 !important;
    }

    [data-testid="stMarkdownContainer"] blockquote {
        background-color: #eff6ff !important;
        border-left: 4px solid #2563eb !important;
        color: #1e3a8a !important;
        padding: 0.75rem 1rem !important;
        border-radius: 0 10px 10px 0 !important;
        margin: 0.65rem 0 !important;
    }
    [data-testid="stMarkdownContainer"] blockquote p {
        color: #1e3a8a !important;
        font-weight: 500 !important;
    }

    /* Sidebar Glass-Clean */
    section[data-testid="stSidebar"] {
        background: linear-gradient(180deg, #ffffff 0%, #f8fafc 100%) !important;
        border-right: 1px solid #cbd5e1 !important;
    }
    section[data-testid="stSidebar"] .block-container {
        padding-top: 1.4rem !important;
        padding-bottom: 1.4rem !important;
    }
    section[data-testid="stSidebar"] label,
    section[data-testid="stSidebar"] p,
    section[data-testid="stSidebar"] span {
        color: #1e293b !important;
    }

    /* Sidebar Brand (Teks Putih Tajam) */
    .sidebar-brand {
        display: flex;
        align-items: center;
        gap: 12px;
        padding: 0.75rem 0.95rem;
        background: linear-gradient(135deg, #0f172a 0%, #1e293b 100%) !important;
        border-radius: 14px;
        box-shadow: 0 4px 12px rgba(15, 23, 42, 0.14);
        margin-bottom: 1.2rem;
    }
    [data-testid="stMarkdownContainer"] .sidebar-brand .brand-text-main {
        font-size: 0.94rem !important;
        font-weight: 700 !important;
        color: #ffffff !important;
        line-height: 1.2;
    }
    [data-testid="stMarkdownContainer"] .sidebar-brand .brand-text-sub {
        font-size: 0.72rem !important;
        color: #cbd5e1 !important;
        font-weight: 500;
    }

    .gemini-sparkle {
        font-size: 1.5rem;
        background: linear-gradient(135deg, #60a5fa, #c084fc, #f472b6);
        -webkit-background-clip: text;
        -webkit-text-fill-color: transparent;
        font-weight: 800;
    }
    .brand-text-main {
        font-size: 0.94rem;
        font-weight: 700;
        color: #ffffff !important;
        line-height: 1.2;
    }
    .brand-text-sub {
        font-size: 0.72rem;
        color: #cbd5e1 !important;
        font-weight: 500;
    }

    .sidebar-section-label {
        font-size: 0.72rem;
        font-weight: 700;
        text-transform: uppercase;
        letter-spacing: 0.08em;
        color: #334155 !important;
        margin: 0.85rem 0 0.45rem 0.2rem;
    }

    /* Hero Banner Eksekutif Modern (Teks Putih Tajam & Kontras Tinggi) */
    .gemini-hero {
        background: linear-gradient(125deg, #0f172a 0%, #1e1b4b 55%, #312e81 100%) !important;
        padding: 1.35rem 1.75rem;
        border-radius: 18px;
        margin-bottom: 1.25rem;
        border: 1px solid rgba(99, 102, 241, 0.35);
        box-shadow: 0 10px 25px -5px rgba(15, 23, 42, 0.18);
    }
    [data-testid="stMarkdownContainer"] .gemini-hero .gemini-badge {
        display: inline-flex;
        align-items: center;
        gap: 6px;
        background: rgba(255, 255, 255, 0.15) !important;
        color: #e0e7ff !important;
        font-size: 0.73rem !important;
        font-weight: 600 !important;
        padding: 0.25rem 0.8rem;
        border-radius: 999px;
        border: 1px solid rgba(224, 231, 255, 0.35);
        margin-bottom: 0.55rem;
        width: fit-content;
    }
    [data-testid="stMarkdownContainer"] .gemini-hero .gemini-hero-title {
        font-size: 1.55rem !important;
        font-weight: 800 !important;
        margin: 0 0 0.35rem 0 !important;
        padding: 0 !important;
        color: #ffffff !important;
        letter-spacing: -0.02em;
        line-height: 1.25 !important;
    }
    [data-testid="stMarkdownContainer"] .gemini-hero .gemini-hero-subtitle {
        font-size: 0.88rem !important;
        color: #e2e8f0 !important;
        margin: 0 !important;
        line-height: 1.45 !important;
    }
    .gemini-badge {
        display: inline-flex;
        align-items: center;
        gap: 6px;
        background: rgba(255, 255, 255, 0.14);
        color: #e0e7ff !important;
        font-size: 0.73rem;
        font-weight: 600;
        padding: 0.25rem 0.8rem;
        border-radius: 999px;
        border: 1px solid rgba(224, 231, 255, 0.3);
        margin-bottom: 0.5rem;
        width: fit-content;
    }
    .gemini-hero-title {
        font-size: 1.55rem !important;
        font-weight: 800 !important;
        margin: 0 0 0.3rem 0 !important;
        padding: 0 !important;
        color: #ffffff !important;
        letter-spacing: -0.02em;
        line-height: 1.25 !important;
    }
    .gemini-hero-subtitle {
        font-size: 0.86rem;
        color: #e2e8f0 !important;
        margin: 0;
        line-height: 1.45;
    }

    /* Card Container Modern */
    div[data-testid="stVerticalBlockBorderWrapper"] {
        background-color: #ffffff !important;
        border-radius: 16px !important;
        border: 1px solid #cbd5e1 !important;
        box-shadow: 0 4px 16px rgba(15, 23, 42, 0.05) !important;
    }

    /* Step Card Header Pill */
    .step-header {
        display: flex;
        align-items: center;
        justify-content: space-between;
        margin-bottom: 0.75rem;
        padding-bottom: 0.6rem;
        border-bottom: 1px solid #e2e8f0;
    }
    .step-title-group {
        display: flex;
        align-items: center;
        gap: 10px;
    }
    .step-number {
        display: inline-flex;
        align-items: center;
        justify-content: center;
        width: 28px;
        height: 28px;
        border-radius: 8px;
        background: linear-gradient(135deg, #2563eb 0%, #4f46e5 100%);
        color: #ffffff !important;
        font-size: 0.82rem;
        font-weight: 700;
        box-shadow: 0 2px 6px rgba(37, 99, 235, 0.25);
    }
    .step-title-text {
        font-size: 1.02rem;
        font-weight: 700;
        color: #0f172a !important;
        margin: 0;
    }
    .step-tag {
        font-size: 0.7rem;
        font-weight: 700;
        color: #1d4ed8 !important;
        background: #dbeafe !important;
        padding: 0.2rem 0.65rem;
        border-radius: 999px;
        border: 1px solid #bfdbfe;
    }

    /* Info Pill File Terpilih */
    .file-info-banner {
        display: flex;
        align-items: center;
        justify-content: space-between;
        background: #f8fafc !important;
        border: 1px solid #cbd5e1;
        border-left: 4px solid #2563eb;
        padding: 0.55rem 0.85rem;
        border-radius: 10px;
        margin-top: 0.5rem;
        font-size: 0.82rem;
        color: #0f172a !important;
    }
    .file-info-banner span, .file-info-banner strong {
        color: #0f172a !important;
    }

    /* Status Chip Hasil */
    .result-status-bar {
        display: flex;
        flex-wrap: wrap;
        align-items: center;
        justify-content: space-between;
        gap: 8px;
        background: #eff6ff !important;
        border: 1px solid #bfdbfe;
        padding: 0.6rem 0.95rem;
        border-radius: 12px;
        margin-bottom: 0.9rem;
        font-size: 0.82rem;
        color: #1e3a8a !important;
    }
    .result-status-bar span, .result-status-bar strong {
        color: #1e3a8a !important;
    }
    .result-status-bar code {
        background: #ffffff !important;
        color: #1d4ed8 !important;
        padding: 0.12rem 0.45rem;
        border-radius: 6px;
        border: 1px solid #bfdbfe;
        font-weight: 600;
    }

    /* Tombol Utama & Sekunder */
    div.stButton > button[kind="primary"],
    div.stDownloadButton > button[kind="primary"] {
        background: linear-gradient(135deg, #2563eb 0%, #4f46e5 100%) !important;
        color: #ffffff !important;
        border: none !important;
        border-radius: 11px !important;
        font-weight: 600 !important;
        padding: 0.58rem 1.15rem !important;
        box-shadow: 0 4px 12px rgba(37, 99, 235, 0.25);
    }
    div.stButton > button[kind="primary"] p,
    div.stDownloadButton > button[kind="primary"] p {
        color: #ffffff !important;
    }

    div.stButton > button[kind="secondary"],
    div.stDownloadButton > button[kind="secondary"] {
        border-radius: 11px !important;
        border: 1px solid #94a3b8 !important;
        background-color: #ffffff !important;
        color: #0f172a !important;
        font-weight: 600 !important;
    }
    div.stButton > button[kind="secondary"] p,
    div.stDownloadButton > button[kind="secondary"] p {
        color: #0f172a !important;
    }

    /* Navigasi Tab Utama Modern */
    div[data-baseweb="tab-list"] {
        background-color: #ffffff !important;
        padding: 0.35rem;
        border-radius: 14px;
        border: 1px solid #cbd5e1;
        box-shadow: 0 2px 6px rgba(15, 23, 42, 0.04);
        gap: 4px;
        margin-bottom: 0.75rem;
    }
    button[data-baseweb="tab"] {
        font-weight: 600 !important;
        font-size: 0.85rem !important;
        border-radius: 10px !important;
        padding: 0.5rem 0.95rem !important;
        color: #334155 !important;
    }
    button[data-baseweb="tab"] p {
        color: #334155 !important;
    }
    button[data-baseweb="tab"][aria-selected="true"] {
        background: #dbeafe !important;
        color: #1e3a8a !important;
        font-weight: 700 !important;
    }
    button[data-baseweb="tab"][aria-selected="true"] p {
        color: #1e3a8a !important;
    }

    /* Tabel Markdown Eksekutif Kontras Tinggi */
    [data-testid="stMarkdownContainer"] table {
        width: 100% !important;
        border-collapse: collapse !important;
        margin: 0.75rem 0 1.1rem 0 !important;
        font-size: 0.88rem !important;
        background-color: #ffffff !important;
        border-radius: 10px;
        overflow: hidden;
    }
    [data-testid="stMarkdownContainer"] thead tr th {
        background-color: #0f172a !important;
        color: #ffffff !important;
        font-weight: 700 !important;
        text-align: left !important;
        padding: 0.65rem 0.85rem !important;
        border: 1px solid #1e293b !important;
    }
    [data-testid="stMarkdownContainer"] tbody tr:nth-child(even) {
        background-color: #f8fafc !important;
    }
    [data-testid="stMarkdownContainer"] tbody tr:nth-child(odd) {
        background-color: #ffffff !important;
    }
    [data-testid="stMarkdownContainer"] tbody td {
        color: #0f172a !important;
        border: 1px solid #cbd5e1 !important;
        padding: 0.6rem 0.85rem !important;
        vertical-align: top !important;
    }

    /* Input, Selectbox & File Uploader agar selalu terang & jelas */
    input, textarea, [data-baseweb="select"] > div {
        background-color: #ffffff !important;
        color: #0f172a !important;
    }
    [data-testid="stFileUploader"] section {
        background-color: #f8fafc !important;
        border: 1.5px dashed #94a3b8 !important;
        color: #0f172a !important;
    }
    [data-testid="stFileUploader"] section span,
    [data-testid="stFileUploader"] section small {
        color: #334155 !important;
    }

    .custom-footer {
        margin-top: 2.5rem;
        padding: 1.15rem 1rem;
        border-top: 1px solid #cbd5e1;
        text-align: center;
        color: #475569 !important;
        font-size: 0.83rem;
        font-weight: 500;
    }
    .custom-footer span {
        color: #1d4ed8 !important;
        font-weight: 700;
    }
</style>
""", unsafe_allow_html=True)

# ==================== SESSION STATE ====================
default_states = {
    "cloud_authenticated": False,
    "pin_terbuka": False,
    "hasil_analisis": None,
    "data_excel_json": None,
    "meta_jdih_kab": None,
    "nama_file_terakhir": "",
    "model_digunakan": "",
    "durasi_proses": 0.0,
    "pdf_bytes_aktif": None,
    "chat_history": [],
    "batch_results": [],
    "diff_markdown": None,
    "diff_excel_rows": []
}
for k, v in default_states.items():
    if k not in st.session_state:
        st.session_state[k] = v

# ==================== GERBANG LOGIN KHUSUS MODE ONLINE (STREAMLIT CLOUD) ====================
if IS_CLOUD and not st.session_state.cloud_authenticated:
    st.markdown("""
    <div class="gemini-hero" style="max-width: 560px; margin: 2.2rem auto 1.25rem auto; text-align: center;">
        <div class="gemini-badge" style="margin: 0 auto 0.55rem auto;">✦ Dokumentasi Hukum JDIH Kab. Malang</div>
        <div class="gemini-hero-title">JDIH Kab Malang Dokumen Legal AI Analisis</div>
        <p class="gemini-hero-subtitle">Portal Akses Web • Silakan masukkan kode akses internal untuk melanjutkan.</p>
    </div>
    """, unsafe_allow_html=True)

    col_sp1, col_login, col_sp2 = st.columns([1, 1.15, 1])
    with col_login:
        with st.container(border=True):
            st.subheader("🔐 Verifikasi Akses Staf")
            pass_input = st.text_input("Kata Sandi / PIN Akses:", type="password", placeholder="Masukkan sandi akses...")
            if st.button("Masuk ke Aplikasi", type="primary", use_container_width=True):
                if pass_input == cloud_app_password:
                    st.session_state.cloud_authenticated = True
                    st.rerun()
                else:
                    st.error("Kata sandi akses salah.")

    st.markdown("""
    <div class="custom-footer">
        © 2026 <span>FxYura Dokumen Legal AI Analisis</span> • Sistem Dokumentasi & Analisis Produk Hukum Cerdas
    </div>
    """, unsafe_allow_html=True)
    st.stop()

# ==================== AMBIL KONFIGURASI TOKEN AKTIF ====================
if IS_CLOUD:
    saved_api_key = cloud_api_key
    saved_pin = cloud_app_password
else:
    saved_api_key = os.getenv("GEMINI_API_KEY", "")
    saved_pin = os.getenv("ADMIN_PIN", "123456")

# ==================== DATABASE LOKAL (SQLITE) ====================
def init_db():
    conn = sqlite3.connect(db_path)
    c = conn.cursor()
    c.execute('''
        CREATE TABLE IF NOT EXISTS riwayat (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            waktu TEXT,
            nama_file TEXT,
            jenis_peraturan TEXT,
            nomor_tahun TEXT,
            tentang_judul TEXT,
            markdown_hasil TEXT,
            json_excel TEXT
        )
    ''')
    conn.commit()
    conn.close()

def simpan_ke_riwayat(nama_file, markdown_hasil, excel_dict):
    conn = sqlite3.connect(db_path)
    c = conn.cursor()
    waktu_str = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    d = excel_dict or {}
    c.execute('''
        INSERT INTO riwayat (waktu, nama_file, jenis_peraturan, nomor_tahun, tentang_judul, markdown_hasil, json_excel)
        VALUES (?, ?, ?, ?, ?, ?, ?)
    ''', (
        waktu_str,
        nama_file,
        d.get("jenis_peraturan", "Dokumen Umum"),
        d.get("nomor_tahun", "-"),
        d.get("tentang_judul", nama_file),
        markdown_hasil,
        json.dumps(excel_dict) if excel_dict else ""
    ))
    conn.commit()
    conn.close()

def ambil_semua_riwayat(kata_kunci=""):
    conn = sqlite3.connect(db_path)
    c = conn.cursor()
    if kata_kunci.strip():
        like_q = f"%{kata_kunci.strip()}%"
        c.execute('''
            SELECT id, waktu, nama_file, jenis_peraturan, nomor_tahun, tentang_judul, markdown_hasil, json_excel
            FROM riwayat
            WHERE nama_file LIKE ? OR jenis_peraturan LIKE ? OR nomor_tahun LIKE ? OR tentang_judul LIKE ?
            ORDER BY id DESC
        ''', (like_q, like_q, like_q, like_q))
    else:
        c.execute('''
            SELECT id, waktu, nama_file, jenis_peraturan, nomor_tahun, tentang_judul, markdown_hasil, json_excel
            FROM riwayat
            ORDER BY id DESC
        ''')
    rows = c.fetchall()
    conn.close()
    return rows

def hapus_riwayat_by_id(row_id):
    conn = sqlite3.connect(db_path)
    c = conn.cursor()
    c.execute("DELETE FROM riwayat WHERE id = ?", (row_id,))
    conn.commit()
    conn.close()

init_db()

# ==================== MODAL KONFIGURASI SISTEM (MODE OFFLINE) ====================
@st.dialog("🔐 Konfigurasi Sistem")
def modal_pengaturan_sistem():
    if not st.session_state.pin_terbuka:
        st.write("Masukkan **PIN Administrator** untuk mengakses konfigurasi sistem.")
        input_pin = st.text_input("PIN Akses:", type="password", placeholder="••••••")
        if st.button("Buka Akses", type="primary", use_container_width=True):
            if input_pin == saved_pin:
                st.session_state.pin_terbuka = True
                st.rerun()
            else:
                st.error("PIN salah. Akses ditolak.")
    else:
        if saved_api_key:
            st.success("🔓 Akses dibuka. Konfigurasi layanan aktif & tersimpan aman.")
        else:
            st.warning("🔓 Akses dibuka. Token layanan belum dikonfigurasi.")

        new_token = st.text_input(
            "Token Layanan Sistem:",
            value="",
            type="password",
            placeholder="Masukkan token baru (kosongkan jika tidak ingin mengubah)..."
        )
        new_pin = st.text_input(
            "Ubah PIN Administrator (Opsional):",
            value="",
            type="password",
            placeholder="Isi PIN baru (kosongkan jika tetap menggunakan PIN lama)..."
        )

        col_s1, col_s2 = st.columns(2)
        with col_s1:
            if st.button("💾 Simpan & Kunci", type="primary", use_container_width=True):
                if new_token.strip():
                    set_key(dotenv_path, "GEMINI_API_KEY", new_token.strip())
                if new_pin.strip():
                    set_key(dotenv_path, "ADMIN_PIN", new_pin.strip())
                st.session_state.pin_terbuka = False
                st.toast("Konfigurasi diperbarui & dikunci kembali!", icon="🔒")
                st.rerun()
        with col_s2:
            if st.button("🔒 Kunci Sekarang", use_container_width=True):
                st.session_state.pin_terbuka = False
                st.rerun()

# ==================== ENGINE HELPER SUPERCEPAT ====================
def potong_pdf(file_bytes, hal_awal, hal_akhir):
    reader = PdfReader(io.BytesIO(file_bytes))
    writer = PdfWriter()
    for i in range(hal_awal - 1, hal_akhir):
        writer.add_page(reader.pages[i])
    output_stream = io.BytesIO()
    writer.write(output_stream)
    return output_stream.getvalue()

def panggil_gemini_supercepat(client, contents_list):
    daftar_model = [
        "gemini-3.5-flash-lite",
        "gemini-3.5-flash",
        "gemini-3-flash-preview"
    ]
    error_terakhir = None

    fast_config = types.GenerateContentConfig(
        temperature=0.1,
        thinking_config=types.ThinkingConfig(thinking_budget=0)
    )

    for nama_model in daftar_model:
        try:
            resp = client.models.generate_content(
                model=nama_model,
                contents=contents_list,
                config=fast_config
            )
            return resp.text, nama_model
        except Exception as e:
            error_terakhir = e

        try:
            resp = client.models.generate_content(
                model=nama_model,
                contents=contents_list,
                config=types.GenerateContentConfig(temperature=0.1)
            )
            return resp.text, nama_model
        except Exception as e:
            error_terakhir = e
            err_str = str(e)
            if "429" in err_str or "503" in err_str or "UNAVAILABLE" in err_str:
                time.sleep(0.8)
            continue

    raise error_terakhir

def kirim_pdf_ke_ai(api_key, list_pdf_bytes, prompt_text):
    client = genai.Client(api_key=api_key)
    total_size = sum(len(b) for b in list_pdf_bytes)

    if total_size < 20 * 1024 * 1024:
        parts = [
            types.Part.from_bytes(data=b, mime_type="application/pdf")
            for b in list_pdf_bytes
        ]
        parts.append(prompt_text)
        return panggil_gemini_supercepat(client, parts)
    else:
        tmp_paths = []
        uploaded_files = []
        try:
            for b in list_pdf_bytes:
                with tempfile.NamedTemporaryFile(delete=False, suffix=".pdf") as tf:
                    tf.write(b)
                    tmp_paths.append(tf.name)
                uploaded_files.append(client.files.upload(file=tmp_paths[-1]))
            contents = uploaded_files + [prompt_text]
            return panggil_gemini_supercepat(client, contents)
        finally:
            for p in tmp_paths:
                if os.path.exists(p):
                    os.remove(p)
            for gf in uploaded_files:
                try:
                    client.files.delete(name=gf.name)
                except Exception:
                    pass

def pisahkan_markdown_dan_json(raw_text, tag_name="json_excel"):
    pattern = rf"```{tag_name}\s*([\{{\[].*?[\}}\]])\s*```"
    match = re.search(pattern, raw_text, re.DOTALL)
    parsed_data = None
    clean_markdown = raw_text

    if match:
        json_str = match.group(1)
        clean_markdown = re.sub(pattern, "", raw_text, flags=re.DOTALL).strip()
        try:
            parsed_data = json.loads(json_str)
        except Exception:
            parsed_data = None

    return clean_markdown, parsed_data

def mapping_ke_template_jdih(excel_dict):
    if not excel_dict:
        return None

    jenis = str(excel_dict.get("badge") or excel_dict.get("jenis_peraturan") or "").strip()
    if "Kabupaten Malang" in jenis:
        jenis_bersih = jenis.replace(" Kabupaten Malang", "").strip()
    else:
        jenis_bersih = jenis

    short_form = str(excel_dict.get("short_form") or "").strip()
    if not short_form:
        jl = jenis_bersih.lower()
        if "peraturan bupati" in jl:
            short_form = "PERBUP"
        elif "peraturan daerah" in jl:
            short_form = "PERDA"
        elif "keputusan bupati" in jl:
            short_form = "KEPBUP"
        elif "instruksi bupati" in jl:
            short_form = "INSBUP"
        elif "surat edaran" in jl:
            short_form = "SE"
        else:
            short_form = jenis_bersih.upper()[:12] if jenis_bersih else ""

    reg_num = str(excel_dict.get("regulation_number") or "").strip()
    reg_year = str(excel_dict.get("regulation_year") or "").strip()
    nomor_tahun = str(excel_dict.get("nomor_tahun") or "").strip()

    if (not reg_num or not reg_year) and nomor_tahun:
        m = re.search(r'(?:Nomor|No\.?)\s*([A-Za-z0-9./-]+)\s*Tahun\s*(\d{4})', nomor_tahun, re.IGNORECASE)
        if m:
            if not reg_num:
                reg_num = m.group(1)
            if not reg_year:
                reg_year = m.group(2)

    title_val = str(excel_dict.get("title") or "").strip()
    if not title_val and jenis_bersih and reg_num and reg_year:
        title_val = f"{jenis_bersih} Nomor {reg_num} Tahun {reg_year}"
    elif not title_val and jenis_bersih and nomor_tahun:
        title_val = f"{jenis_bersih} {nomor_tahun}"

    subtitle_val = str(excel_dict.get("subtitle") or excel_dict.get("tentang_judul") or "").strip()
    if subtitle_val and subtitle_val != "-" and not subtitle_val.lower().startswith("tentang "):
        subtitle_val = f"tentang {subtitle_val}"

    place_val = str(excel_dict.get("place_enacted") or "").strip()
    if not place_val:
        ditetapkan_raw = str(excel_dict.get("ditetapkan_di_tanggal") or "")
        if "," in ditetapkan_raw:
            place_val = ditetapkan_raw.split(",")[0].strip()

    date_enacted = str(excel_dict.get("date_enacted") or "").strip()
    date_promulgated = str(excel_dict.get("date_promulgated") or "").strip()
    date_effective = str(excel_dict.get("date_effective") or date_promulgated).strip()

    source_val = str(excel_dict.get("source") or excel_dict.get("nomor_lembaran_berita_daerah") or "").strip()
    signatory_val = str(excel_dict.get("signatory") or "").strip()
    keywords_val = str(excel_dict.get("keywords_text") or "").strip()
    abstract_val = str(excel_dict.get("abstract") or excel_dict.get("abstrak_kombinasi") or "").strip()
    status_val = str(excel_dict.get("status") or excel_dict.get("status_utama") or "Berlaku").strip()

    return {
        "badge": jenis_bersih if jenis_bersih != "-" else "",
        "short_form": short_form if short_form != "-" else "",
        "category": str(excel_dict.get("category") or jenis_bersih).strip() if jenis_bersih != "-" else "",
        "regulation_number": reg_num if reg_num != "-" else "",
        "regulation_year": reg_year if reg_year != "-" else "",
        "title": title_val if title_val != "-" else "",
        "subtitle": subtitle_val if subtitle_val != "-" else "",
        "place_enacted": place_val if place_val != "-" else "",
        "date_enacted": date_enacted if date_enacted != "-" else "",
        "date_promulgated": date_promulgated if date_promulgated != "-" else "",
        "date_effective": date_effective if date_effective != "-" else "",
        "source": source_val if source_val != "-" else "",
        "signatory": signatory_val if signatory_val != "-" else "",
        "keywords_text": keywords_val if keywords_val != "-" else "",
        "abstract": abstract_val if abstract_val != "-" else "",
        "status": status_val if status_val != "-" else "Berlaku"
    }

# ==================== FUNGSI EXPORT EXCEL TEMPLATE META JDIH KAB. MALANG ====================
def buat_file_excel_template_jdih(list_meta_jdih, sertakan_baris_panduan=True):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Sheet1"

    headers = [
        "badge", "short_form", "category", "regulation_number", "regulation_year",
        "title", "subtitle", "place_enacted", "date_enacted", "date_promulgated",
        "date_effective", "source", "signatory", "keywords_text", "abstract", "status"
    ]

    panduan_row2 = [
        "Jenis / bentuk peraturan (wajib)",
        "Bentuk singkat, contoh: PERBUP",
        "Kategori",
        "Nomor peraturan",
        "Tahun peraturan",
        "Judul lengkap (wajib)",
        "Subtitle / tentang ...",
        "Tempat penetapan",
        "Tanggal penetapan YYYY-MM-DD",
        "Tanggal pengundangan YYYY-MM-DD",
        "Tanggal berlaku YYYY-MM-DD",
        "Sumber (LD / TLD / BN)",
        "Penandatangan",
        "Kata kunci (pisahkan koma)",
        "Abstrak JDIHN",
        "Status hukum (wajib)"
    ]

    header_fill = PatternFill(start_color="0F172A", end_color="0F172A", fill_type="solid")
    guide_fill = PatternFill(start_color="E2E8F0", end_color="E2E8F0", fill_type="solid")
    header_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    guide_font = Font(name="Calibri", size=10, italic=True, color="334155")
    body_font = Font(name="Calibri", size=11, color="0F172A")

    thin_side = Side(border_style="thin", color="CBD5E1")
    cell_border = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)

    ws.row_dimensions[1].height = 26
    for col_idx, h in enumerate(headers, start=1):
        c = ws.cell(row=1, column=col_idx, value=h)
        c.fill = header_fill
        c.font = header_font
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = cell_border

    start_data_row = 2
    if sertakan_baris_panduan:
        ws.row_dimensions[2].height = 28
        for col_idx, g in enumerate(panduan_row2, start=1):
            c = ws.cell(row=2, column=col_idx, value=g)
            c.fill = guide_fill
            c.font = guide_font
            c.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
            c.border = cell_border
        start_data_row = 3

    lebar_kolom = {
        1: 22, 2: 14, 3: 22, 4: 18, 5: 16, 6: 36, 7: 48, 8: 18,
        9: 18, 10: 18, 11: 18, 12: 40, 13: 24, 14: 34, 15: 55, 16: 16
    }
    for col_idx, w in lebar_kolom.items():
        ws.column_dimensions[openpyxl.utils.get_column_letter(col_idx)].width = w

    for idx, meta in enumerate(list_meta_jdih):
        r_num = start_data_row + idx
        yr_raw = str(meta.get("regulation_year", "")).strip()
        yr_val = int(yr_raw) if yr_raw.isdigit() else yr_raw

        row_vals = [
            meta.get("badge", ""),
            meta.get("short_form", ""),
            meta.get("category", ""),
            str(meta.get("regulation_number", "")),
            yr_val,
            meta.get("title", ""),
            meta.get("subtitle", ""),
            meta.get("place_enacted", ""),
            meta.get("date_enacted", ""),
            meta.get("date_promulgated", ""),
            meta.get("date_effective", ""),
            meta.get("source", ""),
            meta.get("signatory", ""),
            meta.get("keywords_text", ""),
            meta.get("abstract", ""),
            meta.get("status", "Berlaku")
        ]

        max_lines = 1
        for col_idx, val in enumerate(row_vals, start=1):
            c = ws.cell(row=r_num, column=col_idx, value=val)
            c.font = body_font
            c.alignment = Alignment(horizontal="left", vertical="top", wrap_text=True)
            c.border = cell_border
            text_str = str(val)
            col_w = lebar_kolom[col_idx]
            wrapped = max(1, (len(text_str) // max(1, col_w - 3)) + 1)
            if wrapped > max_lines:
                max_lines = wrapped

        ws.row_dimensions[r_num].height = max(36, min(350, max_lines * 16 + 10))

    ws.freeze_panes = f"A{start_data_row}"
    bio = io.BytesIO()
    wb.save(bio)
    return bio.getvalue()

# ==================== FUNGSI EXPORT EXCEL & WORD UMUM ====================
def buat_file_excel_multi(list_data_dict):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Metadata Produk Hukum"

    headers = [
        "No",
        "Jenis Peraturan",
        "Nomor & Tahun",
        "Tentang / Judul",
        "Abstrak Kombinasi",
        "Silsilah Perubahan (Induk - Terakhir)",
        "Peraturan yang Dicabut",
        "Status Utama",
        "Label Relasi",
        "Peraturan Terkait",
        "Ditetapkan di & Tanggal",
        "Diundangkan di & Tanggal",
        "Nomor Lembaran / Berita Daerah",
        "Nomor Register"
    ]

    header_fill = PatternFill(start_color="0F172A", end_color="0F172A", fill_type="solid")
    even_fill = PatternFill(start_color="F8FAFC", end_color="F8FAFC", fill_type="solid")
    odd_fill = PatternFill(start_color="FFFFFF", end_color="FFFFFF", fill_type="solid")
    header_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    body_font = Font(name="Calibri", size=11, color="0F172A")

    thin_side = Side(border_style="thin", color="CBD5E1")
    cell_border = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)

    header_alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    body_alignment = Alignment(horizontal="left", vertical="top", wrap_text=True)
    center_top = Alignment(horizontal="center", vertical="top")

    ws.row_dimensions[1].height = 32
    for col_idx, header_text in enumerate(headers, start=1):
        cell = ws.cell(row=1, column=col_idx, value=header_text)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = header_alignment
        cell.border = cell_border

    lebar_kolom = {
        1: 6, 2: 24, 3: 20, 4: 42, 5: 55, 6: 52, 7: 45,
        8: 22, 9: 22, 10: 40, 11: 26, 12: 26, 13: 32, 14: 34
    }

    for col_idx, width in lebar_kolom.items():
        ws.column_dimensions[openpyxl.utils.get_column_letter(col_idx)].width = width

    for idx, data_dict in enumerate(list_data_dict, start=1):
        row_num = idx + 1
        row_fill = even_fill if idx % 2 == 1 else odd_fill
        row_values = [
            idx,
            data_dict.get("jenis_peraturan", "-"),
            data_dict.get("nomor_tahun", "-"),
            data_dict.get("tentang_judul", "-"),
            data_dict.get("abstrak_kombinasi", "-"),
            data_dict.get("silsilah_perubahan", "-"),
            data_dict.get("peraturan_dicabut", "-"),
            data_dict.get("status_utama", "-"),
            data_dict.get("label_relasi", "-"),
            data_dict.get("peraturan_terkait", "-"),
            data_dict.get("ditetapkan_di_tanggal", "-"),
            data_dict.get("diundangkan_di_tanggal", "-"),
            data_dict.get("nomor_lembaran_berita_daerah", "-"),
            data_dict.get("nomor_register", "-")
        ]

        max_lines = 1
        for col_idx, val in enumerate(row_values, start=1):
            cell = ws.cell(row=row_num, column=col_idx, value=str(val) if val else "-")
            cell.font = body_font
            cell.alignment = center_top if col_idx == 1 else body_alignment
            cell.border = cell_border
            cell.fill = row_fill

            text_str = str(val)
            col_w = lebar_kolom[col_idx]
            paragraphs = text_str.split('\n')
            wrapped = sum(max(1, (len(p) // max(1, col_w - 3)) + 1) for p in paragraphs)
            if wrapped > max_lines:
                max_lines = wrapped

        ws.row_dimensions[row_num].height = max(42, min(420, max_lines * 16 + 12))

    ws.freeze_panes = "A2"
    bio = io.BytesIO()
    wb.save(bio)
    return bio.getvalue()

def buat_file_excel_diff(diff_rows):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Sandingkan Pasal"

    headers = ["No", "Pasal / Bagian", "Bunyi Ketentuan Lama", "Bunyi Ketentuan Baru", "Keterangan Perubahan"]
    header_fill = PatternFill(start_color="0F172A", end_color="0F172A", fill_type="solid")
    header_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    body_font = Font(name="Calibri", size=11, color="0F172A")
    thin_side = Side(border_style="thin", color="CBD5E1")
    cell_border = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)

    ws.row_dimensions[1].height = 30
    for col_idx, h in enumerate(headers, start=1):
        c = ws.cell(row=1, column=col_idx, value=h)
        c.fill = header_fill
        c.font = header_font
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = cell_border

    lebar = {1: 6, 2: 24, 3: 50, 4: 50, 5: 40}
    for col_idx, w in lebar.items():
        ws.column_dimensions[openpyxl.utils.get_column_letter(col_idx)].width = w

    for idx, item in enumerate(diff_rows, start=1):
        r_num = idx + 1
        vals = [
            idx,
            item.get("pasal", "-"),
            item.get("ketentuan_lama", "-"),
            item.get("ketentuan_baru", "-"),
            item.get("keterangan_perubahan", "-")
        ]
        max_lines = 1
        for col_idx, val in enumerate(vals, start=1):
            c = ws.cell(row=r_num, column=col_idx, value=str(val))
            c.font = body_font
            c.alignment = Alignment(horizontal="center" if col_idx == 1 else "left", vertical="top", wrap_text=True)
            c.border = cell_border
            paragraphs = str(val).split('\n')
            wrapped = sum(max(1, (len(p) // max(1, lebar[col_idx] - 3)) + 1) for p in paragraphs)
            if wrapped > max_lines:
                max_lines = wrapped
        ws.row_dimensions[r_num].height = max(40, min(420, max_lines * 16 + 12))

    ws.freeze_panes = "A2"
    bio = io.BytesIO()
    wb.save(bio)
    return bio.getvalue()

def buat_file_docx(markdown_text):
    doc = Document()
    style = doc.styles['Normal']
    style.font.name = 'Calibri'
    style.font.size = Pt(11)

    lines = markdown_text.split('\n')
    table_buffer = []

    def flush_table(buffer):
        if not buffer:
            return
        clean_rows = [row for row in buffer if not re.match(r'^\|[\s\-:\|]+\|$', row.strip())]
        if not clean_rows:
            return
        parsed_rows = [[c.strip().replace('**', '') for c in r.strip().strip('|').split('|')] for r in clean_rows]
        if parsed_rows:
            num_cols = max(len(r) for r in parsed_rows)
            table = doc.add_table(rows=len(parsed_rows), cols=num_cols)
            table.style = 'Table Grid'
            for r_idx, row_data in enumerate(parsed_rows):
                for c_idx, val in enumerate(row_data):
                    if c_idx < num_cols:
                        cell = table.cell(r_idx, c_idx)
                        cell.text = val
                        if r_idx == 0:
                            for p in cell.paragraphs:
                                for run in p.runs:
                                    run.bold = True
            doc.add_paragraph("")

    for line in lines:
        stripped = line.strip()
        if stripped.startswith('|') and stripped.endswith('|'):
            table_buffer.append(stripped)
            continue
        else:
            if table_buffer:
                flush_table(table_buffer)
                table_buffer = []

        if not stripped or stripped == '---':
            continue
        elif stripped.startswith('### '):
            doc.add_heading(stripped.replace('### ', '').replace('**', ''), level=2)
        elif stripped.startswith('## '):
            doc.add_heading(stripped.replace('## ', '').replace('**', ''), level=1)
        elif stripped.startswith('> '):
            p = doc.add_paragraph(stripped.replace('> ', '').replace('**', ''))
            p.paragraph_format.left_indent = Pt(20)
        elif stripped.startswith('* ') or stripped.startswith('- '):
            doc.add_paragraph(stripped[2:].replace('**', ''), style='List Bullet')
        elif re.match(r'^\d+\.\s', stripped):
            doc.add_paragraph(re.sub(r'^\d+\.\s', '', stripped).replace('**', ''), style='List Number')
        else:
            doc.add_paragraph(stripped.replace('**', ''))

    if table_buffer:
        flush_table(table_buffer)

    bio = io.BytesIO()
    doc.save(bio)
    return bio.getvalue()

# ==================== PROMPT BUILDER PRODUK HUKUM ====================
def build_prompt_produk_hukum(submode, sumber_menimbang="Kombinasi (Huruf a + b + dst.)"):
    if sumber_menimbang == "Hanya Huruf a":
        instruksi_menimbang = "Susun 1 paragraf abstrak singkat, padat, dan formal HANYA berdasarkan substansi **huruf a** pada bagian Menimbang (hilangkan kata 'bahwa' di awal dan ubah menjadi kalimat baku)."
    elif sumber_menimbang == "Hanya Huruf b":
        instruksi_menimbang = "Susun 1 paragraf abstrak singkat, padat, dan formal HANYA berdasarkan substansi **huruf b** pada bagian Menimbang (hilangkan kata 'bahwa' di awal dan ubah menjadi kalimat baku)."
    elif sumber_menimbang == "Tampilkan Semua (a, b & Kombinasi)":
        instruksi_menimbang = """Sajikan 3 variasi abstraksi dari bagian Menimbang secara terpisah dan rapi:
        1. **Abstraksi dari Huruf a:** (Inti alasan substantif dari huruf a)
        2. **Abstraksi dari Huruf b:** (Inti tujuan penetapan dari huruf b)
        3. **Abstraksi Kombinasi (Huruf a + b):** (Penggabungan utuh alasan substantif dan tujuan penetapan menjadi satu paragraf yang mengalir lancar)"""
    else:
        instruksi_menimbang = "Susun 1 paragraf abstrak yang koheren, padat, dan formal dengan **mengombinasikan seluruh poin (huruf a, huruf b, dst.)** pada bagian Menimbang menjadi kalimat naratif yang mengalir tanpa kata 'bahwa'."

    panduan_silsilah = """
    Lacak secara teliti silsilah riwayat perubahan peraturan ini dari bagian **Judul**, **Menimbang**, **Mengingat**, hingga **Pasal I** (perhatikan frasa *"sebagaimana telah diubah dengan..."* atau *"sebagaimana telah beberapa kali diubah terakhir dengan..."*):
    - Susun secara kronologis dari **Peraturan Induk (Asli)**, **Perubahan Pertama**, **Perubahan Kedua**, **Perubahan Ketiga**, hingga **Perubahan Keempat / Dokumen saat ini**, lengkap dengan Nomor & Tahun, Judul, dan Nomor Berita/Lembaran Daerah.
    - Jika merupakan Peraturan Induk baru tanpa riwayat perubahan sebelumnya, nyatakan secara jelas bahwa dokumen ini adalah Peraturan Induk.
    """

    panduan_status = """
    Klasifikasi Status Keberlakuan Utama:
    - **Berlaku** (masih mengikat dan diterapkan)
    - **Tidak Berlaku** (dicabut seluruhnya, masa berlaku habis, atau dibatalkan)
    - **Tidak Memiliki Daya Guna / Selesai Dilaksanakan** (bersifat *einmalig* / sekali selesai)

    Klasifikasi Label Relasi:
    - **Mencabut**, **Mencabut Sebagian**, **Dicabut**, **Dicabut Sebagian**, **Mengubah**, **Diubah**, atau **Menetapkan Baru**.
    """

    instruksi_json_excel = """
    ---
    PENTING: Di bagian PALING AKHIR responsmu, wajib sertakan satu blok data terstruktur dengan tag persis ```json_excel berisi seluruh key berikut (isi "-" jika bagian tersebut tidak tercantum di halaman PDF yang diproses):
    ```json_excel
    {
      "jenis_peraturan": "Isi jenis peraturan, misal: Peraturan Bupati Malang",
      "nomor_tahun": "Isi nomor dan tahun, misal: Nomor 19 Tahun 2026",
      "tentang_judul": "Isi judul lengkap setelah kata TENTANG",
      "abstrak_kombinasi": "Susun 1 paragraf abstrak kombinasi yang menggabungkan seluruh poin Menimbang (huruf a + b + dst.) tanpa kata 'bahwa'",
      "silsilah_perubahan": "Tuliskan urutan kronologis mulai dari Peraturan Induk, Perubahan Pertama, Perubahan Kedua, dst. hingga dokumen ini",
      "peraturan_dicabut": "Daftarkan peraturan yang dicabut beserta nomor Berita/Lembaran Daerahnya secara rapi (atau 'Tidak ada')",
      "status_utama": "Pilih salah satu: Berlaku / Tidak Berlaku / Tidak Memiliki Daya Guna / Selesai Dilaksanakan",
      "label_relasi": "Pilih label relasi: Mencabut / Mencabut Sebagian / Dicabut / Dicabut Sebagian / Mengubah / Diubah / Menetapkan Baru",
      "peraturan_terkait": "Sebutkan nama, nomor, dan tahun peraturan induk/terkait yang diubah atau dicabut",
      "ditetapkan_di_tanggal": "Isi tempat dan tanggal penetapan, misal: Kepanjen, 30 Juni 2026",
      "diundangkan_di_tanggal": "Isi tempat dan tanggal pengundangan, misal: Kepanjen, 1 Juli 2026",
      "nomor_lembaran_berita_daerah": "Isi nomor Lembaran/Berita Daerah, misal: Berita Daerah Kabupaten Malang Tahun 2026 Nomor 19",
      "nomor_register": "Isi teks utuh Nomor Register jika tercantum (atau 'Tidak tercantum')",
      "badge": "Jenis / bentuk peraturan tanpa kata Kabupaten Malang, contoh: Peraturan Bupati",
      "short_form": "Singkatan resmi: PERBUP / PERDA / KEPBUP / INSBUP / SE",
      "category": "Kategori peraturan, contoh: Peraturan Bupati",
      "regulation_number": "Angka/kode nomor peraturan saja, contoh: 19",
      "regulation_year": "Tahun peraturan 4 digit saja, contoh: 2026",
      "title": "Bentuk + Nomor + Tahun, contoh: Peraturan Bupati Nomor 19 Tahun 2026",
      "subtitle": "Diawali huruf kecil 'tentang ...', contoh: tentang Perubahan atas Peraturan Bupati Nomor 9 Tahun 2024 tentang Tata Cara Kerja Pemerintah Daerah",
      "place_enacted": "Nama kota tempat penetapan saja, contoh: Kepanjen",
      "date_enacted": "Tanggal penetapan format ISO YYYY-MM-DD, contoh: 2026-06-30",
      "date_promulgated": "Tanggal pengundangan format ISO YYYY-MM-DD, contoh: 2026-07-01",
      "date_effective": "Tanggal mulai berlaku format ISO YYYY-MM-DD (biasanya sama dengan tanggal pengundangan kecuali diatur khusus), contoh: 2026-07-01",
      "source": "Sumber penerbitan resmi, contoh: Lembaran Daerah Kabupaten Malang Tahun 2026 Nomor 19 atau Berita Daerah Kabupaten Malang Tahun 2026 Nomor 19/D",
      "signatory": "Jabatan penandatangan, contoh: Bupati Malang",
      "keywords_text": "3 hingga 5 kata kunci relevan dalam huruf kecil dipisahkan koma, contoh: tata cara kerja, pemerintahan daerah, perbup, 2026",
      "abstract": "Abstrak ringkas standar JDIHN (1-2 kalimat padat yang menjelaskan inti pengaturan/perubahan di Kabupaten Malang)",
      "status": "Berlaku / Tidak Berlaku"
    }
    ```
    """

    if submode == "Hanya Kepala / Judul Peraturan":
        return f"""
        Analisis bagian awal (judul/kepala) dari dokumen produk hukum dalam PDF ini.
        Ambil teks mulai dari jenis/instansi peraturan, NOMOR dan TAHUN, hingga keseluruhan judul lengkap setelah kata TENTANG (berhenti tepat sebelum 'DENGAN RAHMAT TUHAN YANG MAHA ESA' atau 'Menimbang:').

        ### 📋 Identitas Kepala Produk Hukum
        | Elemen | Keterangan |
        | :--- | :--- |
        | **Jenis Peraturan** | [Isi jenis peraturan] |
        | **Nomor & Tahun** | [Isi nomor dan tahun] |
        | **Tentang / Judul** | [Isi judul lengkap setelah kata TENTANG] |

        ### 📄 Teks Utuh Bagian Judul
        > [Tuliskan ulang teks utuh dari baris pertama jenis peraturan sampai akhir judul tanpa mengubah redaksi aslinya]
        {instruksi_json_excel}
        """
    elif submode == "Hanya Silsilah / Riwayat Perubahan (Induk - Terakhir)":
        return f"""
        Lacak dan petakan silsilah riwayat perubahan peraturan pada dokumen produk hukum dalam PDF ini.
        {panduan_silsilah}

        ### 🌳 Silsilah / Riwayat Perubahan Peraturan
        | Tahapan / Urutan | Nomor & Tahun Peraturan | Judul / Tentang | Nomor Berita / Lembaran Daerah |
        | :--- | :--- | :--- | :--- |
        | **Peraturan Induk (Asli)** | [Nomor & Tahun Induk] | [Judul Induk] | [Nomor Berita/Lembaran Daerah jika ada] |
        | **Perubahan Pertama** | [Nomor & Tahun Perubahan I] | [Judul Perubahan I] | [Nomor Berita/Lembaran Daerah jika ada] |
        | **Perubahan Terakhir (Dokumen Ini)** | [Nomor & Tahun Dokumen Ini] | [Judul Dokumen Ini] | [Nomor Berita/Lembaran Daerah jika ada] |

        **Ringkasan Kronologi:**
        * [Jelaskan secara singkat alur perubahan dari Peraturan Induk hingga perubahan terakhir dalam 2-3 kalimat baku.]
        {instruksi_json_excel}
        """
    elif submode == "Hanya Peraturan yang Dicabut":
        return f"""
        Periksa bagian Ketentuan Penutup / Ketentuan Peralihan pada dokumen produk hukum dalam PDF ini, khususnya bagian yang memuat frasa seperti "dicabut dan dinyatakan tidak berlaku".

        ### 🚫 Daftar Peraturan yang Dicabut / Dinyatakan Tidak Berlaku
        | Poin / Huruf | Peraturan yang Dicabut | Nomor Berita / Lembaran Daerah & Riwayat Perubahan |
        | :--- | :--- | :--- |
        | [Misal: Huruf a] | [Nama lengkap peraturan, nomor, tahun, dan tentang] | [Nomor Berita Daerah serta catatan jika pernah diubah sebelumnya] |

        **Ringkasan Status Pencabutan:**
        * [Tuliskan kalimat ringkas status pencabutannya.]
        {instruksi_json_excel}
        """
    elif submode == "Hanya Status Keberlakuan & Relasi Peraturan":
        return f"""
        Analisis status keberlakuan utama dan relasi hukum dari produk hukum dalam PDF ini.
        {panduan_status}

        ### 🏷️ 1. Metadata Status Keberlakuan Utama
        | Atribut | Nilai / Penjelasan |
        | :--- | :--- |
        | **Status Keberlakuan Utama** | **[Berlaku / Tidak Berlaku / Tidak Memiliki Daya Guna / Selesai Dilaksanakan]** |
        | **Dasar Penentuan** | [Alasan singkat berdasarkan jenis produk hukum dan ketentuan mulai berlakunya] |

        ---

        ### 🔗 2. Metadata Relasi & Riwayat Perubahan (Keterangan Status)
        | Kategori Relasi | Peraturan Terkait (Nomor, Tahun & Tentang) | Keterangan Detail (Pasal / Ketentuan) |
        | :--- | :--- | :--- |
        | **[Mencabut / Mencabut Sebagian / Mengubah / Diubah / dll.]** | [Peraturan lama/terkait secara lengkap] | [Bagian/pasal yang dicabut atau diubah] |
        {instruksi_json_excel}
        """
    elif submode == "Kepala + Menimbang Saja":
        return f"""
        Analisis bagian **Kepala Peraturan** dan bagian konsiderans **Menimbang** pada dokumen produk hukum dalam PDF ini.

        ### 1. 📋 Identitas Kepala Produk Hukum
        | Elemen | Keterangan |
        | :--- | :--- |
        | **Jenis Peraturan** | [Isi jenis peraturan] |
        | **Nomor & Tahun** | [Isi nomor dan tahun] |
        | **Tentang / Judul** | [Isi keseluruhan judul lengkap setelah kata TENTANG] |

        ---

        ### 2. ⚖️ Rincian Konsiderans (Menimbang)
        * **Huruf a:** [Isi lengkap poin a]
        * **Huruf b:** [Isi lengkap poin b]

        ---

        ### 3. 📝 Abstraksi Bagian Menimbang ({sumber_menimbang})
        {instruksi_menimbang}
        {instruksi_json_excel}
        """
    elif submode == "Kepala + Menimbang + Mengingat":
        return f"""
        Analisis bagian **Kepala Peraturan**, **Menimbang**, dan **Mengingat** pada dokumen produk hukum dalam PDF ini.

        ### 1. 📋 Identitas Kepala Produk Hukum
        | Elemen | Keterangan |
        | :--- | :--- |
        | **Jenis Peraturan** | [Isi jenis peraturan] |
        | **Nomor & Tahun** | [Isi nomor dan tahun] |
        | **Tentang / Judul** | [Isi keseluruhan judul lengkap setelah kata TENTANG] |

        ---

        ### 2. ⚖️ Konsiderans (Menimbang) & Abstraksinya
        **Rincian Poin Menimbang:**
        * **Huruf a:** [Isi lengkap poin a]
        * **Huruf b:** [Isi lengkap poin b]

        **Abstraksi Menimbang ({sumber_menimbang}):**
        > {instruksi_menimbang}

        ---

        ### 3. 📚 Dasar Hukum (Mengingat)
        Daftarkan seluruh peraturan perundang-undangan pada bagian **Mengingat** secara bernomor (1, 2, 3, dst.):
        1. [Peraturan 1]
        {instruksi_json_excel}
        """
    else:
        return f"""
        Analisis dokumen produk hukum dalam PDF ini secara menyeluruh dan akurat sesuai standar dokumentasi hukum (JDIH).
        {panduan_silsilah}
        {panduan_status}

        Tata seluruh elemen berikut dengan format Markdown yang sangat rapi, bersih, dan terstruktur:

        ### 1. 📋 Identitas & Kepala Peraturan
        | Elemen | Keterangan |
        | :--- | :--- |
        | **Jenis Peraturan** | [Misal: Peraturan Daerah / Peraturan Bupati Malang] |
        | **Nomor & Tahun** | [Misal: Nomor 4 Tahun 2026] |
        | **Tentang / Judul** | [Judul lengkap setelah kata TENTANG] |

        ---

        ### 2. 🌳 Silsilah / Riwayat Perubahan Peraturan (Induk s.d. Terakhir)
        Lacak seluruh riwayat perubahan yang disebutkan dalam teks (Mulai dari Peraturan Induk, Perubahan Pertama, Kedua, Ketiga, hingga dokumen ini). Jika ini peraturan induk baru, jelaskan bahwa belum ada perubahan sebelumnya:
        | Tahapan | Nomor & Tahun | Judul / Tentang | Nomor Berita / Lembaran Daerah |
        | :--- | :--- | :--- | :--- |
        | **Peraturan Induk (Asli)** | [Nomor & Tahun Induk] | [Judul Induk] | [Nomor Berita/Lembaran Daerah] |
        | **Perubahan Pertama** | [Nomor & Tahun Perubahan I] | [Judul Perubahan I] | [Nomor Berita/Lembaran Daerah] |
        | **Dokumen Ini (Perubahan Terakhir)** | [Nomor & Tahun Dokumen Ini] | [Judul Dokumen Ini] | [Nomor Berita/Lembaran Daerah] |

        ---

        ### 3. ⚖️ Konsiderans (Menimbang) & Abstraksinya
        **Rincian Poin Menimbang:**
        * **Huruf a:** [Isi poin a]
        * **Huruf b:** [Isi poin b]

        **Abstraksi Menimbang ({sumber_menimbang}):**
        > {instruksi_menimbang}

        ---

        ### 4. 📚 Dasar Hukum (Mengingat)
        Daftarkan peraturan perundang-undangan pada bagian **Mengingat** secara berurutan (1, 2, 3, dst.) lengkap dengan nomor, tahun, dan judulnya.

        ---

        ### 5. 📌 Pokok-Pokok Materi Muatan (Batang Tubuh / Pasal)
        | Pasal / Bagian | Pokok Ketentuan / Perubahan yang Diatur |
        | :--- | :--- |
        | [Misal: Pasal I angka 1 / Pasal 5] | [Ringkasan ketentuan yang diubah, ditambah, dihapus, atau diatur] |

        ---

        ### 6. 🚫 Peraturan yang Dicabut / Dinyatakan Tidak Berlaku
        | Poin / Huruf | Peraturan yang Dicabut | Nomor Berita / Lembaran Daerah & Riwayat Perubahan |
        | :--- | :--- | :--- |
        | [Huruf a, b, dst.] | [Nama lengkap peraturan, nomor, tahun, dan tentang] | [Nomor Berita/Lembaran Daerah serta catatan perubahan sebelumnya] |

        ---

        ### 7. 🏷️ Metadata Status Keberlakuan & Relasi Peraturan
        **A. Status Keberlakuan Utama:**
        | Atribut | Keterangan |
        | :--- | :--- |
        | **Status Utama** | **[Berlaku / Tidak Berlaku / Tidak Memiliki Daya Guna / Selesai Dilaksanakan]** |
        | **Alasan / Sifat Hukum** | [Penjelasan singkat mengenai kekuatan mengikat dan sifat berlaku peraturan ini] |

        **B. Relasi & Riwayat Perubahan (Keterangan Status):**
        | Label Relasi | Peraturan Terkait | Keterangan Detail |
        | :--- | :--- | :--- |
        | **[Mencabut / Mencabut Sebagian / Dicabut / Dicabut Sebagian / Mengubah / Diubah]** | [Nama, Nomor & Tahun Peraturan Induk / Terkait] | [Penjelasan pasal/bagian yang diubah atau dicabut] |

        ---

        ### 8. 🖋️ Penetapan, Pengundangan & Nomor Register
        | Keterangan | Detail |
        | :--- | :--- |
        | **Ditetapkan di & Tanggal** | [Tempat dan tanggal penetapan] |
        | **Penanda Tangan Penetapan** | [Jabatan & nama pejabat yang menetapkan] |
        | **Diundangkan di & Tanggal** | [Tempat dan tanggal pengundangan] |
        | **Nomor Lembaran / Berita Daerah** | [Nomor & Seri Lembaran Daerah atau Berita Daerah] |
        | **Pejabat yang Mengundangkan** | [Jabatan & nama pejabat pengundang] |
        | **Nomor Register** | [Tuliskan utuh teks Nomor Register jika tercantum di bagian akhir dokumen, contoh: NOMOR REGISTER PERATURAN DAERAH KABUPATEN MALANG NOMOR 51-3/2023. Jika tidak tercantum, tulis: Tidak tercantum] |

        ---

        ### 9. 📄 Abstrak Lengkap Produk Hukum (Standar JDIH)
        Susun abstrak resmi yang padat dan formal (sekitar 150-250 kata) dalam 3 bagian terstruktur:
        * **Dasar Pertimbangan:** [Ringkasan singkat alasan pembentukan]
        * **Materi Pokok:** [Ringkasan substansi pasal yang diatur/diubah]
        * **Catatan Status, Register & Relasi:** [Status keberlakuan utama, tanggal mulai berlaku, nomor Lembaran/Berita Daerah, Nomor Register (jika ada), serta silsilah/relasi hukumnya]
        {instruksi_json_excel}
        """

# ==================== SIDEBAR KONFIGURASI MODERN ====================
with st.sidebar:
    st.markdown("""
    <div class="sidebar-brand">
        <span class="gemini-sparkle">✦</span>
        <div>
            <div class="brand-text-main">JDIH Kab. Malang</div>
            <div class="brand-text-sub">Legal AI Workspace v2.6</div>
        </div>
    </div>
    """, unsafe_allow_html=True)

    st.markdown('<div class="sidebar-section-label">Mode Dokumen</div>', unsafe_allow_html=True)
    mode_dokumen = st.segmented_control(
        "Kategori Dokumen:",
        ["⚖️ Produk Hukum", "📄 Dokumen Umum"],
        default="⚖️ Produk Hukum",
        label_visibility="collapsed"
    )
    if not mode_dokumen:
        mode_dokumen = "⚖️ Produk Hukum"

    st.markdown('<div class="sidebar-section-label">Parameter Ekstraksi</div>', unsafe_allow_html=True)
    with st.container(border=True):
        if mode_dokumen == "⚖️ Produk Hukum":
            submode_hukum = st.selectbox(
                "Cakupan Analisis:",
                [
                    "Lengkap Terstruktur (JDIH, Silsilah & Pencabutan)",
                    "Hanya Silsilah / Riwayat Perubahan (Induk - Terakhir)",
                    "Kepala + Menimbang + Mengingat",
                    "Kepala + Menimbang Saja",
                    "Hanya Status Keberlakuan & Relasi Peraturan",
                    "Hanya Peraturan yang Dicabut",
                    "Hanya Kepala / Judul Peraturan"
                ]
            )

            if submode_hukum in [
                "Lengkap Terstruktur (JDIH, Silsilah & Pencabutan)",
                "Kepala + Menimbang + Mengingat",
                "Kepala + Menimbang Saja"
            ]:
                sumber_menimbang = st.selectbox(
                    "Sumber Abstraksi 'Menimbang':",
                    [
                        "Kombinasi (Huruf a + b + dst.)",
                        "Hanya Huruf a",
                        "Hanya Huruf b",
                        "Tampilkan Semua (a, b & Kombinasi)"
                    ]
                )
            else:
                sumber_menimbang = "Kombinasi (Huruf a + b + dst.)"
        else:
            submode_hukum = ""
            sumber_menimbang = "Kombinasi (Huruf a + b + dst.)"
            gaya_abstrak = st.selectbox(
                "Gaya Bahasa Abstrak:",
                ["Akademis / Formal", "Eksekutif / Bisnis (Ringkas)", "Populer / Mudah Dipahami"]
            )
            bahasa_output = st.selectbox("Bahasa Output:", ["Bahasa Indonesia", "English"])

    st.markdown("")
    if IS_CLOUD:
        if st.button("🚪 Keluar Sesi", use_container_width=True):
            st.session_state.cloud_authenticated = False
            st.rerun()
    else:
        if st.button("⚙️ Konfigurasi Sistem", use_container_width=True):
            st.session_state.pin_terbuka = False
            modal_pengaturan_sistem()

# ==================== HEADER BANNER EKSEKUTIF ====================
st.markdown("""
<div class="gemini-hero">
    <div class="gemini-badge">✦ Dokumentasi Hukum JDIH Kab. Malang</div>
    <div class="gemini-hero-title">JDIH Kab Malang Dokumen Legal AI Analisis</div>
    <p class="gemini-hero-subtitle">Ekstraksi otomatis metadata produk hukum, pelacakan silsilah perubahan, penyandingan pasal lama vs. baru, serta ekspor siap unggah portal JDIH.</p>
</div>
""", unsafe_allow_html=True)

# ==================== 5 TAB PEKERJAAN UTAMA ====================
tab_tunggal, tab_meta_jdih, tab_batch, tab_diff, tab_riwayat = st.tabs([
    "✦ 1. Analisis Tunggal & Chat PDF",
    "🏛️ 2. Metadata JDIH Kab. Malang",
    "📚 3. Batch Banyak PDF → 1 Excel",
    "⚖️ 4. Sandingkan Pasal (Lama vs Baru)",
    "🗂️ 5. Riwayat Analisis Lokal"
])

# ==============================================================================
# TAB 1: ANALISIS TUNGGAL & CHAT DOKUMEN (1 & 2 SEJAJAR ATAS, 3 LUAS DI BAWAH)
# ==============================================================================
with tab_tunggal:
    # --- BARIS ATAS: KARTU 1 & KARTU 2 SEJAJAR ---
    col_step1, col_step2 = st.columns([1.05, 1], gap="medium")

    file_bytes = None
    total_halaman = 0

    with col_step1:
        with st.container(border=True):
            st.markdown("""
            <div class="step-header">
                <div class="step-title-group">
                    <span class="step-number">1</span>
                    <span class="step-title-text">Unggah Dokumen PDF</span>
                </div>
                <span class="step-tag">Sumber File</span>
            </div>
            """, unsafe_allow_html=True)

            uploaded_file = st.file_uploader(
                "Pilih atau seret file PDF ke sini",
                type=["pdf"],
                key="single_pdf",
                label_visibility="collapsed"
            )

            if uploaded_file is not None:
                file_bytes = uploaded_file.getvalue()
                try:
                    reader = PdfReader(io.BytesIO(file_bytes))
                    total_halaman = len(reader.pages)
                    ukuran_kb = round(len(file_bytes) / 1024, 1)
                    st.markdown(f"""
                    <div class="file-info-banner">
                        <span>📄 <strong>{uploaded_file.name}</strong></span>
                        <span><strong>{total_halaman} Hal</strong> • {ukuran_kb} KB</span>
                    </div>
                    """, unsafe_allow_html=True)
                except Exception as e:
                    st.error(f"Gagal membaca struktur PDF: {e}")
                    file_bytes = None
            else:
                st.caption("Mendukung file PDF Produk Hukum (Perda, Perbup, Kepbup) maupun dokumen umum hingga 20 MB dengan pemrosesan instan.")

    with col_step2:
        with st.container(border=True):
            st.markdown("""
            <div class="step-header">
                <div class="step-title-group">
                    <span class="step-number">2</span>
                    <span class="step-title-text">Pilih Jangkauan Halaman</span>
                </div>
                <span class="step-tag">Target & Eksekusi</span>
            </div>
            """, unsafe_allow_html=True)

            if uploaded_file is not None and file_bytes is not None and total_halaman > 0:
                if mode_dokumen == "⚖️ Produk Hukum" and submode_hukum == "Hanya Kepala / Judul Peraturan":
                    default_idx = 1
                    default_akhir = 1
                elif mode_dokumen == "⚖️ Produk Hukum" and submode_hukum in [
                    "Kepala + Menimbang Saja",
                    "Kepala + Menimbang + Mengingat",
                    "Hanya Silsilah / Riwayat Perubahan (Induk - Terakhir)"
                ]:
                    default_idx = 1
                    default_akhir = min(3, total_halaman)
                else:
                    default_idx = 0
                    default_akhir = total_halaman

                mode_halaman = st.radio(
                    "Target Halaman:",
                    ["Semua Halaman", "Rentang Halaman Tertentu"],
                    index=default_idx,
                    horizontal=True,
                    key="single_mode_hal"
                )

                hal_awal = 1
                hal_akhir = default_akhir

                if mode_halaman == "Rentang Halaman Tertentu":
                    c_hal1, c_hal2 = st.columns(2)
                    with c_hal1:
                        hal_awal = st.number_input("Dari Halaman:", min_value=1, max_value=total_halaman, value=1, key="s_awal")
                    with c_hal2:
                        hal_akhir = st.number_input("Sampai Halaman:", min_value=hal_awal, max_value=total_halaman, value=default_akhir, key="s_akhir")
                else:
                    st.caption(f"Seluruh **{total_halaman} halaman** akan dianalisis secara menyeluruh.")

                st.markdown("")
                if st.button("✦ Mulai Analisis Dokumen", type="primary", use_container_width=True, key="btn_single"):
                    if not saved_api_key:
                        st.error("Konfigurasi sistem belum diatur.")
                    elif hal_awal > hal_akhir:
                        st.error("Halaman awal tidak boleh lebih besar dari halaman akhir.")
                    else:
                        t_start = time.perf_counter()
                        with st.spinner(f"⚡ Menganalisis cepat halaman {hal_awal}–{hal_akhir}..."):
                            try:
                                pdf_siap_kirim = potong_pdf(file_bytes, hal_awal, hal_akhir) if mode_halaman == "Rentang Halaman Tertentu" else file_bytes

                                if mode_dokumen == "⚖️ Produk Hukum":
                                    prompt = build_prompt_produk_hukum(submode_hukum, sumber_menimbang)
                                else:
                                    prompt = f"""
                                    Baca dan analisis dokumen PDF ini secara menyeluruh (halaman {hal_awal} sampai {hal_akhir}).
                                    Berikan output dalam {bahasa_output}:
                                    1. **POIN-POIN PENTING**: Ekstrak 5 hingga 10 poin paling krusial dalam bentuk bullet points.
                                    2. **ABSTRAK**: Susun paragraf abstrak yang koheren (150-250 kata) dengan gaya bahasa {gaya_abstrak}.
                                    """

                                raw_response, model_terpakai = kirim_pdf_ke_ai(saved_api_key, [pdf_siap_kirim], prompt)
                                clean_md, excel_json = pisahkan_markdown_dan_json(raw_response, "json_excel")

                                st.session_state.hasil_analisis = clean_md
                                st.session_state.data_excel_json = excel_json
                                st.session_state.meta_jdih_kab = mapping_ke_template_jdih(excel_json)
                                st.session_state.nama_file_terakhir = uploaded_file.name
                                st.session_state.model_digunakan = model_terpakai
                                st.session_state.durasi_proses = round(time.perf_counter() - t_start, 1)
                                st.session_state.pdf_bytes_aktif = file_bytes
                                st.session_state.chat_history = []

                                simpan_ke_riwayat(uploaded_file.name, clean_md, excel_json)
                                st.toast(f"Selesai dalam {st.session_state.durasi_proses} detik!", icon="✨")

                            except Exception as e:
                                st.error(f"Terjadi kesalahan saat memproses dokumen: {e}")
            else:
                st.info("👈 Unggah dokumen PDF pada kartu **1. Unggah Dokumen PDF** di sebelah kiri untuk mengaktifkan pengaturan halaman dan tombol analisis.")

    st.markdown("")

    # --- BARIS BAWAH: KARTU 3 LUAS PENUH (FULL-WIDTH) ---
    with st.container(border=True):
        st.markdown("""
        <div class="step-header">
            <div class="step-title-group">
                <span class="step-number">3</span>
                <span class="step-title-text">Hasil Ekstraksi, Ekspor & Tanya Jawab</span>
            </div>
            <span class="step-tag">Workspace Output</span>
        </div>
        """, unsafe_allow_html=True)

        if st.session_state.hasil_analisis:
            info_durasi = f" dalam <strong>{st.session_state.durasi_proses} detik</strong>" if st.session_state.durasi_proses else ""
            st.markdown(f"""
            <div class="result-status-bar">
                <span>⚡ Dokumen: <strong>{st.session_state.nama_file_terakhir}</strong> • Engine: <code>{st.session_state.model_digunakan}</code>{info_durasi}</span>
                <span>✅ Metadata JDIH otomatis terisi di <strong>Tab 2</strong></span>
            </div>
            """, unsafe_allow_html=True)

            docx_bytes = buat_file_docx(st.session_state.hasil_analisis)

            if st.session_state.data_excel_json:
                excel_bytes = buat_file_excel_multi([st.session_state.data_excel_json])
                c_dl1, c_dl2, c_dl3 = st.columns(3, gap="medium")
                with c_dl1:
                    st.download_button(
                        label="📊 Unduh Excel Lengkap (.xlsx)",
                        data=excel_bytes,
                        file_name=f"Metadata_{st.session_state.nama_file_terakhir}.xlsx",
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        type="primary",
                        use_container_width=True
                    )
                with c_dl2:
                    st.download_button(
                        label="📄 Unduh Dokumen Word (.docx)",
                        data=docx_bytes,
                        file_name=f"Abstrak_{st.session_state.nama_file_terakhir}.docx",
                        mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                        use_container_width=True
                    )
                with c_dl3:
                    st.download_button(
                        label="📝 Unduh Markdown (.md)",
                        data=st.session_state.hasil_analisis,
                        file_name=f"Abstrak_{st.session_state.nama_file_terakhir}.md",
                        mime="text/markdown",
                        use_container_width=True
                    )
            else:
                c_dl1, c_dl2 = st.columns(2, gap="medium")
                with c_dl1:
                    st.download_button(
                        label="📄 Unduh Dokumen Word (.docx)",
                        data=docx_bytes,
                        file_name=f"Abstrak_{st.session_state.nama_file_terakhir}.docx",
                        mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                        type="primary",
                        use_container_width=True
                    )
                with c_dl2:
                    st.download_button(
                        label="📝 Unduh Markdown (.md)",
                        data=st.session_state.hasil_analisis,
                        file_name=f"Abstrak_{st.session_state.nama_file_terakhir}.md",
                        mime="text/markdown",
                        use_container_width=True
                    )

            st.markdown("")

            sub_tabs = st.tabs([
                "👁️ Tampilan Terformat",
                "💬 Tanya Jawab Isi PDF",
                "📊 Preview Tabel Excel",
                "📋 Copy-Paste Mentah"
            ])

            with sub_tabs[0]:
                st.markdown(st.session_state.hasil_analisis)

            with sub_tabs[1]:
                st.caption(f"Tanyakan detail pasal, tabel lampiran, atau angka spesifik dari dokumen **{st.session_state.nama_file_terakhir}**:")
                
                for msg in st.session_state.chat_history:
                    with st.chat_message(msg["role"]):
                        st.markdown(msg["content"])

                pertanyaan_user = st.chat_input("Tanyakan isi dokumen PDF ini (misal: Apa isi Pasal 12 atau detail Lampiran?)...")
                if pertanyaan_user:
                    if not saved_api_key:
                        st.error("Konfigurasi sistem belum diatur.")
                    elif not st.session_state.pdf_bytes_aktif:
                        st.warning("Unggah ulang file PDF terlebih dahulu untuk memulai sesi tanya jawab.")
                    else:
                        st.session_state.chat_history.append({"role": "user", "content": pertanyaan_user})
                        with st.chat_message("user"):
                            st.markdown(pertanyaan_user)

                        with st.chat_message("assistant"):
                            with st.spinner("⚡ Mencari jawaban di dalam dokumen PDF..."):
                                try:
                                    prompt_chat = f"""
                                    Kamu adalah asisten ahli analisis produk hukum JDIH Kabupaten Malang. Jawab pertanyaan pengguna berikut secara akurat, rinci, dan hanya berdasarkan isi dokumen PDF terlampir. Sebutkan nomor Pasal, Ayat, atau Lampiran tempat jawaban ditemukan.

                                    Pertanyaan Pengguna: {pertanyaan_user}
                                    """
                                    jawaban_ai, _ = kirim_pdf_ke_ai(saved_api_key, [st.session_state.pdf_bytes_aktif], prompt_chat)
                                    st.markdown(jawaban_ai)
                                    st.session_state.chat_history.append({"role": "assistant", "content": jawaban_ai})
                                except Exception as e:
                                    st.error(f"Gagal menjawab: {e}")

            with sub_tabs[2]:
                if st.session_state.data_excel_json:
                    d = st.session_state.data_excel_json
                    preview_rows = [
                        {"Kolom Excel": "1. Jenis Peraturan", "Isi Data": d.get("jenis_peraturan", "-")},
                        {"Kolom Excel": "2. Nomor & Tahun", "Isi Data": d.get("nomor_tahun", "-")},
                        {"Kolom Excel": "3. Tentang / Judul", "Isi Data": d.get("tentang_judul", "-")},
                        {"Kolom Excel": "4. Abstrak Kombinasi", "Isi Data": d.get("abstrak_kombinasi", "-")},
                        {"Kolom Excel": "5. Silsilah Perubahan (Induk - Terakhir)", "Isi Data": d.get("silsilah_perubahan", "-")},
                        {"Kolom Excel": "6. Peraturan yang Dicabut", "Isi Data": d.get("peraturan_dicabut", "-")},
                        {"Kolom Excel": "7. Status Utama", "Isi Data": d.get("status_utama", "-")},
                        {"Kolom Excel": "8. Label Relasi", "Isi Data": d.get("label_relasi", "-")},
                        {"Kolom Excel": "9. Peraturan Terkait", "Isi Data": d.get("peraturan_terkait", "-")},
                        {"Kolom Excel": "10. Ditetapkan di & Tanggal", "Isi Data": d.get("ditetapkan_di_tanggal", "-")},
                        {"Kolom Excel": "11. Diundangkan di & Tanggal", "Isi Data": d.get("diundangkan_di_tanggal", "-")},
                        {"Kolom Excel": "12. Nomor Lembaran / Berita Daerah", "Isi Data": d.get("nomor_lembaran_berita_daerah", "-")},
                        {"Kolom Excel": "13. Nomor Register", "Isi Data": d.get("nomor_register", "-")},
                    ]
                    st.dataframe(preview_rows, use_container_width=True, hide_index=True)
                else:
                    st.info("Data tabel Excel hanya tersedia untuk mode Produk Hukum.")

            with sub_tabs[3]:
                st.code(st.session_state.hasil_analisis, language="markdown")
        else:
            st.info("⬆️ Unggah dokumen PDF pada **Langkah 1** dan klik **✦ Mulai Analisis Dokumen** pada **Langkah 2** di atas. Hasil analisis lengkap, tombol ekspor Excel/Word, serta fitur Tanya Jawab PDF akan muncul lebar di area ini.")

# ==============================================================================
# TAB 2: METADATA JDIH KAB. MALANG (SESUAI TEMPLATE META JDIH.XLSX)
# ==============================================================================
with tab_meta_jdih:
    with st.container(border=True):
        st.subheader("🏛️ Metadata JDIH Kab. Malang (Format Upload Template JDIH)")
        st.write("Formulir 16 kolom standar **Template Meta JDIH.xlsx** yang otomatis terisi dari hasil analisis dokumen di Tab 1. Kamu dapat meninjau, menyunting setiap kolom, lalu mengunduh file Excel yang siap diunggah ke portal JDIH.")

        meta_aktif = st.session_state.meta_jdih_kab

        if not meta_aktif:
            st.info("👈 Jalankan analisis dokumen pada **Tab 1 (Analisis Tunggal & Chat PDF)** terlebih dahulu agar seluruh kolom metadata terisi otomatis, atau isi secara manual di bawah ini.")
            meta_aktif = {
                "badge": "", "short_form": "", "category": "", "regulation_number": "",
                "regulation_year": "", "title": "", "subtitle": "", "place_enacted": "",
                "date_enacted": "", "date_promulgated": "", "date_effective": "",
                "source": "", "signatory": "", "keywords_text": "", "abstract": "",
                "status": "Berlaku"
            }
        else:
            st.success(f"📄 Data otomatis dimuat dari hasil analisis: **`{st.session_state.nama_file_terakhir}`**")

        st.divider()

        c_m1, c_m2, c_m3 = st.columns(3)
        with c_m1:
            in_badge = st.text_input("1. badge (Jenis / Bentuk Peraturan *)", value=meta_aktif.get("badge", ""), placeholder="Contoh: Peraturan Bupati")
            in_reg_num = st.text_input("4. regulation_number (Nomor Peraturan)", value=meta_aktif.get("regulation_number", ""), placeholder="Contoh: 19")
            in_place = st.text_input("8. place_enacted (Tempat Penetapan)", value=meta_aktif.get("place_enacted", ""), placeholder="Contoh: Kepanjen")
            in_signatory = st.text_input("13. signatory (Penandatangan)", value=meta_aktif.get("signatory", ""), placeholder="Contoh: Bupati Malang")

        with c_m2:
            in_short = st.text_input("2. short_form (Bentuk Singkat)", value=meta_aktif.get("short_form", ""), placeholder="Contoh: PERBUP")
            in_reg_year = st.text_input("5. regulation_year (Tahun Peraturan)", value=meta_aktif.get("regulation_year", ""), placeholder="Contoh: 2026")
            in_date_enacted = st.text_input("9. date_enacted (Tgl Penetapan YYYY-MM-DD)", value=meta_aktif.get("date_enacted", ""), placeholder="2026-06-30")
            in_status = st.selectbox(
                "16. status (Status Hukum *)",
                ["Berlaku", "Tidak Berlaku", "Tidak Memiliki Daya Guna", "Selesai Dilaksanakan"],
                index=0 if meta_aktif.get("status", "Berlaku") == "Berlaku" else 1
            )

        with c_m3:
            in_category = st.text_input("3. category (Kategori)", value=meta_aktif.get("category", ""), placeholder="Contoh: Peraturan Bupati")
            in_date_prom = st.text_input("10. date_promulgated (Tgl Pengundangan YYYY-MM-DD)", value=meta_aktif.get("date_promulgated", ""), placeholder="2026-07-01")
            in_date_eff = st.text_input("11. date_effective (Tgl Berlaku YYYY-MM-DD)", value=meta_aktif.get("date_effective", ""), placeholder="2026-07-01")
            in_keywords = st.text_input("14. keywords_text (Kata Kunci, pisah koma)", value=meta_aktif.get("keywords_text", ""), placeholder="tata cara kerja, pemerintahan daerah, perbup, 2026")

        in_title = st.text_input("6. title (Judul Lengkap *)", value=meta_aktif.get("title", ""), placeholder="Contoh: Peraturan Bupati Nomor 19 Tahun 2026")
        in_subtitle = st.text_input("7. subtitle (Subtitle / tentang ...)", value=meta_aktif.get("subtitle", ""), placeholder="Contoh: tentang Perubahan atas Peraturan Bupati Nomor 9 Tahun 2024 tentang Tata Cara Kerja Pemerintah Daerah")
        in_source = st.text_input("12. source (Sumber LD / TLD / BD / BN)", value=meta_aktif.get("source", ""), placeholder="Contoh: Lembaran Daerah Kabupaten Malang Tahun 2026 Nomor 19")
        in_abstract = st.text_area("15. abstract (Abstrak JDIHN)", value=meta_aktif.get("abstract", ""), height=100, placeholder="Abstrak ringkas standar JDIHN...")

        meta_teredit = {
            "badge": in_badge.strip(),
            "short_form": in_short.strip(),
            "category": in_category.strip(),
            "regulation_number": in_reg_num.strip(),
            "regulation_year": in_reg_year.strip(),
            "title": in_title.strip(),
            "subtitle": in_subtitle.strip(),
            "place_enacted": in_place.strip(),
            "date_enacted": in_date_enacted.strip(),
            "date_promulgated": in_date_prom.strip(),
            "date_effective": in_date_eff.strip(),
            "source": in_source.strip(),
            "signatory": in_signatory.strip(),
            "keywords_text": in_keywords.strip(),
            "abstract": in_abstract.strip(),
            "status": in_status
        }

        st.divider()
        c_opt1, c_opt2 = st.columns([1.2, 1.8])
        with c_opt1:
            sertakan_panduan = st.checkbox("Sertakan baris deskripsi panduan (Row 2) seperti file template asli", value=True)
        with c_opt2:
            excel_template_bytes = buat_file_excel_template_jdih([meta_teredit], sertakan_baris_panduan=sertakan_panduan)
            nama_out_jdih = f"Meta_JDIH_KabMalang_{in_short or 'Dokumen'}_{in_reg_num or ''}_{in_reg_year or ''}.xlsx".replace("__", "_")
            st.download_button(
                label="📥 Unduh Excel Template Meta JDIH Kab. Malang (.xlsx)",
                data=excel_template_bytes,
                file_name=nama_out_jdih,
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                type="primary",
                use_container_width=True
            )

        with st.expander("👁️ Preview Baris Data Excel (16 Kolom Template)", expanded=True):
            st.dataframe([meta_teredit], use_container_width=True, hide_index=True)

# ==============================================================================
# TAB 3: BATCH PROCESSING PARALEL (4 FILE SEKALIGUS -> 1 EXCEL REKAP)
# ==============================================================================
with tab_batch:
    with st.container(border=True):
        st.subheader("📚 Ekstraksi Massal Paralel (Batch ke 1 File Excel)")
        st.write("Unggah beberapa file PDF produk hukum sekaligus. Sistem memproses hingga **4 dokumen secara paralel** dan menggabungkan hasilnya ke dalam **1 file Excel rekapitulasi**.")

        batch_files = st.file_uploader(
            "Pilih banyak file PDF sekaligus (Ctrl+A atau blok beberapa file):",
            type=["pdf"],
            accept_multiple_files=True,
            key="batch_uploader"
        )

        if batch_files:
            st.info(f"📂 Terpilih **{len(batch_files)} file PDF** siap diproses paralel.")
            if st.button(f"⚡ Proses Paralel Semua ({len(batch_files)} File PDF) Sekarang", type="primary", key="btn_batch"):
                if not saved_api_key:
                    st.error("Konfigurasi sistem belum diatur.")
                else:
                    t_batch_start = time.perf_counter()
                    total_files = len(batch_files)
                    hasil_urut = [None] * total_files
                    progress_bar = st.progress(0)
                    status_text = st.empty()

                    prompt_batch = build_prompt_produk_hukum(
                        "Lengkap Terstruktur (JDIH, Silsilah & Pencabutan)",
                        "Kombinasi (Huruf a + b + dst.)"
                    )

                    daftar_tugas = [(i, f.name, f.getvalue()) for i, f in enumerate(batch_files)]

                    def proses_satu_batch(item_tugas):
                        idx_urut, nama_f, bytes_f = item_tugas
                        try:
                            raw_res, _ = kirim_pdf_ke_ai(saved_api_key, [bytes_f], prompt_batch)
                            clean_md, ex_json = pisahkan_markdown_dan_json(raw_res, "json_excel")
                            return idx_urut, nama_f, clean_md, ex_json, None
                        except Exception as err:
                            return idx_urut, nama_f, None, None, str(err)

                    selesai_count = 0
                    status_text.markdown(f"⚡ Memproses paralel **{total_files} dokumen** sekaligus...")

                    with ThreadPoolExecutor(max_workers=min(4, total_files)) as executor:
                        futures = [executor.submit(proses_satu_batch, t) for t in daftar_tugas]
                        for future in as_completed(futures):
                            idx_u, nama_f, clean_md, ex_json, err_msg = future.result()
                            selesai_count += 1
                            progress_bar.progress(selesai_count / total_files)
                            status_text.markdown(f"⚡ Selesai ({selesai_count}/{total_files}): **`{nama_f}`**")

                            if err_msg:
                                hasil_urut[idx_u] = {
                                    "jenis_peraturan": f"Error: {err_msg[:40]}",
                                    "tentang_judul": nama_f
                                }
                            elif ex_json:
                                hasil_urut[idx_u] = ex_json
                                simpan_ke_riwayat(nama_f, clean_md, ex_json)
                            else:
                                hasil_urut[idx_u] = {
                                    "jenis_peraturan": "Gagal Parse",
                                    "tentang_judul": nama_f
                                }

                    durasi_batch = round(time.perf_counter() - t_batch_start, 1)
                    st.session_state.batch_results = hasil_urut
                    status_text.success(f"✅ Selesai memproses {total_files} dokumen secara paralel dalam **{durasi_batch} detik**!")
                    st.toast(f"Batch selesai dalam {durasi_batch} detik!", icon="✨")

        if st.session_state.batch_results:
            st.divider()
            tgl_skrg = datetime.now().strftime("%Y%m%d_%H%M")
            c_b1, c_b2 = st.columns(2)
            with c_b1:
                rekap_excel_bytes = buat_file_excel_multi(st.session_state.batch_results)
                st.download_button(
                    label=f"📊 Unduh Rekap Gabungan Excel ({len(st.session_state.batch_results)} Dokumen) (.xlsx)",
                    data=rekap_excel_bytes,
                    file_name=f"Rekap_Batch_JDIH_{tgl_skrg}.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    type="primary",
                    use_container_width=True
                )
            with c_b2:
                list_meta_batch = [mapping_ke_template_jdih(item) for item in st.session_state.batch_results if item]
                rekap_template_jdih = buat_file_excel_template_jdih(list_meta_batch, sertakan_baris_panduan=True)
                st.download_button(
                    label=f"🏛️ Unduh Format Template Meta JDIH ({len(list_meta_batch)} Dokumen) (.xlsx)",
                    data=rekap_template_jdih,
                    file_name=f"Batch_Meta_JDIH_KabMalang_{tgl_skrg}.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    use_container_width=True
                )

            ringkasan_tampil = [
                {
                    "No": i + 1,
                    "Jenis Peraturan": item.get("jenis_peraturan", "-"),
                    "Nomor & Tahun": item.get("nomor_tahun", "-"),
                    "Tentang / Judul": item.get("tentang_judul", "-"),
                    "Status Utama": item.get("status_utama", "-"),
                    "Label Relasi": item.get("label_relasi", "-"),
                    "Nomor Register": item.get("nomor_register", "-")
                }
                for i, item in enumerate(st.session_state.batch_results)
            ]
            st.dataframe(ringkasan_tampil, use_container_width=True, hide_index=True)

# ==============================================================================
# TAB 4: SANDINGKAN PASAL (PERATURAN LAMA VS PERATURAN BARU - FAST IN-MEMORY)
# ==============================================================================
with tab_diff:
    with st.container(border=True):
        st.subheader("⚖️ Sandingkan Pasal (Peraturan Induk/Lama vs. Peraturan Perubahan/Baru)")
        st.write("Unggah **PDF Peraturan Lama (Induk)** dan **PDF Peraturan Perubahan**, lalu AI akan memetakan pasal demi pasal yang diubah, ditambah, atau dihapus secara berdampingan.")

        c_diff1, c_diff2 = st.columns(2, gap="medium")
        with c_diff1:
            file_lama = st.file_uploader("1️⃣ Unggah PDF Peraturan Lama / Induk", type=["pdf"], key="pdf_lama")
        with c_diff2:
            file_baru = st.file_uploader("2️⃣ Unggah PDF Peraturan Perubahan / Baru", type=["pdf"], key="pdf_baru")

        if file_lama and file_baru:
            if st.button("⚡ Bandingkan & Sandingkan Pasal Sekarang", type="primary", use_container_width=True, key="btn_diff"):
                if not saved_api_key:
                    st.error("Konfigurasi sistem belum diatur.")
                else:
                    t_diff_start = time.perf_counter()
                    with st.spinner("⚡ Membaca kedua dokumen & menyandingkan bunyi pasal..."):
                        try:
                            prompt_diff = """
                            Bandingkan kedua dokumen produk hukum ini secara cermat:
                            - Dokumen Pertama adalah **Peraturan Lama / Induk**.
                            - Dokumen Kedua adalah **Peraturan Perubahan / Baru**.

                            Tugas kamu:
                            1. Identifikasi seluruh **Pasal / Ayat / Huruf** yang mengalami perubahan, penyisipan pasal baru, atau penghapusan.
                            2. Sajikan hasilnya dalam tabel Markdown perbandingan berdampingan yang sangat rapi:

                            ### ⚖️ Tabel Sandingan Pasal Lama vs. Pasal Baru
                            | Pasal / Bagian | Bunyi Ketentuan Lama (Dokumen 1) | Bunyi Ketentuan Baru (Dokumen 2) | Analisis Perubahan (Diubah / Ditambah / Dihapus) |
                            | :--- | :--- | :--- | :--- |
                            | [Misal: Pasal 4 ayat (2)] | [Ringkasan/kutipan bunyi pasal lama, atau tulis "Belum diatur sebelumnya" jika pasal sisipan] | [Ringkasan/kutipan bunyi pasal baru, atau tulis "Dihapus" jika dihapus] | [Jelaskan poin perubahannya secara jelas] |

                            3. Tambahkan bagian **Ringkasan Substansi Perubahan** dalam 3-5 poin di bawah tabel.

                            ---
                            PENTING: Di bagian PALING AKHIR responsmu, wajib sertakan blok JSON array dengan tag persis ```json_diff seperti berikut:
                            ```json_diff
                            [
                              {
                                "pasal": "Pasal ...",
                                "ketentuan_lama": "Isi ketentuan lama",
                                "ketentuan_baru": "Isi ketentuan baru",
                                "keterangan_perubahan": "Jelaskan apa yang diubah/ditambah/dihapus"
                              }
                            ]
                            ```
                            """

                            raw_diff, _ = kirim_pdf_ke_ai(
                                saved_api_key,
                                [file_lama.getvalue(), file_baru.getvalue()],
                                prompt_diff
                            )
                            clean_diff_md, diff_json = pisahkan_markdown_dan_json(raw_diff, "json_diff")

                            durasi_diff = round(time.perf_counter() - t_diff_start, 1)
                            st.session_state.diff_markdown = clean_diff_md
                            st.session_state.diff_excel_rows = diff_json if isinstance(diff_json, list) else []
                            st.toast(f"Perbandingan selesai dalam {durasi_diff} detik!", icon="✨")

                        except Exception as e:
                            st.error(f"Terjadi kesalahan saat membandingkan dokumen: {e}")

        if st.session_state.diff_markdown:
            st.divider()
            c_d1, c_d2 = st.columns(2)
            with c_d1:
                if st.session_state.diff_excel_rows:
                    diff_xlsx = buat_file_excel_diff(st.session_state.diff_excel_rows)
                    st.download_button(
                        label="📊 Unduh Sandingan Excel (.xlsx)",
                        data=diff_xlsx,
                        file_name="Sandingan_Pasal_Lama_vs_Baru.xlsx",
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        type="primary",
                        use_container_width=True
                    )
            with c_d2:
                diff_docx = buat_file_docx(st.session_state.diff_markdown)
                st.download_button(
                    label="📄 Unduh Sandingan Word (.docx)",
                    data=diff_docx,
                    file_name="Sandingan_Pasal_Lama_vs_Baru.docx",
                    mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                    use_container_width=True
                )

            st.markdown(st.session_state.diff_markdown)

# ==============================================================================
# TAB 5: RIWAYAT ANALISIS LOKAL
# ==============================================================================
with tab_riwayat:
    with st.container(border=True):
        st.subheader("🗂️ Arsip Riwayat Analisis Lokal")
        st.write("Seluruh dokumen yang pernah diproses tersimpan otomatis di sistem penyimpanan lokal sehingga dapat dibuka atau diunduh ulang kapan saja.")

        col_cari, col_master = st.columns([2, 1])
        with col_cari:
            kata_kunci = st.text_input("🔍 Cari riwayat berdasarkan Nomor, Tahun, Judul, atau Nama File:", placeholder="Ketik kata kunci pencarian...")

        data_riwayat = ambil_semua_riwayat(kata_kunci)

        with col_master:
            st.markdown("<br>", unsafe_allow_html=True)
            if data_riwayat:
                semua_json_valid = []
                for r in data_riwayat:
                    if r[7]:
                        try:
                            semua_json_valid.append(json.loads(r[7]))
                        except Exception:
                            pass
                if semua_json_valid:
                    master_excel = buat_file_excel_multi(semua_json_valid)
                    st.download_button(
                        label=f"📊 Unduh Master Excel ({len(semua_json_valid)} Data)",
                        data=master_excel,
                        file_name="Master_Rekap_JDIH_KabMalang.xlsx",
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        type="primary",
                        use_container_width=True
                    )

        st.divider()

        if not data_riwayat:
            st.info("Belum ada riwayat analisis tersimpan (atau tidak ada yang cocok dengan pencarian).")
        else:
            for row in data_riwayat:
                r_id, r_waktu, r_file, r_jenis, r_nomor, r_judul, r_md, r_json_str = row
                judul_expander = f"📌 [{r_waktu}] {r_jenis} {r_nomor} — {r_judul[:85]}..." if len(r_judul) > 85 else f"📌 [{r_waktu}] {r_jenis} {r_nomor} — {r_judul}"
                
                with st.expander(judul_expander):
                    st.caption(f"File Asli: `{r_file}`")
                    
                    c_r1, c_r2, c_r3 = st.columns([1.2, 1.2, 0.8])
                    with c_r1:
                        r_docx = buat_file_docx(r_md)
                        st.download_button(
                            label="📄 Unduh Word (.docx)",
                            data=r_docx,
                            file_name=f"Arsip_{r_file}.docx",
                            mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                            key=f"dl_docx_{r_id}",
                            use_container_width=True
                        )
                    with c_r2:
                        if r_json_str:
                            try:
                                r_dict = json.loads(r_json_str)
                                r_xlsx = buat_file_excel_multi([r_dict])
                                st.download_button(
                                    label="📊 Unduh Excel (.xlsx)",
                                    data=r_xlsx,
                                    file_name=f"Arsip_{r_file}.xlsx",
                                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                                    key=f"dl_xlsx_{r_id}",
                                    use_container_width=True
                                )
                            except Exception:
                                pass
                    with c_r3:
                        if st.button("🗑️ Hapus", key=f"del_{r_id}", use_container_width=True):
                            hapus_riwayat_by_id(r_id)
                            st.rerun()

                    st.markdown("---")
                    st.markdown(r_md)

# ==================== FOOTER RESMI ====================
st.markdown("""
<div class="custom-footer">
    © 2026 <span>FxYura Dokumen Legal AI Analisis</span> • Sistem Dokumentasi & Analisis Produk Hukum Cerdas
</div>
""", unsafe_allow_html=True)