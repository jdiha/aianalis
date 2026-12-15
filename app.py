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

# Cek apakah aplikasi berjalan di Streamlit Cloud (memiliki st.secrets)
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

# Jika dijalankan offline (lokal / .exe), siapkan file .env
if not IS_CLOUD:
    if not os.path.exists(dotenv_path):
        with open(dotenv_path, 'w') as f:
            f.write('GEMINI_API_KEY=""\nADMIN_PIN="123456"\n')
    load_dotenv(dotenv_path, override=True)

st.set_page_config(
    page_title="JDIH Kab Malang Dokumen Legal AI Analisis",
    page_icon="✦",
    layout="wide",
    initial_sidebar_state="expanded"
)

# ==================== CUSTOM CSS MODERN ALA GEMINI ====================
st.markdown("""
<style>
    @import url('https://fonts.googleapis.com/css2?family=Plus+Jakarta+Sans:wght@400;500;600;700&display=swap');

    html, body, [class*="css"] {
        font-family: 'Plus Jakarta Sans', -apple-system, BlinkMacSystemFont, sans-serif;
    }

    #MainMenu {visibility: hidden;}
    footer {visibility: hidden;}
    header[data-testid="stHeader"] {
        background: transparent;
    }

    .block-container {
        padding-top: 1.75rem !important;
        padding-bottom: 1.5rem !important;
    }

    section[data-testid="stSidebar"] {
        background-color: #f8fafd;
        border-right: 1px solid #e2e8f0;
    }
    section[data-testid="stSidebar"] .block-container {
        padding-top: 1.5rem !important;
        padding-bottom: 1.5rem !important;
    }

    .sidebar-brand {
        display: flex;
        align-items: center;
        gap: 10px;
        padding: 0.6rem 0.85rem;
        background: #ffffff;
        border-radius: 14px;
        border: 1px solid #e2e8f0;
        box-shadow: 0 2px 6px rgba(15, 23, 42, 0.03);
        margin-bottom: 1.1rem;
    }
    .gemini-sparkle {
        font-size: 1.45rem;
        background: linear-gradient(135deg, #4285f4, #9b72cb, #d96570);
        -webkit-background-clip: text;
        -webkit-text-fill-color: transparent;
        font-weight: 700;
    }
    .brand-text-main {
        font-size: 0.92rem;
        font-weight: 700;
        color: #1e293b;
        line-height: 1.2;
    }
    .brand-text-sub {
        font-size: 0.72rem;
        color: #64748b;
        font-weight: 500;
    }

    .sidebar-section-label {
        font-size: 0.72rem;
        font-weight: 700;
        text-transform: uppercase;
        letter-spacing: 0.06em;
        color: #64748b;
        margin: 0.75rem 0 0.4rem 0.2rem;
    }

    .gemini-hero {
        background: linear-gradient(120deg, #f0f4f9 0%, #eef2ff 55%, #fdf2f8 100%);
        padding: 1.05rem 1.5rem;
        border-radius: 16px;
        margin-bottom: 1rem;
        border: 1px solid #e0e7ff;
        display: flex;
        flex-direction: column;
        justify-content: center;
    }
    .gemini-badge {
        display: inline-flex;
        align-items: center;
        gap: 5px;
        background: #ffffff;
        color: #1d4ed8;
        font-size: 0.72rem;
        font-weight: 600;
        padding: 0.2rem 0.7rem;
        border-radius: 999px;
        border: 1px solid #dbeafe;
        margin-bottom: 0.4rem;
        width: fit-content;
        box-shadow: 0 1px 2px rgba(0,0,0,0.03);
    }
    .gemini-hero-title {
        font-size: 1.42rem !important;
        font-weight: 700 !important;
        margin: 0 0 0.25rem 0 !important;
        padding: 0 !important;
        background: linear-gradient(90deg, #1a73e8 0%, #6366f1 45%, #a855f7 80%, #ec4899 100%);
        -webkit-background-clip: text;
        -webkit-text-fill-color: transparent;
        letter-spacing: -0.02em;
        line-height: 1.25 !important;
    }
    .gemini-hero-subtitle {
        font-size: 0.84rem;
        color: #475569;
        margin: 0;
        line-height: 1.4;
    }

    div.stButton > button[kind="primary"],
    div.stDownloadButton > button[kind="primary"] {
        background: linear-gradient(135deg, #1a73e8 0%, #6366f1 100%);
        color: white;
        border: none;
        border-radius: 12px;
        font-weight: 600;
        padding: 0.55rem 1.1rem;
        box-shadow: 0 3px 10px rgba(26, 115, 232, 0.22);
        transition: all 0.2s ease;
    }
    div.stButton > button[kind="primary"]:hover,
    div.stDownloadButton > button[kind="primary"]:hover {
        background: linear-gradient(135deg, #1557b0 0%, #4f46e5 100%);
        box-shadow: 0 5px 14px rgba(26, 115, 232, 0.32);
        transform: translateY(-1px);
    }

    div.stButton > button[kind="secondary"],
    div.stDownloadButton > button[kind="secondary"] {
        border-radius: 12px;
        border: 1px solid #cbd5e1;
        background-color: #ffffff;
        color: #1e293b;
        font-weight: 500;
    }
    div.stButton > button[kind="secondary"]:hover,
    div.stDownloadButton > button[kind="secondary"]:hover {
        border-color: #6366f1;
        color: #4f46e5;
        background-color: #f8fafc;
    }

    button[data-baseweb="tab"] {
        font-weight: 600;
        font-size: 0.88rem;
        border-radius: 10px 10px 0 0;
        padding: 0.5rem 0.9rem;
    }

    .custom-footer {
        margin-top: 2.5rem;
        padding: 1.1rem 1rem;
        border-top: 1px solid #e2e8f0;
        text-align: center;
        color: #64748b;
        font-size: 0.83rem;
        font-weight: 500;
    }
    .custom-footer span {
        background: linear-gradient(90deg, #1a73e8, #9b72cb);
        -webkit-background-clip: text;
        -webkit-text-fill-color: transparent;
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
    "nama_file_terakhir": "",
    "model_digunakan": "",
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
    <div class="gemini-hero" style="max-width: 540px; margin: 2rem auto 1.2rem auto; text-align: center; align-items: center;">
        <div class="gemini-badge">✦ Dokumentasi Hukum JDIH Kab. Malang</div>
        <div class="gemini-hero-title">JDIH Kab Malang Dokumen Legal AI Analisis</div>
        <p class="gemini-hero-subtitle">Portal Akses Web • Silakan masukkan kode akses internal untuk melanjutkan.</p>
    </div>
    """, unsafe_allow_html=True)

    col_sp1, col_login, col_sp2 = st.columns([1, 1.2, 1])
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

# ==================== FUNGSI HELPER AI & DOKUMEN ====================
def potong_pdf(file_bytes, hal_awal, hal_akhir):
    reader = PdfReader(io.BytesIO(file_bytes))
    writer = PdfWriter()
    for i in range(hal_awal - 1, hal_akhir):
        writer.add_page(reader.pages[i])
    output_stream = io.BytesIO()
    writer.write(output_stream)
    return output_stream.getvalue()

def panggil_gemini_dengan_fallback(client, contents_list):
    daftar_model = ["gemini-3.5-flash-lite", "gemini-3.5-flash", "gemini-3.0-flash"]
    error_terakhir = None
    for nama_model in daftar_model:
        for _ in range(2):
            try:
                resp = client.models.generate_content(
                    model=nama_model,
                    contents=contents_list
                )
                return resp.text, nama_model
            except Exception as e:
                error_terakhir = e
                err_str = str(e)
                if "503" in err_str or "UNAVAILABLE" in err_str or "429" in err_str:
                    time.sleep(2)
                    continue
                elif "404" in err_str or "NOT_FOUND" in err_str:
                    break
                else:
                    raise e
    raise error_terakhir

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

# ==================== FUNGSI EXPORT EXCEL & WORD ====================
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
    PENTING: Di bagian PALING AKHIR responsmu, wajib sertakan satu blok data terstruktur dengan tag persis ```json_excel berisi 13 key berikut (isi "-" jika bagian tersebut tidak tercantum di halaman PDF yang diproses):
    ```json_excel
    {
      "jenis_peraturan": "Isi jenis peraturan, misal: Peraturan Bupati Malang",
      "nomor_tahun": "Isi nomor dan tahun, misal: Nomor 4 Tahun 2026",
      "tentang_judul": "Isi judul lengkap setelah kata TENTANG",
      "abstrak_kombinasi": "Susun 1 paragraf abstrak kombinasi yang menggabungkan seluruh poin Menimbang (huruf a + b + dst.) tanpa kata 'bahwa'",
      "silsilah_perubahan": "Tuliskan urutan kronologis mulai dari Peraturan Induk, Perubahan Pertama, Perubahan Kedua, dst. hingga dokumen ini (pisahkan tiap tingkat dengan baris baru, atau isi 'Peraturan Induk / Baru' jika tidak ada riwayat perubahan)",
      "peraturan_dicabut": "Daftarkan peraturan yang dicabut beserta nomor Berita/Lembaran Daerahnya secara rapi (pisahkan dengan baris baru jika lebih dari satu, atau isi 'Tidak ada' jika tidak mencabut peraturan lain)",
      "status_utama": "Pilih salah satu: Berlaku / Tidak Berlaku / Tidak Memiliki Daya Guna / Selesai Dilaksanakan",
      "label_relasi": "Pilih label relasi yang sesuai: Mencabut / Mencabut Sebagian / Dicabut / Dicabut Sebagian / Mengubah / Diubah / Menetapkan Baru",
      "peraturan_terkait": "Sebutkan nama, nomor, dan tahun peraturan induk/terkait yang diubah atau dicabut",
      "ditetapkan_di_tanggal": "Isi tempat dan tanggal penetapan, misal: Malang, 12 Januari 2026",
      "diundangkan_di_tanggal": "Isi tempat dan tanggal pengundangan, misal: Malang, 12 Januari 2026",
      "nomor_lembaran_berita_daerah": "Isi nomor Lembaran/Berita Daerah, misal: Berita Daerah Kabupaten Malang Tahun 2026 Nomor 4/D",
      "nomor_register": "Isi teks utuh Nomor Register jika tercantum, contoh: NOMOR REGISTER PERATURAN DAERAH KABUPATEN MALANG NOMOR 51-3/2023 (atau 'Tidak tercantum')"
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
        | **Perubahan Kedua** | [Nomor & Tahun Perubahan II] | [Judul Perubahan II] | [Nomor Berita/Lembaran Daerah jika ada] |
        | **Perubahan Ketiga** | [Nomor & Tahun Perubahan III] | [Judul Perubahan III] | [Nomor Berita/Lembaran Daerah jika ada] |
        | **Perubahan Terakhir (Dokumen Ini)** | [Nomor & Tahun Dokumen Ini] | [Judul Dokumen Ini] | [Nomor Berita/Lembaran Daerah jika ada] |
        *(Sesuaikan jumlah baris tabel dengan tingkat perubahan yang sebenarnya tercantum di dalam dokumen).*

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
        *(Tambahkan huruf c, d, dst. jika ada)*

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
        *(Sesuaikan jumlah baris dengan riwayat perubahan aktual yang tercantum di dalam dokumen).*

        ---

        ### 3. ⚖️ Konsiderans (Menimbang) & Abstraksinya
        **Rincian Poin Menimbang:**
        * **Huruf a:** [Isi poin a]
        * **Huruf b:** [Isi poin b]
        *(Tambahkan huruf berikutnya jika ada)*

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
        *(Jika tidak ada peraturan yang dicabut, tuliskan: "Tidak ada peraturan yang dicabut; peraturan ini bersifat mengubah/melaksanakan peraturan sebelumnya.")*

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

# ==================== SIDEBAR KONFIGURASI ALA GEMINI ====================
with st.sidebar:
    st.markdown("""
    <div class="sidebar-brand">
        <span class="gemini-sparkle">✦</span>
        <div>
            <div class="brand-text-main">JDIH Kab. Malang</div>
            <div class="brand-text-sub">Dokumen Legal AI Engine</div>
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

# ==================== HEADER BANNER RAMPING & PROPORSIONAL ====================
st.markdown("""
<div class="gemini-hero">
    <div class="gemini-badge">✦ Dokumentasi Hukum JDIH Kab. Malang</div>
    <div class="gemini-hero-title">JDIH Kab Malang Dokumen Legal AI Analisis</div>
    <p class="gemini-hero-subtitle">Ekstraksi otomatis metadata produk hukum, pelacakan silsilah perubahan, penyandingan pasal lama vs. baru, serta ekspor ke Word & Excel.</p>
</div>
""", unsafe_allow_html=True)

# ==================== 4 TAB PEKERJAAN UTAMA ====================
tab_tunggal, tab_batch, tab_diff, tab_riwayat = st.tabs([
    "✦ 1. Analisis Tunggal & Chat PDF",
    "📚 2. Batch Banyak PDF → 1 Excel",
    "⚖️ 3. Sandingkan Pasal (Lama vs Baru)",
    "🗂️ 4. Riwayat Analisis Lokal"
])

# ==============================================================================
# TAB 1: ANALISIS TUNGGAL & CHAT DOKUMEN
# ==============================================================================
with tab_tunggal:
    col_kiri, col_kanan = st.columns([1, 1.48], gap="large")

    with col_kiri:
        with st.container(border=True):
            st.subheader("1. Unggah Dokumen PDF")
            uploaded_file = st.file_uploader("Pilih atau seret file PDF ke sini", type=["pdf"], key="single_pdf", label_visibility="collapsed")

            if uploaded_file is not None:
                file_bytes = uploaded_file.getvalue()
                try:
                    reader = PdfReader(io.BytesIO(file_bytes))
                    total_halaman = len(reader.pages)
                    st.caption(f"📑 **File Terpilih:** `{uploaded_file.name}` • **{total_halaman} Halaman**")

                    st.divider()
                    st.subheader("2. Pilih Jangkauan Halaman")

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
                            hal_awal = st.number_input("Dari Hal:", min_value=1, max_value=total_halaman, value=1, key="s_awal")
                        with c_hal2:
                            hal_akhir = st.number_input("Sampai Hal:", min_value=hal_awal, max_value=total_halaman, value=default_akhir, key="s_akhir")

                    st.markdown("")
                    if st.button("✦ Mulai Analisis Dokumen", type="primary", use_container_width=True, key="btn_single"):
                        if not saved_api_key:
                            st.error("Konfigurasi sistem belum diatur.")
                        elif hal_awal > hal_akhir:
                            st.error("Halaman awal tidak boleh lebih besar dari halaman akhir.")
                        else:
                            with st.spinner(f"Menganalisis halaman {hal_awal}–{hal_akhir}..."):
                                tmp_path = None
                                gemini_file = None
                                try:
                                    pdf_siap_kirim = potong_pdf(file_bytes, hal_awal, hal_akhir) if mode_halaman == "Rentang Halaman Tertentu" else file_bytes
                                    client = genai.Client(api_key=saved_api_key)

                                    with tempfile.NamedTemporaryFile(delete=False, suffix=".pdf") as tmp_file:
                                        tmp_file.write(pdf_siap_kirim)
                                        tmp_path = tmp_file.name

                                    gemini_file = client.files.upload(file=tmp_path)

                                    if mode_dokumen == "⚖️ Produk Hukum":
                                        prompt = build_prompt_produk_hukum(submode_hukum, sumber_menimbang)
                                    else:
                                        prompt = f"""
                                        Baca dan analisis dokumen PDF ini secara menyeluruh (halaman {hal_awal} sampai {hal_akhir}).
                                        Berikan output dalam {bahasa_output}:
                                        1. **POIN-POIN PENTING**: Ekstrak 5 hingga 10 poin paling krusial dalam bentuk bullet points.
                                        2. **ABSTRAK**: Susun paragraf abstrak yang koheren (150-250 kata) dengan gaya bahasa {gaya_abstrak}.
                                        """

                                    pdf_part = types.Part.from_bytes(
                                        data=pdf_siap_kirim,
                                        mime_type="application/pdf"
                                    )
                                    raw_response, model_terpakai = panggil_gemini_dengan_fallback(client, [pdf_part, prompt])
                                    clean_md, excel_json = pisahkan_markdown_dan_json(raw_response, "json_excel")

                                    st.session_state.hasil_analisis = clean_md
                                    st.session_state.data_excel_json = excel_json
                                    st.session_state.nama_file_terakhir = uploaded_file.name
                                    st.session_state.model_digunakan = model_terpakai
                                    st.session_state.pdf_bytes_aktif = file_bytes
                                    st.session_state.chat_history = []

                                    simpan_ke_riwayat(uploaded_file.name, clean_md, excel_json)
                                    st.toast("Selesai & tersimpan otomatis ke Riwayat!", icon="✦")

                                except Exception as e:
                                    st.error(f"Terjadi kesalahan saat memproses dokumen: {e}")
                                finally:
                                    if tmp_path and os.path.exists(tmp_path):
                                        os.remove(tmp_path)
                                    if gemini_file:
                                        try:
                                            client.files.delete(name=gemini_file.name)
                                        except Exception:
                                            pass
                except Exception as e:
                    st.error(f"Gagal membaca struktur PDF: {e}")

    with col_kanan:
        with st.container(border=True):
            st.subheader("3. Hasil Ekstraksi, Ekspor & Tanya Jawab")
            
            if st.session_state.hasil_analisis:
                if st.session_state.model_digunakan:
                    st.caption(f"✦ Diproses dengan `{st.session_state.model_digunakan}` • Otomatis tersimpan di Tab Riwayat")

                docx_bytes = buat_file_docx(st.session_state.hasil_analisis)

                if st.session_state.data_excel_json:
                    excel_bytes = buat_file_excel_multi([st.session_state.data_excel_json])
                    c_dl1, c_dl2, c_dl3 = st.columns(3)
                    with c_dl1:
                        st.download_button(
                            label="📊 Unduh Excel (.xlsx)",
                            data=excel_bytes,
                            file_name=f"Metadata_{st.session_state.nama_file_terakhir}.xlsx",
                            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                            type="primary",
                            use_container_width=True
                        )
                    with c_dl2:
                        st.download_button(
                            label="📄 Unduh Word (.docx)",
                            data=docx_bytes,
                            file_name=f"Abstrak_{st.session_state.nama_file_terakhir}.docx",
                            mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                            use_container_width=True
                        )
                    with c_dl3:
                        st.download_button(
                            label="📝 Unduh MD (.md)",
                            data=st.session_state.hasil_analisis,
                            file_name=f"Abstrak_{st.session_state.nama_file_terakhir}.md",
                            mime="text/markdown",
                            use_container_width=True
                        )
                else:
                    c_dl1, c_dl2 = st.columns(2)
                    with c_dl1:
                        st.download_button(
                            label="📄 Unduh Word (.docx)",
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

                st.divider()

                sub_tabs = st.tabs([
                    "👁️ Tampilan Terformat",
                    "💬 Tanya Jawab Isi PDF",
                    "📊 Preview Excel",
                    "📋 Copy-Paste"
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
                                with st.spinner("Mencari jawaban di dalam dokumen PDF..."):
                                    tmp_chat_path = None
                                    gem_chat_file = None
                                    try:
                                        client = genai.Client(api_key=saved_api_key)
                                        with tempfile.NamedTemporaryFile(delete=False, suffix=".pdf") as tf:
                                            tf.write(st.session_state.pdf_bytes_aktif)
                                            tmp_chat_path = tf.name

                                        gem_chat_file = client.files.upload(file=tmp_chat_path)
                                        prompt_chat = f"""
                                        Kamu adalah asisten ahli analisis produk hukum JDIH Kabupaten Malang. Jawab pertanyaan pengguna berikut secara akurat, rinci, dan hanya berdasarkan isi dokumen PDF terlampir. Sebutkan nomor Pasal, Ayat, atau Lampiran tempat jawaban ditemukan.

                                        Pertanyaan Pengguna: {pertanyaan_user}
                                        """
                                        jawaban_ai, _ = panggil_gemini_dengan_fallback(client, [gem_chat_file, prompt_chat])
                                        st.markdown(jawaban_ai)
                                        st.session_state.chat_history.append({"role": "assistant", "content": jawaban_ai})
                                    except Exception as e:
                                        st.error(f"Gagal menjawab: {e}")
                                    finally:
                                        if tmp_chat_path and os.path.exists(tmp_chat_path):
                                            os.remove(tmp_chat_path)
                                        if gem_chat_file:
                                            try:
                                                client.files.delete(name=gem_chat_file.name)
                                            except Exception:
                                                pass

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
                        st.table(preview_rows)
                    else:
                        st.info("Data tabel Excel hanya tersedia untuk mode Produk Hukum.")

                with sub_tabs[3]:
                    st.code(st.session_state.hasil_analisis, language="markdown")
            else:
                st.info("👈 Silakan unggah dokumen PDF di panel sebelah kiri dan klik **✦ Mulai Analisis Dokumen**.")

# ==============================================================================
# TAB 2: BATCH PROCESSING (BANYAK PDF SEKALIGUS -> 1 EXCEL REKAP)
# ==============================================================================
with tab_batch:
    with st.container(border=True):
        st.subheader("📚 Ekstraksi Massal (Batch Processing ke 1 File Excel)")
        st.write("Unggah beberapa file PDF produk hukum sekaligus. Sistem akan mengekstrak seluruh 13 kolom metadata masing-masing dokumen dan menggabungkannya ke dalam **1 file Excel rekapitulasi**.")

        batch_files = st.file_uploader(
            "Pilih banyak file PDF sekaligus (Ctrl+A atau blok beberapa file):",
            type=["pdf"],
            accept_multiple_files=True,
            key="batch_uploader"
        )

        if batch_files:
            st.info(f"📂 Terpilih **{len(batch_files)} file PDF** siap diproses.")
            if st.button(f"✦ Proses Semua ({len(batch_files)} File PDF) Sekarang", type="primary", key="btn_batch"):
                if not saved_api_key:
                    st.error("Konfigurasi sistem belum diatur.")
                else:
                    hasil_batch = []
                    progress_bar = st.progress(0)
                    status_text = st.empty()
                    client = genai.Client(api_key=saved_api_key)

                    for idx, f_obj in enumerate(batch_files):
                        status_text.markdown(f"⏳ Memproses ({idx + 1}/{len(batch_files)}): **`{f_obj.name}`** ...")
                        tmp_b_path = None
                        gem_b_file = None
                        try:
                            with tempfile.NamedTemporaryFile(delete=False, suffix=".pdf") as tf:
                                tf.write(f_obj.getvalue())
                                tmp_b_path = tf.name

                            gem_b_file = client.files.upload(file=tmp_b_path)
                            prompt_batch = build_prompt_produk_hukum(
                                "Lengkap Terstruktur (JDIH, Silsilah & Pencabutan)",
                                "Kombinasi (Huruf a + b + dst.)"
                            )
                            raw_res, _ = panggil_gemini_dengan_fallback(client, [gem_b_file, prompt_batch])
                            clean_md, ex_json = pisahkan_markdown_dan_json(raw_res, "json_excel")

                            if ex_json:
                                hasil_batch.append(ex_json)
                                simpan_ke_riwayat(f_obj.name, clean_md, ex_json)
                            else:
                                hasil_batch.append({
                                    "jenis_peraturan": "Gagal Parse",
                                    "tentang_judul": f_obj.name
                                })
                        except Exception as e:
                            hasil_batch.append({
                                "jenis_peraturan": f"Error: {str(e)[:40]}",
                                "tentang_judul": f_obj.name
                            })
                        finally:
                            if tmp_b_path and os.path.exists(tmp_b_path):
                                os.remove(tmp_b_path)
                            if gem_b_file:
                                try:
                                    client.files.delete(name=gem_b_file.name)
                                except Exception:
                                    pass

                        progress_bar.progress((idx + 1) / len(batch_files))

                    st.session_state.batch_results = hasil_batch
                    status_text.success(f"✅ Selesai memproses {len(batch_files)} dokumen! Seluruh data juga telah disimpan ke Tab Riwayat.")

        if st.session_state.batch_results:
            st.divider()
            rekap_excel_bytes = buat_file_excel_multi(st.session_state.batch_results)
            tgl_skrg = datetime.now().strftime("%Y%m%d_%H%M")
            st.download_button(
                label=f"📊 Unduh Rekap Gabungan Excel ({len(st.session_state.batch_results)} Dokumen) (.xlsx)",
                data=rekap_excel_bytes,
                file_name=f"Rekap_Batch_JDIH_{tgl_skrg}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                type="primary",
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
# TAB 3: SANDINGKAN PASAL (PERATURAN LAMA VS PERATURAN BARU)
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
            if st.button("✦ Bandingkan & Sandingkan Pasal Sekarang", type="primary", use_container_width=True, key="btn_diff"):
                if not saved_api_key:
                    st.error("Konfigurasi sistem belum diatur.")
                else:
                    with st.spinner("Membaca kedua dokumen dan menyandingkan bunyi pasal lama vs pasal baru..."):
                        tmp_lama, tmp_baru = None, None
                        gem_lama, gem_baru = None, None
                        try:
                            client = genai.Client(api_key=saved_api_key)
                            with tempfile.NamedTemporaryFile(delete=False, suffix=".pdf") as t1:
                                t1.write(file_lama.getvalue())
                                tmp_lama = t1.name
                            with tempfile.NamedTemporaryFile(delete=False, suffix=".pdf") as t2:
                                t2.write(file_baru.getvalue())
                                tmp_baru = t2.name

                            gem_lama = client.files.upload(file=tmp_lama)
                            gem_baru = client.files.upload(file=tmp_baru)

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

                            raw_diff, _ = panggil_gemini_dengan_fallback(client, [gem_lama, gem_baru, prompt_diff])
                            clean_diff_md, diff_json = pisahkan_markdown_dan_json(raw_diff, "json_diff")

                            st.session_state.diff_markdown = clean_diff_md
                            st.session_state.diff_excel_rows = diff_json if isinstance(diff_json, list) else []
                            st.toast("Perbandingan pasal selesai!", icon="✦")

                        except Exception as e:
                            st.error(f"Terjadi kesalahan saat membandingkan dokumen: {e}")
                        finally:
                            for p in [tmp_lama, tmp_baru]:
                                if p and os.path.exists(p):
                                    os.remove(p)
                            for gf in [gem_lama, gem_baru]:
                                if gf:
                                    try:
                                        client.files.delete(name=gf.name)
                                    except Exception:
                                        pass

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
# TAB 4: RIWAYAT ANALISIS LOKAL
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