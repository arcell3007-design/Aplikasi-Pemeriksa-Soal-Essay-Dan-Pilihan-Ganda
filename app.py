import difflib
import io
import json
import os
import re
import time
from pathlib import Path
import pandas as pd
import pypdf
import streamlit as st
from google import genai
from google.genai import types
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from pydantic import BaseModel, Field

KEY_FILE = Path(__file__).with_name("api_key.txt")


def muat_api_key_tersimpan() -> str:
    if KEY_FILE.exists():
        return KEY_FILE.read_text(encoding="utf-8").strip()
    return os.getenv("GEMINI_API_KEY", "").strip()


def simpan_api_key(key_baru: str) -> None:
    KEY_FILE.write_text(key_baru.strip(), encoding="utf-8")


def hapus_api_key() -> None:
    if KEY_FILE.exists():
        KEY_FILE.unlink()


def parse_daftar_nama(teks_nama: str) -> list[str]:
    if not teks_nama or not teks_nama.strip():
        return []
    potongan = re.split(r"[\n,;]+", teks_nama)
    hasil = []
    for p in potongan:
        bersih = re.sub(r"^\d+[\.\)\-\s]+", "", p.strip())
        if bersih:
            hasil.append(bersih)
    return hasil


def cocokkan_nama_target(nama_terbaca: str, daftar_target: list[str]) -> tuple[bool, str]:
    if not daftar_target:
        return True, nama_terbaca

    nama_clean = re.sub(r"[^a-z0-9\s]", "", nama_terbaca.lower()).strip()
    if not nama_clean or nama_clean == "tidak tercantum":
        return False, nama_terbaca

    for target in daftar_target:
        target_clean = re.sub(r"[^a-z0-9\s]", "", target.lower()).strip()
        if not target_clean:
            continue
        if target_clean in nama_clean or nama_clean in target_clean:
            return True, target
        rasio = difflib.SequenceMatcher(None, nama_clean, target_clean).ratio()
        if rasio >= 0.72:
            return True, target

    return False, nama_terbaca


def rapikan_nama_ke_absen(nama_terbaca: str, daftar_absen: list[str]) -> tuple[str, int]:
    if not daftar_absen:
        return nama_terbaca, 9999

    nama_clean = re.sub(r"[^a-z0-9\s]", "", nama_terbaca.lower()).strip()
    if not nama_clean or nama_clean == "tidak tercantum":
        return nama_terbaca, 9999

    best_idx = 9999
    best_nama = nama_terbaca
    best_score = 0.0

    for idx, absen_nama in enumerate(daftar_absen):
        absen_clean = re.sub(r"[^a-z0-9\s]", "", absen_nama.lower()).strip()
        if not absen_clean:
            continue
        if absen_clean == nama_clean or absen_clean in nama_clean or nama_clean in absen_clean:
            return absen_nama, idx
        skor = difflib.SequenceMatcher(None, nama_clean, absen_clean).ratio()
        if skor > best_score:
            best_score = skor
            best_idx = idx
            best_nama = absen_nama

    if best_score >= 0.72:
        return best_nama, best_idx
    return nama_terbaca, 9999


def buat_excel_rapi(df: pd.DataFrame, sheet_title: str = "Rekap Nilai") -> bytes:
    wb = Workbook()
    ws = wb.active
    ws.title = sheet_title[:31] if sheet_title else "Rekap Nilai"

    headers_upper = [str(col).upper() for col in df.columns]
    ws.append(headers_upper)

    header_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    header_fill = PatternFill(start_color="005A43", end_color="005A43", fill_type="solid")
    thin_side = Side(border_style="thin", color="CBD5E1")
    cell_border = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)

    for col_idx in range(1, len(headers_upper) + 1):
        cell = ws.cell(row=1, column=col_idx)
        cell.font = header_font
        cell.fill = header_fill
        cell.border = cell_border
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

    ws.row_dimensions[1].height = 26

    for row_tuple in df.itertuples(index=False, name=None):
        ws.append(list(row_tuple))

    for row_idx in range(2, ws.max_row + 1):
        max_lines_in_row = 1
        for col_idx in range(1, ws.max_column + 1):
            cell = ws.cell(row=row_idx, column=col_idx)
            val_str = "" if cell.value is None else str(cell.value)
            col_name = headers_upper[col_idx - 1]

            if "NILAI" in col_name:
                cell.alignment = Alignment(horizontal="center", vertical="center")
                cell.number_format = "0"
            elif "TOTAL POIN" in col_name or "STATUS" in col_name or col_name == "NO":
                cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            else:
                cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)

            cell.font = Font(name="Calibri", size=11, bold=False, color="0F172A")
            cell.border = cell_border

            line_count = max(1, len(val_str.splitlines()))
            if line_count > max_lines_in_row:
                max_lines_in_row = line_count

        ws.row_dimensions[row_idx].height = max(22, max_lines_in_row * 18)

    for col_idx in range(1, ws.max_column + 1):
        col_letter = get_column_letter(col_idx)
        max_len = 0
        for row_idx in range(1, ws.max_row + 1):
            v = ws.cell(row=row_idx, column=col_idx).value
            v_str = "" if v is None else str(v)
            longest_line = max((len(line) for line in v_str.splitlines()), default=0)
            if longest_line > max_len:
                max_len = longest_line
        ws.column_dimensions[col_letter].width = min(max(max_len + 5, 10), 85)

    ws.freeze_panes = "A2"

    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


class HasilNomor(BaseModel):
    nomor: int = Field(description="Nomor soal")
    jenis_soal: str = Field(description="Pilihan Ganda atau Essay")
    jawaban_peserta: str = Field(
        default="-",
        description="Opsi PG (A/B/C/D/E) atau ringkasan jawaban tulisan tangan siswa",
    )
    kunci_jawaban: str = Field(default="-", description="Kunci/intisari jawaban benar")
    status: str = Field(
        description="Benar / Cocok, Cukup Mendekati, Kurang Cocok, Salah / Tidak Cocok, atau Perlu Cek Guru (Tulisan Samar)"
    )
    tulisan_jelas: bool = Field(
        default=True,
        description="False jika tulisan tangan pada nomor ini samar, terpotong, atau sulit dibaca",
    )
    poin_didapat: float = Field(description="Poin yang diperoleh sesuai bobot soal tersebut")
    poin_maksimal: float = Field(description="Bobot poin maksimal untuk nomor soal tersebut")
    catatan_singkat: str = Field(description="Alasan penilaian atau keterangan jika tulisan samar")


class EvaluasiLembar(BaseModel):
    halaman_kosong: bool = Field(
        default=False,
        description="True jika halaman ini kosong, buram total, atau tidak ada jawaban siswa",
    )
    nama_peserta: str = Field(default="Tidak tercantum", description="Nama siswa/peserta pada lembar ini")
    ringkasan_umum: str = Field(description="Ringkasan singkat hasil pemeriksaan siswa ini")
    detail_soal: list[HasilNomor]
    total_poin_didapat: float
    total_poin_maksimal: float
    nilai_skala_100: float


class EvaluasiMultiPeserta(BaseModel):
    daftar_peserta: list[EvaluasiLembar] = Field(
        description="Daftar hasil evaluasi tiap siswa yang ditemukan pada lembar/bagian ini"
    )


st.set_page_config(
    page_title="Pemeriksa Soal - PONPES AR-RAHMAN DDI GALLA RAYA",
    page_icon="📝",
    layout="wide",
)

st.markdown("""
<style>
    @import url('https://fonts.googleapis.com/css2?family=Plus+Jakarta+Sans:wght@400;500;600;700;800&display=swap');
    
    html, body, [data-testid="stAppViewContainer"], .stMarkdown {
        font-family: 'Plus Jakarta Sans', sans-serif;
        background-color: #F8FAFC !important;
    }
    
    .kop-madrasah {
        background-color: #005A43;
        color: #FFFFFF;
        text-align: center;
        padding: 24px 20px;
        border-radius: 12px;
        margin-bottom: 22px;
        border: 1px solid #004432;
        box-shadow: 0 4px 12px rgba(0, 90, 67, 0.15);
    }
    .kop-sub {
        font-size: 11.5px;
        letter-spacing: 2px;
        font-weight: 700;
        margin: 0;
        color: #A3E2D1;
        text-transform: uppercase;
    }
    .kop-title {
        font-size: 22px;
        font-weight: 800;
        margin: 4px 0 2px 0;
        letter-spacing: 0.5px;
        color: #FFFFFF;
        text-transform: uppercase;
    }
    .kop-kec {
        font-size: 13px;
        font-weight: 600;
        margin: 0 0 14px 0;
        color: #D1FAE5;
        letter-spacing: 1px;
    }
    .kop-line {
        border-top: 1.5px solid rgba(255, 255, 255, 0.65);
        margin: 10px auto;
        width: 90%;
    }
    .kop-alamat {
        font-size: 10px;
        color: #D1FAE5;
        margin-top: 6px;
        font-weight: 400;
    }

    .section-card {
        background: #FFFFFF;
        padding: 20px;
        border-radius: 12px;
        border: 1px solid #E2E8F0;
        margin-bottom: 18px;
        box-shadow: 0 2px 6px rgba(0, 0, 0, 0.03);
    }

    div[data-testid="stMarkdownContainer"] p {
        font-size: 12px;
        font-weight: 600;
        color: #0F172A;
        margin-bottom: 4px;
    }

    button[kind="primary"] {
        background-color: #005A43 !important;
        color: #FFFFFF !important;
        font-weight: 700 !important;
        border-radius: 6px !important;
        border: 1.5px solid #004432 !important;
        box-shadow: 0 2px 6px rgba(0, 90, 67, 0.25) !important;
    }
    button[kind="primary"]:hover {
        background-color: #004432 !important;
    }

    button[kind="secondary"] {
        background-color: #FFFFFF !important;
        color: #0F172A !important;
        font-weight: 700 !important;
        border-radius: 4px !important;
        border: 1.5px solid #334155 !important;
        padding: 2px 6px !important;
        min-height: 34px !important;
    }
    button[kind="secondary"]:hover {
        background-color: #ECFDF5 !important;
        border-color: #005A43 !important;
        color: #005A43 !important;
    }

    .nomor-ljk {
        font-weight: 700;
        font-size: 13px;
        color: #0F172A;
        padding-top: 6px;
        text-align: right;
    }

    .daftar-title {
        color: #005A43;
        font-size: 18px;
        font-weight: 700;
        margin-top: 15px;
        margin-bottom: 12px;
        border-bottom: 2px solid #E2E8F0;
        padding-bottom: 6px;
    }
</style>
""", unsafe_allow_html=True)

st.markdown("""
<div class="kop-madrasah">
    <p class="kop-sub">MADRASAH ALIYAH</p>
    <h1 class="kop-title">PONPES AR-RAHMAN DDI GALLA RAYA</h1>
    <p class="kop-kec">KEC. MANDALLE KAB. PANGKEP</p>
    <div class="kop-line"></div>
    <p class="kop-alamat">Jl. Pendidikan Galla Raya, Desa Coppo Tompong, Kec. Mandalle, Kab. Pangkep · HP. 0823 4498 4535</p>
</div>
""", unsafe_allow_html=True)

if "api_key_input" not in st.session_state:
    st.session_state["api_key_input"] = muat_api_key_tersimpan()
if "hasil_evaluasi_tersimpan" not in st.session_state:
    st.session_state["hasil_evaluasi_tersimpan"] = []

st.markdown('<div class="section-card">', unsafe_allow_html=True)
col1, col2, col3, col4, col5 = st.columns([1.8, 1.0, 1.8, 1.7, 1.8])

with col1:
    st.markdown("**KELAS / SHEET :**")
    kelas_pilihan = st.selectbox(
        "Pilih Kelas",
        options=["X AZ-ZAHRAWI", "X MIA AL-BATTANI", "X IIS", "XI MIA", "XII MIA"],
        label_visibility="collapsed",
    )

with col2:
    st.markdown("**TOTAL SOAL :**")
    jumlah_soal = st.number_input(
        "Total soal",
        min_value=1,
        max_value=60,
        value=6,
        step=1,
        label_visibility="collapsed",
    )

with col3:
    st.markdown("**BENTUK SOAL :**")
    bentuk_soal = st.selectbox(
        "Bentuk Soal",
        options=[
            "Essay Saja",
            "Pilihan Ganda Saja",
            "Campuran (Pilihan Ganda + Essay)",
        ],
        label_visibility="collapsed",
    )

with col4:
    st.markdown("**SUMBER PENILAIAN :**")
    sumber_jawaban = st.selectbox(
        "Sumber Jawaban",
        options=["AI Otomatis + Koreksi Manual", "Manual Penuh (Tanpa AI)"],
        label_visibility="collapsed",
    )

with col5:
    st.markdown("**MODEL & SIKAP NILAI :**")
    if "AI" in sumber_jawaban:
        model_name = st.selectbox(
            "Pilih Model AI",
            options=["gemini-3.5-flash-lite", "gemini-2.5-flash", "gemini-2.5-flash-lite"],
            label_visibility="collapsed",
        )
        toleransi_mode = st.selectbox(
            "Mode Penilaian",
            options=["Toleran (Mendekati Inti & Tulisan Samar)", "Ketat (Tepat Konsep)"],
            label_visibility="collapsed",
        )
    else:
        model_name = "gemini-2.5-flash-lite"
        toleransi_mode = "Manual"
        st.caption("Mode **Manual**: isi jawaban & poin siswa langsung di bawah.")

mode_isi_pdf = "1 File = 1 Peserta"
halaman_per_batch = 1
target_nama_input = ""
daftar_absen_input = ""

if "AI" in sumber_jawaban:
    st.markdown("---")
    c_pdf_mode, c_batch, c_target_nama = st.columns([2.0, 0.9, 2.3])
    with c_pdf_mode:
        st.markdown("**STRUKTUR ISI FILE PDF / UPLOAD :**")
        mode_isi_pdf = st.selectbox(
            "Struktur Isi File",
            options=[
                "1 PDF = Banyak Siswa (Otomatis Periksa per Halaman/Siswa)",
                "1 File = 1 Peserta",
            ],
            label_visibility="collapsed",
        )
    with c_batch:
        st.markdown("**HALAMAN / PROSES :**")
        halaman_per_batch = int(
            st.number_input(
                "Halaman per proses",
                min_value=1,
                max_value=5,
                value=1,
                step=1,
                disabled=("1 File = 1 Peserta" in mode_isi_pdf),
                label_visibility="collapsed",
            )
        )
    with c_target_nama:
        st.markdown("**FILTER NAMA PESERTA TERTENTU (OPSIONAL) :**")
        target_nama_input = st.text_input(
            "Filter nama peserta",
            placeholder="Kosongkan untuk semua siswa, atau ketik nama (misal: Khanza, Sakinah Ali)...",
            label_visibility="collapsed",
        )

    with st.expander("📋 Daftar Nama Absen Kelas (Opsional — untuk merapikan ejaan tulisan tangan & urutan absen)"):
        daftar_absen_input = st.text_area(
            "Tempel daftar nama siswa sesuai absen (1 nama per baris atau dipisah koma):",
            placeholder="1. Khanza Az Zohra\n2. Asriani\n3. Muh. Firman Nurdin\n...",
            height=95,
        )

daftar_target_nama = parse_daftar_nama(target_nama_input)
daftar_absen_resmi = parse_daftar_nama(daftar_absen_input)

if daftar_target_nama:
    st.info(f"🎯 **Filter Aktif**: Hanya memeriksa peserta yang cocok dengan: **{', '.join(daftar_target_nama)}**")

jumlah_pg = 0
jumlah_essay = 0
opsi_huruf = ["A", "B", "C", "D"]

if bentuk_soal == "Pilihan Ganda Saja":
    jumlah_pg = int(jumlah_soal)
    c_opsi, c_info_pg = st.columns([1.5, 3.5])
    with c_opsi:
        jumlah_opsi = st.selectbox("Jumlah Opsi Pilihan Ganda:", options=["4 Opsi (A - D)", "5 Opsi (A - E)"], index=0)
        opsi_huruf = ["A", "B", "C", "D"] if "4" in jumlah_opsi else ["A", "B", "C", "D", "E"]
    with c_info_pg:
        st.info(f"📋 Mode **Pilihan Ganda Saja**: Nomor **1 – {jumlah_pg}** ({', '.join(opsi_huruf)}).")

elif bentuk_soal == "Campuran (Pilihan Ganda + Essay)":
    c_pg, c_opsi, c_info_campur = st.columns([1.3, 1.5, 2.5])
    with c_pg:
        jumlah_pg = int(
            st.number_input(
                "Jumlah Soal PG (Nomor 1 s.d. ...):",
                min_value=1,
                max_value=max(1, int(jumlah_soal) - 1) if int(jumlah_soal) > 1 else 1,
                value=min(3, max(1, int(jumlah_soal) - 1)),
                step=1,
            )
        )
    with c_opsi:
        jumlah_opsi = st.selectbox("Jumlah Opsi PG:", options=["4 Opsi (A - D)", "5 Opsi (A - E)"], index=0)
        opsi_huruf = ["A", "B", "C", "D"] if "4" in jumlah_opsi else ["A", "B", "C", "D", "E"]
    jumlah_essay = max(0, int(jumlah_soal) - jumlah_pg)
    with c_info_campur:
        st.info(
            f"📋 Nomor **1 – {jumlah_pg}** = Pilihan Ganda · "
            f"Nomor **{jumlah_pg + 1} – {int(jumlah_soal)}** = Essay ({jumlah_essay} soal)."
        )
else:
    jumlah_essay = int(jumlah_soal)

kunci_pg_dict: dict[int, str] = {}

if jumlah_pg > 0:
    st.markdown("---")
    st.markdown("**KUNCI JAWABAN PILIHAN GANDA (KLIK KOTAK HURUF ATAU UPLOAD FILE KUNCI DI BAWAH) :**")

    for no_pg in range(1, jumlah_pg + 1):
        if f"kunci_pg_{no_pg}" not in st.session_state:
            st.session_state[f"kunci_pg_{no_pg}"] = ""

    c_cepat1, c_cepat2, c_cepat3 = st.columns([2.2, 1.2, 1.2])
    with c_cepat1:
        kunci_string = st.text_input(
            "Isi cepat kunci PG berurutan (opsional, contoh: A, B, C, D):",
            placeholder="Ketik urutan huruf kunci jika ingin mengisi cepat...",
        )
    with c_cepat2:
        st.markdown("<div style='height: 22px;'></div>", unsafe_allow_html=True)
        if st.button("Terapkan Urutan Kunci", type="primary"):
            bersih = [ch for ch in kunci_string.upper() if ch in opsi_huruf]
            if bersih:
                for idx_h, huruf in enumerate(bersih[:jumlah_pg], start=1):
                    st.session_state[f"kunci_pg_{idx_h}"] = huruf
                st.rerun()
    with c_cepat3:
        st.markdown("<div style='height: 22px;'></div>", unsafe_allow_html=True)
        if st.button("Reset Semua Kotak PG"):
            for no_pg in range(1, jumlah_pg + 1):
                st.session_state[f"kunci_pg_{no_pg}"] = ""
            st.rerun()

    jumlah_kolom_ljk = 3 if jumlah_pg >= 15 else (2 if jumlah_pg >= 6 else 1)
    per_kolom = (jumlah_pg + jumlah_kolom_ljk - 1) // jumlah_kolom_ljk
    kolom_utama = st.columns(jumlah_kolom_ljk)

    for k_idx in range(jumlah_kolom_ljk):
        start_num = k_idx * per_kolom + 1
        end_num = min(jumlah_pg, (k_idx + 1) * per_kolom)
        with kolom_utama[k_idx]:
            for no_pg in range(start_num, end_num + 1):
                terpilih = st.session_state.get(f"kunci_pg_{no_pg}", "")
                row_ljk = st.columns([0.9] + [1.0] * len(opsi_huruf))
                with row_ljk[0]:
                    st.markdown(f"<div class='nomor-ljk'>{no_pg}.</div>", unsafe_allow_html=True)
                for idx_opt, huruf in enumerate(opsi_huruf):
                    with row_ljk[idx_opt + 1]:
                        is_selected = terpilih == huruf
                        label_btn = f"✓ {huruf}" if is_selected else huruf
                        if st.button(
                            label_btn,
                            key=f"btn_ljk_{no_pg}_{huruf}",
                            type="primary" if is_selected else "secondary",
                            use_container_width=True,
                        ):
                            st.session_state[f"kunci_pg_{no_pg}"] = "" if is_selected else huruf
                            st.rerun()

    for no_pg in range(1, jumlah_pg + 1):
        kunci_pg_dict[no_pg] = st.session_state.get(f"kunci_pg_{no_pg}", "")

st.markdown("---")
st.markdown("**ATUR BOBOT POIN SETIAP NOMOR SOAL :**")

c_default, c_koma, c_btn_seragam = st.columns([1.2, 2.2, 1.3])
with c_default:
    bobot_seragam = st.number_input(
        "Poin seragam:",
        min_value=0.5,
        max_value=500.0,
        value=15.0,
        step=0.5,
    )
with c_koma:
    daftar_koma = st.text_input(
        "Atau daftar poin dipisah koma (contoh: 15, 15, 20, 15, 20, 15):",
        placeholder="Kosongkan jika mengatur per kotak di bawah...",
    )
with c_btn_seragam:
    st.markdown("<div style='height: 22px;'></div>", unsafe_allow_html=True)
    if st.button("Terapkan Poin Seragam", type="primary"):
        for i in range(1, int(jumlah_soal) + 1):
            st.session_state[f"poin_soal_{i}"] = float(bobot_seragam)
        st.rerun()

for i in range(1, 61):
    key_no = f"poin_soal_{i}"
    if key_no not in st.session_state:
        st.session_state[key_no] = float(bobot_seragam)

if daftar_koma.strip():
    try:
        angka_list = [float(x.strip()) for x in daftar_koma.split(",") if x.strip()]
        if angka_list and st.button("Terapkan Daftar Koma ke Nomor Soal"):
            for idx_k, val_k in enumerate(angka_list[: int(jumlah_soal)], start=1):
                st.session_state[f"poin_soal_{idx_k}"] = float(val_k)
            st.rerun()
    except ValueError:
        st.caption("⚠️ Format koma tidak valid, gunakan angka dipisah koma.")

bobot_per_nomor: dict[int, float] = {}
cols_per_row = 6
for start_no in range(1, int(jumlah_soal) + 1, cols_per_row):
    row_cols = st.columns(cols_per_row)
    for offset in range(cols_per_row):
        no_soal = start_no + offset
        if no_soal <= int(jumlah_soal):
            tag_jenis = "PG" if no_soal <= jumlah_pg else "Essay"
            with row_cols[offset]:
                val_poin = st.number_input(
                    f"No {no_soal} ({tag_jenis})",
                    min_value=0.5,
                    max_value=500.0,
                    step=0.5,
                    key=f"poin_soal_{no_soal}",
                )
                bobot_per_nomor[no_soal] = float(val_poin)

total_bobot_diatur = sum(bobot_per_nomor.values())
st.caption(f"Total bobot maksimal semua soal ({int(jumlah_soal)} soal): **{total_bobot_diatur:g} poin**")
st.markdown("</div>", unsafe_allow_html=True)

st.markdown('<div class="section-card">', unsafe_allow_html=True)

MIME_MAP = {
    "pdf": "application/pdf",
    "jpg": "image/jpeg",
    "jpeg": "image/jpeg",
    "png": "image/png",
    "webp": "image/webp",
    "txt": "text/plain",
}

if "AI" in sumber_jawaban:
    c_api, c_kunci_file, c_file = st.columns([1.1, 1.3, 1.4])

    with c_api:
        st.markdown("**1. GEMINI API KEY :**")
        api_key = st.text_input(
            "Masukkan API Key",
            key="api_key_input",
            type="password",
            placeholder="Tempel API Key lalu klik Simpan...",
            label_visibility="collapsed",
        )

        b_simpan, b_hapus = st.columns(2)
        with b_simpan:
            if st.button("💾 Simpan Key", type="primary"):
                if api_key.strip():
                    simpan_api_key(api_key)
                    st.success("Tersimpan.")
                else:
                    st.warning("Isi dulu.")
        with b_hapus:
            if st.button("🗑️ Hapus Key"):
                hapus_api_key()
                st.session_state["api_key_input"] = ""
                st.rerun()

        if KEY_FILE.exists():
            st.caption("✅ API Key tersimpan lokal.")
        else:
            st.caption("ℹ️ API Key belum disimpan.")

    with c_kunci_file:
        st.markdown("**2. UPLOAD FILE KUNCI JAWABAN (OPSIONAL) :**")
        file_kunci = st.file_uploader(
            "Upload file kunci PG / Essay (PDF, JPG, PNG, TXT)",
            type=["pdf", "jpg", "jpeg", "png", "webp", "txt"],
            accept_multiple_files=False,
            key="uploader_kunci",
            label_visibility="collapsed",
        )
        if file_kunci:
            st.success(f"🔑 File kunci aktif: **{file_kunci.name}**")

        st.markdown("**ATAU KETIK KUNCI / RUBRIK SINGKAT :**")
        kunci_atau_rubrik = st.text_area(
            "Kunci Jawaban Teks",
            placeholder="Contoh: No 1: Pernyataan umum = pembuka/gambaran umum, deskripsi bagian = rincian ciri/bagian...",
            height=75,
            label_visibility="collapsed",
        )

    with c_file:
        st.markdown("**3. UPLOAD LEMBAR JAWABAN SISWA :**")
        uploaded_files = st.file_uploader(
            "Upload file lembar jawaban",
            type=["pdf", "jpg", "jpeg", "png", "webp"],
            accept_multiple_files=True,
            key="uploader_siswa",
            label_visibility="collapsed",
        )
        if uploaded_files:
            st.info(f"📂 **{len(uploaded_files)} file** siap diperiksa.")

    st.markdown("</div>", unsafe_allow_html=True)

    btn_col1, btn_col2, btn_col3 = st.columns([1, 2, 1])
    with btn_col2:
        mulai_periksa_ai = st.button("🚀 MULAI PERIKSA LEMBAR JAWABAN", type="primary", use_container_width=True)

    def panggil_gemini_dengan_retry(
        client: genai.Client,
        model: str,
        contents: list,
        config: types.GenerateContentConfig,
        max_coba: int = 4,
    ):
        jeda = 2
        for percobaan in range(1, max_coba + 1):
            try:
                return client.models.generate_content(
                    model=model,
                    contents=contents,
                    config=config,
                )
            except Exception as err:
                teks_err = str(err)
                bisa_ulang = ("503" in teks_err) or ("UNAVAILABLE" in teks_err) or ("429" in teks_err)
                if (not bisa_ulang) or (percobaan == max_coba):
                    raise
                time.sleep(jeda)
                jeda *= 2

    def pecah_pdf_per_chunk(pdf_bytes: bytes, pages_per_chunk: int) -> list[tuple[str, bytes]]:
        reader = pypdf.PdfReader(io.BytesIO(pdf_bytes))
        total_hal = len(reader.pages)
        chunks = []
        for start_p in range(0, total_hal, pages_per_chunk):
            end_p = min(total_hal, start_p + pages_per_chunk)
            writer = pypdf.PdfWriter()
            for p_idx in range(start_p, end_p):
                writer.add_page(reader.pages[p_idx])
            buf = io.BytesIO()
            writer.write(buf)
            label_hal = f"Hal {start_p + 1}" if start_p + 1 == end_p else f"Hal {start_p + 1}-{end_p}"
            chunks.append((label_hal, buf.getvalue()))
        return chunks

    def format_daftar_bobot_dan_kunci() -> str:
        baris = []
        for no, bobot in bobot_per_nomor.items():
            if no <= jumlah_pg:
                kunci_h = kunci_pg_dict.get(no, "")
                info_kunci = f"Kunci PG = {kunci_h}" if kunci_h else "Lihat kunci PG dari file kunci/soal"
                baris.append(f"- Nomor {no} [Pilihan Ganda]: maksimal {bobot:g} poin | {info_kunci}")
            else:
                baris.append(f"- Nomor {no} [Essay]: maksimal {bobot:g} poin")
        return "\n".join(baris)

    def buat_contents_kunci(file_kunci_obj) -> list:
        if file_kunci_obj is None:
            return []
        ext_k = file_kunci_obj.name.rsplit(".", 1)[-1].lower()
        if ext_k == "txt":
            teks_k = file_kunci_obj.getvalue().decode("utf-8", errors="ignore")
            return [f"ISI FILE KUNCI JAWABAN ({file_kunci_obj.name}):\n{teks_k}"]
        mime_k = MIME_MAP.get(ext_k, "application/octet-stream")
        return [
            f"LAMPIRAN FILE KUNCI JAWABAN RESMI ({file_kunci_obj.name}) — jadikan acuan utama:",
            types.Part.from_bytes(data=file_kunci_obj.getvalue(), mime_type=mime_k),
        ]

    def periksa_bagian_dokumen(
        client: genai.Client,
        file_bytes: bytes,
        mime_type: str,
        label_sumber: str,
        file_kunci_obj,
        multi_siswa: bool,
    ) -> list[EvaluasiLembar]:
        rincian = format_daftar_bobot_dan_kunci()
        instruksi_multi = (
            "Dokumen ini bisa berisi 1 atau beberapa siswa. Pisahkan setiap siswa menjadi entri tersendiri di daftar_peserta."
            if multi_siswa
            else "Dokumen ini milik 1 peserta."
        )
        instruksi_filter = ""
        if daftar_target_nama:
            instruksi_filter = (
                f"\nFILTER NAMA PESERTA AKTIF: Guru HANYA ingin memeriksa peserta dengan nama berikut: "
                f"{', '.join(daftar_target_nama)}. Jika lembar/siswa ini BUKAN salah satu nama tersebut, "
                "set `halaman_kosong = true` dan jangan nilai."
            )
        instruksi_absen = ""
        if daftar_absen_resmi:
            instruksi_absen = (
                f"\nDAFTAR NAMA ABSEN RESMI KELAS: {', '.join(daftar_absen_resmi)}. "
                "Jika nama tulisan tangan siswa cocok/mirip dengan salah satu nama di daftar absen, gunakan ejaan nama resmi dari daftar absen tersebut."
            )

        prompt = f"""
Anda adalah guru pemeriksa lembar jawaban di MAS DDI Galla Raya (Kelas {kelas_pilihan} - {bentuk_soal}).
{instruksi_multi}
{instruksi_filter}
{instruksi_absen}

Daftar nomor soal, jenis soal, bobot poin maksimal, dan kunci acuan:
{rincian}

ATURAN KHUSUS TULISAN TANGAN & LEMBAR SCAN:
1. Jika halaman ini kosong, buram total, tidak berisi jawaban siswa, atau tidak termasuk filter nama peserta aktif, set `halaman_kosong = true` dan `daftar_peserta = []`.
2. Siswa sering menulis nomor jawaban secara ACAK / TIDAK BERURUTAN. Cocokkan setiap jawaban siswa ke nomor soal yang tepat berdasarkan isi kalimatnya.
3. Jika tulisan tangan siswa agak samar, terpotong pinggir scan, atau kurang jelas:
   - Jika masih terbaca arah/inti jawabannya dalam mode `{toleransi_mode}`, beri poin proporsional dan set `tulisan_jelas = false` serta status `"Perlu Cek Guru (Tulisan Samar)"`.
   - Jika benar-benar tidak terbaca sama sekali, beri 0 poin, set `tulisan_jelas = false`, dan status `"Perlu Cek Guru (Tulisan Samar)"`.
4. Untuk Pilihan Ganda: cocokkan tanda silang/centang/lingkaran siswa dengan kunci PG (penuh jika benar, 0 jika salah/kosong/ganda).
5. Pastikan `poin_didapat` tiap nomor tidak melebihi `poin_maksimal`.
6. Hitung `total_poin_didapat`, `total_poin_maksimal = {total_bobot_diatur:g}`, dan `nilai_skala_100 = round((total_poin_didapat / total_poin_maksimal) * 100)` (bilangan bulat).
{f"Catatan/rubrik tambahan dari guru:{chr(10)}{kunci_atau_rubrik}" if kunci_atau_rubrik.strip() else ""}
""".strip()

        contents_kirim = buat_contents_kunci(file_kunci_obj) + [
            f"LEMBAR JAWABAN SISWA ({label_sumber}):",
            types.Part.from_bytes(data=file_bytes, mime_type=mime_type),
            prompt,
        ]

        schema_target = EvaluasiMultiPeserta if multi_siswa else EvaluasiLembar
        response = panggil_gemini_dengan_retry(
            client=client,
            model=model_name,
            contents=contents_kirim,
            config=types.GenerateContentConfig(
                response_mime_type="application/json",
                response_schema=schema_target,
                temperature=0.1,
            ),
        )

        if response.parsed is not None:
            parsed_obj = response.parsed
        else:
            parsed_obj = schema_target.model_validate(json.loads(response.text))

        kandidat = (
            [x for x in parsed_obj.daftar_peserta if not x.halaman_kosong]
            if multi_siswa
            else ([] if parsed_obj.halaman_kosong else [parsed_obj])
        )

        terfilter = []
        for ev in kandidat:
            lolos, nama_cocok = cocokkan_nama_target(ev.nama_peserta, daftar_target_nama)
            if not lolos:
                continue
            nama_final, _ = rapikan_nama_ke_absen(nama_cocok, daftar_absen_resmi)
            ev.nama_peserta = nama_final
            terfilter.append(ev)

        return terfilter

    if mulai_periksa_ai:
        active_key = api_key.strip() or muat_api_key_tersimpan()
        if not active_key:
            st.error("⚠️ Masukkan Gemini API Key terlebih dahulu.")
            st.stop()
        if not uploaded_files:
            st.warning("⚠️ Silakan upload minimal 1 file lembar jawaban terlebih dahulu.")
            st.stop()

        client = genai.Client(api_key=active_key)
        hasil_batch = []

        tugas_periksa = []
        for f in uploaded_files:
            ext = f.name.rsplit(".", 1)[-1].lower()
            if ext == "pdf" and "Banyak Siswa" in mode_isi_pdf:
                chunks = pecah_pdf_per_chunk(f.getvalue(), halaman_per_batch)
                for label_hal, chunk_bytes in chunks:
                    tugas_periksa.append((f"{f.name} ({label_hal})", chunk_bytes, "application/pdf", True))
            else:
                mime_t = MIME_MAP.get(ext, "application/octet-stream")
                tugas_periksa.append((f.name, f.getvalue(), mime_t, False))

        progress_bar = st.progress(0, text="Memulai pemeriksaan...")

        for idx, (label_item, item_bytes, item_mime, is_multi) in enumerate(tugas_periksa, start=1):
            progress_bar.progress(
                (idx - 1) / len(tugas_periksa),
                text=f"Memeriksa ({idx}/{len(tugas_periksa)}): {label_item}...",
            )
            try:
                daftar_eval = periksa_bagian_dokumen(
                    client=client,
                    file_bytes=item_bytes,
                    mime_type=item_mime,
                    label_sumber=label_item,
                    file_kunci_obj=file_kunci,
                    multi_siswa=is_multi,
                )
                for s_idx, ev in enumerate(daftar_eval, start=1):
                    nama_sumber = label_item if len(daftar_eval) == 1 else f"{label_item} - Siswa #{s_idx}"
                    hasil_batch.append({"filename": nama_sumber, "data": ev.model_dump(), "error": None})
            except Exception as e:
                hasil_batch.append({"filename": label_item, "data": None, "error": str(e)})

            if idx < len(tugas_periksa):
                time.sleep(0.8)

        progress_bar.progress(1.0, text="Selesai memeriksa lembar jawaban.")
        st.session_state["hasil_evaluasi_tersimpan"] = hasil_batch

else:
    st.markdown("**INPUT JAWABAN SISWA & POIN MANUAL (TANPA AI) :**")
    m_col1, m_col2, m_col3 = st.columns([1.5, 1.5, 2.0])
    with m_col1:
        nama_siswa_manual = st.text_input("Nama Siswa / Peserta:", placeholder="Contoh: Khanza Az Zohra")
    with m_col2:
        label_lembar_manual = st.text_input("Nama File / Kode Lembar:", value="Lembar_Manual_1")
    with m_col3:
        ringkasan_manual = st.text_input("Catatan / Ringkasan Guru:", placeholder="Contoh: Koreksi manual oleh guru")

    detail_manual: list[HasilNomor] = []
    for no_s in range(1, int(jumlah_soal) + 1):
        jenis_s = "Pilihan Ganda" if no_s <= jumlah_pg else "Essay"
        poin_max_s = bobot_per_nomor[no_s]
        kunci_s = kunci_pg_dict.get(no_s, "-") if jenis_s == "Pilihan Ganda" else "-"

        r1, r2, r3, r4 = st.columns([1.2, 2.2, 1.4, 2.2])
        with r1:
            st.markdown(f"**Soal {no_s} ({jenis_s})**")
            st.caption(f"Maks: {poin_max_s:g} poin")
        with r2:
            if jenis_s == "Pilihan Ganda":
                pilihan_jwb = st.selectbox(
                    f"Jawaban Siswa No {no_s}",
                    options=["-"] + opsi_huruf + ["Kosong", "Ganda"],
                    key=f"man_jwb_pg_{no_s}",
                )
                default_poin_s = float(poin_max_s) if (kunci_s and pilihan_jwb == kunci_s) else 0.0
            else:
                pilihan_jwb = st.text_input(
                    f"Jawaban Siswa No {no_s}",
                    key=f"man_jwb_es_{no_s}",
                    placeholder="Ringkasan jawaban siswa...",
                )
                default_poin_s = float(poin_max_s)
        with r3:
            poin_s = st.number_input(
                f"Poin No {no_s}",
                min_value=0.0,
                max_value=float(poin_max_s),
                value=float(st.session_state.get(f"man_poin_{no_s}", default_poin_s)),
                step=0.5,
                key=f"man_poin_{no_s}",
            )
        with r4:
            catatan_s = st.text_input(
                f"Catatan No {no_s}",
                key=f"man_cat_{no_s}",
                placeholder="Catatan singkat (opsional)...",
            )

        status_s = (
            ("Benar" if poin_s >= poin_max_s and poin_max_s > 0 else "Salah")
            if jenis_s == "Pilihan Ganda"
            else ("Cocok" if poin_s >= poin_max_s and poin_max_s > 0 else ("Cukup Mendekati" if poin_s > 0 else "Tidak Cocok"))
        )

        detail_manual.append(
            HasilNomor(
                nomor=no_s,
                jenis_soal=jenis_s,
                jawaban_peserta=str(pilihan_jwb) if pilihan_jwb else "-",
                kunci_jawaban=kunci_s or "-",
                status=status_s,
                tulisan_jelas=True,
                poin_didapat=float(poin_s),
                poin_maksimal=float(poin_max_s),
                catatan_singkat=catatan_s.strip() or "Diisi manual",
            )
        )

    st.markdown("</div>", unsafe_allow_html=True)

    btn_col1, btn_col2, btn_col3 = st.columns([1, 2, 1])
    with btn_col2:
        simpan_manual = st.button("✅ HITUNG & SIMPAN PENILAIAN MANUAL", type="primary", use_container_width=True)

    if simpan_manual:
        tot_didapat = sum(x.poin_didapat for x in detail_manual)
        tot_maks = sum(x.poin_maksimal for x in detail_manual)
        nilai_bulat = int(round((tot_didapat / tot_maks) * 100)) if tot_maks > 0 else 0
        eval_obj = EvaluasiLembar(
            halaman_kosong=False,
            nama_peserta=nama_siswa_manual.strip() or "Tidak tercantum",
            ringkasan_umum=ringkasan_manual.strip() or "Penilaian diinput secara manual.",
            detail_soal=detail_manual,
            total_poin_didapat=tot_didapat,
            total_poin_maksimal=tot_maks,
            nilai_skala_100=float(nilai_bulat),
        )
        st.session_state["hasil_evaluasi_tersimpan"] = [
            {"filename": label_lembar_manual.strip() or "Lembar_Manual", "data": eval_obj.model_dump(), "error": None}
        ]

hasil_list = st.session_state.get("hasil_evaluasi_tersimpan", [])
if hasil_list:
    st.divider()
    st.markdown(
        f'<div class="daftar-title">Hasil Pemeriksaan Kelas: {kelas_pilihan} ({bentuk_soal})</div>',
        unsafe_allow_html=True,
    )

    c_cari, c_urut = st.columns([2.2, 1.5])
    with c_cari:
        kata_cari_nama = st.text_input(
            "🔍 Cari / Filter Hasil Berdasarkan Nama Peserta:",
            placeholder="Ketik sebagian nama siswa untuk menampilkan hasil siswa tersebut saja...",
        )
    with c_urut:
        urutkan_berdasarkan = st.selectbox(
            "Urutkan Rekapitulasi:",
            options=[
                "Sesuai Urutan Lembar / Absen",
                "Nama Peserta (A - Z)",
                "Nilai Tertinggi - Terendah",
            ],
        )

    rekap_rows = []
    for entry_idx, item_entry in enumerate(hasil_list):
        fname = item_entry["filename"]
        if item_entry.get("error"):
            st.error(f"Gagal memeriksa **{fname}**: {item_entry['error']}")
            continue

        d = item_entry["data"]
        nama_awal = d.get("nama_peserta", "Tidak tercantum")
        nama_tersimpan_edit = st.session_state.get(f"edit_nama_{entry_idx}", nama_awal)

        if kata_cari_nama.strip() and kata_cari_nama.strip().lower() not in nama_tersimpan_edit.lower():
            continue

        detail_list = d.get("detail_soal", [])
        tot_d_awal = sum(float(x.get("poin_didapat", 0)) for x in detail_list)
        tot_m_awal = sum(float(x.get("poin_maksimal", 0)) for x in detail_list)
        nilai_bulat_awal = int(round((tot_d_awal / tot_m_awal) * 100)) if tot_m_awal > 0 else 0
        ada_samar = any(not x.get("tulisan_jelas", True) for x in detail_list)
        tanda_samar = " ⚠️ Ada Tulisan Samar" if ada_samar else ""

        with st.expander(
            f"📄 {fname} — Siswa: {nama_tersimpan_edit} | Nilai: {nilai_bulat_awal} ({tot_d_awal:g}/{tot_m_awal:g} poin){tanda_samar}",
            expanded=ada_samar or bool(kata_cari_nama.strip()) or (len(hasil_list) <= 5),
        ):
            nama_edit = st.text_input(
                "Nama Peserta (bisa diedit jika terbaca kurang tepat):",
                value=nama_awal,
                key=f"edit_nama_{entry_idx}",
            )
            st.write(f"**Ringkasan:** {d.get('ringkasan_umum', '')}")

            df_detail_edit = pd.DataFrame([
                {
                    "No": x.get("nomor"),
                    "Jenis": x.get("jenis_soal"),
                    "Jawaban Siswa": x.get("jawaban_peserta"),
                    "Status": x.get("status"),
                    "Poin Didapat": float(x.get("poin_didapat", 0)),
                    "Poin Maks": float(x.get("poin_maksimal", 0)),
                    "Catatan Guru": x.get("catatan_singkat", ""),
                }
                for x in detail_list
            ])

            edited_df = st.data_editor(
                df_detail_edit,
                use_container_width=True,
                hide_index=True,
                disabled=["No", "Jenis", "Poin Maks"],
                key=f"editor_detail_{entry_idx}",
            )

            tot_d = float(edited_df["Poin Didapat"].sum()) if not edited_df.empty else 0.0
            tot_m = float(edited_df["Poin Maks"].sum()) if not edited_df.empty else 0.0
            nilai_bulat = int(round((tot_d / tot_m) * 100)) if tot_m > 0 else 0
            _, idx_absen = rapikan_nama_ke_absen(nama_edit, daftar_absen_resmi)

            rekap_rows.append({
                "_idx_absen": idx_absen,
                "Sumber Halaman / File": fname,
                "Nama Peserta": str(nama_edit).upper(),
                "Total Poin": f"{tot_d:g}/{tot_m:g}",
                "Nilai (0-100)": nilai_bulat,
                "Status Baca": "Perlu Cek Tulisan Samar" if ada_samar else "Jelas",
                "Ringkasan Evaluasi": d.get("ringkasan_umum", ""),
            })

    if rekap_rows:
        st.divider()
        st.markdown('<div class="daftar-title">📊 Rekapitulasi Nilai Seluruh Siswa</div>', unsafe_allow_html=True)
        df_rekap = pd.DataFrame(rekap_rows)

        if urutkan_berdasarkan == "Nama Peserta (A - Z)":
            df_rekap = df_rekap.sort_values(by="Nama Peserta", ascending=True)
        elif urutkan_berdasarkan == "Nilai Tertinggi - Terendah":
            df_rekap = df_rekap.sort_values(by="Nilai (0-100)", ascending=False)
        elif daftar_absen_resmi:
            df_rekap = df_rekap.sort_values(by="_idx_absen", ascending=True)

        df_rekap = df_rekap.drop(columns=["_idx_absen"]).reset_index(drop=True)
        if "Nama Peserta" in df_rekap.columns:
            df_rekap["Nama Peserta"] = df_rekap["Nama Peserta"].fillna("").astype(str).str.upper()
        st.dataframe(df_rekap, use_container_width=True, hide_index=True)

        excel_bytes = buat_excel_rapi(df_rekap, sheet_title=f"Rekap {kelas_pilihan}")
        st.download_button(
            label="📥 Unduh Rekapitulasi Excel (.XLSX) — Auto Lebar & Bold",
            data=excel_bytes,
            file_name=f"Rekap_Nilai_{kelas_pilihan.replace(' ', '_')}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            type="primary",
        )