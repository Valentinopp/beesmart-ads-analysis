import concurrent.futures
import json
import os
import re
import threading
from datetime import datetime
from io import BytesIO
from typing import Any, Optional

import pandas as pd
import streamlit as st
from google import genai
from google.genai import types
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter


class ApiKeyManager:
    """
    Mengelola daftar API key secara thread-safe.

    - Key dibagi rata (round-robin) ke semua worker paralel.
    - Kalau satu key gagal dipakai (limit habis, quota exceeded, error,
      dll), key itu ditandai nonaktif untuk sisa proses supaya tidak
      dicoba berulang-ulang, lalu request otomatis lanjut ke key
      berikutnya yang masih aktif.
    """

    def __init__(self, keys: list):
        cleaned = []
        for key in keys:
            key = (key or "").strip()
            if key and key not in cleaned:
                cleaned.append(key)

        self._keys = cleaned
        self._disabled = {}  # key -> alasan error terakhir
        self._index = 0
        self._lock = threading.Lock()

    def total_keys(self) -> int:
        return len(self._keys)

    def active_keys(self) -> list:
        with self._lock:
            return [k for k in self._keys if k not in self._disabled]

    def disabled_keys(self) -> dict:
        with self._lock:
            return dict(self._disabled)

    def get_next_key(self, exclude: set) -> str:
        """Mengambil key aktif berikutnya (round-robin), selain yang ada di `exclude`."""
        with self._lock:
            n = len(self._keys)
            if n == 0:
                return None
            for _ in range(n):
                key = self._keys[self._index % n]
                self._index += 1
                if key not in self._disabled and key not in exclude:
                    return key
            return None

    def mark_failed(self, key: str, reason: str) -> None:
        with self._lock:
            self._disabled[key] = reason


def mask_key(key: str) -> str:
    """Menyamarkan API key untuk ditampilkan di UI (tidak menampilkan key penuh)."""
    if not key:
        return "-"
    if len(key) <= 10:
        return key[:2] + "..." + key[-2:]
    return key[:4] + "..." + key[-3:]


# ============================================================
# KONFIGURASI
# ============================================================
#
# API key TIDAK disimpan di dalam kode. Untuk deployment production,
# isi lewat salah satu cara berikut (server-side, tidak pernah tampil
# di UI ataupun di source code):
#
#   1) Streamlit Secrets (.streamlit/secrets.toml atau menu "Secrets"
#      di Streamlit Community Cloud):
#
#         GEMINI_API_KEYS = ["key-pertama", "key-kedua"]
#
#   2) Environment variable, dipisah koma atau baris baru:
#
#         export GEMINI_API_KEYS="key-pertama,key-kedua"
#
# Jika belum dikonfigurasi lewat cara di atas, aplikasi akan meminta
# key secara manual lewat sidebar (hanya tersimpan untuk sesi berjalan,
# tidak pernah ditulis ke disk).

AI_MODEL = "gemini-3.6-flash"

# Berapa banyak iklan yang dianalisis secara bersamaan (paralel).
DEFAULT_BATCH_SIZE = 5


def load_configured_api_keys() -> list:
    """
    Memuat API key dari Streamlit Secrets atau environment variable.
    Tidak pernah menampilkan key ini di UI.
    """
    collected: list = []

    try:
        secret_value = st.secrets.get("GEMINI_API_KEYS")
    except Exception:
        secret_value = None

    if secret_value:
        if isinstance(secret_value, (list, tuple)):
            collected.extend(str(v) for v in secret_value)
        else:
            collected.extend(re.split(r"[\n,]+", str(secret_value)))

    if not collected:
        env_value = os.environ.get("GEMINI_API_KEYS", "")
        if env_value:
            collected.extend(re.split(r"[\n,]+", env_value))

    cleaned = []
    for key in collected:
        key = key.strip()
        if key and key not in cleaned:
            cleaned.append(key)
    return cleaned


# ============================================================
# KONFIGURASI HALAMAN STREAMLIT
# ============================================================

st.set_page_config(
    page_title="Analisis Performa Iklan",
    page_icon="📊",
    layout="wide",
)


# ============================================================
# CSS — TEMA LIGHT, KONSISTEN DI SEMUA KOMPONEN
# ============================================================

st.markdown(
    """
    <style>
        :root {
            --accent: #4f46e5;
            --accent-hover: #4338ca;
            --accent-soft: #eef2ff;
            --text-main: #111827;
            --text-muted: #64748b;
            --border: #e5e7eb;
            --bg: #f8fafc;
        }

        html, body, .stApp, [data-testid="stAppViewContainer"] {
            background-color: var(--bg) !important;
        }
        [data-testid="stHeader"] {
            background-color: var(--bg) !important;
        }
        [data-testid="stSidebar"] {
            background-color: #ffffff !important;
            border-right: 1px solid var(--border);
        }
        [data-testid="stMarkdownContainer"],
        [data-testid="stMetricValue"],
        [data-testid="stMetricLabel"],
        .stMarkdown, .stText, label, p, span, li {
            color: var(--text-main) !important;
        }

        /* ---- Hero header ---- */
        .hero {
            background: linear-gradient(135deg, #4f46e5 0%, #6366f1 45%, #818cf8 100%);
            border-radius: 18px;
            padding: 28px 32px;
            margin-bottom: 22px;
            box-shadow: 0 8px 20px rgba(79, 70, 229, 0.18);
        }
        .hero .main-title {
            font-size: 28px;
            font-weight: 800;
            color: #ffffff !important;
            margin-bottom: 4px;
        }
        .hero .sub-title {
            color: #e0e7ff !important;
            font-size: 14.5px;
        }

        .app-card {
            background: #ffffff;
            border: 1px solid var(--border);
            border-radius: 14px;
            padding: 18px 20px;
            margin-bottom: 16px;
            box-shadow: 0 1px 2px rgba(15, 23, 42, 0.04);
        }

        .metric-card {
            border: 1px solid var(--border);
            border-radius: 12px;
            padding: 14px;
            background: #ffffff;
            color: var(--text-main);
            box-shadow: 0 1px 2px rgba(15, 23, 42, 0.04);
        }

        .metric-title { font-size: 12px; color: var(--text-muted) !important; font-weight: 600; }
        .metric-value { font-size: 21px; font-weight: 800; color: #0f172a !important; margin-top: 2px; }

        .status-box {
            border-radius: 12px;
            padding: 12px 18px;
            font-weight: 700;
            margin-bottom: 14px;
            display: inline-block;
        }

        .status-baik { background: #dcfce7; color: #166534 !important; }
        .status-optimasi { background: #fef3c7; color: #92400e !important; }
        .status-buruk { background: #fee2e2; color: #991b1b !important; }

        .section-title {
            font-size: 17px;
            font-weight: 700;
            margin-top: 10px;
            margin-bottom: 6px;
            color: #0f172a !important;
        }

        .summary-pill {
            display: inline-block;
            padding: 6px 14px;
            border-radius: 999px;
            font-weight: 700;
            font-size: 13px;
            margin-right: 8px;
            margin-bottom: 8px;
        }

        hr { border-color: var(--border) !important; }

        /* ---- Buttons ---- */
        .stButton>button, .stDownloadButton>button {
            border-radius: 10px;
            font-weight: 700;
        }
        button[kind="primary"], [data-testid="stBaseButton-primary"],
        [data-testid="baseButton-primary"] {
            background-color: var(--accent) !important;
            color: #ffffff !important;
            border: 1px solid var(--accent) !important;
        }
        button[kind="primary"]:hover, [data-testid="stBaseButton-primary"]:hover,
        [data-testid="baseButton-primary"]:hover {
            background-color: var(--accent-hover) !important;
            border-color: var(--accent-hover) !important;
        }
        button[kind="secondary"], [data-testid="stBaseButton-secondary"],
        [data-testid="baseButton-secondary"], [data-testid="stFileUploader"] button {
            background-color: #ffffff !important;
            color: var(--text-main) !important;
            border: 1px solid #cbd5e1 !important;
        }
        button[kind="secondary"]:hover, [data-testid="stBaseButton-secondary"]:hover {
            background-color: #f8fafc !important;
            border-color: var(--accent) !important;
        }

        div[data-testid="stExpander"] {
            background: #ffffff;
            border: 1px solid var(--border);
            border-radius: 12px;
            margin-bottom: 10px;
        }
        div[data-testid="stExpander"] summary {
            color: var(--text-main) !important;
        }

        /* ---- Alerts ---- */
        [data-testid="stAlert"] {
            border-radius: 10px !important;
        }

        /* ---- Progress bar ---- */
        [data-testid="stProgress"] > div > div > div {
            background-color: var(--accent) !important;
        }

        /* ---- File uploader ---- */
        [data-testid="stFileUploaderDropzone"],
        [data-testid="stFileUploader"] section {
            background-color: #ffffff !important;
            border: 1px dashed #cbd5e1 !important;
        }
        [data-testid="stFileUploaderDropzone"] *,
        [data-testid="stFileUploader"] section * {
            color: #334155 !important;
        }
        [data-testid="stFileUploaderDropzone"] svg {
            fill: var(--text-muted) !important;
        }
        [data-testid="stFileUploaderDropzoneInstructions"] small {
            color: #94a3b8 !important;
        }

        /* ---- Inputs ---- */
        [data-testid="stNumberInput"] input,
        [data-testid="stTextInput"] input,
        input, textarea, select {
            background-color: #ffffff !important;
            color: var(--text-main) !important;
        }
        [data-testid="stNumberInputStepDown"],
        [data-testid="stNumberInputStepUp"],
        [data-testid="stNumberInput"] button {
            background-color: #f1f5f9 !important;
            color: var(--text-main) !important;
            border: 1px solid #cbd5e1 !important;
        }
        [data-testid="stNumberInput"] > div {
            background-color: #ffffff !important;
            border: 1px solid #cbd5e1 !important;
        }

        [data-testid="stWidgetLabel"] p,
        [data-testid="stWidgetLabel"] label {
            color: var(--text-main) !important;
        }

        [data-testid="stMultiSelect"] div,
        [data-testid="stSelectbox"] div {
            color: var(--text-main) !important;
        }

        [data-baseweb="select"] {
            background-color: #ffffff !important;
        }
        [data-baseweb="tag"] {
            background-color: var(--accent-soft) !important;
            color: var(--accent) !important;
        }

        /* ---- Dropdown / popover menus (select, multiselect) ---- */
        [data-baseweb="popover"] [data-baseweb="menu"],
        ul[role="listbox"] {
            background-color: #ffffff !important;
            border: 1px solid var(--border) !important;
        }
        [data-baseweb="menu"] li,
        ul[role="listbox"] li,
        [role="option"] {
            color: var(--text-main) !important;
            background-color: #ffffff !important;
        }
        [role="option"]:hover,
        [data-baseweb="menu"] li:hover {
            background-color: var(--accent-soft) !important;
        }

        /* ---- Checkbox / radio ---- */
        [data-testid="stCheckbox"] label,
        [data-testid="stRadio"] label {
            color: var(--text-main) !important;
        }

        /* ---- Sidebar collapse arrow ---- */
        [data-testid="stSidebarCollapseButton"] svg,
        [data-testid="collapsedControl"] svg,
        [data-testid="stExpanderToggleIcon"] {
            fill: var(--text-main) !important;
        }

        /* ---- Tooltip icon ---- */
        [data-testid="stTooltipIcon"] svg {
            fill: var(--text-muted) !important;
        }

        /* ---- Links ---- */
        a { color: var(--accent) !important; }

        /* ---- Dataframe preview ---- */
        [data-testid="stDataFrame"] {
            border: 1px solid var(--border);
            border-radius: 10px;
            overflow: hidden;
        }
    </style>
    """,
    unsafe_allow_html=True,
)


# ============================================================
# FUNGSI UTILITAS
# ============================================================

def clean_column_name(value: Any) -> str:
    """Membersihkan nama kolom agar mudah dicocokkan."""
    text = str(value).strip()
    text = re.sub(r"\s+", " ", text)
    return text


def normalize_columns(df: pd.DataFrame) -> pd.DataFrame:
    """Membersihkan nama semua kolom."""
    result = df.copy()
    result.columns = [clean_column_name(col) for col in result.columns]
    return result


def parse_number(value: Any) -> float:
    """
    Mengubah angka dari Excel/teks menjadi float.
    Mendukung:
    - 25000
    - 25000.0
    - "25,000"
    - "25.000,50"
    - "0.96%"
    - "--"
    """
    if value is None:
        return 0.0

    if pd.isna(value):
        return 0.0

    if isinstance(value, (int, float)):
        return float(value)

    text = str(value).strip()

    if not text or text in {"--", "-", "nan", "NaN", "None"}:
        return 0.0

    is_percent = "%" in text
    text = text.replace("%", "").strip()

    text = re.sub(r"[^\d,.\-]", "", text)

    if not text:
        return 0.0

    if "," in text and "." in text:
        if text.rfind(",") > text.rfind("."):
            text = text.replace(".", "").replace(",", ".")
        else:
            text = text.replace(",", "")
    elif "," in text:
        parts = text.split(",")
        if len(parts[-1]) in {1, 2}:
            text = "".join(parts[:-1]) + "." + parts[-1]
        else:
            text = text.replace(",", "")
    elif text.count(".") > 1:
        text = text.replace(".", "")

    try:
        number = float(text)
        if is_percent:
            return number
        return number
    except ValueError:
        return 0.0


def format_rupiah(value: Any) -> str:
    """Format angka sebagai Rupiah."""
    number = parse_number(value)
    return f"Rp{number:,.0f}".replace(",", ".")


def format_number(value: Any, decimals: int = 2) -> str:
    """Format angka dengan pemisah ribuan gaya Indonesia."""
    number = parse_number(value)
    formatted = f"{number:,.{decimals}f}"
    return formatted.replace(",", "X").replace(".", ",").replace("X", ".")


def safe_str(value: Any) -> str:
    """Konversi nilai ke string yang aman untuk prompt."""
    if value is None or pd.isna(value):
        return ""
    return str(value).strip()


def get_column_value(row: pd.Series, column_name: str, default: Any = "") -> Any:
    """Mengambil nilai dari kolom, tanpa error jika kolom tidak ada."""
    if column_name in row.index:
        return row[column_name]
    return default


def build_ad_dictionary(row: pd.Series) -> dict:
    """
    Mengubah satu baris Excel menjadi dictionary terstruktur.
    Nama kolom mengikuti file Excel yang diberikan pengguna.
    """
    return {
        "nama_produk": safe_str(get_column_value(row, "Nama Produk")),
        "mode_bidding": safe_str(get_column_value(row, "Mode Bidding")),
        "periode_iklan": safe_str(get_column_value(row, "Periode Iklan")),
        "status": safe_str(get_column_value(row, "Status")),
        "id_iklan": safe_str(get_column_value(row, "ID Iklan")),
        "toko": safe_str(get_column_value(row, "Toko")),
        "item_id_produk": safe_str(get_column_value(row, "Item ID Produk")),
        "modal": parse_number(get_column_value(row, "Modal")),
        "budget_pembagian_waktu": safe_str(
            get_column_value(row, "Budget Pembagian Waktu")
        ),
        "target_roas": parse_number(get_column_value(row, "Target ROAS")),
        "biaya_iklan": parse_number(get_column_value(row, "Biaya Iklan")),
        "penjualan_dari_iklan": parse_number(
            get_column_value(row, "Penjualan dari iklan")
        ),
        "roas": parse_number(get_column_value(row, "ROAS")),
        "iklan_dilihat": parse_number(get_column_value(row, "Iklan Dilihat")),
        "jumlah_klik": parse_number(get_column_value(row, "Jumlah Klik")),
        "persentase_klik": parse_number(get_column_value(row, "Persentase Klik")),
        "konversi": parse_number(get_column_value(row, "Konversi")),
        "tingkat_konversi": parse_number(get_column_value(row, "Tingkat Konversi")),
        "produk_terjual": parse_number(get_column_value(row, "Produk Terjual")),
        "biaya_per_konversi": parse_number(
            get_column_value(row, "Biaya per Konversi")
        ),
        "acos": parse_number(
            get_column_value(row, "Persentase Biaya Iklan (ACOS)")
        ),
        "konversi_langsung": parse_number(
            get_column_value(row, "Konversi Langsung")
        ),
        "produk_terjual_langsung": parse_number(
            get_column_value(row, "Produk Terjual Langsung")
        ),
        "penjualan_iklan_langsung": parse_number(
            get_column_value(row, "Penjualan dari Iklan Langsung")
        ),
        "roas_langsung": parse_number(
            get_column_value(row, "ROAS (Efektivitas Iklan) Langsung")
        ),
        "acos_langsung": parse_number(get_column_value(row, "ACOS Langsung")),
        "tingkat_konversi_langsung": parse_number(
            get_column_value(row, "Tingkat Konversi Langsung")
        ),
        "biaya_per_konversi_langsung": parse_number(
            get_column_value(row, "Biaya per Konversi Langsung")
        ),
    }


def recalculate_derived_metrics(data: dict) -> dict:
    """
    Menghitung ulang beberapa metrik dari data dasar agar analisis
    tidak hanya bergantung pada format angka di Excel.
    """
    impressions = data.get("iklan_dilihat", 0.0)
    clicks = data.get("jumlah_klik", 0.0)
    conversions = data.get("konversi", 0.0)
    ad_cost = data.get("biaya_iklan", 0.0)
    ad_sales = data.get("penjualan_dari_iklan", 0.0)

    if impressions > 0:
        data["persentase_klik_hitung"] = (clicks / impressions) * 100
    else:
        data["persentase_klik_hitung"] = 0.0

    if clicks > 0:
        data["tingkat_konversi_hitung"] = (conversions / clicks) * 100
    else:
        data["tingkat_konversi_hitung"] = 0.0

    if ad_cost > 0:
        data["roas_hitung"] = ad_sales / ad_cost
        data["acos_hitung"] = (ad_cost / ad_sales) * 100 if ad_sales > 0 else 0.0
    else:
        data["roas_hitung"] = 0.0
        data["acos_hitung"] = 0.0

    return data


# ============================================================
# LOGIKA INDIKATOR
# ============================================================

def build_rule_based_indicators(data: dict) -> dict:
    """
    Memberikan sinyal awal berbasis aturan. AI tetap bertugas menyusun
    analisis final dan tindakan.
    """
    ctr = data.get("persentase_klik_hitung", data.get("persentase_klik", 0.0))
    conversion = data.get(
        "tingkat_konversi_hitung", data.get("tingkat_konversi", 0.0)
    )
    roas = data.get("roas_hitung", data.get("roas", 0.0))
    target_roas = data.get("target_roas", 0.0)
    clicks = data.get("jumlah_klik", 0.0)
    conversions = data.get("konversi", 0.0)
    ad_cost = data.get("biaya_iklan", 0.0)
    sales = data.get("penjualan_dari_iklan", 0.0)
    impressions = data.get("iklan_dilihat", 0.0)

    if ctr >= 3:
        ctr_status = "BAIK"
    elif ctr >= 1:
        ctr_status = "SEDANG"
    else:
        ctr_status = "RENDAH"

    if conversion >= 5:
        conv_status = "BAIK"
    elif conversion >= 2:
        conv_status = "SEDANG"
    else:
        conv_status = "RENDAH"

    if target_roas > 0:
        ratio_to_target = roas / target_roas
        if ratio_to_target >= 1:
            roas_status = "BAIK"
        elif ratio_to_target >= 0.7:
            roas_status = "SEDANG"
        else:
            roas_status = "RENDAH"
    else:
        if roas >= 4:
            roas_status = "BAIK"
        elif roas >= 2:
            roas_status = "SEDANG"
        elif roas > 0:
            roas_status = "RENDAH"
        else:
            roas_status = "TIDAK ADA PENJUALAN"

    if clicks >= 10 and conversions <= 0:
        funnel_issue = "KLIK ADA, TETAPI BELUM ADA KONVERSI"
    elif ctr_status == "BAIK" and conv_status == "RENDAH":
        funnel_issue = "TRAFFIC BAIK, KONVERSI RENDAH"
    elif ctr_status == "RENDAH" and impressions >= 100:
        funnel_issue = "TRAFFIC/CTR RENDAH"
    elif ad_cost > 0 and sales <= 0:
        funnel_issue = "BIAYA IKLAN SUDAH KELUAR, BELUM ADA PENJUALAN"
    else:
        funnel_issue = "PERLU DILIHAT BERSAMAAN DENGAN METRIK LAIN"

    if (
        roas_status == "BAIK"
        and conv_status == "BAIK"
        and ctr_status in {"BAIK", "SEDANG"}
    ):
        overall = "BAIK"
    elif sales <= 0 and ad_cost > 0:
        overall = "BURUK"
    elif roas_status == "RENDAH" or conv_status == "RENDAH":
        overall = "PERLU OPTIMASI"
    else:
        overall = "PERLU OPTIMASI"

    return {
        "ctr_status": ctr_status,
        "conversion_rate_status": conv_status,
        "roas_status": roas_status,
        "funnel_issue": funnel_issue,
        "status_awal": overall,
        "jumlah_klik": clicks,
        "konversi": conversions,
    }


# ============================================================
# PROMPT AI
# ============================================================

def build_ai_prompt(data: dict, indicators: dict) -> str:
    """
    Membuat prompt terstruktur agar AI menganalisis data iklan
    berdasarkan metrik, bukan mengarang angka, dan menulis seperti
    analis performa iklan sungguhan — bukan template generik.
    """
    return f"""
PERAN ANDA:
Anda adalah senior performance ads analyst yang sudah bertahun-tahun
menangani campaign iklan marketplace (Shopee/Tokopedia/TikTok Shop dan
sejenisnya). Anda terbiasa membaca angka mentah, menemukan akar masalah
di funnel iklan (impresi -> klik -> konversi -> penjualan), dan menulis
rekomendasi yang bisa langsung dieksekusi tim ads/operasional — bukan
laporan template yang terdengar generik.

DATA IKLAN (mentah + hasil perhitungan sistem, field berakhiran "_hitung"
adalah hasil hitung ulang sistem dari data mentah dan HARUS diprioritaskan
dibanding field aslinya jika ada selisih pembulatan):
{json.dumps(data, ensure_ascii=False, indent=2)}

INDIKATOR AWAL DARI SISTEM (rule-based, sudah dihitung dari data di atas.
Gunakan sebagai referensi utama, bukan sekadar hiasan):
{json.dumps(indicators, ensure_ascii=False, indent=2)}

CARA BERPIKIR YANG HARUS ANDA IKUTI (sebelum menulis output):
1. Baca funnel iklan secara berurutan: Iklan Dilihat -> Jumlah Klik (CTR)
   -> Konversi (Conversion Rate) -> Penjualan dari Iklan (ROAS). Temukan
   di titik mana funnel paling lemah — itu adalah akar masalah utama.
2. Bandingkan ROAS aktual terhadap Target ROAS (jika target_roas > 0).
   Jika target_roas = 0 (tidak diisi), jangan mengaku ada target, gunakan
   tolok ukur umum ROAS >= 4x baik, 2-4x sedang, di bawah itu rendah, dan
   nyatakan secara eksplisit bahwa target ROAS belum diisi pengguna.
3. Perhatikan skala data. Jika Iklan Dilihat / Jumlah Klik / Konversi
   masih sangat kecil (misalnya di bawah puluhan), JANGAN membuat
   kesimpulan yang terdengar terlalu yakin. Nyatakan secara jujur bahwa
   data masih terbatas/awal sehingga kesimpulan bersifat indikatif, dan
   sebutkan berapa hari/periode iklan berjalan (lihat periode_iklan) bila
   relevan.
4. Cek konsistensi: status_analisis yang Anda tentukan HARUS sejalan
   dengan angka dan indikator yang Anda tulis sendiri. Dilarang menulis
   "kondisi" yang terdengar positif tetapi status_analisis "BURUK", atau
   sebaliknya.
5. Jika status akhir Anda berbeda dari "status_awal" pada indikator
   sistem, jelaskan secara eksplisit di "kondisi" mengapa Anda menilai
   berbeda (misalnya karena mempertimbangkan periode iklan yang masih
   baru, atau konversi langsung vs tidak langsung).
6. Manfaatkan field tambahan yang relevan bila ada datanya dan membantu
   analisis: acos/acos_hitung (efisiensi biaya iklan terhadap penjualan),
   konversi_langsung/roas_langsung/acos_langsung (kontribusi penjualan
   yang benar-benar berasal dari klik iklan itu sendiri, bukan produk
   lain di toko yang sama), biaya_per_konversi, dan modal (jika ingin
   membahas gambaran biaya, tetap ikuti aturan #7 di bawah).

ATURAN PENULISAN (WAJIB DIPATUHI):
1. Tentukan status akhir: "BAIK", "PERLU OPTIMASI", atau "BURUK".
2. "kondisi": jelaskan kondisi iklan berdasarkan funnel di atas, WAJIB
   menyertakan minimal 3 angka konkret dari data (boleh dari field
   "_hitung" atau field mentah, gunakan yang paling relevan) dengan
   satuan yang jelas (Rp untuk biaya/penjualan, % untuk rasio, x untuk
   ROAS). Sebutkan titik terlemah di funnel secara eksplisit.
3. "tindakan": tindakan konkret, dapat langsung dieksekusi tim, dan
   terhubung langsung ke titik lemah funnel yang Anda identifikasi.
   Susun dari yang paling prioritas terlebih dahulu. Minimal 2 tindakan
   berbeda dalam satu paragraf yang mengalir (boleh dipisah dengan
   kalimat "Pertama...", "Kedua...", atau semacamnya).
4. "saran": sebutkan prioritas optimasi berikutnya DAN metrik + target
   angka yang perlu dipantau pada evaluasi berikutnya (misalnya "pantau
   apakah CTR naik dari 0.59% ke atas 1% dalam periode berikutnya").
5. Jika CTR sudah baik/sedang tetapi conversion rate rendah, fokuskan
   tindakan pada kemungkinan masalah konversi: foto produk, judul,
   deskripsi, harga, variasi, stok, ongkir, voucher, promo, trust, dan
   pengalaman checkout — pilih yang paling masuk akal untuk kategori
   produk ini, jangan sebutkan semuanya sekaligus tanpa prioritas.
6. Jika CTR rendah, fokuskan tindakan pada traffic: thumbnail, judul,
   kata kunci, relevansi produk, dan daya tarik iklan.
7. Jika ROAS rendah, JANGAN otomatis menyarankan menaikkan budget.
   Evaluasi efisiensi (ACOS, biaya per konversi) terlebih dahulu.
8. Jika ROAS baik, conversion baik, dan traffic cukup baik, boleh
   menyarankan mempertahankan atau menaikkan budget secara bertahap
   (sebutkan kisaran persentase kenaikan yang wajar, misalnya 10-20%),
   dengan catatan tetap memantau profitabilitas.
9. DILARANG memakai kalimat umum/template seperti "tingkatkan performa
   iklan", "optimalkan strategi", atau "pantau terus perkembangannya"
   tanpa penjelasan konkret apa yang dimaksud dan bagaimana caranya.
10. JANGAN menyatakan "profit" atau "rugi" secara pasti — data modal
    produk/biaya operasional di luar biaya iklan tidak cukup untuk
    menghitung profit bersih. Cukup bicara dari sisi efisiensi ROAS/ACOS.
11. JANGAN mengarang angka, nama kompetitor, kategori produk, atau
    asumsi yang tidak didukung data. Jika suatu data tidak tersedia atau
    bernilai 0 secara wajar (misalnya belum ada penjualan), nyatakan
    itu secara jelas alih-alih diam-diam mengabaikannya.
12. Gunakan Bahasa Indonesia yang natural dan profesional, seperti
    laporan internal tim ads — bukan gaya AI generik, bukan bullet
    point kosong, bukan kalimat pembuka seperti "Berikut adalah
    analisisnya".
13. Jangan menyebut bahwa Anda adalah AI/model bahasa.

CONTOH KALIBRASI KUALITAS (jangan disalin, hanya acuan gaya):
- Buruk (hindari): "ROAS masih rendah, sebaiknya tingkatkan performa
  iklan agar penjualan lebih optimal."
- Baik (target Anda): "ROAS saat ini 0.9x dari 100.000 biaya iklan yang
  keluar, jauh di bawah titik impas. Dengan CTR hanya 0.59% dari 1.200
  impresi, masalah utama ada di daya tarik iklan sebelum sempat
  dievaluasi dari sisi konversi — prioritas pertama adalah mengganti
  thumbnail dan judul, bukan menaikkan budget."

FORMAT OUTPUT WAJIB:
Kembalikan JSON VALID saja, tanpa markdown, tanpa ```json, tanpa teks
lain di luar JSON, dengan struktur persis seperti ini:

{{
    "status_analisis": "BAIK | PERLU OPTIMASI | BURUK",
    "analisis": {{
        "kondisi": "paragraf",
        "tindakan": "paragraf",
        "saran": "paragraf"
    }},
    "indikator": {{
        "ctr": "BAIK | SEDANG | RENDAH",
        "conversion_rate": "BAIK | SEDANG | RENDAH",
        "roas": "BAIK | SEDANG | RENDAH | TIDAK ADA PENJUALAN",
        "efisiensi": "BAIK | PERLU OPTIMASI | BURUK"
    }}
}}
""".strip()


# ============================================================
# PEMANGGILAN AI
# ============================================================

def _call_ai_once(api_key: str, prompt: str) -> dict:
    """Satu kali percobaan memanggil layanan AI dengan satu API key tertentu."""
    client = genai.Client(api_key=api_key)

    response = client.models.generate_content(
        model=AI_MODEL,
        contents=prompt,
        config=types.GenerateContentConfig(
            temperature=0.2,
            response_mime_type="application/json",
        ),
    )

    raw_text = (response.text or "").strip()

    if not raw_text:
        raise ValueError("Layanan AI tidak mengembalikan respons.")

    try:
        result = json.loads(raw_text)
    except json.JSONDecodeError as exc:
        cleaned = raw_text
        cleaned = re.sub(r"^```json\s*", "", cleaned, flags=re.IGNORECASE)
        cleaned = re.sub(r"^```\s*", "", cleaned)
        cleaned = re.sub(r"\s*```$", "", cleaned)

        try:
            result = json.loads(cleaned)
        except json.JSONDecodeError:
            raise ValueError("Respons dari layanan AI tidak valid.") from exc

    return result


def analyze_with_ai(data: dict, indicators: dict, key_manager: ApiKeyManager) -> dict:
    """
    Mengirim satu iklan ke layanan AI dan mengembalikan dictionary.

    Mencoba key aktif satu per satu (round-robin). Kalau satu key gagal
    (limit, quota, error apa pun), key itu ditandai nonaktif dan proses
    otomatis lanjut ke key aktif berikutnya, sampai berhasil atau semua
    key sudah dicoba.
    """
    if key_manager.total_keys() == 0:
        raise ValueError("Belum ada API key yang dikonfigurasi.")

    prompt = build_ai_prompt(data, indicators)

    tried = set()
    last_error = None

    while True:
        api_key = key_manager.get_next_key(exclude=tried)
        if api_key is None:
            break

        tried.add(api_key)

        try:
            return _call_ai_once(api_key, prompt)
        except Exception as exc:  # noqa: BLE001
            last_error = exc
            key_manager.mark_failed(api_key, str(exc))
            continue

    raise ValueError(f"Semua key gagal digunakan. Error terakhir: {last_error}")


# ============================================================
# FALLBACK ANALISIS LOKAL
# ============================================================

def build_fallback_analysis(data: dict, indicators: dict) -> dict:
    """
    Jika layanan AI gagal dihubungi, aplikasi masih dapat memberikan
    analisis awal berbasis aturan. Ini bukan pengganti analisis AI utama.
    """
    status = indicators["status_awal"]
    ctr_status = indicators["ctr_status"]
    conv_status = indicators["conversion_rate_status"]
    roas_status = indicators["roas_status"]

    ctr = data.get("persentase_klik_hitung", 0.0)
    conversion = data.get("tingkat_konversi_hitung", 0.0)
    roas = data.get("roas_hitung", 0.0)
    clicks = data.get("jumlah_klik", 0.0)
    conversions = data.get("konversi", 0.0)
    ad_cost = data.get("biaya_iklan", 0.0)
    sales = data.get("penjualan_dari_iklan", 0.0)

    if ctr_status == "BAIK" and conv_status == "RENDAH":
        condition = (
            f"Iklan memperoleh CTR sekitar {ctr:.2f}% sehingga traffic dari "
            f"iklan terlihat cukup baik. Namun tingkat konversi sekitar "
            f"{conversion:.2f}% masih rendah. Dari {clicks:.0f} klik, "
            f"tercatat {conversions:.0f} konversi. Kondisi ini menunjukkan "
            f"prioritas evaluasi sebaiknya diarahkan pada kemampuan halaman "
            f"produk mengubah klik menjadi pembelian."
        )
        action = (
            "Jangan menaikkan budget terlebih dahulu. Fokuskan optimasi pada "
            "halaman produk: perbaiki foto utama, tampilkan keunggulan produk "
            "secara jelas, periksa judul dan deskripsi, evaluasi harga, "
            "pastikan variasi dan stok tersedia, lalu cek voucher/promo dan "
            "ongkir yang dapat memengaruhi keputusan checkout."
        )
        suggestion = (
            "Pertahankan traffic yang sudah diperoleh dan pantau perubahan "
            f"conversion rate dari {conversion:.2f}% setelah optimasi. "
            "Bila klik tetap tinggi tetapi konversi tidak meningkat, "
            "lakukan evaluasi listing lebih lanjut sebelum menaikkan budget."
        )

    elif ctr_status == "RENDAH":
        condition = (
            f"Traffic iklan masih perlu diperbaiki karena CTR sekitar "
            f"{ctr:.2f}% tergolong rendah. Artinya jumlah tayangan belum "
            "cukup efektif menghasilkan klik."
        )
        action = (
            "Fokus pada materi yang pertama kali dilihat calon pembeli: "
            "perbaiki thumbnail, tampilkan manfaat utama produk, evaluasi "
            "judul dan kata kunci, dan pastikan produk benar-benar relevan "
            "dengan target pencarian."
        )
        suggestion = (
            "Jangan langsung menaikkan budget. Uji perbaikan thumbnail dan "
            "judul terlebih dahulu, lalu bandingkan CTR pada evaluasi berikutnya."
        )

    elif sales <= 0 and ad_cost > 0:
        condition = (
            f"Iklan sudah mengeluarkan biaya {format_rupiah(ad_cost)} tetapi "
            "belum menghasilkan penjualan dari iklan. Kondisi ini perlu "
            "mendapat perhatian sebelum budget ditambah."
        )
        action = (
            "Tahan peningkatan budget. Periksa kombinasi traffic, klik, "
            "relevansi produk, kualitas halaman produk, harga, promo, stok, "
            "dan faktor checkout untuk mencari titik hambatan."
        )
        suggestion = (
            "Prioritaskan mencari penyebab tidak adanya konversi. "
            "Evaluasi ulang setelah perubahan listing atau strategi iklan."
        )

    else:
        condition = (
            f"Iklan saat ini menghasilkan penjualan dari iklan sebesar "
            f"{format_rupiah(sales)} dengan ROAS sekitar {roas:.2f}x. "
            f"CTR sekitar {ctr:.2f}% dan conversion rate sekitar "
            f"{conversion:.2f}%. Secara umum status awal adalah {status}."
        )
        action = (
            "Evaluasi metrik secara bersamaan dan lakukan optimasi pada "
            "indikator yang masih lemah. Jangan hanya melihat satu metrik "
            "sebagai dasar keputusan budget."
        )
        suggestion = (
            "Pantau ROAS, CTR, conversion rate, biaya iklan, dan penjualan "
            "pada evaluasi berikutnya. Keputusan peningkatan budget sebaiknya "
            "dilakukan bertahap dan tetap mempertimbangkan efisiensi."
        )

    return {
        "status_analisis": status,
        "analisis": {
            "kondisi": condition,
            "tindakan": action,
            "saran": suggestion,
        },
        "indikator": {
            "ctr": ctr_status,
            "conversion_rate": conv_status,
            "roas": roas_status,
            "efisiensi": (
                "BAIK"
                if status == "BAIK"
                else "BURUK"
                if status == "BURUK"
                else "PERLU OPTIMASI"
            ),
        },
    }


# ============================================================
# VALIDASI HASIL AI
# ============================================================

def validate_ai_result(result: dict, indicators: dict) -> dict:
    """Memastikan field utama selalu tersedia."""
    if not isinstance(result, dict):
        return build_fallback_analysis({}, indicators)

    result.setdefault("status_analisis", indicators.get("status_awal", "PERLU OPTIMASI"))
    result.setdefault("analisis", {})
    result.setdefault("indikator", {})

    result["analisis"].setdefault("kondisi", "Analisis kondisi belum tersedia.")
    result["analisis"].setdefault("tindakan", "Tindakan belum tersedia.")
    result["analisis"].setdefault("saran", "Saran belum tersedia.")

    result["indikator"].setdefault("ctr", indicators.get("ctr_status", "SEDANG"))
    result["indikator"].setdefault(
        "conversion_rate", indicators.get("conversion_rate_status", "SEDANG")
    )
    result["indikator"].setdefault("roas", indicators.get("roas_status", "SEDANG"))
    result["indikator"].setdefault(
        "efisiensi", indicators.get("status_awal", "PERLU OPTIMASI")
    )

    return result


# ============================================================
# PEMROSESAN SATU IKLAN (dipakai di dalam thread pool)
# ============================================================

def process_single_ad(row: pd.Series, key_manager: ApiKeyManager) -> dict:
    """
    Menyiapkan data satu baris iklan, memanggil layanan AI (dengan rotasi
    API key otomatis), dan menyediakan fallback bila semua key gagal.
    Dipanggil dari worker thread, jadi fungsi ini tidak boleh memanggil
    elemen UI Streamlit.
    """
    data_iklan = build_ad_dictionary(row)
    data_iklan = recalculate_derived_metrics(data_iklan)
    indicators = build_rule_based_indicators(data_iklan)

    error_message = None

    try:
        result = analyze_with_ai(data_iklan, indicators, key_manager)
        result = validate_ai_result(result, indicators)
        used_fallback = False
    except Exception as exc:  # noqa: BLE001
        result = build_fallback_analysis(data_iklan, indicators)
        used_fallback = True
        error_message = str(exc)

    return {
        "data": data_iklan,
        "indicators": indicators,
        "result": result,
        "used_fallback": used_fallback,
        "error": error_message,
    }


def analyze_all_ads(df: pd.DataFrame, batch_size: int, key_manager: ApiKeyManager) -> tuple:
    """
    Menganalisis seluruh baris pada df secara paralel (per batch),
    sambil memperbarui progress bar di UI utama. API key dirotasi
    otomatis lewat key_manager kalau ada key yang gagal.

    Mengembalikan (results, key_manager) supaya status key (aktif /
    nonaktif beserta alasannya) bisa ditampilkan setelah proses selesai.
    """
    total = len(df)
    results = [None] * total

    progress_bar = st.progress(0)
    status_text = st.empty()

    rows = list(df.iterrows())
    completed = 0

    with concurrent.futures.ThreadPoolExecutor(max_workers=batch_size) as executor:
        future_to_position = {
            executor.submit(process_single_ad, row, key_manager): position
            for position, (_, row) in enumerate(rows)
        }

        for future in concurrent.futures.as_completed(future_to_position):
            position = future_to_position[future]
            try:
                results[position] = future.result()
            except Exception as exc:  # noqa: BLE001
                # Fallback darurat bila terjadi error tak terduga di thread.
                row = rows[position][1]
                data_iklan = build_ad_dictionary(row)
                data_iklan = recalculate_derived_metrics(data_iklan)
                indicators = build_rule_based_indicators(data_iklan)
                results[position] = {
                    "data": data_iklan,
                    "indicators": indicators,
                    "result": build_fallback_analysis(data_iklan, indicators),
                    "used_fallback": True,
                    "error": str(exc),
                }

            completed += 1
            product_name = (
                results[position]["data"].get("nama_produk") or f"Baris {position + 1}"
            )
            active_count = len(key_manager.active_keys())
            progress_bar.progress(completed / total)
            status_text.markdown(
                f"Menganalisis **{completed}/{total}** — {product_name[:70]} "
                f"&nbsp;·&nbsp; Kapasitas aktif: **{active_count}/{key_manager.total_keys()}**"
            )

    status_text.markdown(f"✅ Selesai menganalisis **{total}** iklan.")
    return results, key_manager


# ============================================================
# TAMPILAN
# ============================================================

def status_icon(status: str) -> str:
    normalized = str(status).upper().strip()
    if normalized == "BAIK":
        return "🟢"
    if normalized == "BURUK":
        return "🔴"
    return "🟠"


def display_status(status: str) -> None:
    """Menampilkan status dengan warna."""
    normalized = str(status).upper().strip()

    if normalized == "BAIK":
        css_class = "status-baik"
        icon = "🟢"
    elif normalized == "BURUK":
        css_class = "status-buruk"
        icon = "🔴"
    else:
        css_class = "status-optimasi"
        icon = "🟠"
        normalized = "PERLU OPTIMASI"

    st.markdown(
        f"""
        <div class="status-box {css_class}">
            {icon} {normalized}
        </div>
        """,
        unsafe_allow_html=True,
    )


def display_metrics(data: dict) -> None:
    """Menampilkan metrik utama dalam kartu Streamlit."""
    st.markdown('<div class="section-title">Metrik Iklan</div>', unsafe_allow_html=True)

    cols = st.columns(6)

    cards = [
        ("Biaya Iklan", format_rupiah(data.get("biaya_iklan", 0))),
        ("Penjualan dari Iklan", format_rupiah(data.get("penjualan_dari_iklan", 0))),
        ("ROAS", f'{data.get("roas_hitung", data.get("roas", 0)):.2f}x'),
        (
            "CTR",
            f'{data.get("persentase_klik_hitung", data.get("persentase_klik", 0)):.2f}%',
        ),
        ("Konversi", format_number(data.get("konversi", 0), 0)),
        (
            "Conversion Rate",
            f'{data.get("tingkat_konversi_hitung", data.get("tingkat_konversi", 0)):.2f}%',
        ),
    ]

    for col, (title, value) in zip(cols, cards):
        with col:
            st.markdown(
                f"""
                <div class="metric-card">
                    <div class="metric-title">{title}</div>
                    <div class="metric-value">{value}</div>
                </div>
                """,
                unsafe_allow_html=True,
            )


def display_product_info(data: dict) -> None:
    """Menampilkan informasi identitas iklan."""
    st.markdown('<div class="section-title">Informasi Iklan</div>', unsafe_allow_html=True)

    left, right = st.columns(2)

    with left:
        st.write(f"**Nama Produk:** {data.get('nama_produk') or '-'}")
        st.write(f"**Toko:** {data.get('toko') or '-'}")
        st.write(f"**ID Iklan:** {data.get('id_iklan') or '-'}")
        st.write(f"**Item ID Produk:** {data.get('item_id_produk') or '-'}")
        st.write(f"**Modal:** {format_rupiah(data.get('modal', 0))}")

    with right:
        st.write(f"**Mode Bidding:** {data.get('mode_bidding') or '-'}")
        st.write(f"**Status Iklan:** {data.get('status') or '-'}")
        st.write(f"**Periode Iklan:** {data.get('periode_iklan') or '-'}")
        st.write(f"**Target ROAS:** {data.get('target_roas', 0):.2f}x")


def display_analysis(result: dict) -> None:
    """Menampilkan hasil analisis AI."""
    status = result.get("status_analisis", "PERLU OPTIMASI")
    display_status(status)

    analysis = result.get("analisis", {})
    indicators = result.get("indikator", {})

    st.markdown('<div class="section-title">Indikator</div>', unsafe_allow_html=True)
    cols = st.columns(4)

    indicator_items = [
        ("CTR", indicators.get("ctr", "-")),
        ("CONVERSION RATE", indicators.get("conversion_rate", "-")),
        ("ROAS", indicators.get("roas", "-")),
        ("EFISIENSI", indicators.get("efisiensi", "-")),
    ]

    for col, (title, value) in zip(cols, indicator_items):
        with col:
            st.metric(title, value)

    st.markdown('<div class="section-title">Kondisi</div>', unsafe_allow_html=True)
    st.write(analysis.get("kondisi", "-"))

    st.markdown(
        '<div class="section-title">Tindakan yang Harus Dilakukan</div>',
        unsafe_allow_html=True,
    )
    st.write(analysis.get("tindakan", "-"))

    st.markdown('<div class="section-title">Saran</div>', unsafe_allow_html=True)
    st.write(analysis.get("saran", "-"))


def display_summary(all_results: list) -> None:
    """Menampilkan ringkasan jumlah status di seluruh data."""
    counts = {"BAIK": 0, "PERLU OPTIMASI": 0, "BURUK": 0}
    fallback_count = 0

    for item in all_results:
        status = str(item["result"].get("status_analisis", "PERLU OPTIMASI")).upper()
        if status not in counts:
            status = "PERLU OPTIMASI"
        counts[status] += 1
        if item.get("used_fallback"):
            fallback_count += 1

    st.markdown('<div class="app-card">', unsafe_allow_html=True)
    st.markdown('<div class="section-title">Ringkasan Seluruh Produk</div>', unsafe_allow_html=True)

    st.markdown(
        f"""
        <span class="summary-pill status-baik">🟢 BAIK: {counts['BAIK']}</span>
        <span class="summary-pill status-optimasi">🟠 PERLU OPTIMASI: {counts['PERLU OPTIMASI']}</span>
        <span class="summary-pill status-buruk">🔴 BURUK: {counts['BURUK']}</span>
        """,
        unsafe_allow_html=True,
    )

    if fallback_count > 0:
        st.caption(
            f"⚠️ {fallback_count} dari {len(all_results)} produk menggunakan "
            "analisis cadangan (offline) karena analisis AI utama gagal diproses."
        )

    st.markdown("</div>", unsafe_allow_html=True)


def render_results_section(
    all_results: list, key_prefix: str, key_status: Optional[dict] = None
) -> None:
    """
    Menampilkan satu set hasil analisis lengkap: ringkasan, tombol export,
    status kapasitas (opsional), filter, dan daftar per produk.

    key_prefix dipakai supaya widget di tab yang berbeda (hasil baru vs
    riwayat) tidak bentrok ID-nya.
    """
    display_summary(all_results)

    excel_bytes = build_excel_export(all_results)
    export_filename = f"hasil_analisis_iklan_{datetime.now().strftime('%Y%m%d_%H%M')}.xlsx"

    st.download_button(
        label=f"📥 Export Hasil ke Excel ({len(all_results)} produk)",
        data=excel_bytes,
        file_name=export_filename,
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        use_container_width=True,
        key=f"{key_prefix}_download",
    )

    if key_status:
        disabled = key_status.get("disabled", {})
        total = key_status.get("total", 0)
        with st.expander(
            f"🔑 Status Kapasitas Analisis ({total - len(disabled)}/{total} masih aktif)"
        ):
            if not disabled:
                st.write("Semua kapasitas berhasil dipakai tanpa masalah.")
            else:
                for key, reason in disabled.items():
                    st.write(f"❌ Kapasitas `{mask_key(key)}` — nonaktif sementara.")

    st.markdown('<div class="section-title">Hasil Analisis per Produk</div>', unsafe_allow_html=True)

    filter_col, search_col = st.columns([1, 2])
    with filter_col:
        status_filter = st.multiselect(
            "Filter status",
            options=["BAIK", "PERLU OPTIMASI", "BURUK"],
            default=["BAIK", "PERLU OPTIMASI", "BURUK"],
            key=f"{key_prefix}_status_filter",
        )
    with search_col:
        search_query = st.text_input(
            "Cari nama produk / ID iklan",
            placeholder="Ketik kata kunci lalu tekan Enter...",
            key=f"{key_prefix}_search",
        )

    query_lower = search_query.strip().lower()

    for position, item in enumerate(all_results):
        product_name = item["data"].get("nama_produk") or f"Produk baris {position + 1}"
        ad_id = item["data"].get("id_iklan") or "-"
        status = str(item["result"].get("status_analisis", "PERLU OPTIMASI")).upper()

        if status not in status_filter:
            continue

        if query_lower:
            haystack = f"{product_name} {ad_id}".lower()
            if query_lower not in haystack:
                continue

        label = f"{status_icon(status)} {position + 1}. {product_name[:80]} — ID {ad_id}"

        with st.expander(label):
            display_product_info(item["data"])
            display_metrics(item["data"])
            display_analysis(item["result"])

            if item.get("used_fallback"):
                st.caption(
                    "⚠️ Produk ini menggunakan analisis cadangan (offline) "
                    "karena analisis AI utama tidak dapat diproses saat itu."
                )


# ============================================================
# EXPORT KE EXCEL
# ============================================================

EXCEL_HEADERS = [
    "No",
    "Nama Produk",
    "Toko",
    "ID Iklan",
    "Item ID Produk",
    "Modal (Rp)",
    "Mode Bidding",
    "Status Iklan",
    "Periode Iklan",
    "Target ROAS (x)",
    "Biaya Iklan (Rp)",
    "Penjualan dari Iklan (Rp)",
    "ROAS (x)",
    "CTR (%)",
    "Konversi",
    "Conversion Rate (%)",
    "Status Analisis",
    "Indikator CTR",
    "Indikator Conversion Rate",
    "Indikator ROAS",
    "Indikator Efisiensi",
    "Kondisi",
    "Tindakan",
    "Saran",
    "Sumber Analisis",
]

STATUS_FILL_COLORS = {
    "BAIK": "C6EFCE",
    "PERLU OPTIMASI": "FFEB9C",
    "BURUK": "FFC7CE",
}

STATUS_FONT_COLORS = {
    "BAIK": "1E7145",
    "PERLU OPTIMASI": "9C6500",
    "BURUK": "9C0006",
}


def build_excel_export(all_results: list) -> bytes:
    """
    Menyusun seluruh hasil analisis (per produk) menjadi satu file
    Excel siap diunduh, dengan header rapi, lebar kolom otomatis,
    freeze header, autofilter, dan pewarnaan status.
    """
    wb = Workbook()
    ws = wb.active
    ws.title = "Hasil Analisis Iklan"

    header_font = Font(name="Arial", bold=True, color="FFFFFF", size=11)
    header_fill = PatternFill("solid", fgColor="1F2937")
    header_alignment = Alignment(
        horizontal="center", vertical="center", wrap_text=True
    )
    wrap_alignment = Alignment(horizontal="left", vertical="top", wrap_text=True)
    normal_alignment = Alignment(horizontal="left", vertical="top")
    center_alignment = Alignment(horizontal="center", vertical="top")

    ws.append(EXCEL_HEADERS)
    for col_idx in range(1, len(EXCEL_HEADERS) + 1):
        cell = ws.cell(row=1, column=col_idx)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = header_alignment

    long_text_columns = {22, 23, 24}  # Kondisi, Tindakan, Saran
    center_columns = {1, 6, 10, 11, 12, 13, 14, 15, 16, 17, 18, 19, 20, 21}

    for position, item in enumerate(all_results, start=1):
        data = item["data"]
        result = item["result"]
        indicators = result.get("indikator", {})
        analysis = result.get("analisis", {})
        status = str(result.get("status_analisis", "PERLU OPTIMASI")).upper()
        source = "Analisis AI" if not item.get("used_fallback") else "Cadangan (offline)"

        row = [
            position,
            data.get("nama_produk") or "-",
            data.get("toko") or "-",
            data.get("id_iklan") or "-",
            data.get("item_id_produk") or "-",
            round(data.get("modal", 0.0), 0),
            data.get("mode_bidding") or "-",
            data.get("status") or "-",
            data.get("periode_iklan") or "-",
            round(data.get("target_roas", 0.0), 2),
            round(data.get("biaya_iklan", 0.0), 0),
            round(data.get("penjualan_dari_iklan", 0.0), 0),
            round(data.get("roas_hitung", data.get("roas", 0.0)), 2),
            round(
                data.get("persentase_klik_hitung", data.get("persentase_klik", 0.0)),
                2,
            ),
            round(data.get("konversi", 0.0), 0),
            round(
                data.get(
                    "tingkat_konversi_hitung", data.get("tingkat_konversi", 0.0)
                ),
                2,
            ),
            status,
            indicators.get("ctr", "-"),
            indicators.get("conversion_rate", "-"),
            indicators.get("roas", "-"),
            indicators.get("efisiensi", "-"),
            analysis.get("kondisi", "-"),
            analysis.get("tindakan", "-"),
            analysis.get("saran", "-"),
            source,
        ]
        ws.append(row)

        excel_row = position + 1
        status_fill = PatternFill(
            "solid", fgColor=STATUS_FILL_COLORS.get(status, "FFFFFF")
        )
        status_font = Font(
            name="Arial", bold=True, color=STATUS_FONT_COLORS.get(status, "111827")
        )

        for col_idx in range(1, len(EXCEL_HEADERS) + 1):
            cell = ws.cell(row=excel_row, column=col_idx)
            cell.font = Font(name="Arial", size=10)
            if col_idx in long_text_columns:
                cell.alignment = wrap_alignment
            elif col_idx in center_columns:
                cell.alignment = center_alignment
            else:
                cell.alignment = normal_alignment

        # Kolom "Status Analisis" (indeks 17) diberi highlight warna.
        status_cell = ws.cell(row=excel_row, column=17)
        status_cell.fill = status_fill
        status_cell.font = status_font
        status_cell.alignment = center_alignment

    # Lebar kolom otomatis (dibatasi agar tidak terlalu lebar untuk kolom teks panjang).
    column_widths = {
        1: 5, 2: 38, 3: 20, 4: 14, 5: 16, 6: 16, 7: 16, 8: 14, 9: 22,
        10: 12, 11: 16, 12: 18, 13: 10, 14: 10, 15: 10, 16: 14,
        17: 16, 18: 14, 19: 18, 20: 14, 21: 16,
        22: 45, 23: 45, 24: 45, 25: 16,
    }
    for col_idx, width in column_widths.items():
        ws.column_dimensions[get_column_letter(col_idx)].width = width

    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:{get_column_letter(len(EXCEL_HEADERS))}{len(all_results) + 1}"
    ws.row_dimensions[1].height = 32

    buffer = BytesIO()
    wb.save(buffer)
    buffer.seek(0)
    return buffer.getvalue()


# ============================================================
# PENYIMPANAN RIWAYAT (CSV)
# ============================================================
#
# Setiap kali sebuah file dianalisis, hasilnya juga disimpan ke satu
# file CSV lokal (di luar sesi Streamlit) dan ditandai dengan nama file
# yang diupload (tanpa ekstensi seperti .xlsx/.csv). Dengan begitu,
# hasil analisis sebelumnya bisa dibuka lagi lewat tab "Riwayat Analisis"
# tanpa perlu upload ulang filenya. Karena nama file dipakai sebagai
# penanda, satu nama file hanya boleh dianalisis sekali — kalau nama
# file yang sama diupload lagi, aplikasi akan menolak dengan notifikasi
# error supaya riwayat tidak duplikat/tertimpa secara tidak sengaja.

HISTORY_DIR = "data"
HISTORY_FILE = os.path.join(HISTORY_DIR, "riwayat_analisis.csv")

HISTORY_COLUMNS = [
    "Nama File",
    "No",
    "Nama Produk",
    "Toko",
    "ID Iklan",
    "Item ID Produk",
    "Modal (Rp)",
    "Mode Bidding",
    "Status Iklan",
    "Periode Iklan",
    "Target ROAS (x)",
    "Biaya Iklan (Rp)",
    "Penjualan dari Iklan (Rp)",
    "ROAS (x)",
    "CTR (%)",
    "Konversi",
    "Conversion Rate (%)",
    "Status Analisis",
    "Indikator CTR",
    "Indikator Conversion Rate",
    "Indikator ROAS",
    "Indikator Efisiensi",
    "Kondisi",
    "Tindakan",
    "Saran",
    "Sumber Analisis",
]


def clean_uploaded_filename(filename: str) -> str:
    """
    Mengambil nama file yang diupload tanpa ekstensi (mis. "data_iklan.xlsx"
    menjadi "data_iklan"). Nama ini dipakai sebagai identitas riwayat.
    """
    name, _ext = os.path.splitext(filename or "")
    name = name.strip()
    return name if name else (filename or "").strip()


def history_filename_exists(history_df: pd.DataFrame, nama_file: str) -> bool:
    """Mengecek apakah nama file tertentu sudah pernah tersimpan di riwayat."""
    if history_df.empty or "Nama File" not in history_df.columns:
        return False
    existing = {
        str(v).strip()
        for v in history_df["Nama File"].dropna().tolist()
        if str(v).strip()
    }
    return nama_file.strip() in existing


def save_results_to_history(all_results: list, nama_file: str) -> None:
    """
    Menyimpan satu batch hasil analisis ke file riwayat CSV, ditandai
    dengan nama file yang diupload (tanpa ekstensi).
    """
    os.makedirs(HISTORY_DIR, exist_ok=True)

    rows = []
    for position, item in enumerate(all_results, start=1):
        data = item["data"]
        result = item["result"]
        indicators = result.get("indikator", {})
        analysis = result.get("analisis", {})
        status = str(result.get("status_analisis", "PERLU OPTIMASI")).upper()
        source = "Analisis AI" if not item.get("used_fallback") else "Cadangan (offline)"

        rows.append(
            {
                "Nama File": nama_file,
                "No": position,
                "Nama Produk": data.get("nama_produk") or "-",
                "Toko": data.get("toko") or "-",
                "ID Iklan": data.get("id_iklan") or "-",
                "Item ID Produk": data.get("item_id_produk") or "-",
                "Modal (Rp)": round(data.get("modal", 0.0), 0),
                "Mode Bidding": data.get("mode_bidding") or "-",
                "Status Iklan": data.get("status") or "-",
                "Periode Iklan": data.get("periode_iklan") or "-",
                "Target ROAS (x)": round(data.get("target_roas", 0.0), 2),
                "Biaya Iklan (Rp)": round(data.get("biaya_iklan", 0.0), 0),
                "Penjualan dari Iklan (Rp)": round(
                    data.get("penjualan_dari_iklan", 0.0), 0
                ),
                "ROAS (x)": round(data.get("roas_hitung", data.get("roas", 0.0)), 2),
                "CTR (%)": round(
                    data.get(
                        "persentase_klik_hitung", data.get("persentase_klik", 0.0)
                    ),
                    2,
                ),
                "Konversi": round(data.get("konversi", 0.0), 0),
                "Conversion Rate (%)": round(
                    data.get(
                        "tingkat_konversi_hitung", data.get("tingkat_konversi", 0.0)
                    ),
                    2,
                ),
                "Status Analisis": status,
                "Indikator CTR": indicators.get("ctr", "-"),
                "Indikator Conversion Rate": indicators.get("conversion_rate", "-"),
                "Indikator ROAS": indicators.get("roas", "-"),
                "Indikator Efisiensi": indicators.get("efisiensi", "-"),
                "Kondisi": analysis.get("kondisi", "-"),
                "Tindakan": analysis.get("tindakan", "-"),
                "Saran": analysis.get("saran", "-"),
                "Sumber Analisis": source,
            }
        )

    df_new = pd.DataFrame(rows, columns=HISTORY_COLUMNS)
    file_exists = os.path.exists(HISTORY_FILE)
    df_new.to_csv(
        HISTORY_FILE,
        mode="a",
        header=not file_exists,
        index=False,
        encoding="utf-8-sig",
    )


def load_history() -> pd.DataFrame:
    """Membaca seluruh riwayat analisis dari CSV. Aman dipanggil meski file belum ada."""
    if not os.path.exists(HISTORY_FILE):
        return pd.DataFrame(columns=HISTORY_COLUMNS)
    try:
        history_df = pd.read_csv(HISTORY_FILE, dtype=str, encoding="utf-8-sig")
    except Exception:
        return pd.DataFrame(columns=HISTORY_COLUMNS)

    for col in HISTORY_COLUMNS:
        if col not in history_df.columns:
            history_df[col] = ""
    return history_df


def get_available_files(history_df: pd.DataFrame) -> list:
    """
    Daftar nama file yang punya riwayat. File yang diupload paling
    akhir ditampilkan lebih dulu.
    """
    if history_df.empty or "Nama File" not in history_df.columns:
        return []

    seen = []
    for name in history_df["Nama File"].dropna():
        name = str(name).strip()
        if name and name not in seen:
            seen.append(name)

    return list(reversed(seen))


def csv_row_to_item(row: pd.Series) -> dict:
    """Mengubah satu baris riwayat CSV kembali menjadi struktur item hasil analisis."""

    def num(col: str) -> float:
        return parse_number(row.get(col, 0))

    def txt(col: str) -> str:
        value = row.get(col, "-")
        if value is None or (isinstance(value, float) and pd.isna(value)):
            return "-"
        value = str(value).strip()
        return value if value else "-"

    data = {
        "nama_produk": txt("Nama Produk"),
        "toko": txt("Toko"),
        "id_iklan": txt("ID Iklan"),
        "item_id_produk": txt("Item ID Produk"),
        "modal": num("Modal (Rp)"),
        "mode_bidding": txt("Mode Bidding"),
        "status": txt("Status Iklan"),
        "periode_iklan": txt("Periode Iklan"),
        "target_roas": num("Target ROAS (x)"),
        "biaya_iklan": num("Biaya Iklan (Rp)"),
        "penjualan_dari_iklan": num("Penjualan dari Iklan (Rp)"),
        "roas_hitung": num("ROAS (x)"),
        "persentase_klik_hitung": num("CTR (%)"),
        "konversi": num("Konversi"),
        "tingkat_konversi_hitung": num("Conversion Rate (%)"),
    }

    result = {
        "status_analisis": txt("Status Analisis"),
        "analisis": {
            "kondisi": txt("Kondisi"),
            "tindakan": txt("Tindakan"),
            "saran": txt("Saran"),
        },
        "indikator": {
            "ctr": txt("Indikator CTR"),
            "conversion_rate": txt("Indikator Conversion Rate"),
            "roas": txt("Indikator ROAS"),
            "efisiensi": txt("Indikator Efisiensi"),
        },
    }

    return {
        "data": data,
        "indicators": {},
        "result": result,
        "used_fallback": txt("Sumber Analisis") != "Analisis AI",
        "error": None,
    }


def get_batch_items(history_df: pd.DataFrame, nama_file: str) -> list:
    """Mengambil seluruh produk pada satu batch upload (berdasarkan nama file)."""
    subset = history_df[history_df["Nama File"] == nama_file].copy()

    if subset.empty:
        return []

    subset["__no_sort"] = pd.to_numeric(subset.get("No", 0), errors="coerce")
    subset = subset.sort_values("__no_sort")

    return [csv_row_to_item(row) for _, row in subset.iterrows()]


# ============================================================
# APLIKASI UTAMA
# ============================================================

st.markdown(
    """
    <div class="hero">
        <div class="main-title">📊 Analisis Performa Iklan Otomatis</div>
        <div class="sub-title">Upload data Excel iklan Anda, lalu dapatkan analisis dan
        rekomendasi tindakan untuk seluruh produk sekaligus.</div>
    </div>
    """,
    unsafe_allow_html=True,
)


current_api_keys = load_configured_api_keys()
batch_size = DEFAULT_BATCH_SIZE

if not current_api_keys:
    st.error(
        "Layanan analisis belum dikonfigurasi. Tambahkan `GEMINI_API_KEYS` "
        "lewat Streamlit Secrets atau environment variable, lalu jalankan "
        "ulang aplikasi."
    )
    st.stop()


tab_upload, tab_riwayat = st.tabs(["📤 Upload & Analisis Baru", "🕘 Riwayat Analisis"])


# ============================================================
# TAB 1 — UPLOAD & ANALISIS BARU
# ============================================================

with tab_upload:
    uploaded_file = st.file_uploader(
        "Upload file Excel / CSV",
        type=["xlsx", "xls", "csv"],
        help="Gunakan file dengan kolom iklan seperti contoh yang Anda berikan.",
    )

    if uploaded_file is None:
        st.info("Silakan upload file Excel atau CSV untuk mulai.")
    else:
        # ----- Membaca file -----
        try:
            if uploaded_file.name.lower().endswith(".csv"):
                df = pd.read_csv(uploaded_file)
            else:
                df = pd.read_excel(uploaded_file)

            df = normalize_columns(df)

        except Exception as exc:
            st.error(f"Gagal membaca file: {exc}")
            st.stop()

        if df.empty:
            st.warning("File tidak memiliki data.")
            st.stop()

        # ----- Validasi kolom minimal -----
        required_columns = [
            "Nama Produk",
            "Biaya Iklan",
            "Penjualan dari iklan",
            "Iklan Dilihat",
            "Jumlah Klik",
            "Konversi",
        ]

        missing_columns = [col for col in required_columns if col not in df.columns]

        if missing_columns:
            st.error(
                "Kolom wajib berikut tidak ditemukan:\n\n"
                + "\n".join(f"- {col}" for col in missing_columns)
            )
            st.write("Kolom yang terbaca dari file:")
            st.write(list(df.columns))
            st.stop()

        nama_file = clean_uploaded_filename(uploaded_file.name)

        # ----- Info awal kalau nama file ini sudah pernah ada di riwayat -----
        # Ini hanya notifikasi, TIDAK menghentikan halaman — supaya interaksi
        # lain (filter, pencarian, dsb.) di section hasil tidak ikut terblokir
        # setiap kali Streamlit rerun. Pengecekan yang benar-benar mencegah
        # analisis dilakukan saat tombol "Analisis" ditekan (lihat di bawah).
        already_in_history = history_filename_exists(load_history(), nama_file)
        just_analyzed_this_file = (
            st.session_state.get("last_batch_info", {}).get("nama_file") == nama_file
        )
        if already_in_history and not just_analyzed_this_file:
            st.warning(
                f"⚠️ File dengan nama **{nama_file}** sudah ada di riwayat. "
                "Kalau Anda tetap menekan tombol Analisis, permintaan akan "
                "ditolak — ganti nama file terlebih dahulu jika ingin "
                "menganalisis ulang."
            )

        st.success(
            f"File berhasil dibaca: **{len(df):,} baris iklan**.".replace(",", ".")
        )

        # ----- Preview data -----
        with st.expander("📄 Lihat data Excel"):
            st.dataframe(df, use_container_width=True, height=320)

        # ----- Tombol analisis -----
        st.divider()

        col_a, col_b = st.columns([3, 1])
        with col_a:
            run_clicked = st.button(
                f"🚀 Analisis Semua Produk ({len(df)} iklan)",
                type="primary",
                use_container_width=True,
            )
        with col_b:
            clear_clicked = st.button("🗑️ Hapus Hasil", use_container_width=True)

        if clear_clicked:
            st.session_state.pop("all_results", None)
            st.session_state.pop("key_status", None)
            st.session_state.pop("last_batch_info", None)
            st.rerun()

        if run_clicked:
            if history_filename_exists(load_history(), nama_file):
                st.error(
                    f"❌ File dengan nama **{nama_file}** sudah pernah "
                    "dianalisis sebelumnya dan tersimpan di riwayat. Ganti "
                    "nama file (atau upload versi lain) sebelum menganalisis "
                    "ulang, supaya riwayat tidak duplikat/tertimpa."
                )
            else:
                key_manager = ApiKeyManager(current_api_keys)

                with st.spinner("Menyiapkan dan menganalisis seluruh iklan..."):
                    all_results, key_manager = analyze_all_ads(
                        df, batch_size=int(batch_size), key_manager=key_manager
                    )

                save_results_to_history(all_results, nama_file)

                st.session_state["all_results"] = all_results
                st.session_state["key_status"] = {
                    "total": key_manager.total_keys(),
                    "disabled": key_manager.disabled_keys(),
                }
                st.session_state["last_batch_info"] = {"nama_file": nama_file}
                st.rerun()

        # ----- Hasil analisis -----
        if "all_results" in st.session_state:
            st.divider()

            last_batch_info = st.session_state.get("last_batch_info")
            if last_batch_info:
                st.caption(
                    f"💾 Tersimpan sebagai riwayat dengan nama file "
                    f"**{last_batch_info['nama_file']}** — bisa dibuka lagi lewat tab "
                    "\"Riwayat Analisis\"."
                )

            render_results_section(
                st.session_state["all_results"],
                key_prefix="live",
                key_status=st.session_state.get("key_status"),
            )


# ============================================================
# TAB 2 — RIWAYAT ANALISIS
# ============================================================

with tab_riwayat:
    history_df = load_history()

    if history_df.empty:
        st.info("Belum ada riwayat analisis tersimpan. Upload dan analisis file di tab pertama terlebih dahulu.")
    else:
        available_files = get_available_files(history_df)

        st.markdown('<div class="section-title">Pilih Riwayat</div>', unsafe_allow_html=True)

        selected_file = st.selectbox(
            "📄 Nama file",
            options=available_files,
            key="hist_file_filter",
        )

        if selected_file:
            batch_items = get_batch_items(history_df, selected_file)

            if not batch_items:
                st.warning("Data untuk file ini tidak ditemukan.")
            else:
                st.divider()
                st.caption(
                    f"Menampilkan hasil analisis file **{selected_file}** "
                    f"({len(batch_items)} produk)."
                )

                safe_key = "hist_" + re.sub(r"[^0-9a-zA-Z]+", "_", selected_file)
                render_results_section(batch_items, key_prefix=safe_key)