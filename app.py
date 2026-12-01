import streamlit as st
import pandas as pd
import numpy as np
import io
from datetime import date, timedelta
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

st.set_page_config(
    page_title="OOH Planlama Stüdyosu | Medya Planlama",
    page_icon="⚡",
    layout="wide",
    initial_sidebar_state="expanded"
)

# --- KURUMSAL TEMA CSS ---
st.markdown("""
<style>
    @import url('https://fonts.googleapis.com/css2?family=Outfit:wght@400;500;600;700;800&display=swap');

    html, body, .stApp, p, label, input, select, textarea, span, div {
        font-family: 'Outfit', -apple-system, BlinkMacSystemFont, sans-serif !important;
    }

    span[data-testid="stIconMaterial"], .material-symbols-rounded, [class*="material-symbols"] {
        font-family: 'Material Symbols Rounded', 'Material Icons' !important;
    }

    .stApp {
        background: radial-gradient(circle at 50% -10%, #1e3a8a 0%, #0f172a 50%, #030712 100%) !important;
        color: #f8fafc !important;
        font-size: 15px !important;
    }

    section[data-testid="stSidebar"] {
        background: linear-gradient(180deg, #172554 0%, #090d16 100%) !important;
        border-right: 1.5px solid rgba(56, 189, 248, 0.3) !important;
    }

    .app-header {
        display: flex;
        align-items: center;
        justify-content: space-between;
        margin-bottom: 20px;
        padding-bottom: 16px;
        border-bottom: 2px solid rgba(56, 189, 248, 0.35);
    }
    .app-header h1 {
        font-size: 30px !important;
        font-weight: 800 !important;
        letter-spacing: -0.5px;
        background: linear-gradient(135deg, #38bdf8 0%, #818cf8 55%, #c084fc 100%);
        -webkit-background-clip: text;
        -webkit-text-fill-color: transparent;
        margin: 0;
    }

    div[data-testid="stWidgetLabel"] p {
        font-size: 14px !important;
        font-weight: 700 !important;
        color: #38bdf8 !important;
        margin-bottom: 6px !important;
    }

    div[data-baseweb="input"], div[data-baseweb="select"], div[data-baseweb="datepicker"] > div {
        border-radius: 12px !important;
        background-color: #172554 !important;
        border: 2px solid #3b82f6 !important;
        min-height: 50px !important;
        box-shadow: 0 6px 16px rgba(59, 130, 246, 0.22) !important;
    }
    div[data-baseweb="input"]:focus-within, div[data-baseweb="select"]:focus-within {
        border-color: #38bdf8 !important;
        box-shadow: 0 0 0 4px rgba(56, 189, 248, 0.35) !important;
    }
    div[data-baseweb="input"] input {
        font-size: 15.5px !important;
        font-weight: 600 !important;
        color: #ffffff !important;
    }

    div.stForm {
        max-width: 440px !important;
        width: 100% !important;
        margin: 50px auto !important;
        background: linear-gradient(145deg, #131f3b 0%, #0d1529 100%) !important;
        border: 2px solid rgba(56, 189, 248, 0.4) !important;
        border-radius: 20px !important;
        padding: 34px 30px !important;
        box-shadow: 0 25px 50px rgba(0,0,0,0.7) !important;
    }

    .stButton>button {
        border-radius: 12px !important;
        font-weight: 700 !important;
        font-size: 15px !important;
        height: 50px !important;
        padding: 0 20px !important;
        transition: all 0.22s ease !important;
        white-space: nowrap !important;
    }
    .stButton>button:hover {
        transform: translateY(-2px) !important;
        cursor: pointer !important;
    }

    .action-add-btn > button {
        background: linear-gradient(135deg, #059669 0%, #10b981 100%) !important;
        color: #ffffff !important;
        border: 2px solid #34d399 !important;
        box-shadow: 0 8px 22px rgba(16, 185, 129, 0.4) !important;
    }

    div[data-testid="stMetric"] {
        background: linear-gradient(145deg, #1e3a8a 0%, #0f172a 100%) !important;
        border: 2px solid rgba(56, 189, 248, 0.4) !important;
        border-radius: 16px !important;
        padding: 18px 20px !important;
    }
    div[data-testid="stMetricLabel"] {
        font-size: 13px !important;
        font-weight: 700 !important;
        color: #38bdf8 !important;
    }
    div[data-testid="stMetricValue"] {
        font-size: 28px !important;
        font-weight: 800 !important;
        color: #4ade80 !important;
    }

    .budget-strip {
        background: linear-gradient(145deg, #064e3b 0%, #0f172a 100%);
        border: 2px solid #34d399;
        border-radius: 14px;
        padding: 16px 22px;
        margin: 12px 0 18px 0;
        box-shadow: 0 8px 24px rgba(16, 185, 129, 0.22);
    }

    .table-responsive-box {
        width: 100%;
        overflow-x: auto;
        margin: 16px 0 24px 0;
        border: 2px solid rgba(56, 189, 248, 0.3);
        border-radius: 16px;
        background-color: #0f172a;
    }
    .custom-ooh-table {
        width: 100%;
        border-collapse: collapse;
        font-size: 14px;
    }
    .custom-ooh-table th {
        background: linear-gradient(180deg, #1e3a8a 0%, #172554 100%);
        color: #38bdf8;
        padding: 14px 12px;
        text-align: center !important;
        font-weight: 700;
        font-size: 13px;
        border-bottom: 2px solid #3b82f6;
        white-space: nowrap;
    }
    .custom-ooh-table td {
        padding: 12px;
        text-align: center !important;
        color: #f1f5f9;
        border-bottom: 1px solid #1e3a8a;
        white-space: nowrap;
    }
    .custom-ooh-table tbody tr:hover {
        background-color: rgba(56, 189, 248, 0.1);
    }

    .corporate-footer {
        text-align: center;
        color: #94a3b8;
        font-size: 14px;
        font-weight: 600;
        margin-top: 50px;
        padding-top: 20px;
        border-top: 2px solid rgba(56, 189, 248, 0.2);
    }
</style>
""", unsafe_allow_html=True)

# --- 1. KULLANICI GİRİŞİ ---
KULLANICI_ADI = "ibozbek"
KULLANICI_SIFRE = "ibozbek"

if "logged_in" not in st.session_state:
    st.session_state.logged_in = False
    st.session_state.username = ""

def login_form():
    st.markdown("<div style='height: 30px;'></div>", unsafe_allow_html=True)
    st.markdown("<h2 style='text-align: center; font-weight: 800; font-size: 34px; color: #38bdf8; margin-bottom: 6px;'>⚡ OOH Planlama Stüdyosu</h2>", unsafe_allow_html=True)
    st.markdown("<p style='text-align: center; color: #94a3b8; font-size: 15px; margin-bottom: 14px; font-weight: 600;'>Kurumsal Medya Planlama & Simülasyon Portalı</p>", unsafe_allow_html=True)
    with st.form("login_box"):
        user = st.text_input("Kullanıcı Adı:", placeholder="Kullanıcı adınızı giriniz")
        pwd = st.text_input("Şifre:", type="password", placeholder="••••••••")
        st.markdown("<div style='height: 8px;'></div>", unsafe_allow_html=True)
        if st.form_submit_button("Güvenli Giriş Yap", use_container_width=True, type="primary"):
            if user == KULLANICI_ADI and pwd == KULLANICI_SIFRE:
                st.session_state.logged_in = True
                st.session_state.username = user
                st.rerun()
            else:
                st.error("Kullanıcı adı veya şifre hatalı!")
    st.markdown("<div class='corporate-footer'>📌 CAFAS verileri dikkate alınarak geliştirilmiştir.</div>", unsafe_allow_html=True)

if not st.session_state.logged_in:
    login_form()
    st.stop()

# --- 2. FORMAT YARDIMCILARI ---
def tr_tam_sayi(val):
    try:
        return f"{int(round(float(val))):,}".replace(",", ".")
    except Exception:
        return str(val)

def tr_ondalik(val, basamak=2):
    try:
        fmt = f"{float(val):,.{basamak}f}"
        return fmt.replace(",", "X").replace(".", ",").replace("X", ".")
    except Exception:
        return str(val)

def format_periyod(val):
    try:
        fv = float(val)
        return str(int(fv)) if fv.is_integer() else tr_ondalik(fv, 2)
    except Exception:
        return str(val)

def temiz_sayi_al(val, default=0.0):
    if val is None or (isinstance(val, float) and np.isnan(val)):
        return default
    if pd.isna(val):
        return default
    if isinstance(val, (int, float, np.number)):
        return float(val)
    s = str(val).strip().replace("%", "").replace("₺", "").strip()
    if not s or s.lower() in ["nan", "none", ""]:
        return default
    if "." in s and "," in s:
        if s.rfind(",") > s.rfind("."):
            s = s.replace(".", "").replace(",", ".")
        else:
            s = s.replace(",", "")
    elif "," in s:
        s = s.replace(",", ".")
    elif "." in s:
        parts = s.split(".")
        if len(parts) == 2 and len(parts[1]) == 3 and parts[0].isdigit() and parts[1].isdigit():
            s = parts[0] + parts[1]
    try:
        return float(s)
    except Exception:
        return default

# --- 3. OUTDOOR.XLSX VERİ OKUYUCU ---
@st.cache_data
def outdoor_excel_yukle():
    path = "OUTDOOR.xlsx"
    xls = pd.ExcelFile(path)

    nufus_dict = {
        "Türkiye": 86920168.0,
        "Anadolu İlleri": 719000.0,
        "Starbucks İlleri": 58150000.0,
        "MacFit İlleri": 52274000.0,
        "Üni İlleri": 36462000.0
    }
    sure_dict = {
        "Durak Raket CLP": 7.0, "Billboard": 7.0, "Afiş Değiştiricili Megalight": 7.0,
        "Megalight": 7.0, "Üst Geçit Alınlık": 15.0, "Giantboard": 10.0,
        "Elektrik Direği Banner": 14.0, "Avm Dış Led Ekran": 7.0, "Dijital Raket": 7.0,
        "Dijital Ekran": 7.0, "Toplu Taşıma Ekran": 7.0, "Tramvay Raket CLP": 7.0,
        "Raket CLP": 7.0, "Otobüs Superback": 30.0, "Metrobüs Tam Kaplama": 90.0
    }
    mecra_set = set()
    kullanim_set = set()
    env_rows = []

    if "Günlük Gösterim Sayıları" in xls.sheet_names:
        df_gs = pd.read_excel(path, sheet_name="Günlük Gösterim Sayıları", header=None)
        for r in range(2, len(df_gs)):
            if df_gs.shape[1] > 16:
                il_n = str(df_gs.iloc[r, 15]).strip() if pd.notna(df_gs.iloc[r, 15]) else ""
                nuf_v = temiz_sayi_al(df_gs.iloc[r, 16], None)
                if il_n and il_n.lower() != "nan" and nuf_v and nuf_v > 0:
                    nufus_dict[il_n] = nuf_v

            if df_gs.shape[1] > 13:
                m_v = str(df_gs.iloc[r, 13]).strip() if pd.notna(df_gs.iloc[r, 13]) else ""
                if m_v and m_v.lower() != "nan":
                    mecra_set.add(m_v)

            if df_gs.shape[1] > 21:
                u_s = str(df_gs.iloc[r, 19]).strip() if pd.notna(df_gs.iloc[r, 19]) else ""
                s_v = temiz_sayi_al(df_gs.iloc[r, 21], None)
                if u_s and u_s.lower() != "nan" and s_v and s_v > 0:
                    sure_dict[u_s] = s_v

        for r in range(2, len(df_gs)):
            il_val = str(df_gs.iloc[r, 1]).strip() if df_gs.shape[1] > 1 and pd.notna(df_gs.iloc[r, 1]) else ""
            kul_val = str(df_gs.iloc[r, 2]).strip() if df_gs.shape[1] > 2 and pd.notna(df_gs.iloc[r, 2]) else ""
            uni_val = str(df_gs.iloc[r, 3]).strip() if df_gs.shape[1] > 3 and pd.notna(df_gs.iloc[r, 3]) else ""
            if not il_val or il_val.lower() in ["nan", "none", ""] or not uni_val or uni_val.lower() in ["nan", "none", ""]:
                continue
            if kul_val and kul_val.lower() != "nan":
                kullanim_set.add(kul_val)

            gost_val = temiz_sayi_al(df_gs.iloc[r, 4] if df_gs.shape[1] > 4 else 0.0, 0.0)
            frek_val = temiz_sayi_al(df_gs.iloc[r, 5] if df_gs.shape[1] > 5 else 1.0, 1.0)
            net_val = temiz_sayi_al(df_gs.iloc[r, 6] if df_gs.shape[1] > 6 else 100.0, 100.0)
            end_raw = temiz_sayi_al(df_gs.iloc[r, 7] if df_gs.shape[1] > 7 else 1.0, 1.0)
            endeks_pct = round(end_raw * 100.0, 1) if (0 < end_raw <= 3.0) else (round(end_raw, 1) if end_raw > 0 else 100.0)

            env_rows.append({
                "İl": il_val,
                "Kullanım": kul_val if kul_val else "Poster",
                "Ünite": uni_val,
                "Günlük Gösterim": gost_val,
                "Frekans": frek_val,
                "Network Adedi": max(1, int(round(net_val))),
                "Endeks (%)": endeks_pct
            })

    if "Bunu Dikkate Alma" in xls.sheet_names:
        df_bda = pd.read_excel(path, sheet_name="Bunu Dikkate Alma", header=None)
        mevcut = {(x["İl"], x["Ünite"]) for x in env_rows}
        for r in range(2, len(df_bda)):
            il_val = str(df_bda.iloc[r, 1]).strip() if df_bda.shape[1] > 1 and pd.notna(df_bda.iloc[r, 1]) else ""
            uni_val = str(df_bda.iloc[r, 2]).strip() if df_bda.shape[1] > 2 and pd.notna(df_bda.iloc[r, 2]) else ""
            if not il_val or il_val.lower() in ["nan", "none", ""] or not uni_val or uni_val.lower() in ["nan", "none", ""]:
                continue
            if (il_val, uni_val) in mevcut:
                continue

            gost_val = temiz_sayi_al(df_bda.iloc[r, 3] if df_bda.shape[1] > 3 else 0.0, 0.0)
            frek_val = temiz_sayi_al(df_bda.iloc[r, 4] if df_bda.shape[1] > 4 else 1.0, 1.0)
            net_val = temiz_sayi_al(df_bda.iloc[r, 5] if df_bda.shape[1] > 5 else 100.0, 100.0)
            end_raw = temiz_sayi_al(df_bda.iloc[r, 6] if df_bda.shape[1] > 6 else 1.0, 1.0)
            endeks_pct = round(end_raw * 100.0, 1) if (0 < end_raw <= 3.0) else (round(end_raw, 1) if end_raw > 0 else 100.0)

            env_rows.append({
                "İl": il_val,
                "Kullanım": "Poster",
                "Ünite": uni_val,
                "Günlük Gösterim": gost_val,
                "Frekans": frek_val,
                "Network Adedi": max(1, int(round(net_val))),
                "Endeks (%)": endeks_pct
            })
            mevcut.add((il_val, uni_val))

    if not mecra_set:
        mecra_set = {"Kentvizyon", "İBB / Medya A.Ş.", "Donanım Medya", "Core Medya"}
    if not kullanim_set:
        kullanim_set = {"Poster"}

    df_env = pd.DataFrame(env_rows)
    tr_nufus = float(nufus_dict.get("Türkiye", 86920168.0))
    return df_env, nufus_dict, sure_dict, sorted(list(mecra_set)), sorted(list(kullanim_set)), tr_nufus

try:
    df_env, nufus_dict, sure_dict, mecra_listesi, kullanim_listesi, TR_TOTAL_NUFUS = outdoor_excel_yukle()
except Exception as e:
    st.error(f"OUTDOOR.xlsx okuma hatası: {e}")
    df_env = pd.DataFrame(columns=["İl", "Kullanım", "Ünite", "Günlük Gösterim", "Frekans", "Network Adedi", "Endeks (%)"])
    nufus_dict = {"Türkiye": 86920168.0, "Anadolu İlleri": 719000.0}
    sure_dict = {"Billboard": 7.0, "Durak Raket CLP": 7.0}
    mecra_listesi = ["Kentvizyon"]
    kullanim_listesi = ["Poster"]
    TR_TOTAL_NUFUS = 86920168.0

# --- 4. HESAPLAMA MOTORU (ENDEKS YÜZDESİ + BÜTÇE FORMÜLLERİ) ---
def get_il_nufusu(il_adi):
    il_s = str(il_adi).strip()
    if "starbuck" in il_s.lower():
        return float(nufus_dict.get("Starbucks İlleri", 58150000.0))
    if "macfit" in il_s.lower() or "mac fit" in il_s.lower():
        return float(nufus_dict.get("MacFit İlleri", 52274000.0))
    if "üni" in il_s.lower() or "uni" in il_s.lower():
