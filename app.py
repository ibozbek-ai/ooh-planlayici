import streamlit as st
import pandas as pd
import numpy as np
import io
import os
import json
from datetime import date, timedelta
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

st.set_page_config(
    page_title="OOH Planlama Stüdyosu | Medya Yönetim Merkezi",
    page_icon="⚡",
    layout="wide",
    initial_sidebar_state="expanded"
)

# --- CANLI & KURUMSAL TEMA CSS ---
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

    div.stForm:has(input[aria-label*="Şifre"]) {
        max-width: 440px !important;
        width: 100% !important;
        margin: 50px auto !important;
        background: linear-gradient(145deg, #131f3b 0%, #0d1529 100%) !important;
        border: 2px solid rgba(56, 189, 248, 0.4) !important;
        border-radius: 20px !important;
        padding: 34px 30px !important;
        box-shadow: 0 25px 50px rgba(0,0,0,0.7) !important;
    }

    div.stForm:not(:has(input[aria-label*="Şifre"])) {
        max-width: 100% !important;
        width: 100% !important;
        margin: 16px 0 24px 0 !important;
        background: linear-gradient(145deg, #131f3b 0%, #0d1529 100%) !important;
        border: 2px solid rgba(56, 189, 248, 0.35) !important;
        border-radius: 18px !important;
        padding: 24px !important;
        box-shadow: 0 18px 40px rgba(0,0,0,0.55) !important;
    }

    .stButton>button, div[data-testid="stPopover"]>button {
        border-radius: 12px !important;
        font-weight: 700 !important;
        font-size: 15px !important;
        height: 50px !important;
        padding: 0 20px !important;
        transition: all 0.22s ease !important;
        white-space: nowrap !important;
    }
    .stButton>button:hover, div[data-testid="stPopover"]>button:hover {
        transform: translateY(-2px) !important;
        cursor: pointer !important;
    }

    .tab-btn-active > button {
        background: linear-gradient(135deg, #2563eb 0%, #06b6d4 100%) !important;
        color: #ffffff !important;
        border: 2px solid #38bdf8 !important;
        box-shadow: 0 8px 24px rgba(6, 182, 212, 0.45) !important;
    }
    .tab-btn-inactive > button {
        background: linear-gradient(135deg, #1e293b 0%, #0f172a 100%) !important;
        color: #94a3b8 !important;
        border: 2px solid #334155 !important;
    }
    .tab-btn-inactive > button:hover {
        color: #ffffff !important;
        border-color: #38bdf8 !important;
    }

    .action-add-btn > button {
        background: linear-gradient(135deg, #059669 0%, #10b981 100%) !important;
        color: #ffffff !important;
        border: 2px solid #34d399 !important;
        box-shadow: 0 8px 22px rgba(16, 185, 129, 0.4) !important;
    }

    .brand-folder-btn > button {
        background: linear-gradient(145deg, #1e3a8a 0%, #0f172a 100%) !important;
        color: #38bdf8 !important;
        border: 2px solid rgba(56, 189, 248, 0.4) !important;
        border-radius: 16px !important;
        height: 82px !important;
        font-size: 15.5px !important;
        font-weight: 700 !important;
        white-space: pre-line !important;
        line-height: 1.35 !important;
    }
    .brand-folder-btn > button:hover {
        background: linear-gradient(145deg, #2563eb 0%, #172554 100%) !important;
        color: #ffffff !important;
        border-color: #38bdf8 !important;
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
ARSIV_DOSYA = "ooh_arsiv_kayitlari.json"

if "logged_in" not in st.session_state:
    st.session_state.logged_in = False
    st.session_state.username = ""

def login_form():
    st.markdown("<div style='height: 30px;'></div>", unsafe_allow_html=True)
    st.markdown("<h2 style='text-align: center; font-weight: 800; font-size: 34px; color: #38bdf8; margin-bottom: 6px;'>⚡ OOH Planlama Stüdyosu</h2>", unsafe_allow_html=True)
    st.markdown("<p style='text-align: center; color: #94a3b8; font-size: 15px; margin-bottom: 14px; font-weight: 600;'>Kurumsal Medya Planlama & Simülasyon Portalı</p>", unsafe_allow_html=True)
    with st.form("login_gh"):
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

# --- 2. SABİTLER & FORMAT YARDIMCILARI ---
MASTER_BRANDS = [
    "BİM", "Casper", "Hayat", "Kumtel", "Muratbey", "Namet", "Maret", "Kale",
    "File Market", "Kervan", "Kastamonu Entegre", "Biota", "Daikin", "Brita", "Doğanlar Holding",
    "Paribu", "Koton", "Geberit", "Yolcu360", "Weber", "Saint-Gobain", "Pasifik Holding",
    "Turna.com", "Herbalife", "Kopaş Kozmetik", "KFC", "Makarnam", "Pidem", "HD İskender",
    "Yataş", "Burgan Bank", "Milhans", "Çizmeci Time", "Hayat Finans", "Demant", "Siemens",
    "Pozitif", "Gloria Jean's", "Karnaval", "Bosch", "De'Longhi", "Braun", "Humm", "Evolvia"
]

def load_arsiv():
    if os.path.exists(ARSIV_DOSYA):
        try:
            with open(ARSIV_DOSYA, "r", encoding="utf-8") as f:
                data = json.load(f)
                if isinstance(data, list):
                    return data
        except Exception:
            pass
    return []

def save_arsiv(rows):
    try:
        with open(ARSIV_DOSYA, "w", encoding="utf-8") as f:
            json.dump(rows, f, ensure_ascii=False, indent=2)
    except Exception:
        pass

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
    mecra_set = {
        "Kentvizyon", "İBB / Medya A.Ş.", "Donanım Medya", "Core Medya",
        "Üniversite Network", "Allcity", "Panout", "Advertcity", "Panoffect",
        "Urban", "Medya Atak", "MGS", "United", "123 Medya", "Ventus", "Vento", "Vendo"
    }
    kullanim_set = {"Poster", "Dijital", "Statik", "Giydirme"}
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
            kul_val = str(df_gs.iloc[r, 2]).strip() if df_gs.shape[1] > 2 and pd.notna(df_gs.iloc[r, 2]) else "Poster"
            uni_val = str(df_gs.iloc[r, 3]).strip() if df_gs.shape[1] > 3 and pd.notna(df_gs.iloc[r, 3]) else ""
            if not il_val or il_val.lower() in ["nan", "none", ""] or not uni_val or uni_val.lower() in ["nan", "none", ""]:
                continue
            if not kul_val or kul_val.lower() == "nan":
                kul_val = "Poster"
            kullanim_set.add(kul_val)

            gost_val = temiz_sayi_al(df_gs.iloc[r, 4] if df_gs.shape[1] > 4 else 0.0, 0.0)
            frek_val = temiz_sayi_al(df_gs.iloc[r, 5] if df_gs.shape[1] > 5 else 1.0, 1.0)
            net_val = temiz_sayi_al(df_gs.iloc[r, 6] if df_gs.shape[1] > 6 else 100.0, 100.0)
            end_raw = temiz_sayi_al(df_gs.iloc[r, 7] if df_gs.shape[1] > 7 else 1.0, 1.0)
            endeks_pct = round(end_raw * 100.0, 1) if (0 < end_raw <= 3.0) else (round(end_raw, 1) if end_raw > 0 else 100.0)

            env_rows.append({
                "İl": il_val,
                "Kullanım": kul_val,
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

            kul_guess = "Dijital" if any(k in uni_val.lower() for k in ["led", "ekran", "dijital"]) else "Poster"
            env_rows.append({
                "İl": il_val,
                "Kullanım": kul_guess,
                "Ünite": uni_val,
                "Günlük Gösterim": gost_val,
                "Frekans": frek_val,
                "Network Adedi": max(1, int(round(net_val))),
                "Endeks (%)": endeks_pct
            })
            mevcut.add((il_val, uni_val))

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
        return float(nufus_dict.get("Üni İlleri", 36462000.0))
    if "anadolu" in il_s.lower():
        v = float(nufus_dict.get("Anadolu İlleri", 719000.0))
        return v if v > 0 else 719000.0
    v = float(nufus_dict.get(il_s, 0.0))
    if v <= 0:
        v = float(nufus_dict.get("Anadolu İlleri", 719000.0))
    return v if v > 0 else 719000.0

def hesapla_satir_metrikleri(il_adi, ana_unite, adet, periyod, gun, birim_fiyat, baski_butce, endeks_yuzde):
    m_row = df_env[(df_env["İl"] == il_adi) & (df_env["Ünite"] == ana_unite)]
    if m_row.empty:
        m_row = df_env[df_env["Ünite"] == ana_unite]

    gunluk_gost = float(m_row["Günlük Gösterim"].values[0]) if not m_row.empty else 15000.0
    baz_frekans = float(m_row["Frekans"].values[0]) if not m_row.empty else 10.0
    network_adedi = float(m_row["Network Adedi"].values[0]) if not m_row.empty else 100.0

    endeks_carpan = float(endeks_yuzde) / 100.0 if float(endeks_yuzde) > 0 else 1.0

    if network_adedi > 0 and adet > 0 and periyod > 0:
        frekans = baz_frekans * ((float(adet) / network_adedi) ** 0.55) * endeks_carpan * (float(periyod) ** 0.80)
    else:
        frekans = 0.0

    toplam_gosterim = gunluk_gost * float(gun) * float(adet)
    erisim_kisi = (toplam_gosterim / frekans) if frekans > 0 else 0.0
    erisim_pct_tr = (erisim_kisi / TR_TOTAL_NUFUS) * 100.0
    grp_tr = (toplam_gosterim / TR_TOTAL_NUFUS) * 100.0

    kiralama_butcesi = float(adet) * float(birim_fiyat) * float(periyod)
    baski_butcesi = float(baski_butce)
    toplam_butce = kiralama_butcesi + baski_butcesi

    return {
        "Kiralama Bütçesi": round(kiralama_butcesi, 2),
        "Baskı Bütçesi": round(baski_butcesi, 2),
        "Toplam Bütçe": round(toplam_butce, 2),
        "Toplam Gösterim": int(round(toplam_gosterim)),
        "Frekans": round(frekans, 2),
        "Erişim (Kişi)": int(round(erisim_kisi)),
        "TR Erişim %": round(erisim_pct_tr, 2),
        "TR GRP": round(grp_tr, 2)
    }

def hesapla_kapsama(df):
    if df is None or df.empty or "Ünite (İl/Bölge)" not in df.columns:
        return 0, 0.0
    iller = {str(x).strip() for x in df["Ünite (İl/Bölge)"].dropna().unique() if str(x).strip()}
    il_say = min(81, len(iller))
    net_nuf = sum(get_il_nufusu(i) for i in iller)
    maks_er = min(100.0, round((net_nuf / TR_TOTAL_NUFUS) * 100.0, 1))
    return il_say, maks_er

# --- 5. SESSION STATE & KALICI ARŞİV ---
if "active_tab" not in st.session_state:
    st.session_state.active_tab = "simulasyon"
if "plan_rows" not in st.session_state:
    st.session_state.plan_rows = []
if "arsiv_rows" not in st.session_state:
    st.session_state.arsiv_rows = load_arsiv()
if "selected_brand" not in st.session_state:
    st.session_state.selected_brand = None
if "selected_camp" not in st.session_state:
    st.session_state.selected_camp = None

# --- 6. YAN PANEL ---
st.sidebar.markdown(f"**👤 Kullanıcı:** `{st.session_state.username}`")
if st.sidebar.button("🚪 Çıkış Yap"):
    st.session_state.logged_in = False
    st.session_state.username = ""
    st.rerun()

st.sidebar.markdown("---")
st.sidebar.subheader("⚙️ Hesaplama Ayarları")
if st.sidebar.button("🔄 OUTDOOR.xlsx Yenile", use_container_width=True):
    st.cache_data.clear()
    st.rerun()

genel_endeks_pct = st.sidebar.number_input(
    "📈 Endeks Yüzdesi (%):",
    min_value=1.0,
    max_value=500.0,
    value=100.0,
    step=1.0,
    help="Frekans formülünde (Endeks % / 100) olarak uygulanır."
)

looker_url = st.sidebar.text_input(
    "🗺️ Looker Studio Harita Linki:",
    placeholder="https://lookerstudio.google.com/embed/reporting/..."
)
st.sidebar.markdown("---")
st.sidebar.caption("⚡ Geliştirici: İbrahim Özbek Arslan")

# --- 7. FORMÜLLÜ EXCEL & HTML RAPOR ---
PLAN_COLS = [
    "Mecra", "Ünite", "Kullanım", "Ünite (İl/Bölge)", "Adet",
    "Başlangıç Tarihi", "Bitiş Tarihi", "Periyod", "Gün",
    "Birim Fiyat", "Kiralama Bütçesi", "Baskı Bütçesi", "Toplam Bütçe",
    "Toplam Gösterim", "Frekans", "Erişim (Kişi)", "TR Erişim %", "TR GRP"
]

def generate_formula_excel(df_exp, title):
    out = io.BytesIO()
    df_clean = df_exp.copy()
    if "TR Erişim %" in df_clean.columns:
        df_clean["TR Erişim %"] = df_clean["TR Erişim %"].apply(lambda x: temiz_sayi_al(x, 0.0) / 100.0)

    with pd.ExcelWriter(out, engine="openpyxl") as writer:
        df_clean.to_excel(writer, sheet_name="Medya Planı", index=False)
        wb = writer.book
        ws = wb["Medya Planı"]

        h_fill = PatternFill(start_color="1E3A8A", end_color="1E3A8A", fill_type="solid")
        h_font = Font(name="Segoe UI", size=11, bold=True, color="38BDF8")
        t_fill = PatternFill(start_color="172554", end_color="172554", fill_type="solid")
        t_font = Font(name="Segoe UI", size=11, bold=True, color="38BDF8")
        r_font = Font(name="Segoe UI", size=10, color="0F172A")
        alt_fill = PatternFill(start_color="F1F5F9", end_color="F1F5F9", fill_type="solid")
        center = Alignment(horizontal="center", vertical="center")
        border = Border(
            left=Side(style="thin", color="CBD5E1"),
            right=Side(style="thin", color="CBD5E1"),
            top=Side(style="thin", color="CBD5E1"),
            bottom=Side(style="thin", color="CBD5E1")
        )

        headers = [c.value for c in ws[1]]
        last_r = ws.max_row

        def l_of(name):
            return get_column_letter(headers.index(name) + 1) if name in headers else None

        adet_l = l_of("Adet")
        per_l = l_of("Periyod")
        bf_l = l_of("Birim Fiyat")
        kir_l = l_of("Kiralama Bütçesi")
        bas_l = l_of("Baskı Bütçesi")

        for r in range(2, last_r + 1):
            for idx, h in enumerate(headers, start=1):
                cell = ws.cell(row=r, column=idx)
                cell.border = border
                cell.font = r_font
                cell.alignment = center
                if r % 2 == 0:
                    cell.fill = alt_fill

                if h in ["Adet", "Gün", "Toplam Gösterim", "Erişim (Kişi)"]:
                    cell.number_format = "#,##0"
                elif h in ["Periyod", "Frekans", "TR GRP"]:
                    cell.number_format = "#,##0.00"
                elif h == "TR Erişim %":
                    cell.number_format = "0.00%"
                elif h == "Kiralama Bütçesi" and adet_l and bf_l and per_l:
                    cell.value = f"={adet_l}{r}*{bf_l}{r}*{per_l}{r}"
                    cell.number_format = "#,##0.00 ₺"
                elif h == "Toplam Bütçe" and kir_l and bas_l:
                    cell.value = f"={kir_l}{r}+{bas_l}{r}"
                    cell.number_format = "#,##0.00 ₺"
                elif h in ["Birim Fiyat", "Baskı Bütçesi"]:
                    cell.number_format = "#,##0.00 ₺"

        for cell in ws[1]:
            cell.fill = h_fill
            cell.font = h_font
            cell.alignment = center

        tot_r = last_r + 1
        ws.cell(row=tot_r, column=1, value="GENEL TOPLAM")
        for idx, h in enumerate(headers, start=1):
            cell = ws.cell(row=tot_r, column=idx)
            cell.fill = t_fill
            cell.font = t_font
            cell.alignment = center
            col_let = get_column_letter(idx)
            if h in ["Adet", "Toplam Gösterim", "Erişim (Kişi)"]:
                cell.value = f"=SUM({col_let}2:{col_let}{last_r})"
                cell.number_format = "#,##0"
            elif h == "TR GRP":
                cell.value = f"=SUM({col_let}2:{col_let}{last_r})"
                cell.number_format = "#,##0.00"
            elif h in ["Kiralama Bütçesi", "Baskı Bütçesi", "Toplam Bütçe"]:
                cell.value = f"=SUM({col_let}2:{col_let}{last_r})"
                cell.number_format = "#,##0.00 ₺"

        for col in ws.columns:
            m_len = max(len(str(c.value or "")) for c in col)
            ws.column_dimensions[get_column_letter(col[0].column)].width = max(m_len + 4, 14)

    return out.getvalue()

def generate_html(df_exp, title):
    cols = [c for c in PLAN_COLS if c in df_exp.columns]
    ths = "".join([f"<th>{c}</th>" for c in cols])
    trs = []
    for _, r in df_exp.iterrows():
        tds = []
        for c in cols:
            v = r[c]
            if c in ["Adet", "Gün", "Toplam Gösterim", "Erişim (Kişi)"]:
                tds.append(f"<td>{tr_tam_sayi(v)}</td>")
            elif c in ["Periyod", "Frekans", "TR GRP"]:
                tds.append(f"<td>{tr_ondalik(v, 2)}</td>")
            elif c == "TR Erişim %":
                tds.append(f"<td>%{tr_ondalik(v, 2)}</td>")
            elif c in ["Birim Fiyat", "Kiralama Bütçesi", "Baskı Bütçesi", "Toplam Bütçe"]:
                tds.append(f"<td>{tr_ondalik(v, 2)} ₺</td>")
            else:
                tds.append(f"<td>{v}</td>")
        trs.append("<tr>" + "".join(tds) + "</tr>")
    return f"""<!DOCTYPE html><html lang="tr"><head><meta charset="UTF-8"><title>{title}</title>
    <style>body{{background:#030712;color:#f8fafc;font-family:'Outfit',sans-serif;padding:24px;}}
    table{{width:100%;border-collapse:collapse;font-size:13px;}}th{{background:#1e3a8a;color:#38bdf8;padding:10px;border:1px solid #3b82f6;}}
    td{{padding:9px;border:1px solid #1e3a8a;text-align:center;}}</style></head>
    <body><h2>{title}</h2><table><thead><tr>{ths}</tr></thead><tbody>{''.join(trs)}</tbody></table></body></html>"""

# --- 8. ÜST MENÜ ---
st.markdown("""
<div class="app-header">
    <h1>⚡ OOH PLANLAMA & SİMÜLASYON MERKEZİ (GitHub v3)</h1>
</div>
""", unsafe_allow_html=True)

t1, t2, t3, t4 = st.columns(4)
with t1:
    st.markdown(f'<div class="{"tab-btn-active" if st.session_state.active_tab=="simulasyon" else "tab-btn-inactive"}">', unsafe_allow_html=True)
    if st.button("📊 Anlık Plan & Simülatör", key="gh_t1", use_container_width=True):
        st.session_state.active_tab = "simulasyon"
        st.rerun()
    st.markdown("</div>", unsafe_allow_html=True)
with t2:
    st.markdown(f'<div class="{"tab-btn-active" if st.session_state.active_tab=="arsiv" else "tab-btn-inactive"}">', unsafe_allow_html=True)
    if st.button("📁 Kampanya Yönetimi & Arşiv", key="gh_t2", use_container_width=True):
        st.session_state.active_tab = "arsiv"
        st.rerun()
    st.markdown("</div>", unsafe_allow_html=True)
with t3:
    st.markdown(f'<div class="{"tab-btn-active" if st.session_state.active_tab=="markalar" else "tab-btn-inactive"}">', unsafe_allow_html=True)
    if st.button("🏢 Markalarımız & Portföy", key="gh_t3", use_container_width=True):
        st.session_state.active_tab = "markalar"
        st.rerun()
    st.markdown("</div>", unsafe_allow_html=True)
with t4:
    st.markdown(f'<div class="{"tab-btn-active" if st.session_state.active_tab=="ornekler" else "tab-btn-inactive"}">', unsafe_allow_html=True)
    if st.button("📑 Envanter & Listeler", key="gh_t4", use_container_width=True):
        st.session_state.active_tab = "ornekler"
        st.rerun()
    st.markdown("</div>", unsafe_allow_html=True)

st.markdown("<div style='height:12px;'></div>", unsafe_allow_html=True)

# ==========================================
# 1. SEKME: ANLIK PLAN & SİMÜLATÖR
# ==========================================
if st.session_state.active_tab == "simulasyon":
    st.markdown("<h4 style='color:#38bdf8;font-weight:700;margin-bottom:8px;'>📝 MEDYA PLANI SATIRI OLUŞTUR</h4>", unsafe_allow_html=True)

    c1, c2, c3, c4, c5, c6 = st.columns([1.8, 2.0, 1.4, 2.0, 1.1, 1.4])
    with c1:
        s_mecra = st.selectbox("1. Mecra:", mecra_listesi, key="gh_mecra")
    with c2:
        uniteler_all = sorted(df_env["Ünite"].dropna().unique().tolist()) if not df_env.empty else ["Billboard"]
        s_unite = st.selectbox("2. Ünite:", uniteler_all, key="gh_unite")
    with c3:
        s_kullanim = st.selectbox("3. Kullanım:", kullanim_listesi, key="gh_kullanim")
    with c4:
        il_opts = sorted(df_env[df_env["Ünite"] == s_unite]["İl"].dropna().unique().tolist()) if not df_env.empty else ["İstanbul"]
        if not il_opts and not df_env.empty:
            il_opts = sorted(df_env["İl"].dropna().unique().tolist())
        s_unite_il = st.selectbox("4. Ünite (İl / Bölge):", il_opts or ["İstanbul"], key="gh_unite_il")
    with c5:
        s_adet = st.number_input("5. Adet:", min_value=1, value=50, step=1, key="gh_adet")
    with c6:
        s_endeks = st.number_input("Endeks (%):", min_value=1.0, max_value=500.0, value=float(genel_endeks_pct), step=1.0, key="gh_endeks")

    baz_gun = int(round(sure_dict.get(s_unite, 7.0)))

    d1, d2, d3, d4, d5, d6 = st.columns([1.6, 1.6, 1.2, 1.2, 1.5, 1.5])
    with d1:
        s_bas = st.date_input("6. Başlangıç Tarihi:", value=date(2026, 12, 1), key="gh_bas")
    with d2:
        s_bit = st.date_input("7. Bitiş Tarihi:", value=s_bas + timedelta(days=max(1, baz_gun - 1)), key="gh_bit")
    with d3:
        s_per = st.number_input("8. Periyod:", min_value=0.1, max_value=52.0, value=1.0, step=0.5, key="gh_per")
    with d4:
        oto_gun = max(1, (s_bit - s_bas).days + 1) if s_bit >= s_bas else baz_gun
        s_gun = st.number_input("9. Gün:", min_value=1, value=int(oto_gun), step=1, key="gh_gun")
    with d5:
        s_bf = st.number_input("10. Birim Fiyat (₺):", min_value=0.0, value=2500.0, step=250.0, key="gh_bf")
    with d6:
        s_baski = st.number_input("12. Baskı Bütçesi (₺):", min_value=0.0, value=15000.0, step=1000.0, key="gh_baski")

    kir_tutar = float(s_adet) * float(s_bf) * float(s_per)
    top_tutar = kir_tutar + float(s_baski)

    st.markdown(f"""
    <div class="budget-strip">
        <div style="display:flex;flex-wrap:wrap;gap:24px;justify-content:space-between;align-items:center;">
            <div>
                <div style="font-size:12px;color:#6ee7b7;font-weight:700;text-transform:uppercase;">11. Kiralama Bütçesi (Adet × Birim Fiyat × Periyod)</div>
                <div style="font-size:21px;font-weight:800;color:#fff;">{tr_tam_sayi(s_adet)} × {tr_ondalik(s_bf, 2)} ₺ × {format_periyod(s_per)} = <span style="color:#34d399;">{tr_ondalik(kir_tutar, 2)} ₺</span></div>
            </div>
            <div>
                <div style="font-size:12px;color:#38bdf8;font-weight:700;text-transform:uppercase;">13. Toplam Bütçe (Kiralama + Baskı)</div>
                <div style="font-size:24px;font-weight:800;color:#4ade80;">{tr_ondalik(top_tutar, 2)} ₺</div>
            </div>
        </div>
    </div>
    """, unsafe_allow_html=True)

    st.markdown('<div class="action-add-btn">', unsafe_allow_html=True)
    if st.button("➕ Plana Ekle", key="gh_ekle_btn", use_container_width=True):
        m_out = hesapla_satir_metrikleri(
            il_adi=s_unite_il,
            ana_unite=s_unite,
            adet=s_adet,
            periyod=s_per,
            gun=s_gun,
            birim_fiyat=s_bf,
            baski_butce=s_baski,
            endeks_yuzde=s_endeks
        )
        st.session_state.plan_rows.append({
            "Mecra": s_mecra,
            "Ünite": s_unite,
            "Kullanım": s_kullanim,
            "Ünite (İl/Bölge)": s_unite_il,
            "Adet": int(s_adet),
            "Başlangıç Tarihi": s_bas.strftime("%d.%m.%Y"),
            "Bitiş Tarihi": s_bit.strftime("%d.%m.%Y"),
            "Periyod": float(s_per),
            "Gün": int(s_gun),
            "Birim Fiyat": float(s_bf),
            "Kiralama Bütçesi": m_out["Kiralama Bütçesi"],
            "Baskı Bütçesi": m_out["Baskı Bütçesi"],
            "Toplam Bütçe": m_out["Toplam Bütçe"],
            "Toplam Gösterim": m_out["Toplam Gösterim"],
            "Frekans": m_out["Frekans"],
            "Erişim (Kişi)": m_out["Erişim (Kişi)"],
            "TR Erişim %": m_out["TR Erişim %"],
            "TR GRP": m_out["TR GRP"]
        })
        st.rerun()
    st.markdown("</div>", unsafe_allow_html=True)

    if st.session_state.plan_rows:
        df_p = pd.DataFrame(st.session_state.plan_rows)
        st.markdown("<div style='height:14px;'></div>", unsafe_allow_html=True)

        m1, m2, m3, m4 = st.columns(4)
        m1.metric("💰 Toplam Bütçe", f"{tr_ondalik(df_p['Toplam Bütçe'].sum(), 2)} ₺")
        m2.metric("📊 Toplam Gösterim", tr_tam_sayi(df_p["Toplam Gösterim"].sum()))
        m3.metric("🇹🇷 Toplam TR GRP", tr_ondalik(df_p["TR GRP"].sum(), 2))
        k_il, k_er = hesapla_kapsama(df_p)
        m4.metric("🌐 Kapsama / Erişim", f"{k_il} İl / %{tr_ondalik(k_er, 1)}")

        body_rows = []
        for _, r in df_p.iterrows():
            body_rows.append(
                f"<tr>"
                f"<td>{r['Mecra']}</td><td><strong>{r['Ünite']}</strong></td><td>{r['Kullanım']}</td><td>{r['Ünite (İl/Bölge)']}</td>"
                f"<td>{tr_tam_sayi(r['Adet'])}</td><td>{r['Başlangıç Tarihi']}</td><td>{r['Bitiş Tarihi']}</td>"
                f"<td>{format_periyod(r['Periyod'])}</td><td>{tr_tam_sayi(r['Gün'])}</td>"
                f"<td>{tr_ondalik(r['Birim Fiyat'], 2)} ₺</td><td>{tr_ondalik(r['Kiralama Bütçesi'], 2)} ₺</td>"
                f"<td>{tr_ondalik(r['Baskı Bütçesi'], 2)} ₺</td>"
                f"<td style='color:#4ade80;font-weight:800;'>{tr_ondalik(r['Toplam Bütçe'], 2)} ₺</td>"
                f"<td>{tr_tam_sayi(r['Toplam Gösterim'])}</td><td>{tr_ondalik(r['Frekans'], 2)}</td>"
                f"<td>{tr_tam_sayi(r['Erişim (Kişi)'])}</td><td>%{tr_ondalik(r['TR Erişim %'], 2)}</td>"
                f"<td>{tr_ondalik(r['TR GRP'], 2)}</td>"
                f"</tr>"
            )

        st.markdown(f"""
        <div class="table-responsive-box">
            <table class="custom-ooh-table">
                <thead>
                    <tr>
                        <th>Mecra</th><th>Ünite</th><th>Kullanım</th><th>Ünite (İl/Bölge)</th><th>Adet</th>
                        <th>Başlangıç Tarihi</th><th>Bitiş Tarihi</th><th>Periyod</th><th>Gün</th>
                        <th>Birim Fiyat</th><th>Kiralama Bütçesi</th><th>Baskı Bütçesi</th><th>Toplam Bütçe</th>
                        <th>Toplam Gösterim</th><th>Frekans</th><th>Erişim (Kişi)</th><th>TR Erişim %</th><th>TR GRP</th>
                    </tr>
                </thead>
                <tbody>{''.join(body_rows)}</tbody>
            </table>
        </div>
        """, unsafe_allow_html=True)

        b1, b2, b3, b4 = st.columns([1.2, 1.2, 1.5, 1.5])
        with b1:
            if st.button("↩️ Son Satırı Sil", use_container_width=True):
                st.session_state.plan_rows.pop()
                st.rerun()
        with b2:
            if st.button("🧹 Planı Temizle", use_container_width=True):
                st.session_state.plan_rows = []
                st.rerun()
        with b3:
            st.download_button(
                "📄 HTML Rapor İndir",
                data=generate_html(df_p, "OOH Medya Planı").encode("utf-8"),
                file_name="OOH_Medya_Plani.html",
                mime="text/html",
                use_container_width=True
            )
        with b4:
            st.download_button(
                "📊 Formüllü Excel İndir",
                data=generate_formula_excel(df_p, "OOH Medya Planı"),
                file_name="OOH_Medya_Plani_Formullu.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                use_container_width=True
            )

# ==========================================
# 2. SEKME: KAMPANYA YÖNETİMİ & ARŞİV
# ==========================================
elif st.session_state.active_tab == "arsiv":
    st.markdown("<h4 style='color:#38bdf8;font-weight:700;margin-bottom:10px;'>📁 KAMPANYA YÖNETİMİ & ARŞİV AKTARIMI</h4>", unsafe_allow_html=True)
    st.caption("Arşive gönderdiğiniz kayıtlar marka/kampanya klasörlerinde kalıcı kalır; bu sekmedeki listeden satır silebilirsiniz.")

    with st.form("arsiv_gh_form"):
        f1, f2, f3, f4 = st.columns([2, 2, 1, 1.5])
        with f1:
            m_sec = st.selectbox("Marka:", MASTER_BRANDS)
        with f2:
            k_ad = st.text_input("Kampanya Adı:", placeholder="Örn: Kırtasiye Kampanyası")
        with f3:
            y_val = st.number_input("Yıl:", min_value=2020, max_value=2035, value=2026, step=1)
        with f4:
            aylar = ["Ocak", "Şubat", "Mart", "Nisan", "Mayıs", "Haziran", "Temmuz", "Ağustos", "Eylül", "Ekim", "Kasım", "Aralık"]
            d_val = st.selectbox("Dönem:", aylar, index=11)

        if st.form_submit_button("🚀 Arşive Gönder", use_container_width=True, type="primary"):
            if not st.session_state.plan_rows:
                st.warning("Önce 'Anlık Plan & Simülatör' sekmesinden plana satır ekleyin.")
            else:
                k_temiz = k_ad.strip() if k_ad.strip() else "Genel Kampanya"
                for r in st.session_state.plan_rows:
                    item = dict(r)
                    item["Marka"] = m_sec
                    item["Kampanya Adı"] = k_temiz
                    item["Yıl"] = int(y_val)
                    item["Dönem"] = d_val
                    st.session_state.arsiv_rows.append(item)
                save_arsiv(st.session_state.arsiv_rows)
                st.session_state.plan_rows = []
                st.success(f"✅ '{m_sec} / {k_temiz}' arşive kaydedildi ve aktif çalışma listesinden temizlendi.")
                st.rerun()

    if st.session_state.arsiv_rows:
        st.markdown("<h5 style='color:#38bdf8;font-weight:700;margin-top:14px;'>📋 Arşiv Listesi (Bu Sekmeden Silinebilir)</h5>", unsafe_allow_html=True)
        df_ar = pd.DataFrame(st.session_state.arsiv_rows)
        st.dataframe(df_ar, use_container_width=True)

        s1, s2 = st.columns([2, 1])
        with s1:
            sec_sil_idx = st.selectbox(
                "Silinecek Satırı Seçin:",
                range(len(st.session_state.arsiv_rows)),
                format_func=lambda i: f"#{i+1} | {st.session_state.arsiv_rows[i].get('Marka','-')} — {st.session_state.arsiv_rows[i].get('Kampanya Adı','-')} ({st.session_state.arsiv_rows[i].get('Ünite','-')})"
            )
        with s2:
            st.markdown("<div style='height:28px;'></div>", unsafe_allow_html=True)
            if st.button("🗑️ Seçili Satırı Sil", use_container_width=True):
                st.session_state.arsiv_rows.pop(sec_sil_idx)
                save_arsiv(st.session_state.arsiv_rows)
                st.rerun()

# ==========================================
# 3. SEKME: MARKALARIMIZ & PORTFÖY
# ==========================================
elif st.session_state.active_tab == "markalar":
    st.markdown("<h4 style='color:#38bdf8;font-weight:700;margin-bottom:12px;'>🏢 MARKALARIMIZ & KAMPANYA KLASÖRLERİ</h4>", unsafe_allow_html=True)
    df_ar = pd.DataFrame(st.session_state.arsiv_rows) if st.session_state.arsiv_rows else pd.DataFrame()

    if st.session_state.selected_brand is None:
        cols = st.columns(4)
        for idx, marka in enumerate(MASTER_BRANDS):
            cnt = len(df_ar[df_ar["Marka"] == marka]) if not df_ar.empty and "Marka" in df_ar.columns else 0
            with cols[idx % 4]:
                st.markdown('<div class="brand-folder-btn">', unsafe_allow_html=True)
                if st.button(f"📁 {marka}\n({cnt} Kayıt)", key=f"gh_b_{marka}", use_container_width=True):
                    st.session_state.selected_brand = marka
                    st.session_state.selected_camp = None
                    st.rerun()
                st.markdown("</div><div style='height:10px;'></div>", unsafe_allow_html=True)
    elif st.session_state.selected_camp is None:
        marka = st.session_state.selected_brand
        if st.button("⬅️ Tüm Markalara Dön"):
            st.session_state.selected_brand = None
            st.rerun()
        st.markdown(f"### 📁 {marka} • Kampanya Klasörleri")
        if not df_ar.empty and marka in df_ar["Marka"].values:
            sub = df_ar[df_ar["Marka"] == marka]
            for k_adi in sorted(sub["Kampanya Adı"].unique()):
                b_top = sub[sub["Kampanya Adı"] == k_adi]["Toplam Bütçe"].sum()
                if st.button(f"📂 {k_adi} — Toplam Bütçe: {tr_ondalik(b_top, 2)} ₺", key=f"gh_k_{k_adi}", use_container_width=True):
                    st.session_state.selected_camp = k_adi
                    st.rerun()
        else:
            st.info("Bu markaya ait kayıtlı kampanya bulunmuyor.")
    else:
        marka = st.session_state.selected_brand
        k_adi = st.session_state.selected_camp
        if st.button("⬅️ Kampanyalara Dön"):
            st.session_state.selected_camp = None
            st.rerun()
        st.markdown(f"### 📂 {marka} / {k_adi}")
        det = df_ar[(df_ar["Marka"] == marka) & (df_ar["Kampanya Adı"] == k_adi)]
        if not det.empty:
            st.dataframe(det, use_container_width=True)
            c1, c2 = st.columns(2)
            with c1:
                st.download_button(
                    "📄 Kampanya HTML İndir",
                    data=generate_html(det, f"{marka} - {k_adi}").encode("utf-8"),
                    file_name=f"{marka}_{k_adi}.html",
                    mime="text/html",
                    use_container_width=True
                )
            with c2:
                st.download_button(
                    "📊 Kampanya Formüllü Excel İndir",
                    data=generate_formula_excel(det, f"{marka} - {k_adi}"),
                    file_name=f"{marka}_{k_adi}.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    use_container_width=True
                )

# ==========================================
# 4. SEKME: ENVANTER & LİSTELER
# ==========================================
elif st.session_state.active_tab == "ornekler":
    st.markdown("<h4 style='color:#38bdf8;font-weight:700;margin-bottom:12px;'>📑 OUTDOOR.XLSX ENVANTER VERİLERİ</h4>", unsafe_allow_html=True)
    if df_env is not None and not df_env.empty:
        st.dataframe(df_env, use_container_width=True)
        buf = io.BytesIO()
        with pd.ExcelWriter(buf, engine="openpyxl") as w:
            df_env.to_excel(w, sheet_name="Envanter", index=False)
        st.download_button("📥 Envanter Tablosunu İndir", data=buf.getvalue(), file_name="OUTDOOR_Envanter.xlsx", use_container_width=True)
    else:
        st.warning("OUTDOOR.xlsx envanter verisi okunamadı.")

st.markdown("<div class='corporate-footer'>📌 CAFAS verileri dikkate alınarak geliştirilmiştir.</div>", unsafe_allow_html=True)
