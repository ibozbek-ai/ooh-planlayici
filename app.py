import streamlit as st
import pandas as pd
import numpy as np
import io
import urllib.request
from datetime import date, timedelta
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

# Sayfa Yapılandırması
st.set_page_config(
    page_title="OOH Planlama Stüdyosu | Medya Yönetim Merkezi",
    page_icon="⚡",
    layout="wide",
    initial_sidebar_state="expanded"
)

# --- CANLI & ULTRA-PREMIUM DYNAMIC CSS ---
st.markdown("""
<style>
    @import url('https://fonts.googleapis.com/css2?family=Outfit:wght@400;500;600;700;800&family=Plus+Jakarta+Sans:wght@400;500;600;700&display=swap');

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
        gap: 14px;
        margin-bottom: 24px;
        padding-bottom: 18px;
        border-bottom: 2px solid rgba(56, 189, 248, 0.35);
    }
    .app-header h1 {
        font-size: 32px !important;
        font-weight: 800 !important;
        letter-spacing: -0.5px;
        background: linear-gradient(135deg, #38bdf8 0%, #818cf8 50%, #c084fc 100%);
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
        min-height: 48px !important;
        box-shadow: 0 6px 16px rgba(59, 130, 246, 0.25) !important;
    }
    div[data-baseweb="input"]:focus-within, div[data-baseweb="select"]:focus-within {
        border-color: #38bdf8 !important;
        box-shadow: 0 0 0 4px rgba(56, 189, 248, 0.4) !important;
    }
    div[data-baseweb="input"] input {
        font-size: 15px !important;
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
        padding: 35px 30px !important;
        box-shadow: 0 25px 50px rgba(0,0,0,0.7) !important;
    }

    div.stForm:not(:has(input[aria-label*="Şifre"])) {
        max-width: 100% !important;
        width: 100% !important;
        margin: 20px 0 30px 0 !important;
        background: linear-gradient(145deg, #131f3b 0%, #0d1529 100%) !important;
        border: 2px solid rgba(56, 189, 248, 0.35) !important;
        border-radius: 20px !important;
        padding: 25px !important;
        box-shadow: 0 20px 45px rgba(0,0,0,0.6) !important;
    }

    .stButton>button, div[data-testid="stPopover"]>button {
        border-radius: 12px !important;
        font-weight: 700 !important;
        font-size: 15px !important;
        height: 50px !important;
        padding: 0 20px !important;
        transition: all 0.25s cubic-bezier(0.4, 0, 0.2, 1) !important;
        white-space: nowrap !important;
    }

    .stButton>button:hover, div[data-testid="stPopover"]>button:hover {
        transform: translateY(-3px) scale(1.02) !important;
        cursor: pointer !important;
    }

    .tab-btn-active > button {
        background: linear-gradient(135deg, #2563eb 0%, #06b6d4 100%) !important;
        color: #ffffff !important;
        border: 2px solid #38bdf8 !important;
        box-shadow: 0 8px 25px rgba(6, 182, 212, 0.5) !important;
    }

    .tab-btn-inactive > button {
        background: linear-gradient(135deg, #1e293b 0%, #0f172a 100%) !important;
        color: #94a3b8 !important;
        border: 2px solid #334155 !important;
    }
    .tab-btn-inactive > button:hover {
        background: linear-gradient(135deg, #334155 0%, #1e293b 100%) !important;
        color: #ffffff !important;
        border-color: #38bdf8 !important;
    }

    .action-add-btn > button {
        background: linear-gradient(135deg, #059669 0%, #34d399 100%) !important;
        color: #ffffff !important;
        border: 2px solid #6ee7b7 !important;
        box-shadow: 0 8px 25px rgba(16, 185, 129, 0.5) !important;
        font-size: 16px !important;
    }

    .brand-folder-btn > button {
        background: linear-gradient(145deg, #1e3a8a 0%, #0f172a 100%) !important;
        color: #38bdf8 !important;
        border: 2px solid rgba(56, 189, 248, 0.4) !important;
        border-radius: 16px !important;
        height: 84px !important;
        font-size: 16px !important;
        font-weight: 700 !important;
        display: flex !important;
        align-items: center !important;
        justify-content: center !important;
        box-shadow: 0 10px 25px rgba(0,0,0,0.4) !important;
        white-space: pre-line !important;
        line-height: 1.4 !important;
    }
    .brand-folder-btn > button:hover {
        background: linear-gradient(145deg, #2563eb 0%, #172554 100%) !important;
        border-color: #38bdf8 !important;
        box-shadow: 0 12px 30px rgba(56, 189, 248, 0.5) !important;
        transform: translateY(-4px) !important;
        color: #ffffff !important;
    }

    div[data-testid="stMetric"] {
        background: linear-gradient(145deg, #1e3a8a 0%, #0f172a 100%) !important;
        border: 2px solid rgba(56, 189, 248, 0.4) !important;
        border-radius: 16px !important;
        padding: 18px 20px !important;
        box-shadow: 0 10px 25px rgba(0, 0, 0, 0.4) !important;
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

    .calc-preview-card {
        background: linear-gradient(145deg, #064e3b 0%, #0f172a 100%);
        border: 2px solid #34d399;
        border-radius: 14px;
        padding: 16px 20px;
        margin: 12px 0 18px 0;
        box-shadow: 0 8px 24px rgba(16, 185, 129, 0.25);
    }

    .table-responsive-box {
        width: 100%;
        overflow-x: auto;
        margin: 20px 0 28px 0;
        border: 2px solid rgba(56, 189, 248, 0.3);
        border-radius: 16px;
        background-color: #0f172a;
        box-shadow: 0 12px 35px rgba(0,0,0,0.5);
    }
    .custom-ooh-table {
        width: 100%;
        border-collapse: collapse;
        font-size: 14px;
    }
    .custom-ooh-table th {
        background: linear-gradient(180deg, #1e3a8a 0%, #172554 100%);
        color: #38bdf8;
        padding: 15px 12px;
        text-align: center !important;
        vertical-align: middle;
        font-weight: 700;
        font-size: 13px;
        border-bottom: 2px solid #3b82f6;
        white-space: nowrap;
    }
    .custom-ooh-table td {
        padding: 13px 12px;
        text-align: center !important;
        vertical-align: middle;
        color: #f1f5f9;
        border-bottom: 1px solid #1e3a8a;
        white-space: nowrap;
    }
    .custom-ooh-table tbody tr:hover {
        background-color: rgba(56, 189, 248, 0.12);
    }

    .corporate-footer {
        text-align: center;
        color: #94a3b8;
        font-size: 14px;
        font-weight: 600;
        margin-top: 55px;
        padding-top: 22px;
        border-top: 2px solid rgba(56, 189, 248, 0.2);
    }
</style>
""", unsafe_allow_html=True)

# --- 1. KULLANICI GİRİŞ SİSTEMİ ---
KULLANICI_ADI = "ibozbek"
KULLANICI_SIFRE = "ibozbek"

if "logged_in" not in st.session_state:
    st.session_state.logged_in = False
    st.session_state.username = ""

def login_form():
    st.markdown("<div style='height: 30px;'></div>", unsafe_allow_html=True)
    st.markdown("<h2 style='text-align: center; font-weight: 800; font-size: 34px; color: #38bdf8; margin-bottom: 6px;'>OOH Planlama Stüdyosu</h2>", unsafe_allow_html=True)
    st.markdown("<p style='text-align: center; color: #94a3b8; font-size: 16px; margin-bottom: 15px; font-weight: 600;'>Kurumsal Medya Planlama & Simülasyon Portalı</p>", unsafe_allow_html=True)
    
    with st.form("login_box_form"):
        user = st.text_input("Kullanıcı Adı:", placeholder="Kullanıcı adınızı giriniz")
        pwd = st.text_input("Şifre:", type="password", placeholder="••••••••")
        st.markdown("<div style='height: 10px;'></div>", unsafe_allow_html=True)
        submit = st.form_submit_button("Güvenli Giriş Yap", use_container_width=True, type="primary")
        if submit:
            if user == KULLANICI_ADI and pwd == KULLANICI_SIFRE:
                st.session_state.logged_in = True
                st.session_state.username = user
                st.rerun()
            else:
                st.error("Kullanıcı adı veya şifre hatalı!")
                
    st.markdown("<div class='corporate-footer'>CAFAS verileri dikkate alınarak geliştirilmiştir.</div>", unsafe_allow_html=True)

if not st.session_state.logged_in:
    login_form()
    st.stop()

# --- 2. 44 MÜŞTERİ MARKASI LİSTESİ ---
MASTER_BRANDS = [
    "BİM", "Casper", "Hayat", "Kumtel", "Muratbey", "Namet", "Maret", "Kale",
    "File Market", "Kervan", "Kastamonu Entegre", "Biota", "Daikin", "Brita", "Doğanlar Holding",
    "Paribu", "Koton", "Geberit", "Yolcu360", "Weber", "Saint-Gobain", "Pasifik Holding",
    "Turna.com", "Herbalife", "Kopaş Kozmetik", "KFC", "Makarnam", "Pidem", "HD İskender",
    "Yataş", "Burgan Bank", "Milhans", "Çizmeci Time", "Hayat Finans", "Demant", "Siemens",
    "Pozitif", "Gloria Jean's", "Karnaval", "Bosch", "De'Longhi", "Braun", "Humm", "Evolvia"
]

GSHEET_ID = "19XUBd2QxMj9ObOkqhJp9Ie-hjCDk-A2RarpoxdDP5y0"
GSHEET_XLSX_URL = f"https://docs.google.com/spreadsheets/d/{GSHEET_ID}/export?format=xlsx"

# --- 3. SAYI BİÇİMLENDİRME VE YARDIMCILAR ---
def tr_tam_sayi(val):
    try:
        n = int(round(float(val)))
        return f"{n:,}".replace(",", ".")
    except:
        return str(val)

def tr_ondalik(val, basamak=2):
    try:
        f = float(val)
        fmt = f"{f:,.{basamak}f}"
        return fmt.replace(",", "X").replace(".", ",").replace("X", ".")
    except:
        return str(val)

def format_periyod(val):
    try:
        f_val = float(val)
        if f_val.is_integer():
            return str(int(f_val))
        return tr_ondalik(f_val, 2)
    except:
        return str(val)

def temiz_sayi_al(val, default=0.0):
    if pd.isna(val):
        return default
    if isinstance(val, (int, float, np.number)):
        if pd.isna(val):
            return default
        return float(val)
    s = str(val).strip().replace('%', '').replace('₺', '').strip()
    if not s or s.lower() in ['nan', 'none', '']:
        return default
    if '.' in s and ',' in s:
        if s.rfind(',') > s.rfind('.'):
            s = s.replace('.', '').replace(',', '.')
        else:
            s = s.replace(',', '')
    elif ',' in s:
        s = s.replace(',', '.')
    elif '.' in s:
        parts = s.split('.')
        if len(parts) == 2 and len(parts[1]) == 3 and parts[0].isdigit() and parts[1].isdigit():
            s = parts[0] + parts[1]
    try:
        return float(s)
    except:
        return default

# --- 4. YENİ OUTDOOR.XLSX VERİ MOTORU ---
@st.cache_data
def yeni_outdoor_excel_yukle():
    """
    Yeni OUTDOOR.xlsx yapısını okur:
    - 'Günlük Gösterim Sayıları' sayfasından:
      B: İl, C: Kullanım, D: Ünite, E: Günlük Gösterim/Adet, F: Frekans, G: Network Adedi, H: Endeks
      N: Mecra, P: İl (Nüfus), Q: Nüfus
      T: Ünite (Süre tablosu), U: Baz Periyod, V: Kullanım Süresi (Gün)
    - 'Bunu Dikkate Alma' sayfasındaki ek satırlarla birleştirir.
    """
    excel_path = "OUTDOOR.xlsx"
    excel_obj = pd.ExcelFile(excel_path)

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
        "Raket CLP": 7.0, "Otobüs Superback": 30.0, "Metrobüs Tam Kaplama": 90.0,
        "Üniversite İçi Led Ekran": 7.0, "Üniversite Kantin İçi Ekran": 7.0,
        "Mac Spor Salonu İçi Ekran": 7.0
    }
    mecra_set = {
        "Kentvizyon", "İBB / Medya A.Ş.", "Donanım Medya", "Core Medya",
        "Üniversite Network", "Allcity", "Panout", "Advertcity", "Panoffect",
        "Urban", "Medya Atak", "MGS", "United", "123 Medya", "Ventus", "Vento", "Vendo"
    }
    kullanim_set = {"Poster", "Dijital", "Statik", "Giydirme"}

    rows_data = []

    if "Günlük Gösterim Sayıları" in excel_obj.sheet_names:
        df_gs = pd.read_excel(excel_path, sheet_name="Günlük Gösterim Sayıları", header=None)

        # İl Nüfusları (P=15, Q=16) ve Ünite Kullanım Süreleri (T=19, V=21)
        for r in range(2, len(df_gs)):
            if df_gs.shape[1] > 16:
                il_n = str(df_gs.iloc[r, 15]).strip() if pd.notna(df_gs.iloc[r, 15]) else ""
                nuf_v = temiz_sayi_al(df_gs.iloc[r, 16], None)
                if il_n and il_n.lower() != "nan" and nuf_v is not None and nuf_v > 0:
                    nufus_dict[il_n] = nuf_v

            if df_gs.shape[1] > 13:
                mec_v = str(df_gs.iloc[r, 13]).strip() if pd.notna(df_gs.iloc[r, 13]) else ""
                if mec_v and mec_v.lower() != "nan":
                    mecra_set.add(mec_v)

            if df_gs.shape[1] > 21:
                u_s = str(df_gs.iloc[r, 19]).strip() if pd.notna(df_gs.iloc[r, 19]) else ""
                s_v = temiz_sayi_al(df_gs.iloc[r, 21], None)
                if u_s and u_s.lower() != "nan" and s_v is not None and s_v > 0:
                    sure_dict[u_s] = s_v

        # Ana tablo (B=1: İl, C=2: Kullanım, D=3: Ünite, E=4: Günlük Gösterim/Adet, F=5: Frekans, G=6: Network Adedi, H=7: Endeks)
        for r in range(2, len(df_gs)):
            il_val = str(df_gs.iloc[r, 1]).strip() if df_gs.shape[1] > 1 and pd.notna(df_gs.iloc[r, 1]) else ""
            kul_val = str(df_gs.iloc[r, 2]).strip() if df_gs.shape[1] > 2 and pd.notna(df_gs.iloc[r, 2]) else "Poster"
            uni_val = str(df_gs.iloc[r, 3]).strip() if df_gs.shape[1] > 3 and pd.notna(df_gs.iloc[r, 3]) else ""

            if not il_val or il_val.lower() in ["nan", "none", ""] or not uni_val or uni_val.lower() in ["nan", "none", ""]:
                continue

            if kul_val and kul_val.lower() != "nan":
                kullanim_set.add(kul_val)
            else:
                kul_val = "Poster"

            gost_val = temiz_sayi_al(df_gs.iloc[r, 4] if df_gs.shape[1] > 4 else 0, 0.0)
            frek_val = temiz_sayi_al(df_gs.iloc[r, 5] if df_gs.shape[1] > 5 else 1.0, 1.0)
            net_val = temiz_sayi_al(df_gs.iloc[r, 6] if df_gs.shape[1] > 6 else 100, 100.0)
            endeks_raw = temiz_sayi_al(df_gs.iloc[r, 7] if df_gs.shape[1] > 7 else 1.0, 1.0)
            # Endeks yüzdesi: örn 1.0 -> %100, 117 -> %117, 1.17 -> %117
            if endeks_raw <= 0:
                endeks_pct = 100.0
            elif endeks_raw <= 3.0:
                endeks_pct = round(endeks_raw * 100.0, 1)
            else:
                endeks_pct = round(endeks_raw, 1)

            rows_data.append({
                "İl": il_val,
                "Kullanım": kul_val,
                "Ünite": uni_val,
                "Günlük Gösterim": gost_val,
                "Frekans": frek_val,
                "Network Adedi": max(1, int(round(net_val))),
                "Endeks (%)": endeks_pct
            })

    # 'Bunu Dikkate Alma' sayfasındaki ünite/il kombinasyonlarını da ekle (ör. Anadolu İlleri, Starbucks/MacFit/Üni ağları)
    if "Bunu Dikkate Alma" in excel_obj.sheet_names:
        df_bda = pd.read_excel(excel_path, sheet_name="Bunu Dikkate Alma", header=None)
        mevcut_pairs = {(x["İl"], x["Ünite"]) for x in rows_data}
        for r in range(2, len(df_bda)):
            il_val = str(df_bda.iloc[r, 1]).strip() if df_bda.shape[1] > 1 and pd.notna(df_bda.iloc[r, 1]) else ""
            uni_val = str(df_bda.iloc[r, 2]).strip() if df_bda.shape[1] > 2 and pd.notna(df_bda.iloc[r, 2]) else ""
            if not il_val or il_val.lower() in ["nan", "none", ""] or not uni_val or uni_val.lower() in ["nan", "none", ""]:
                continue
            if (il_val, uni_val) in mevcut_pairs:
                continue

            gost_val = temiz_sayi_al(df_bda.iloc[r, 3] if df_bda.shape[1] > 3 else 0, 0.0)
            frek_val = temiz_sayi_al(df_bda.iloc[r, 4] if df_bda.shape[1] > 4 else 1.0, 1.0)
            net_val = temiz_sayi_al(df_bda.iloc[r, 5] if df_bda.shape[1] > 5 else 100, 100.0)
            endeks_raw = temiz_sayi_al(df_bda.iloc[r, 6] if df_bda.shape[1] > 6 else 1.0, 1.0)
            if endeks_raw <= 0:
                endeks_pct = 100.0
            elif endeks_raw <= 3.0:
                endeks_pct = round(endeks_raw * 100.0, 1)
            else:
                endeks_pct = round(endeks_raw, 1)

            kul_guess = "Dijital" if any(k in uni_val.lower() for k in ["led", "ekran", "dijital"]) else "Poster"
            rows_data.append({
                "İl": il_val,
                "Kullanım": kul_guess,
                "Ünite": uni_val,
                "Günlük Gösterim": gost_val,
                "Frekans": frek_val,
                "Network Adedi": max(1, int(round(net_val))),
                "Endeks (%)": endeks_pct
            })
            mevcut_pairs.add((il_val, uni_val))

    df_env = pd.DataFrame(rows_data)
    tr_nufus = float(nufus_dict.get("Türkiye", 86920168.0))
    return df_env, nufus_dict, sure_dict, sorted(list(mecra_set)), sorted(list(kullanim_set)), tr_nufus

try:
    df_env, nufus_dict, sure_dict, mecra_listesi, kullanim_listesi, TR_TOTAL_NUFUS = yeni_outdoor_excel_yukle()
except Exception as e:
    st.error(f"OUTDOOR.xlsx okuma hatası: {e}")
    df_env, nufus_dict, sure_dict, mecra_listesi, kullanim_listesi, TR_TOTAL_NUFUS = pd.DataFrame(), {}, {}, ["Kentvizyon"], ["Poster"], 86920168.0

# --- 5. HESAPLAMA FONKSİYONLARI (V2 ENDEKS YÜZDESİ DAHİL) ---
def get_il_nufusu(il_adi):
    il_adi = str(il_adi).strip()
    if "starbuck" in il_adi.lower():
        return float(nufus_dict.get("Starbucks İlleri", 58150000.0))
    elif "macfit" in il_adi.lower() or "mac fit" in il_adi.lower():
        return float(nufus_dict.get("MacFit İlleri", 52274000.0))
    elif "üni" in il_adi.lower() or "uni" in il_adi.lower():
        return float(nufus_dict.get("Üni İlleri", 36462000.0))
    elif "anadolu" in il_adi.lower():
        val = float(nufus_dict.get("Anadolu İlleri", 719000.0))
        return val if val > 0 else 719000.0
    val = float(nufus_dict.get(il_adi, 0.0))
    if val <= 0:
        val = float(nufus_dict.get("Anadolu İlleri", 719000.0))
    return val if val > 0 else 719000.0

def hesapla_satir_metrikleri(il_adi, ana_unite, alt_unite, adet, periyod, gun, birim_fiyat, baski_butce, endeks_yuzde):
    """
    Hesaplama mantığı korunur; frekans formülüne Endeks Yüzdesi (endeks_yuzde / 100.0) eklenir.
    Kiralama Bütçesi = Adet * Birim Fiyat * Periyod
    Toplam Bütçe = Kiralama Bütçesi + Baskı Bütçesi
    """
    m_gost = df_env[(df_env["İl"] == il_adi) & (df_env["Ünite"] == ana_unite)]
    if m_gost.empty:
        m_gost = df_env[df_env["Ünite"] == ana_unite]

    gunluk_gost = float(m_gost["Günlük Gösterim"].values[0]) if not m_gost.empty else 15000.0
    baz_frekans = float(m_gost["Frekans"].values[0]) if not m_gost.empty else 10.0
    network_adedi = float(m_gost["Network Adedi"].values[0]) if not m_gost.empty else 100.0

    endeks_carpan = float(endeks_yuzde) / 100.0 if float(endeks_yuzde) > 0 else 1.0

    if network_adedi > 0 and adet > 0 and periyod > 0:
        dinamik_frekans = baz_frekans * ((float(adet) / network_adedi) ** 0.55) * endeks_carpan * (float(periyod) ** 0.80)
    else:
        dinamik_frekans = 0.0

    il_nufus = get_il_nufusu(il_adi)
    toplam_gosterim = gunluk_gost * float(gun) * float(adet)
    erisim_kisi = (toplam_gosterim / dinamik_frekans) if dinamik_frekans > 0 else 0.0
    erisim_pct_tr = (erisim_kisi / TR_TOTAL_NUFUS) * 100.0
    grp_tr = (toplam_gosterim / TR_TOTAL_NUFUS) * 100.0

    # Bütçe Formülleri
    kiralama_butcesi = float(adet) * float(birim_fiyat) * float(periyod)
    baski_butcesi_val = float(baski_butce)
    toplam_butce = kiralama_butcesi + baski_butcesi_val

    return {
        "Toplam Gösterim": int(round(toplam_gosterim)),
        "Frekans": float(round(dinamik_frekans, 2)),
        "Erişim (Kişi)": int(round(erisim_kisi)),
        "İl Nüfusu": int(round(il_nufus)),
        "TR Nüfusu": int(round(TR_TOTAL_NUFUS)),
        "TR Erişim %": float(round(erisim_pct_tr, 2)),
        "TR GRP": float(round(grp_tr, 2)),
        "Kiralama Bütçesi": float(round(kiralama_butcesi, 2)),
        "Baskı Bütçesi": float(round(baski_butcesi_val, 2)),
        "Toplam Bütçe": float(round(toplam_butce, 2))
    }

def hesapla_net_kapsama_metrikleri(df):
    if df is None or df.empty:
        return 0, 0.0
    il_col = "İl" if "İl" in df.columns else ("Ünite (2)" if "Ünite (2)" in df.columns else None)
    if not il_col:
        return 0, 0.0
    tekil_iller = {str(x).strip() for x in df[il_col].dropna().unique() if str(x).strip()}
    toplam_il_sayisi = min(81, len(tekil_iller))
    net_nufus = sum(get_il_nufusu(il) for il in tekil_iller)
    maks_erisim_pct = min(100.0, round((net_nufus / TR_TOTAL_NUFUS) * 100.0, 1))
    return toplam_il_sayisi, maks_erisim_pct

# --- 6. SESSION STATE ---
if "active_tab" not in st.session_state:
    st.session_state.active_tab = "simulasyon"

if "plan_rows" not in st.session_state:
    st.session_state.plan_rows = []

if "arsiv_rows" not in st.session_state:
    st.session_state.arsiv_rows = []

if "selected_brand_folder" not in st.session_state:
    st.session_state.selected_brand_folder = None

if "selected_campaign_folder" not in st.session_state:
    st.session_state.selected_campaign_folder = None

# --- 7. YAN PANEL (SIDEBAR) ---
st.sidebar.markdown(f"**Giriş Yapan:** `{st.session_state.username}`")
if st.sidebar.button("Çıkış Yap"):
    st.session_state.logged_in = False
    st.session_state.username = ""
    st.rerun()

st.sidebar.markdown("---")
st.sidebar.subheader("Sistem Ayarları")

if st.sidebar.button("OUTDOOR.xlsx Verisini Yenile", use_container_width=True):
    st.cache_data.clear()
    st.rerun()

genel_endeks_pct = st.sidebar.number_input(
    "📈 Varsayılan Endeks (%):",
    min_value=1.0,
    max_value=500.0,
    value=100.0,
    step=1.0,
    help="Frekans formülünde (Endeks % / 100) olarak çarpan uygulanır."
)

looker_url = st.sidebar.text_input(
    "🗺️ Looker Studio Harita Linki:",
    placeholder="https://lookerstudio.google.com/embed/reporting/..."
)

st.sidebar.markdown("---")
st.sidebar.caption("Geliştirici: İbrahim Özbek Arslan")

# --- 8. EXCEL & HTML RAPOR ÜRETİCİLERİ (FORMÜLLÜ EXCEL) ---
PLAN_DISPLAY_COLS = [
    "Mecra", "Ünite", "Kullanım", "Ünite (İl/Bölge)", "Adet",
    "Başlangıç Tarihi", "Bitiş Tarihi", "Periyod", "Gün",
    "Birim Fiyat", "Kiralama Bütçesi", "Baskı Bütçesi", "Toplam Bütçe",
    "Toplam Gösterim", "Frekans", "Erişim (Kişi)", "TR Erişim %", "TR GRP"
]

def generate_excel_report(df_to_export, report_title, looker_link=""):
    output = io.BytesIO()
    df_excel = df_to_export.copy()

    if "TR Erişim %" in df_excel.columns:
        df_excel["TR Erişim %"] = df_excel["TR Erişim %"].apply(lambda v: temiz_sayi_al(v, 0.0) / 100.0)

    toplam_adet = int(df_to_export["Adet"].sum()) if "Adet" in df_to_export.columns else 0
    toplam_gos = int(df_to_export["Toplam Gösterim"].sum()) if "Toplam Gösterim" in df_to_export.columns else 0
    toplam_grp = float(round(df_to_export["TR GRP"].sum(), 2)) if "TR GRP" in df_to_export.columns else 0.0
    toplam_kiralama = float(round(df_to_export["Kiralama Bütçesi"].sum(), 2)) if "Kiralama Bütçesi" in df_to_export.columns else 0.0
    toplam_baski = float(round(df_to_export["Baskı Bütçesi"].sum(), 2)) if "Baskı Bütçesi" in df_to_export.columns else 0.0
    toplam_butce_genel = toplam_kiralama + toplam_baski
    kapsanan_il, maks_erisim = hesapla_net_kapsama_metrikleri(df_to_export)

    with pd.ExcelWriter(output, engine='openpyxl') as writer:
        summary_df = pd.DataFrame([
            {"Metrik": "Rapor Başlığı", "Değer": str(report_title)},
            {"Metrik": "Geliştirici & Sistem", "Değer": "İbrahim Özbek Arslan | OOH Planlama Stüdyosu"},
            {"Metrik": "Toplam Adet", "Değer": toplam_adet},
            {"Metrik": "Toplam Gösterim", "Değer": toplam_gos},
            {"Metrik": "Toplam TR GRP", "Değer": toplam_grp},
            {"Metrik": "Kiralama Bütçesi Toplamı", "Değer": toplam_kiralama},
            {"Metrik": "Baskı Bütçesi Toplamı", "Değer": toplam_baski},
            {"Metrik": "Genel Toplam Bütçe", "Değer": toplam_butce_genel},
            {"Metrik": "Kapsanan İl Sayısı", "Değer": f"{kapsanan_il} İl"},
            {"Metrik": "Maks. TR Erişimi", "Değer": float(round(maks_erisim / 100.0, 4))},
            {"Metrik": "Looker Studio Harita Linki", "Değer": str(looker_link) if looker_link else "Belirtilmedi"}
        ])

        summary_df.to_excel(writer, sheet_name='Özet KPI', index=False)
        df_excel.to_excel(writer, sheet_name='Medya Planı', index=False)

        wb = writer.book
        header_fill = PatternFill(start_color="1E3A8A", end_color="1E3A8A", fill_type="solid
