import datetime
import hmac
import io
import json
import os
import zipfile
import altair as alt
import numpy as np
import openpyxl
from openpyxl.styles import Alignment as XLAlignment, Border as XLBorder, Font as XLFont, PatternFill as XLFill, Side as XLSide
from openpyxl.utils import get_column_letter
import pandas as pd
import pydeck as pdk
import requests
import streamlit as st
from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls
from docx.shared import Inches, Pt, RGBColor
from PIL import Image, ImageDraw
from reportlab.lib.pagesizes import A4
from reportlab.lib.utils import ImageReader
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.pdfgen import canvas

st.set_page_config(
    page_title="ALPS - IOM EDF Yönetici & Kobo Kontrol Merkezi",
    page_icon="🛰️",
    layout="wide",
)

# ---------------------------------------------------------
# KULLANICI ADI & PAROLA GİRİŞ KONTROLÜ
# ---------------------------------------------------------
DEFAULT_USERS = {
    "mucahit": "ALPS2026!",
    "yonetici": "IOM2026!",
}


def get_authorized_users() -> dict[str, str]:
    try:
        if "users" in st.secrets:
            return {str(k).strip().lower(): str(v) for k, v in dict(st.secrets["users"]).items()}
    except Exception:
        pass
    return DEFAULT_USERS


def check_login() -> bool:
    if st.session_state.get("authenticated", False):
        return True

    st.markdown(
        """
        <div style="max-width:440px;margin:48px auto 16px auto;padding:24px;border-radius:12px;
                    background:#0F172A;border:1px solid #334155;color:#F8FAFC;">
            <h3 style="margin:0 0 6px 0;color:#93C5FD;">🔐 ALPS – IOM EDF Yönetim Merkezi</h3>
            <p style="margin:0;font-size:13px;color:#CBD5E1;">
                Saha doğrulama verilerine, harita takibine ve firma PDF/Word raporlarına erişmek için giriş yapın.
            </p>
        </div>
        """,
        unsafe_allow_html=True,
    )

    _, col_m, _ = st.columns([1, 1.3, 1])
    with col_m:
        with st.form("login_form", clear_on_submit=False):
            username = st.text_input("Kullanıcı Adı", placeholder="Örn: mucahit veya yonetici")
            password = st.text_input("Parola", type="password", placeholder="Parolanızı giriniz")
            submitted = st.form_submit_button("Giriş Yap", use_container_width=True)

            if submitted:
                users_db = get_authorized_users()
                u_clean = username.strip().lower()
                expected_pw = users_db.get(u_clean)
                if expected_pw is not None and hmac.compare_digest(str(password), str(expected_pw)):
                    st.session_state["authenticated"] = True
                    st.session_state["current_user"] = u_clean
                    st.rerun()
                else:
                    st.error("Kullanıcı adı veya parola hatalı.")

        st.caption("Yetkili ALPS Danışmanlık / IOM Proje Yönetimi erişimi • RFP 30000032247")
    return False


if not check_login():
    st.stop()

st.markdown(
    """
    <style>
    .block-container { padding-top: 1.15rem; padding-bottom: 2rem; }
    .alps-hero {
        background: linear-gradient(135deg, #0F172A 0%, #1E293B 68%, #0F3D3E 100%);
        border-radius: 14px;
        padding: 18px 22px 16px 22px;
        color: #F8FAFC;
        border-bottom: 4px solid #0D9488;
        box-shadow: 0 8px 24px rgba(15, 23, 42, 0.14);
        margin-bottom: 14px;
    }
    .alps-hero-sub {
        font-size: 11px;
        letter-spacing: 0.08em;
        text-transform: uppercase;
        color: #5EEAD4;
        font-weight: 700;
        margin-bottom: 4px;
    }
    .alps-hero-title {
        font-size: 22px;
        font-weight: 800;
        color: #FFFFFF;
        margin: 0 0 6px 0;
        line-height: 1.25;
    }
    .alps-hero-desc {
        font-size: 12.5px;
        color: #CBD5E1;
        margin: 0;
    }
    .alps-pill {
        display: inline-block;
        padding: 3px 10px;
        border-radius: 999px;
        font-size: 11px;
        font-weight: 700;
        margin-right: 6px;
        margin-top: 8px;
        background: rgba(13, 148, 136, 0.22);
        color: #99F6E4;
        border: 1px solid rgba(94, 234, 212, 0.35);
    }
    .alps-pill-blue {
        background: rgba(59, 130, 246, 0.22);
        color: #BFDBFE;
        border: 1px solid rgba(147, 197, 253, 0.35);
    }
    div[data-testid="stMetric"] {
        background: #FFFFFF;
        border: 1px solid #E2E8F0;
        border-left: 4px solid #0D9488;
        border-radius: 10px;
        padding: 10px 14px;
        box-shadow: 0 2px 6px rgba(15, 23, 42, 0.04);
    }
    div[data-testid="stMetric"] label {
        font-size: 12px !important;
        font-weight: 600 !important;
        color: #475569 !important;
    }
    div[data-testid="stMetric"] [data-testid="stMetricValue"] {
        font-size: 23px !important;
        font-weight: 800 !important;
        color: #0F172A !important;
    }
    .stTabs [data-baseweb="tab-list"] {
        gap: 6px;
        border-bottom: 2px solid #E2E8F0;
    }
    .stTabs [data-baseweb="tab"] {
        background: #F8FAFC;
        border-radius: 8px 8px 0 0;
        padding: 8px 14px;
        font-weight: 600;
        color: #334155;
        border: 1px solid #E2E8F0;
        border-bottom: none;
    }
    .stTabs [aria-selected="true"] {
        background: #0F172A !important;
        color: #FFFFFF !important;
        border-color: #0F172A !important;
    }
    .sla-card {
        border-radius: 10px;
        padding: 12px 14px;
        margin-bottom: 8px;
        border-left: 5px solid #DC2626;
        background: #FEF2F2;
        color: #1E293B;
    }
    .sla-card-warn {
        border-left-color: #D97706;
        background: #FFFBEB;
    }
    .sla-card-ok {
        border-left-color: #0D9488;
        background: #F0FDFA;
    }
    </style>
    """,
    unsafe_allow_html=True,
)

if "ui_lang" not in st.session_state:
    st.session_state["ui_lang"] = "TR"

top_c1, top_c2, top_c3 = st.columns([4.4, 1.3, 0.9])
with top_c2:
    ui_lang_sel = st.radio(
        "Sunum Dili / UI Language",
        ["🇹🇷 Türkçe", "🇬🇧 English (IOM)"],
        horizontal=True,
        index=0 if st.session_state["ui_lang"] == "TR" else 1,
        label_visibility="collapsed",
        key="top_ui_lang_radio",
    )
    st.session_state["ui_lang"] = "EN" if "English" in ui_lang_sel else "TR"
with top_c3:
    if st.button("🚪 Çıkış" if st.session_state["ui_lang"] == "TR" else "🚪 Logout", use_container_width=True):
        st.session_state["authenticated"] = False
        st.session_state.pop("current_user", None)
        st.rerun()

UI_EN = (st.session_state["ui_lang"] == "EN")

with top_c1:
    st.caption(
        f"👤 {'Active User' if UI_EN else 'Aktif Kullanıcı'}: **{st.session_state.get('current_user', '-')}**  •  "
        f"📞 IOM LVH Hotline: **0850 302 29 85**  •  ✉️ **lvhjp@iom.int**"
    )

hero_sub = "IOM TÜRKİYE – ALPS CONSULTANCY  |  RFP 30000032247  |  KOBOTOOLBOX V6 LIVE QA LAYER" if UI_EN else "IOM TÜRKİYE – ALPS DANIŞMANLIK  |  RFP 30000032247  |  KOBOTOOLBOX V6 CANLI QA MERKEZİ"
hero_title = "ALPS – IOM EDF Field Monitoring, Quality Assurance & Reporting Centre" if UI_EN else "ALPS – IOM EDF Yönetici Kontrol, Canlı Saha, 2. Göz QA ve Raporlama Merkezi"
hero_desc = (
    "Live field verification tracking across 15 provinces (E1–E8), 30/40/30 rubric analytics, Kobo v6 & Mazen I01–I07 governance insights, 2nd-Eye QA sign-off, 24h SLA escalation, bilingual PDF sheets, and one-click D1-T2 Excel reporting."
    if UI_EN
    else "15 ilde canlı saha takibi (E1–E8), %30/%40/%30 puan analizi, Kobo v6 ve Mazen I01–I07 kurumsal değerlendirmesi, 2. Göz QA onayı, 24 saat kritik eskalasyon sayacı, TR/EN PDF fişleri ve tek tıkla 5 sekmeli D1-T2 Excel çıktısı."
)
st.markdown(
    f"""
    <div class="alps-hero">
        <div class="alps-hero-sub">{hero_sub}</div>
        <div class="alps-hero-title">🛰️ {hero_title}</div>
        <p class="alps-hero-desc">{hero_desc}</p>
        <div>
            <span class="alps-pill">✓ 30% / 40% / 30% Scoring Rubric</span>
            <span class="alps-pill">✓ Kobo v6 + Mazen I01–I07</span>
            <span class="alps-pill alps-pill-blue">✓ 1-Day City Transition Engine</span>
            <span class="alps-pill alps-pill-blue">✓ Native 5-Sheet D1-T2 Export</span>
        </div>
    </div>
    """,
    unsafe_allow_html=True,
)

CACHE_DATA_FILE = "alps_kobo_cache.json"
CACHE_META_FILE = "alps_kobo_meta.json"

TR_DAYS_FULL = {
    0: "Pazartesi", 1: "Salı", 2: "Çarşamba", 3: "Perşembe", 4: "Cuma", 5: "Cumartesi", 6: "Pazar",
}

DEFAULT_PROVINCE_DISTRICTS: dict[str, list[str]] = {
    "Adana": ["Aladağ", "Ceyhan", "Çukurova", "Feke", "İmamoğlu", "Karaisalı", "Karataş", "Kozan", "Pozantı", "Saimbeyli", "Seyhan", "Tufanbeyli", "Yumurtalık", "Yüreğir"],
    "Adıyaman": ["Besni", "Çelikhan", "Gerger", "Gölbaşı", "Kahta", "Merkez", "Samsat", "Sincik", "Tut"],
    "Ankara": ["Akyurt", "Altındağ", "Ayaş", "Bala", "Beypazarı", "Çamlıdere", "Çankaya", "Çubuk", "Elmadağ", "Etimesgut", "Evren", "Gölbaşı", "Güdül", "Haymana", "Kalecik", "Kazan", "Keçiören", "Kızılcahamam", "Mamak", "Nallıhan", "Polatlı", "Pursaklar", "Şereflikoçhisar", "Sincan", "Yenimahalle"],
    "Bursa": ["Büyükorhan", "Gemlik", "Gürsu", "Harmancık", "İnegöl", "İznik", "Karacabey", "Keles", "Kestel", "Mudanya", "Mustafakemalpaşa", "Nilüfer", "Orhaneli", "Orhangazi", "Osmangazi", "Yenişehir", "Yıldırım"],
    "Gaziantep": ["Araban", "İslahiye", "Karkamış", "Nizip", "Nurdağı", "Oğuzeli", "Şahinbey", "Şehitkamil", "Yavuzeli"],
    "Hatay": ["Altınözü", "Antakya", "Arsuz", "Belen", "Defne", "Dörtyol", "Erzin", "Hassa", "İskenderun", "Kırıkhan", "Kumlu", "Payas", "Reyhanlı", "Samandağ", "Yayladağı"],
    "İstanbul": ["Adalar", "Arnavutköy", "Ataşehir", "Avcılar", "Bağcılar", "Bahçelievler", "Bakırköy", "Başakşehir", "Bayrampaşa", "Beşiktaş", "Beykoz", "Beylikdüzü", "Beyoğlu", "Büyükçekmece", "Çatalca", "Çekmeköy", "Esenler", "Esenyurt", "Eyüpsultan", "Fatih", "Gaziosmanpaşa", "Güngören", "Kadıköy", "Kağıthane", "Kartal", "Küçükçekmece", "Maltepe", "Pendik", "Sancaktepe", "Sarıyer", "Şile", "Şişli", "Sultanbeyli", "Sultangazi", "Tuzla", "Ümraniye", "Üsküdar", "Zeytinburnu"],
    "İzmir": ["Aliağa", "Balçova", "Bayındır", "Bayraklı", "Bergama", "Beydağ", "Bornova", "Buca", "Çeşme", "Çiğli", "Dikili", "Foça", "Gaziemir", "Güzelbahçe", "Karabağlar", "Karaburun", "Karşıyaka", "Kemalpaşa", "Kınık", "Kiraz", "Konak", "Menderes", "Menemen", "Narlıdere", "Ödemiş", "Seferihisar", "Selçuk", "Tire", "Torbalı", "Urla"],
    "Kahramanmaraş": ["Afşin", "Andırın", "Çağlayancerit", "Dulkadiroğlu", "Ekinözü", "Elbistan", "Göksun", "Nurhak", "Onikişubat", "Pazarcık", "Türkoğlu"],
    "Kayseri": ["Akkışla", "Bünyan", "Develi", "Felahiye", "Hacılar", "İncesu", "Kocasinan", "Melikgazi", "Özvatan", "Pınarbaşı", "Sarıoğlan", "Sarız", "Talas", "Tomarza", "Yahyalı", "Yeşilhisar"],
    "Kilis": ["Elbeyli", "Merkez", "Musabeyli", "Polateli"],
    "Konya": ["Ahırlı", "Akören", "Akşehir", "Altınekin", "Beyşehir", "Bozkır", "Cihanbeyli", "Çeltik", "Çumra", "Derbent", "Derebucak", "Doğanhisar", "Emirgazi", "Ereğli", "Güneysınır", "Hadim", "Halkapınar", "Hüyük", "Ilgın", "Kadınhanı", "Karapınar", "Karatay", "Kulu", "Meram", "Sarayönü", "Selçuklu", "Seydişehir", "Taşkent", "Tuzlukçu", "Yalıhüyük", "Yunak"],
    "Malatya": ["Akçadağ", "Arapgir", "Arguvan", "Battalgazi", "Darende", "Doğanşehir", "Doğanyol", "Hekimhan", "Kale", "Kuluncak", "Pütürge", "Yazıhan", "Yeşilyurt"],
    "Mersin": ["Akdeniz", "Anamur", "Aydıncık", "Bozyazı", "Çamlıyayla", "Erdemli", "Gülnar", "Mezitli", "Mut", "Silifke", "Tarsus", "Toroslar", "Yenişehir"],
    "Şanlıurfa": ["Akçakale", "Birecik", "Bozova", "Ceylanpınar", "Eyyübiye", "Halfeti", "Haliliye", "Harran", "Hilvan", "Karaköprü", "Siverek", "Suruç", "Viranşehir"],
}

DEFAULT_CITY_COUNTS: dict[str, int] = {
    "Adana": 83, "Adıyaman": 66, "Ankara": 17, "Bursa": 49, "Gaziantep": 81,
    "Hatay": 28, "İstanbul": 123, "İzmir": 17, "Kahramanmaraş": 44, "Kayseri": 163,
    "Kilis": 7, "Konya": 47, "Malatya": 15, "Mersin": 45, "Şanlıurfa": 15,
}

DEFAULT_TEAMS_LIST = [
    {"Ekip": "E1", "Kobo_Kodu": "E1", "Sorumlu": "Mücahit İlkdoğan & Gizem İlkdoğan", "Iletisim": "+90 507 066 31 37 / +90 543 971 23 77", "Rota_Iller": "Gaziantep, Adıyaman, Kilis, Şanlıurfa", "Destek_Firma": 0, "Aktif": True},
    {"Ekip": "E2", "Kobo_Kodu": "E2", "Sorumlu": "İbrahim Çakmak", "Iletisim": "+90 542 539 63 63", "Rota_Iller": "İstanbul", "Destek_Firma": 0, "Aktif": True},
    {"Ekip": "E3-A", "Kobo_Kodu": "E3", "Sorumlu": "Fuat Ünalmış", "Iletisim": "+90 533 927 52 06", "Rota_Iller": "Malatya, Kahramanmaraş", "Destek_Firma": 0, "Aktif": True},
    {"Ekip": "E3-B", "Kobo_Kodu": "E3", "Sorumlu": "Hasan Uluöz", "Iletisim": "+90 544 962 40 00", "Rota_Iller": "Hatay", "Destek_Firma": 0, "Aktif": True},
    {"Ekip": "E4", "Kobo_Kodu": "E4", "Sorumlu": "Salih Levent Aksoydan", "Iletisim": "+90 544 415 15 57", "Rota_Iller": "Ankara, Konya", "Destek_Firma": 0, "Aktif": True},
    {"Ekip": "E5", "Kobo_Kodu": "E5", "Sorumlu": "Yasin Bayraktar", "Iletisim": "+90 534 582 15 99", "Rota_Iller": "Adana, Mersin", "Destek_Firma": 0, "Aktif": True},
    {"Ekip": "E6", "Kobo_Kodu": "E6", "Sorumlu": "Selahattin Demircan", "Iletisim": "+90 545 743 99 47", "Rota_Iller": "Kayseri", "Destek_Firma": 0, "Aktif": True},
    {"Ekip": "E7", "Kobo_Kodu": "E7", "Sorumlu": "İlkay Özenç", "Iletisim": "+90 545 387 34 09", "Rota_Iller": "İzmir, Bursa", "Destek_Firma": 0, "Aktif": True},
    {"Ekip": "E8", "Kobo_Kodu": "E8", "Sorumlu": "Emre Karacalıoğlu", "Iletisim": "+90 536 914 28 43", "Rota_Iller": "Gaziantep", "Destek_Firma": 36, "Aktif": True},
]

TEAM_COLORS_RGBA: dict[str, list[int]] = {
    "E1": [239, 68, 68, 255],
    "E2": [59, 130, 246, 255],
    "E3": [16, 185, 129, 255],
    "E3-A": [16, 185, 129, 255],
    "E3-B": [5, 150, 105, 255],
    "E4": [245, 158, 11, 255],
    "E5": [168, 85, 247, 255],
    "E6": [20, 184, 166, 255],
    "E7": [236, 72, 153, 255],
    "E8": [234, 88, 12, 255],
}

TEAM_COLORS_HEX: dict[str, str] = {
    "E1": "#EF4444", "E2": "#3B82F6", "E3": "#10B981", "E3-A": "#10B981", "E3-B": "#059669", "E4": "#F59E0B",
    "E5": "#A855F7", "E6": "#14B8A6", "E7": "#EC4899", "E8": "#EA580C",
}

FALLBACK_PALETTE = [[99, 102, 241, 255], [132, 204, 22, 255], [249, 115, 22, 255], [6, 182, 212, 255]]

READINESS_LABELS = {
    "TR": {
        "ready_both": "Tam Hazır (Düzenli İstihdam + Makine Alımı)",
        "ready_with_minor_prep": "Büyük Ölçüde Hazır (Küçük Altyapı/İK Tamamlaması Gerekli)",
        "ready_machinery_only": "Yalnızca Makine Alımına Hazır",
        "ready_employment_only": "Yalnızca Düzenli İstihdama Hazır",
        "not_ready": "Hazır Değil",
    },
    "EN": {
        "ready_both": "Fully Ready (Formal Employment + Machinery Procurement)",
        "ready_with_minor_prep": "Mostly Ready (Minor Utility/HR Prep Needed)",
        "ready_machinery_only": "Ready for Machinery Procurement Only",
        "ready_employment_only": "Ready for Formal Employment Only",
        "not_ready": "Not Ready",
    },
}

GAP_LABELS = {
    "TR": {
        "space_utility": "Fiziki alan / elektrik / havalandırma altyapısı eksik",
        "hr_ssi_payroll": "İK / SGK / bordro / sözleşme düzeni zayıf",
        "cofinancing_cashflow": "Eş finansman / nakit akışı / kurulum bütçesi yetersiz",
        "recruitment_pool": "Nitelikli aday havuzu / işe alım planı belirsiz",
        "equipment_mismatch": "Talep edilen makine mevcut üretim süreciyle uyumsuz",
    },
    "EN": {
        "space_utility": "Physical space / electrical / ventilation infrastructure gap",
        "hr_ssi_payroll": "Weak HR / SSI / payroll / contract administration",
        "cofinancing_cashflow": "Insufficient co-financing / cash flow / setup budget",
        "recruitment_pool": "Unclear qualified candidate pool / recruitment plan",
        "equipment_mismatch": "Requested machinery misaligned with current production",
    },
}

VALUE_TR_MAP = {
    "yes": "Evet", "no": "Hayır", "partial": "Kısmen", "na": "Uygulanamaz",
    "full": "Tam Aktif", "seasonal": "Sezonluk", "temporarily_closed": "Geçici Kapalı", "dormant": "Faaliyetsiz",
    "adequate": "Yeterli", "partially_adequate": "Kısmen Yeterli", "inadequate": "Yetersiz",
    "good": "İyi", "mixed": "Orta/Karışık", "poor": "Yetersiz/Bozuk",
    "valid": "Geçerli", "invalid": "Geçersiz",
    "strong": "Güçlü", "reasonable": "Makul", "unsupported": "Yetersiz",
    "limited": "Sınırlı", "insufficient": "Yetersiz",
    "proceed": "PROCEED", "conditional": "CONDITIONAL", "do_not_proceed": "DO NOT PROCEED",
}

VALUE_EN_MAP = {
    "yes": "Yes", "no": "No", "partial": "Partial", "na": "N/A",
    "full": "Fully Operational", "seasonal": "Seasonal", "temporarily_closed": "Temporarily Closed", "dormant": "Dormant",
    "adequate": "Adequate", "partially_adequate": "Partially Adequate", "inadequate": "Inadequate",
    "good": "Good", "mixed": "Mixed", "poor": "Poor",
    "valid": "Valid", "invalid": "Invalid",
    "strong": "Strong", "reasonable": "Reasonable", "unsupported": "Unsupported",
    "limited": "Limited", "insufficient": "Insufficient",
    "proceed": "PROCEED", "conditional": "CONDITIONAL", "do_not_proceed": "DO NOT PROCEED",
}

PRIME_CLASS_EN = {
    "EVET_ONCELIKLI": "PRIORITY_READY",
    "UYGUN_ADAY": "ELIGIBLE_CANDIDATE",
    "KOSULLU_ADAY": "CONDITIONAL_CANDIDATE",
    "UYGUN_DEGIL_VEYA_BEKLEMEDE": "NOT_ELIGIBLE",
    "DEGERLENDIRILMEDI": "NOT_ASSESSED",
}

COMPANY_TYPE_LABELS = {
    "TR": {"limited": "Ltd. Şti.", "anonim": "A.Ş.", "sahis": "Şahıs İşletmesi", "other": "Diğer"},
    "EN": {"limited": "Ltd.", "anonim": "A.Ş.", "sahis": "Sole Proprietorship", "other": "Other"},
}

SIX_MONTH_PLAN_LABELS = {
    "TR": {"growth": "Büyüme Planı Var", "downsize": "Küçülme Planı Var", "stable": "Mevcut Ölçeği Koruma"},
    "EN": {"growth": "Growth Planned", "downsize": "Downsizing Planned", "stable": "Maintain Current Scale"},
}

MAZEN_QUESTIONS = [
    ("mazen_q1_hr_system", "I01", "Çalışan Yönetim Sistemi (Sözleşme/Puantaj/SGK)", "Employee Management System (Contracts/SGK)"),
    ("mazen_q2_financial_statements", "I02", "Denetlenmiş / Güvenilir Mali Tablolar", "Audited / Reliable Financial Records"),
    ("mazen_q3_business_risks", "I03", "İş Riski Tespiti ve Yönetim Önlemleri", "Business Risk Identification & Mitigation"),
    ("mazen_q4_doc_storage", "I04", "Belge Düzenleme ve Güvenli Saklama", "Document Organization & Safe Storage"),
    ("mazen_q5_financial_review", "I05", "Mali Kayıtların Düzenli Kontrolü", "Regular Financial Review & Transparency"),
    ("mazen_q6_chamber_connections", "I06", "Ticaret / Sanayi Odası Bağlantıları", "Chamber of Commerce / Industry Links"),
    ("mazen_q7_asset_safeguarding", "I07", "İş Yeri, Ekipman ve Varlık Koruma", "Premises & Asset Safeguarding"),
]


def get_team_rgba(team_code: str) -> list[int]:
    t = str(team_code).strip().upper()
    return TEAM_COLORS_RGBA.get(t, FALLBACK_PALETTE[sum(ord(c) for c in t) % len(FALLBACK_PALETTE)])


def get_team_hex(team_code: str) -> str:
    return TEAM_COLORS_HEX.get(str(team_code).strip().upper(), "#6366F1")


def find_col(columns: list[str], candidates: list[str]) -> str | None:
    col_map = {str(c).lower().strip(): c for c in columns}
    for cand in candidates:
        if cand.lower() in col_map:
            return col_map[cand.lower()]
    for c in columns:
        cl = str(c).lower()
        for cand in candidates:
            if cand.lower() in cl:
                return c
    return None


def normalize_kobo_columns(df: pd.DataFrame) -> pd.DataFrame:
    out = df.copy()
    rename_dict = {}
    existing = set(out.columns)
    for col in out.columns:
        c_str = str(col)
        if "/" in c_str:
            short_name = c_str.split("/")[-1].strip()
            if short_name and short_name not in existing and short_name not in rename_dict.values():
                rename_dict[col] = short_name
    if rename_dict:
        out = out.rename(columns=rename_dict)
    return out


def safe_str(row: pd.Series, col_name: str, default: str = "-", lang: str = "TR") -> str:
    if not col_name or col_name not in row.index:
        return default
    val = row[col_name]
    if val is None or (isinstance(val, float) and np.isnan(val)):
        return default
    s = str(val).strip()
    if not s or s.lower() in {"nan", "none", "null"}:
        return default
    vmap = VALUE_EN_MAP if lang == "EN" else VALUE_TR_MAP
    return vmap.get(s.lower(), s)


def parse_geopoint(val) -> tuple[float | None, float | None]:
    if val is None or (isinstance(val, float) and np.isnan(val)):
        return None, None
    if isinstance(val, (list, tuple)) and len(val) >= 2:
        try:
            la, lo = float(val[0]), float(val[1])
            if -90 <= la <= 90 and -180 <= lo <= 180:
                return la, lo
        except Exception:
            return None, None
    s = str(val).strip()
    if not s or s.lower() in {"nan", "none", "null"}:
        return None, None
    nums = []
    for p in s.replace(",", " ").split():
        try:
            nums.append(float(p))
        except ValueError:
            pass
    if len(nums) >= 2 and -90 <= nums[0] <= 90 and -180 <= nums[1] <= 180:
        return nums[0], nums[1]
    return None, None


def get_db_url() -> str | None:
    try:
        if "database" in st.secrets and "url" in st.secrets["database"]:
            u = str(st.secrets["database"]["url"]).strip()
            if u:
                return u
    except Exception:
        pass
    env_u = os.environ.get("DATABASE_URL", "").strip()
    return env_u or None


def get_kobo_secrets() -> tuple[str, str, str, bool, int]:
    base_u, uid_v, tok_v = "https://kf.kobotoolbox.org", "", ""
    auto_sync = True
    cooldown = 30
    try:
        if "kobo" in st.secrets:
            ks = st.secrets["kobo"]
            base_u = str(ks.get("base_url", base_u)).strip() or base_u
            uid_v = str(ks.get("asset_uid", "")).strip()
            tok_v = str(ks.get("api_token", "")).strip()
            if "auto_sync" in ks:
                auto_sync = bool(ks.get("auto_sync"))
            if "sync_cooldown_sec" in ks:
                cooldown = max(5, int(ks.get("sync_cooldown_sec", 30)))
    except Exception:
        pass
    return base_u, uid_v, tok_v, auto_sync, cooldown


def init_pg_table(db_url: str):
    import psycopg2
    with psycopg2.connect(db_url, connect_timeout=10) as conn:
        with conn.cursor() as cur:
            cur.execute(
                """
                CREATE TABLE IF NOT EXISTS kobo_submissions (
                    id SERIAL PRIMARY KEY,
                    source_label TEXT,
                    updated_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
                    payload_json JSONB NOT NULL
                );
                """
            )
        conn.commit()


def save_kobo_to_db(df: pd.DataFrame, label: str) -> tuple[bool, str]:
    db_url = get_db_url()
    if not db_url:
        return False, "Veritabanı URL tanımlı değil (yerel önbellek kullanıldı)."
    try:
        import psycopg2
        from psycopg2.extras import Json
        init_pg_table(db_url)
        safe_df = df.drop(columns=["_raw_attachments"], errors="ignore").copy()
        records = json.loads(safe_df.to_json(orient="records", force_ascii=False, date_format="iso"))
        with psycopg2.connect(db_url, connect_timeout=10) as conn:
            with conn.cursor() as cur:
                cur.execute("DELETE FROM kobo_submissions;")
                cur.execute(
                    "INSERT INTO kobo_submissions (source_label, updated_at, payload_json) VALUES (%s, %s, %s);",
                    (label, datetime.datetime.now(), Json(records)),
                )
            conn.commit()
        return True, f"PostgreSQL veritabanına {len(records)} kayıt kalıcı olarak kaydedildi."
    except Exception as exc:
        return False, f"PostgreSQL kayıt uyarısı: {exc}"


def load_kobo_from_db() -> tuple[pd.DataFrame | None, str | None]:
    db_url = get_db_url()
    if not db_url:
        return None, None
    try:
        import psycopg2
        init_pg_table(db_url)
        with psycopg2.connect(db_url, connect_timeout=10) as conn:
            with conn.cursor() as cur:
                cur.execute("SELECT source_label, updated_at, payload_json FROM kobo_submissions ORDER BY id DESC LIMIT 1;")
                row = cur.fetchone()
        if row and row[2]:
            recs = row[2] if isinstance(row[2], list) else json.loads(row[2])
            if recs:
                df = pd.DataFrame(recs)
                src_lbl = row[0] or "PostgreSQL Saha Verisi"
                return df, f"{src_lbl} (SQL Kalıcı)"
    except Exception:
        return None, None
    return None, None


def clear_kobo_db():
    db_url = get_db_url()
    if not db_url:
        return
    try:
        import psycopg2
        with psycopg2.connect(db_url, connect_timeout=10) as conn:
            with conn.cursor() as cur:
                cur.execute("DELETE FROM kobo_submissions;")
            conn.commit()
    except Exception:
        pass


def save_kobo_cache(df: pd.DataFrame, label: str):
    try:
        safe_df = df.drop(columns=["_raw_attachments"], errors="ignore").copy()
        safe_df.to_json(CACHE_DATA_FILE, orient="records", force_ascii=False, date_format="iso")
        with open(CACHE_META_FILE, "w", encoding="utf-8") as f:
            json.dump({"label": label, "saved_at": datetime.datetime.now().isoformat()}, f, ensure_ascii=False)
    except Exception:
        pass


def load_kobo_cache() -> tuple[pd.DataFrame | None, str | None]:
    if os.path.exists(CACHE_DATA_FILE):
        try:
            df = pd.read_json(CACHE_DATA_FILE, orient="records")
            if df is not None and not df.empty:
                label = "Önbellekten Yüklenen Kobo Verisi"
                if os.path.exists(CACHE_META_FILE):
                    with open(CACHE_META_FILE, "r", encoding="utf-8") as f:
                        meta = json.load(f)
                        label = f"{meta.get('label', label)} (Önbellek)"
                return df, label
        except Exception:
            return None, None
    return None, None


def clear_kobo_cache():
    for fn in (CACHE_DATA_FILE, CACHE_META_FILE):
        if os.path.exists(fn):
            try:
                os.remove(fn)
            except Exception:
                pass


def compute_kobo_scores_row(r: pd.Series) -> dict:
    vstat = str(r.get("visit_status", "completed")).strip().lower()
    if vstat not in ["completed", "tamamlandi", "tamamlandı", ""]:
        return {
            "score_physical_emp": 0.0,
            "score_investment_readiness": 0.0,
            "score_financial_ohs": 0.0,
            "overall_score": 0.0,
            "critical_flag_count": 0,
            "is_prime_candidate": "DEGERLENDIRILMEDI",
            "system_recommendation": "not_assessed",
        }

    def num_or_none(col):
        if col in r.index and pd.notna(r[col]):
            try:
                return float(r[col])
            except Exception:
                return None
        return None

    sp_e = num_or_none("score_physical_emp")
    si_r = num_or_none("score_investment_readiness")
    sf_o = num_or_none("score_financial_ohs")
    ov_s = num_or_none("overall_score")

    if sp_e is None:
        sp_e = (
            (15 if r.get("physical_presence") == "yes" else (8 if r.get("physical_presence") == "partial" else 0))
            + (10 if r.get("signage_address_match") == "yes" else (5 if r.get("signage_address_match") == "partial" else 0))
            + (15 if r.get("operational_status") == "full" else (8 if r.get("operational_status") == "partial" else (6 if r.get("operational_status") == "seasonal" else 0)))
            + (10 if r.get("activity_observed") == "yes" else 0)
            + (15 if r.get("ssi_observation_match") == "yes" else (8 if r.get("ssi_observation_match") == "partial" else 0))
            + (15 if r.get("informal_indicator") == "no" else 0)
            + (10 if r.get("formal_employment_commitment") == "yes" else 0)
            + (10 if r.get("hr_payroll_readiness") == "yes" else (5 if r.get("hr_payroll_readiness") == "partial" else 0))
        )

    readiness_val = str(r.get("readiness_emp_machinery", "")).strip()
    if si_r is None:
        r_pts = 30 if readiness_val == "ready_both" else (20 if readiness_val == "ready_with_minor_prep" else (10 if readiness_val in ["ready_machinery_only", "ready_employment_only"] else 0))
        si_r = (
            (15 if r.get("investment_plan_status") == "valid" else (8 if r.get("investment_plan_status") == "partial" else 0))
            + (15 if r.get("investment_activity_fit") == "yes" else (8 if r.get("investment_activity_fit") == "partial" else 0))
            + (15 if r.get("space_and_utilities_adequacy") == "adequate" else (8 if r.get("space_and_utilities_adequacy") == "partially_adequate" else 0))
            + (15 if r.get("investment_employment_link") == "yes" else (8 if r.get("investment_employment_link") == "partial" else 0))
            + (10 if r.get("cofinancing_readiness") == "yes" else (5 if r.get("cofinancing_readiness") == "partial" else 0))
            + r_pts
        )

    if sf_o is None:
        sf_o = (
            (20 if r.get("post_investment_demand") == "strong" else (15 if r.get("post_investment_demand") == "reasonable" else (8 if r.get("post_investment_demand") == "partial" else 0)))
            + (20 if r.get("financial_health") == "adequate" else (10 if r.get("financial_health") == "partially_adequate" else 0))
            + (20 if r.get("tax_ssi_legal_issue") == "no" else 0)
            + (15 if r.get("ongoing_cost_capacity") == "yes" else (8 if r.get("ongoing_cost_capacity") == "partial" else 0))
            + (15 if r.get("ohs_standards_ok") == "yes" else (8 if r.get("ohs_standards_ok") == "partial" else 0))
            + (10 if r.get("inclusion_openness") == "yes" else 0)
        )

    if ov_s is None:
        ov_s = round((sp_e * 0.30) + (si_r * 0.40) + (sf_o * 0.30), 1)

    c_flags = num_or_none("critical_flag_count")
    if c_flags is None:
        c_flags = (
            (1 if r.get("physical_presence") == "no" else 0)
            + (1 if r.get("informal_indicator") == "yes" else 0)
            + (1 if r.get("formal_employment_commitment") == "no" else 0)
            + (1 if r.get("acute_ohs_risk") == "yes" else 0)
            + (1 if r.get("safeguarding_fraud_flag") == "yes" else 0)
        )
    c_flags = int(c_flags)

    new_hires = num_or_none("committed_new_hires")
    sutp_cnt = num_or_none("committed_sutp")
    if sutp_cnt is None:
        sutp_cnt = num_or_none("committed_sutp_women")
    emp_met = (new_hires is not None and new_hires >= 2) and (sutp_cnt is not None and sutp_cnt >= 1)

    ssi_seen_raw = str(r.get("ssi_document_seen", "")).strip().lower()
    if ssi_seen_raw in ["yes", "no"]:
        ssi_seen = (ssi_seen_raw == "yes")
    else:
        ssi_seen = (num_or_none("ssi_workers") is not None)

    emp_days = num_or_none("employment_ready_days")
    mach_days = num_or_none("machinery_ready_days")
    days_ok = (emp_days is None or emp_days <= 7) and (mach_days is None or mach_days <= 7)
    phys_doubt = str(r.get("physical_doubt", "no")).strip().lower() == "yes"
    tax_issue = str(r.get("tax_ssi_legal_issue", "no")).strip().lower() == "yes"

    ready_elig = (
        emp_met and ssi_seen and readiness_val == "ready_both"
        and days_ok and c_flags == 0 and ov_s >= 75 and (not tax_issue) and (not phys_doubt)
    )

    sys_rec = str(r.get("system_recommendation", "")).strip()
    if not sys_rec or sys_rec.lower() in ["nan", "none"]:
        if (not emp_met) or c_flags > 0 or ov_s < 55:
            sys_rec = "do_not_proceed"
        elif ready_elig:
            sys_rec = "ready"
        elif (not ssi_seen) or ov_s < 75 or readiness_val != "ready_both" or tax_issue or phys_doubt:
            sys_rec = "conditional"
        else:
            sys_rec = "proceed"

    prime = str(r.get("is_prime_candidate", "")).strip()
    if not prime or prime.lower() in ["nan", "none"]:
        if sys_rec == "ready":
            prime = "EVET_ONCELIKLI"
        elif sys_rec == "proceed":
            prime = "UYGUN_ADAY"
        elif sys_rec == "conditional":
            prime = "KOSULLU_ADAY"
        else:
            prime = "UYGUN_DEGIL_VEYA_BEKLEMEDE"

    return {
        "score_physical_emp": round(float(sp_e), 1),
        "score_investment_readiness": round(float(si_r), 1),
        "score_financial_ohs": round(float(sf_o), 1),
        "overall_score": round(float(ov_s), 1),
        "critical_flag_count": c_flags,
        "is_prime_candidate": prime,
        "system_recommendation": sys_rec,
    }


def fetch_kobo_submissions(base_url: str, asset_uid: str, api_token: str, fmt: str = "json") -> pd.DataFrame:
    clean_base = base_url.rstrip("/")
    clean_uid = asset_uid.strip()
    headers = {"Authorization": f"Token {api_token.strip()}"}
    if fmt == "csv":
        resp = requests.get(f"{clean_base}/api/v2/assets/{clean_uid}/data.csv", headers=headers, timeout=45)
        resp.raise_for_status()
        return normalize_kobo_columns(pd.read_csv(io.StringIO(resp.text)))
    all_results = []
    next_url = f"{clean_base}/api/v2/assets/{clean_uid}/data.json?limit=500"
    page_guard = 0
    while next_url and page_guard < 30:
        page_guard += 1
        resp = requests.get(next_url, headers=headers, timeout=45)
        resp.raise_for_status()
        payload = resp.json()
        if isinstance(payload, list):
            all_results.extend(payload)
            break
        batch = payload.get("results", [])
        all_results.extend(batch)
        next_url = payload.get("next")
    df = pd.json_normalize(all_results) if all_results else pd.DataFrame()
    if all_results and len(all_results) == len(df):
        df["_raw_attachments"] = [item.get("_attachments", []) for item in all_results]
    return normalize_kobo_columns(df)


def generate_demo_kobo() -> pd.DataFrame:
    now = datetime.datetime.now()
    sample = [
        ("E1", "Mücahit İlkdoğan", "Gaziantep", "Şehitkamil", "EDF-2026-0101", "Fırat Tekstil ve Konfeksiyon A.Ş.", "completed", "Ahmet Yılmaz", "Genel Müdür", "0532 111 22 33", "Ayşe Kaya", "İK Müdürü", "0532 444 55 66", "ik@firattekstil.example", "yes", "yes", "full", "yes", 42, 40, 42, "yes", "no", 12, 6, "yes", "yes", "strong", "valid", "yes", "good", "adequate", "yes", "yes", "ready_both", "", "", "increase", "strong", "adequate", "no", "yes", "yes", "no", "accessible", "yes", "no", "", "ready", "Mevcut 42 SGK'lı çalışan, tam aktif üretim hattı, 380V altyapı hazır ve 12 yeni formal istihdam ile 6 geçici koruma (SuTP) istihdamı için yeterli sipariş hacmi doğrulandı.", 37.0662, 37.3833, -18, "GTO-48291", "anonim", "yes", "2 şube (Gaziantep OSB, Adıyaman)", "no", "", "growth", "Yeni kesim hattı ile %30 kapasite artışı planlanıyor.", "yes", "", "yes", "yes", "yes", "yes", "yes", "yes", "yes", "yes", "tr", "yes", "yes", "demo_facade.jpg", "signed_0101.pdf", 5, 6),
        ("E1", "Gizem İlkdoğan", "Adıyaman", "Kahta", "EDF-2026-0102", "Kahta Gıda ve Paketleme San. Ltd.", "completed", "Mehmet Demir", "Şirket Ortağı", "0533 222 33 44", "Fatma Öz", "Muhasebe Sorumlusu", "0533 777 88 99", "muhasebe@kahtagida.example", "yes", "yes", "full", "yes", 18, 17, 18, "yes", "no", 6, 3, "yes", "partial", "adequate", "valid", "yes", "mixed", "partially_adequate", "yes", "yes", "ready_with_minor_prep", "space_utility", "Yeni paketleme hattı için ek havalandırma ve pano düzenlemesi 10 gün içinde tamamlanacak.", "stable", "reasonable", "adequate", "no", "yes", "yes", "no", "partial", "yes", "no", "", "conditional", "Üretim ve mali yapı güçlü; yeni makine alanı için havalandırma/elektrik panosu tamamlama şartıyla uygundur.", 37.7845, 38.6231, -9, "ATSO-19344", "limited", "no", "", "no", "", "growth", "Soğuk zincir paketleme birimi kurulumu.", "partial", "Depo havalandırması güçlendirilmeli.", "yes", "yes", "yes", "yes", "yes", "yes", "yes", "yes", "tr", "yes", "yes", "demo_facade.jpg", "signed_0102.pdf", 10, 12),
        ("E2", "İbrahim Çakmak", "İstanbul", "Başakşehir", "EDF-2026-0201", "İkitelli Hassas Metal ve Kalıp A.Ş.", "completed", "Kemal Arslan", "Yönetim Kurulu Bşk.", "0530 555 66 77", "Selin Yıldız", "Operasyon Müdürü", "0530 888 99 00", "selin@ikitellimetal.example", "yes", "yes", "full", "yes", 55, 53, 55, "yes", "no", 15, 7, "yes", "yes", "strong", "valid", "yes", "good", "adequate", "yes", "yes", "ready_both", "", "", "increase", "strong", "adequate", "no", "yes", "yes", "no", "accessible", "yes", "no", "", "ready", "CNC parkuru modern, 15 yeni operatör için eğitim ve İSG altyapısı eksiksiz; 7 gün içinde alım ve istihdam başlatılabilir.", 41.0932, 28.8017, -14, "İTO-772104", "anonim", "yes", "1 şube (Tuzla Serbest Bölge)", "no", "", "growth", "İhracat siparişleri için 2 yeni CNC tezgâhı.", "yes", "", "yes", "yes", "yes", "yes", "yes", "yes", "yes", "yes", "tr", "yes", "yes", "demo_facade.jpg", "signed_0201.pdf", 4, 5),
        ("E3", "Fuat Ünalmış", "Malatya", "Battalgazi", "EDF-2026-0302", "Anadolu Teknik Yapı ve İnşaat Ltd.", "completed", "Ali Vural", "Firma Sahibi", "0536 444 11 22", "Murat Can", "Şantiye Şefi", "0536 333 22 11", "info@anadoluteknik.example", "yes", "partial", "partial", "yes", 14, 19, 12, "no", "yes", 8, 2, "yes", "no", "limited", "partial", "partial", "mixed", "inadequate", "partial", "no", "not_ready", "hr_ssi_payroll", "SGK dökümü (12) ile fiili çalışan (19) arasında fark tespit edildi; kayıt dışı işçi göstergesi mevcut ve yeni makine alanı yetersiz.", "decrease", "partial", "inadequate", "yes", "no", "partial", "yes", "not_accessible", "yes", "yes", "SGK-fiili çalışan uyumsuzluğu ve açık elektrik panosu acil İSG riski gözlemlendi.", "do_not_proceed", "Kayıt dışı istihdam göstergesi, SGK borcu ve ciddi İSG/fiziki alan yetersizliği nedeniyle uygun bulunmadı.", 38.3680, 38.3620, -2, "MTSO-33108", "limited", "no", "", "yes", "2025 dönemi başvurdu – hibe alınmadı", "downsize", "Kış döneminde vardiya azaltımı bekleniyor.", "no", "Açık elektrik panosu ve yetersiz aydınlatma mevcut.", "yes", "no", "no", "no", "no", "no", "yes", "no", "tr", "yes", "yes", "demo_facade.jpg", "signed_0302.pdf", 30, 45),
        ("E3", "Hasan Uluöz", "Hatay", "Antakya", "EDF-2026-0305", "Defne Zeytinyağı ve Sabun İmalat Ltd.", "completed", "Sami Mansur", "Genel Müdür", "0534 812 90 11", "Nadia Mansur", "İdari İşler", "0534 812 90 12", "info@defnesabun.example", "yes", "yes", "full", "yes", 22, 21, 22, "yes", "no", 5, 3, "yes", "yes", "strong", "valid", "yes", "good", "adequate", "yes", "yes", "ready_both", "", "", "increase", "strong", "adequate", "no", "yes", "yes", "no", "accessible", "yes", "no", "", "ready", "Konteyner sonrası kalıcı tesis kurulumu tamamlanmış; dolum makinesi ve 5 yeni kayıtlı personel (3 SuTP) için tam hazır.", 36.2023, 36.1613, -5, "ATSO-88412", "limited", "no", "", "no", "", "growth", "Otomatik dolum hattı ile üretim iki katına çıkacak.", "yes", "", "yes", "yes", "yes", "yes", "yes", "yes", "yes", "yes", "ar", "yes", "yes", "demo_facade.jpg", "signed_0305.pdf", 5, 7),
        ("E4", "Salih Levent Aksoydan", "Ankara", "Sincan", "EDF-2026-0401", "Başkent Makine ve Savunma Yan San.", "completed", "Serkan Aydın", "Yönetim Kurulu Üyesi", "0533 999 88 77", "Merve Tunç", "İK Yöneticisi", "0533 666 55 44", "merve@baskentmakine.example", "yes", "yes", "full", "yes", 34, 34, 34, "yes", "no", 9, 4, "yes", "yes", "strong", "valid", "yes", "good", "adequate", "yes", "yes", "ready_both", "", "", "increase", "strong", "adequate", "no", "yes", "yes", "no", "accessible", "yes", "no", "", "ready", "AS9100 kalite süreçleri oturmuş, 9 yeni formal personel alımı ve CNC yatırımı doğrudan uyumlu.", 39.9696, 32.5819, -7, "ATO-512093", "anonim", "no", "", "no", "", "growth", "Savunma yan sanayi sipariş artışı.", "yes", "", "yes", "yes", "yes", "yes", "yes", "yes", "yes", "yes", "tr", "yes", "yes", "demo_facade.jpg", "signed_0401.pdf", 4, 6),
        ("E5", "Yasin Bayraktar", "Adana", "Seyhan", "EDF-2026-0501", "Çukurova Tarım ve Gıda İşleme Ltd.", "completed", "Hasan Öztürk", "Fabrika Müdürü", "0535 123 45 67", "Zeynep Ak", "İK Uzmanı", "0535 765 43 21", "ik@cukurovatarim.example", "yes", "yes", "full", "yes", 30, 29, 30, "yes", "no", 10, 5, "yes", "yes", "adequate", "valid", "yes", "good", "adequate", "yes", "yes", "ready_both", "", "", "increase", "strong", "adequate", "no", "yes", "yes", "no", "accessible", "yes", "no", "", "ready", "Soğuk hava deposu ve paketleme bandı genişlemeye hazır; 10 yeni personel için SGK/bordro sistemi düzenli.", 36.9914, 35.3308, -11, "ADSO-64012", "limited", "yes", "1 şube (Mersin Tarsus)", "no", "", "growth", "Yeni şoklama ünitesi planlanıyor.", "yes", "", "yes", "yes", "yes", "yes", "yes", "yes", "yes", "yes", "tr", "yes", "yes", "demo_facade.jpg", "signed_0501.pdf", 6, 7),
        ("E6", "Selahattin Demircan", "Kayseri", "Melikgazi", "EDF-2026-0601", "Erciyes Çelik Eşya ve Mobilya San.", "completed", "Osman Kılıç", "Genel Müdür", "0532 654 32 10", "Hülya Polat", "İdari İşler", "0532 012 34 56", "hulya@erciyescelik.example", "yes", "yes", "full", "yes", 48, 47, 48, "yes", "no", 14, 6, "yes", "yes", "strong", "valid", "yes", "good", "adequate", "yes", "yes", "ready_both", "", "", "increase", "strong", "adequate", "no", "yes", "yes", "no", "accessible", "yes", "no", "", "ready", "Boya fırını ve sac işleme hattı tam kapasite çalışıyor; 14 yeni formal istihdam ve makine kurulumu için tüm koşullar hazır.", 38.7312, 35.4787, -6, "KTO-92841", "anonim", "no", "", "no", "", "growth", "İç Anadolu dağıtım kapasitesi artışı.", "yes", "", "yes", "yes", "yes", "yes", "yes", "yes", "yes", "yes", "tr", "yes", "yes", "demo_facade.jpg", "signed_0601.pdf", 5, 5),
        ("E7", "İlkay Özenç", "İzmir", "Bornova", "EDF-2026-0701", "Ege Endüstriyel Otomasyon A.Ş.", "completed", "Burak Şahin", "Genel Müdür", "0532 987 65 43", "Elif Koç", "Mali İşler Müdürü", "0532 345 67 89", "elif@egeotomasyon.example", "yes", "yes", "full", "yes", 26, 26, 26, "yes", "no", 8, 4, "yes", "yes", "strong", "valid", "yes", "good", "adequate", "yes", "yes", "ready_both", "", "", "increase", "strong", "adequate", "no", "yes", "yes", "no", "accessible", "yes", "no", "", "proceed", "Tüm teknik, mali ve İSG kriterleri tam karşılanıyor; teslimat süresi 14 gün olduğu için Eligible sınıflandırması önerildi.", 38.4622, 27.2177, -12, "İZTO-441209", "anonim", "no", "", "no", "", "stable", "", "yes", "", "yes", "yes", "yes", "yes", "yes", "yes", "yes", "yes", "tr", "yes", "yes", "demo_facade.jpg", "signed_0701.pdf", 10, 14),
        ("E8", "Emre Karacalıoğlu", "Gaziantep", "Şahinbey", "EDF-2026-0801", "Zeugma Ayakkabı ve Taban İmalatı", "completed", "Yusuf Çelik", "İşletme Sahibi", "0537 510 42 18", "Kerem Çelik", "Üretim Sorumlusu", "0537 510 42 19", "kerem@zeugmaayakkabi.example", "yes", "yes", "full", "yes", 16, 16, None, "partial", "no", 4, 2, "yes", "yes", "adequate", "valid", "yes", "good", "adequate", "yes", "yes", "ready_both", "", "", "stable", "reasonable", "adequate", "no", "yes", "yes", "no", "partial", "yes", "no", "", "conditional", "Üretim aktif ve fiziki altyapı uygun; SGK dökümü muhasebeciden talep edildi, teslim edildiğinde uygunluk kesinleşecek.", 37.0428, 37.3679, -4, "GESOB-14820", "sahis", "no", "", "no", "", "growth", "Yeni enjeksiyon makinesi ile 4 yeni personel.", "yes", "", "no", "yes", "no", "yes", "yes", "no", "yes", "yes", "tr", "yes", "yes", "demo_facade.jpg", "signed_0801.pdf", 6, 7),
    ]
    cols = [
        "team_code", "assessor_name", "province", "district", "application_id", "company_name", "visit_status",
        "interviewee_name", "interviewee_title", "contact_phone", "contact2_name", "contact2_title", "contact2_phone", "contact2_email",
        "physical_presence", "signage_address_match", "operational_status", "activity_observed",
        "workers_total", "workers_present", "ssi_workers", "ssi_observation_match", "informal_indicator",
        "committed_new_hires", "committed_sutp", "formal_employment_commitment", "hr_payroll_readiness", "workload_retention_capacity",
        "investment_plan_status", "investment_activity_fit", "existing_equipment_condition", "space_and_utilities_adequacy",
        "investment_employment_link", "cofinancing_readiness", "readiness_emp_machinery", "readiness_gap_type", "readiness_action_note",
        "sales_trend", "post_investment_demand", "financial_health", "tax_ssi_legal_issue", "ongoing_cost_capacity",
        "ohs_standards_ok", "acute_ohs_risk", "disability_accessibility", "inclusion_openness", "safeguarding_fraud_flag", "safeguarding_fraud_note",
        "final_recommendation", "final_recommendation_reason", "_lat_demo", "_lon_demo", "_mins_ago",
        "company_registry_no", "company_type", "has_branch", "branch_details", "applied_edf_before", "applied_edf_before_note",
        "six_month_plan", "six_month_plan_note", "work_env_conditions_ok", "work_env_conditions_note",
        "ssi_document_seen", "mazen_q1_hr_system", "mazen_q2_financial_statements", "mazen_q3_business_risks",
        "mazen_q4_doc_storage", "mazen_q5_financial_review", "mazen_q6_chamber_connections", "mazen_q7_asset_safeguarding",
        "privacy_notice_language", "privacy_notice_delivered", "survey_consent", "facade_photo", "signed_visit_record",
        "employment_ready_days", "machinery_ready_days",
    ]
    rows = []
    for item in sample:
        d = dict(zip(cols, item))
        d["_submission_time"] = (now + datetime.timedelta(hours=d.pop("_mins_ago"))).strftime("%Y-%m-%dT%H:%M:%S")
        la, lo = d.pop("_lat_demo"), d.pop("_lon_demo")
        d["firm_geopoint"] = f"{la} {lo} 850 4.2"
        d["photo_consent"] = "yes"
        d["production_equipment_photo"] = "demo_production.jpg"
        d["investment_area_photo"] = "demo_investment.jpg"
        d["mazen_q1_hr_system_why"] = "Sözleşmeler ve SGK kayıtları düzenli." if d["mazen_q1_hr_system"] == "yes" else "Kayıt dışı çalışan göstergesi nedeniyle uygun değil."
        d["mazen_q2_financial_statements_why"] = "Güncel mizan ve mali tablolar ibraz edildi." if d["mazen_q2_financial_statements"] == "yes" else "Denetlenmiş mali tablo mevcut değil."
        d["mazen_q3_business_risks_why"] = ""
        d["mazen_q4_doc_storage_why"] = ""
        d["mazen_q5_financial_review_why"] = ""
        d["mazen_q6_chamber_connections_why"] = "İlgili ticaret/sanayi odasına aktif kayıtlı." if d["mazen_q6_chamber_connections"] == "yes" else ""
        d["mazen_q7_asset_safeguarding_why"] = "İşyeri sigortası ve temel güvenlik kameraları mevcut." if d["mazen_q7_asset_safeguarding"] == "yes" else "Koruma ve sigorta düzenlemesi bulunmuyor."
        rows.append(d)
    return pd.DataFrame(rows)

def init_app_state():
    if "prov_districts" not in st.session_state or not isinstance(st.session_state.prov_districts, dict):
        st.session_state.prov_districts = {k: list(v) for k, v in DEFAULT_PROVINCE_DISTRICTS.items()}
    if not isinstance(st.session_state.get("city_df"), pd.DataFrame) or st.session_state.city_df.empty or "İl" not in st.session_state.city_df.columns:
        st.session_state.city_df = pd.DataFrame(
            [{"İl": k, "Firma_Sayisi": v, "Aktif": True} for k, v in DEFAULT_CITY_COUNTS.items()]
        )
    if not isinstance(st.session_state.get("teams_df"), pd.DataFrame) or st.session_state.teams_df.empty or "Ekip" not in st.session_state.teams_df.columns or "Iletisim" not in st.session_state.teams_df.columns:
        st.session_state.teams_df = pd.DataFrame(DEFAULT_TEAMS_LIST)
    if not isinstance(st.session_state.get("district_df"), pd.DataFrame) or st.session_state.district_df.empty or "İl" not in st.session_state.district_df.columns:
        d_rows = []
        for prov, dists in st.session_state.prov_districts.items():
            for d_name in dists:
                d_rows.append({"İl": prov, "İlçe": d_name, "Firma_Sayisi": 0, "Sira": 1})
        st.session_state.district_df = pd.DataFrame(d_rows)
    if "kobo_df" not in st.session_state:
        db_df, db_label = load_kobo_from_db()
        if db_df is not None and not db_df.empty:
            st.session_state.kobo_df = normalize_kobo_columns(db_df)
            st.session_state.kobo_label = db_label
        else:
            cached_df, cached_label = load_kobo_cache()
            if cached_df is not None and not cached_df.empty:
                st.session_state.kobo_df = normalize_kobo_columns(cached_df)
                st.session_state.kobo_label = cached_label
            else:
                st.session_state.kobo_df = generate_demo_kobo()
                st.session_state.kobo_label = "Örnek Demo Saha Verisi (10 Firma – Kobo v6)"
    if "uploaded_media_bytes" not in st.session_state:
        st.session_state.uploaded_media_bytes = {}
    if "qa_state" not in st.session_state or not isinstance(st.session_state.qa_state, dict):
        st.session_state.qa_state = {}
    if "pdf_cache_store" not in st.session_state or not isinstance(st.session_state.pdf_cache_store, dict):
        st.session_state.pdf_cache_store = {}


init_app_state()


def build_team_queues(teams_df: pd.DataFrame, city_df: pd.DataFrame, district_df: pd.DataFrame, use_district: bool) -> dict[str, dict]:
    active_cities = city_df[city_df["Aktif"] == True].copy() if ("Aktif" in city_df.columns) else city_df.copy()
    city_totals = dict(zip(active_cities["İl"], active_cities["Firma_Sayisi"].fillna(0).astype(int)))
    active_teams = teams_df[teams_df["Aktif"] == True].copy() if ("Aktif" in teams_df.columns) else teams_df.copy()

    city_team_count: dict[str, int] = {}
    for _, trow in active_teams.iterrows():
        if int(trow.get("Destek_Firma", 0) or 0) > 0:
            continue
        for c in [x.strip() for x in str(trow.get("Rota_Iller", "")).split(",") if x.strip()]:
            if c in city_totals:
                city_team_count[c] = city_team_count.get(c, 0) + 1

    total_support_by_city: dict[str, int] = {}
    for _, trow in active_teams.iterrows():
        sup_cnt = int(trow.get("Destek_Firma", 0) or 0)
        if sup_cnt > 0:
            sup_cities = [x.strip() for x in str(trow.get("Rota_Iller", "")).split(",") if x.strip()]
            target_c = sup_cities[0] if sup_cities else "Destek Havuzu"
            total_support_by_city[target_c] = total_support_by_city.get(target_c, 0) + sup_cnt

    city_share_seen: dict[str, int] = {}
    queues: dict[str, dict] = {}
    for _, trow in active_teams.iterrows():
        tc = str(trow.get("Ekip", "")).strip()
        kobo_code = str(trow.get("Kobo_Kodu", "") or tc.split("-")[0]).strip().upper()
        lead = str(trow.get("Sorumlu", "")).strip()
        phone = str(trow.get("Iletisim", "") or "-").strip()
        sup_cnt = int(trow.get("Destek_Firma", 0) or 0)
        seq = []
        if sup_cnt > 0:
            sup_cities = [x.strip() for x in str(trow.get("Rota_Iller", "")).split(",") if x.strip()]
            target_c = sup_cities[0] if sup_cities else "Destek Havuzu"
            seq.append((target_c, "Ek Destek Kümesi", sup_cnt, True))
        else:
            for c in [x.strip() for x in str(trow.get("Rota_Iller", "")).split(",") if x.strip()]:
                if c not in city_totals:
                    continue
                share_div = max(city_team_count.get(c, 1), 1)
                rem_after_sup = max(0, city_totals[c] - total_support_by_city.get(c, 0))
                if use_district and not district_df.empty and share_div == 1:
                    sub_d = district_df[(district_df["İl"] == c) & (district_df["Firma_Sayisi"].fillna(0) > 0)].sort_values(["Sira", "İlçe"])
                    if not sub_d.empty:
                        for _, dr in sub_d.iterrows():
                            seq.append((c, str(dr["İlçe"]), int(dr["Firma_Sayisi"]), False))
                        continue
                slot_idx = city_share_seen.get(c, 0)
                city_share_seen[c] = slot_idx + 1
                base_share = rem_after_sup // share_div
                extra = 1 if slot_idx < (rem_after_sup % share_div) else 0
                assigned = base_share + extra
                if assigned > 0:
                    seq.append((c, "Tüm İlçeler" if share_div == 1 else "Paylaşımlı Kapsam", assigned, False))
        queues[tc] = {"lead": lead, "phone": phone, "kobo_code": kobo_code, "seq": seq}
    return queues


def run_route_simulation(
    queues: dict[str, dict], start_date: datetime.date, daily_cap: int,
    work_sat_default: bool, sat_on_cities: set[str], sat_off_cities: set[str],
    work_sunday: bool, holiday_date: datetime.date | None, transition_day: bool, buffer_days: int,
    trans_days_per_hop: int = 1, max_days: int = 180
) -> tuple[pd.DataFrame, pd.DataFrame, pd.DataFrame, datetime.date | None, datetime.date | None]:
    hop_days = max(0, int(trans_days_per_hop)) if transition_day else 0
    state = {}
    for tc, info in queues.items():
        seq = info["seq"]
        distinct_cities = []
        for c_nm, _, cnt_v, _ in seq:
            if cnt_v > 0 and (not distinct_cities or distinct_cities[-1] != c_nm):
                distinct_cities.append(c_nm)
        route_summary = " → ".join(f"{c_nm} ({cnt_v})" for c_nm, _, cnt_v, _ in seq if cnt_v > 0) or "-"
        state[tc] = {
            "lead": info["lead"],
            "phone": info.get("phone", "-"),
            "kobo_code": info.get("kobo_code", tc.split("-")[0]),
            "cities": distinct_cities,
            "route_summary": route_summary,
            "seq": seq, "idx": 0, "rem": seq[0][2] if seq else 0,
            "done": 0, "visit_days": 0, "trans_days": 0,
            "first_visit": None, "last_visit": None, "pending_trans_days": 0, "logs": {},
        }
    cur = start_date
    end_visit = None
    for _ in range(max_days):
        if all(s["idx"] >= len(s["seq"]) for s in state.values()):
            break
        wd = cur.weekday()
        is_sat, is_sun = (wd == 5), (wd == 6)
        is_hol = holiday_date is not None and cur == holiday_date
        for tc, s in state.items():
            if s["idx"] >= len(s["seq"]):
                s["logs"][cur] = (s["seq"][-1][0] if s["seq"] else "-", "-", 0, "Tamamlandı / QA")
                continue
            cur_c, cur_d, _, is_sup = s["seq"][s["idx"]]
            if is_hol:
                s["logs"][cur] = (cur_c, cur_d, 0, "Resmi Tatil")
                continue
            if is_sun and not work_sunday:
                s["logs"][cur] = (cur_c, cur_d, 0, "Pazar Dinlenme")
                continue
            if is_sat:
                allow_sat = work_sat_default
                if cur_c in sat_on_cities:
                    allow_sat = True
                if cur_c in sat_off_cities:
                    allow_sat = False
                if not allow_sat:
                    s["logs"][cur] = (cur_c, cur_d, 0, "Cumartesi Kapalı/Telafi")
                    continue
            if s["pending_trans_days"] > 0:
                s["pending_trans_days"] -= 1
                s["trans_days"] += 1
                s["logs"][cur] = (cur_c, cur_d, 0, f"Şehir Geçişi (→ {cur_c})")
                continue
            cnt = min(daily_cap, s["rem"])
            s["rem"] -= cnt
            s["done"] += cnt
            s["visit_days"] += 1
            if s["first_visit"] is None:
                s["first_visit"] = cur
            s["last_visit"] = cur
            end_visit = cur if (end_visit is None or cur > end_visit) else end_visit
            s["logs"][cur] = (cur_c, cur_d, cnt, "Destek Ziyareti" if is_sup else "Saha Ziyareti")
            if s["rem"] == 0:
                prev_c = cur_c
                s["idx"] += 1
                if s["idx"] < len(s["seq"]):
                    nxt_c, _, nxt_cnt, _ = s["seq"][s["idx"]]
                    s["rem"] = nxt_cnt
                    if nxt_c != prev_c and hop_days > 0:
                        s["pending_trans_days"] = hop_days
        cur += datetime.timedelta(days=1)

    last_act = end_visit or start_date
    bd = last_act
    for b in range(1, buffer_days + 1):
        bd = bd + datetime.timedelta(days=1)
        while (bd.weekday() == 6 and not work_sunday) or (bd.weekday() == 5 and not work_sat_default) or (holiday_date is not None and bd == holiday_date):
            bd = bd + datetime.timedelta(days=1)
        for tc, s in state.items():
            s["logs"][bd] = (s["seq"][-1][0] if s["seq"] else "-", "-", 0, "IOM Nihai Teslim" if b == buffer_days else "Konsolidasyon ve QA")

    final_deliv = bd if buffer_days > 0 else last_act
    all_dates = sorted({d for s in state.values() for d in s["logs"].keys()})
    t_codes = list(state.keys())
    matrix_rows, detail_rows = [], []
    cum = 0
    for d in all_dates:
        mr = {"Tarih": d.strftime("%d.%m.%Y"), "Gün": TR_DAYS_FULL[d.weekday()]}
        day_tot = 0
        for tc in t_codes:
            c_n, d_n, cnt, act = state[tc]["logs"].get(d, ("-", "-", 0, "-"))
            day_tot += cnt
            loc_s = f"{c_n}/{d_n}" if d_n not in ["-", "Tüm İlçeler", "Paylaşımlı Kapsam", "Ek Destek Kümesi"] else c_n
            mr[tc] = f"{loc_s} ({cnt})" if cnt > 0 else f"{loc_s} [{act}]"
            detail_rows.append({"Tarih": d.strftime("%d.%m.%Y"), "Gün": TR_DAYS_FULL[d.weekday()], "Ekip": tc, "Sorumlu": state[tc]["lead"], "İl": c_n, "İlçe / Kapsam": d_n, "Faaliyet": act, "Ziyaret": cnt})
        cum += day_tot
        mr["Günlük Ziyaret"] = day_tot
        mr["Kümülatif"] = cum
        matrix_rows.append(mr)

    team_rows = []
    for tc in t_codes:
        s = state[tc]
        tot_est_days = s["visit_days"] + s["trans_days"]
        team_rows.append({
            "Ekip": tc,
            "Kobo_Kodu": s["kobo_code"],
            "Sorumlu": s["lead"],
            "İletişim": s["phone"],
            "Rota Özeti": s["route_summary"],
            "Toplam Firma": s["done"],
            "İl Sayısı": len(s["cities"]),
            "Ziyaret Günü": s["visit_days"],
            "Şehir Geçişi (Gün)": s["trans_days"],
            "Tahmini Süre (İş Günü)": tot_est_days,
            "Tahmini Bitiş": s["last_visit"].strftime("%d.%m.%Y") if s["last_visit"] else "-",
        })
    return pd.DataFrame(matrix_rows), pd.DataFrame(detail_rows), pd.DataFrame(team_rows), end_visit, final_deliv


def match_kobo_counts_to_teams(tm_df: pd.DataFrame, proc_kobo: pd.DataFrame) -> dict[str, int]:
    """Match Kobo submissions to each operational team row (handles E3-A vs E3-B by province cleanly)."""
    counts = {str(r["Ekip"]).strip(): 0 for _, r in tm_df.iterrows()}
    if proc_kobo.empty or tm_df.empty:
        return counts
    # Group team rows by Kobo_Kodu
    code_to_rows: dict[str, list[tuple[str, set[str]]]] = {}
    for _, tr in tm_df.iterrows():
        ek = str(tr["Ekip"]).strip()
        kc = str(tr.get("Kobo_Kodu", ek.split("-")[0])).strip().upper()
        # Extract city names from Rota Özeti
        r_sum = str(tr.get("Rota Özeti", ""))
        c_set = {part.split("(")[0].strip().lower() for part in r_sum.split("→") if part.strip() and part.strip() != "-"}
        code_to_rows.setdefault(kc, []).append((ek, c_set))

    for _, kr in proc_kobo.iterrows():
        kt = str(kr.get("_team", "")).strip().upper()
        kp = str(kr.get("_prov", "")).strip().lower()
        cands = code_to_rows.get(kt, [])
        if not cands:
            continue
        if len(cands) == 1:
            counts[cands[0][0]] += 1
        else:
            matched = False
            for ek, c_set in cands:
                if kp in c_set:
                    counts[ek] += 1
                    matched = True
                    break
            if not matched:
                counts[cands[0][0]] += 1
    return counts

def prepare_kobo_processed(raw_df: pd.DataFrame, col_map: dict, decay_hours: float) -> pd.DataFrame:
    df = normalize_kobo_columns(raw_df)
    c_team = col_map.get("team")
    c_time = col_map.get("time")
    c_geo = col_map.get("geo")
    c_prov = col_map.get("prov")
    c_dist = col_map.get("dist")
    c_comp = col_map.get("comp")
    c_stat = col_map.get("stat")
    c_ready = col_map.get("ready")
    c_id = col_map.get("id")

    df["_team"] = df[c_team].astype(str).str.strip().str.upper() if (c_team and c_team in df.columns) else "E1"
    df["_prov"] = df[c_prov].astype(str).str.strip() if (c_prov and c_prov in df.columns) else "Belirtilmedi"
    df["_dist"] = df[c_dist].astype(str).str.strip() if (c_dist and c_dist in df.columns) else ""
    df["_comp"] = df[c_comp].astype(str).str.strip() if (c_comp and c_comp in df.columns) else "Firma"
    df["_stat"] = df[c_stat].astype(str).str.strip() if (c_stat and c_stat in df.columns) else "completed"
    df["_ready"] = df[c_ready].astype(str).str.strip() if (c_ready and c_ready in df.columns) else "-"
    df["_app_id"] = df[c_id].astype(str).str.strip() if (c_id and c_id in df.columns) else ""

    if c_time and c_time in df.columns:
        df["_dt"] = pd.to_datetime(df[c_time], errors="coerce")
    else:
        df["_dt"] = pd.NaT
    fallback_dt = [datetime.datetime.now() - datetime.timedelta(minutes=(len(df) - i) * 10) for i in range(len(df))]
    df["_dt"] = df["_dt"].fillna(pd.Series(fallback_dt, index=df.index))

    lats, lons = [], []
    for _, r in df.iterrows():
        la, lo = parse_geopoint(r[c_geo]) if (c_geo and c_geo in df.columns) else (None, None)
        lats.append(la)
        lons.append(lo)
    df["_lat"] = lats
    df["_lon"] = lons

    score_dicts = [compute_kobo_scores_row(r) for _, r in df.iterrows()]
    score_df = pd.DataFrame(score_dicts, index=df.index)
    for sc_col in score_df.columns:
        df[f"_{sc_col}"] = score_df[sc_col]

    valid_ids = df["_app_id"].replace({"": np.nan, "nan": np.nan, "None": np.nan})
    df["_is_duplicate"] = valid_ids.duplicated(keep=False) & valid_ids.notna()

    max_dt = df["_dt"].max()
    age_h = ((max_dt - df["_dt"]).dt.total_seconds() / 3600.0).clip(lower=0.0)
    win_h = min(max(float(age_h.max()), 0.1), max(float(decay_hours), 0.1)) if decay_hours > 0 else max(float(age_h.max()), 0.1)
    rec = np.clip(np.exp(-2.2 * (age_h / win_h)), 0.08, 1.0)
    df["_age_h"] = age_h.round(1)
    df["_rec"] = rec
    df["_time_str"] = df["_dt"].dt.strftime("%d.%m.%Y %H:%M")
    df["_hex"] = df["_team"].apply(get_team_hex)

    rgba_list, rad_list = [], []
    for _, r in df.iterrows():
        base = get_team_rgba(r["_team"])
        rv = float(r["_rec"])
        alpha = int(55 + 200 * (rv ** 1.2))
        dim = 0.55 + 0.45 * rv
        rgba_list.append([min(255, int(base[0] * dim)), min(255, int(base[1] * dim)), min(255, int(base[2] * dim)), alpha])
        rad_list.append(int(1400 + 3600 * (rv ** 2)))
    df["_rgba"] = rgba_list
    df["_rad"] = rad_list

    ev_ok_list, miss_ev_list, mazen_cnt_list, rec_label_en_list = [], [], [], []
    rec_map_en = {
        "ready": "Ready",
        "proceed": "Eligible",
        "conditional": "Conditionally Eligible",
        "do_not_proceed": "Not Eligible",
        "not_assessed": "Not Assessed",
    }
    for _, r in df.iterrows():
        vstat = str(r.get("_stat", "completed")).strip().lower()
        missing = []
        if vstat in ["completed", "tamamlandi", "tamamlandı", ""]:
            if pd.isna(r.get("_lat")) or pd.isna(r.get("_lon")):
                missing.append("GPS")
            f_ph = str(r.get("facade_photo", "") or "").strip()
            if not f_ph or f_ph.lower() in ["nan", "none", "-"]:
                missing.append("Façade Photo")
            s_rec = str(r.get("signed_visit_record", "") or "").strip()
            if not s_rec or s_rec.lower() in ["nan", "none", "-"]:
                missing.append("Signed Record")
            cons = str(r.get("survey_consent", "yes") or "yes").strip().lower()
            if cons == "no":
                missing.append("Consent")
        ev_ok_list.append(len(missing) == 0)
        miss_ev_list.append(", ".join(missing) if missing else "Tam / Complete")

        m_yes = sum(1 for col_k, _, _, _ in MAZEN_QUESTIONS if str(r.get(col_k, "")).strip().lower() == "yes")
        mazen_cnt_list.append(m_yes)

        sr = str(r.get("_system_recommendation", "not_assessed")).strip().lower()
        rec_label_en_list.append(rec_map_en.get(sr, "Not Assessed"))

    df["_evidence_ok"] = ev_ok_list
    df["_missing_evidence"] = miss_ev_list
    df["_mazen_yes_cnt"] = mazen_cnt_list
    df["_rec_label_en"] = rec_label_en_list

    return df.sort_values("_dt", ascending=False).reset_index(drop=True)


def register_tr_fonts():
    base_dir = os.path.dirname(os.path.abspath(__file__)) if "__file__" in globals() else os.getcwd()
    tmp_font_dir = "/tmp/alps_fonts"

    local_candidates = [
        (os.path.join(base_dir, "font", "DejaVuSans.ttf"), os.path.join(base_dir, "font", "DejaVuSans-Bold.ttf")),
        (os.path.join(base_dir, "fonts", "DejaVuSans.ttf"), os.path.join(base_dir, "fonts", "DejaVuSans-Bold.ttf")),
        (os.path.join(base_dir, "DejaVuSans.ttf"), os.path.join(base_dir, "DejaVuSans-Bold.ttf")),
        ("C:/Windows/Fonts/arial.ttf", "C:/Windows/Fonts/arialbd.ttf"),
        ("C:/Windows/Fonts/calibri.ttf", "C:/Windows/Fonts/calibrib.ttf"),
        ("/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf", "/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf"),
        ("/usr/share/fonts/truetype/liberation/LiberationSans-Regular.ttf", "/usr/share/fonts/truetype/liberation/LiberationSans-Bold.ttf"),
    ]

    def _try_register(p_reg: str, p_bold: str | None) -> tuple[str, str] | None:
        if not p_reg or not os.path.exists(p_reg) or os.path.getsize(p_reg) < 20000:
            return None
        try:
            if "TRFont" not in pdfmetrics.getRegisteredFontNames():
                pdfmetrics.registerFont(TTFont("TRFont", p_reg))
            b_path = p_bold if (p_bold and os.path.exists(p_bold) and os.path.getsize(p_bold) >= 20000) else p_reg
            if "TRFontBold" not in pdfmetrics.getRegisteredFontNames():
                pdfmetrics.registerFont(TTFont("TRFontBold", b_path))
            return "TRFont", "TRFontBold"
        except Exception:
            return None

    for reg_p, bold_p in local_candidates:
        res = _try_register(reg_p, bold_p)
        if res:
            return res

    try:
        os.makedirs(tmp_font_dir, exist_ok=True)
        dl_reg = os.path.join(tmp_font_dir, "DejaVuSans.ttf")
        dl_bold = os.path.join(tmp_font_dir, "DejaVuSans-Bold.ttf")
        urls = {
            dl_reg: "https://github.com/dejavu-fonts/dejavu-fonts/raw/master/ttf/DejaVuSans.ttf",
            dl_bold: "https://github.com/dejavu-fonts/dejavu-fonts/raw/master/ttf/DejaVuSans-Bold.ttf",
        }
        for target_p, u in urls.items():
            if not os.path.exists(target_p) or os.path.getsize(target_p) < 20000:
                r = requests.get(u, timeout=15)
                if r.status_code == 200 and len(r.content) > 20000:
                    with open(target_p, "wb") as f:
                        f.write(r.content)
        res = _try_register(dl_reg, dl_bold)
        if res:
            return res
    except Exception:
        pass

    return "Helvetica", "Helvetica-Bold"


def make_placeholder_photo(title_txt: str, subtitle_txt: str) -> Image.Image:
    img = Image.new("RGB", (640, 420), color=(241, 245, 249))
    draw = ImageDraw.Draw(img)
    draw.rectangle([8, 8, 631, 411], outline=(203, 213, 225), width=3)
    draw.text((28, 175), title_txt[:45], fill=(51, 65, 85))
    draw.text((28, 215), subtitle_txt[:55], fill=(100, 116, 139))
    return img


def resolve_row_images(row: pd.Series, media_store: dict[str, bytes], kobo_token: str = "", lang: str = "TR") -> list[tuple[str, Image.Image]]:
    if lang == "EN":
        photo_fields = [
            ("facade_photo", "Exterior Facade & Signage"),
            ("production_equipment_photo", "Production Area & Existing Machinery"),
            ("investment_area_photo", "New Machinery Installation Area"),
        ]
        no_img_txt = "No field photo uploaded / attached"
        file_prefix = "File"
    else:
        photo_fields = [
            ("facade_photo", "Dış Cephe & Tabela"),
            ("production_equipment_photo", "Üretim Alanı & Mevcut Makine"),
            ("investment_area_photo", "Yeni Makine Kurulum Alanı"),
        ]
        no_img_txt = "Saha görseli eklenmedi / yüklenmedi"
        file_prefix = "Dosya"

    att_url_map = {}
    raw_atts = row.get("_raw_attachments", [])
    if isinstance(raw_atts, list):
        for att in raw_atts:
            if isinstance(att, dict):
                fn = os.path.basename(str(att.get("filename", "")))
                dl = att.get("download_medium_url") or att.get("download_url")
                if fn and dl:
                    att_url_map[fn] = dl

    resolved = []
    for f_col, f_label in photo_fields:
        val = safe_str(row, f_col, "", lang=lang)
        img_obj = None
        if val and val != "-":
            base_fn = os.path.basename(val)
            if base_fn in media_store:
                try:
                    img_obj = Image.open(io.BytesIO(media_store[base_fn])).convert("RGB")
                except Exception:
                    img_obj = None
            if img_obj is None and base_fn in att_url_map and kobo_token.strip():
                try:
                    resp = requests.get(att_url_map[base_fn], headers={"Authorization": f"Token {kobo_token.strip()}"}, timeout=15)
                    if resp.status_code == 200:
                        img_obj = Image.open(io.BytesIO(resp.content)).convert("RGB")
                except Exception:
                    img_obj = None

        if img_obj is None:
            sub = f"{file_prefix}: {val}" if (val and val != "-") else no_img_txt
            img_obj = make_placeholder_photo(f_label, sub)
        resolved.append((f_label, img_obj))
    return resolved


def wrap_text_lines(c_obj: canvas.Canvas, text: str, font_name: str, font_size: float, max_width: float) -> list[str]:
    words = str(text or "").split()
    if not words:
        return ["-"]
    lines = []
    cur = words[0]
    for w in words[1:]:
        test = f"{cur} {w}"
        if c_obj.stringWidth(test, font_name, font_size) <= max_width:
            cur = test
        else:
            lines.append(cur)
            cur = w
    lines.append(cur)
    return lines


def get_sutp_value(row: pd.Series, lang: str = "TR") -> str:
    for col_cand in ["committed_sutp", "committed_sutp_women"]:
        if col_cand in row.index:
            v = safe_str(row, col_cand, "", lang=lang)
            if v and v != "-":
                return v
    return "-"


def fit_text_width(c_obj: canvas.Canvas, text: str, font_name: str, base_size: float, max_width: float, min_size: float = 5.8) -> tuple[str, float]:
    s = str(text or "")
    size = float(base_size)
    while size > min_size and c_obj.stringWidth(s, font_name, size) > max_width:
        size = round(size - 0.25, 2)
    if c_obj.stringWidth(s, font_name, size) <= max_width:
        return s, size
    ell = "…"
    while len(s) > 1 and c_obj.stringWidth(s + ell, font_name, size) > max_width:
        s = s[:-1]
    return (s.rstrip() + ell), size


def draw_fitted_left(c_obj: canvas.Canvas, x: float, y: float, text: str, font_name: str, base_size: float, max_width: float, min_size: float = 5.8):
    s, sz = fit_text_width(c_obj, text, font_name, base_size, max_width, min_size)
    c_obj.setFont(font_name, sz)
    c_obj.drawString(x, y, s)


def draw_fitted_center(c_obj: canvas.Canvas, cx: float, y: float, text: str, font_name: str, base_size: float, max_width: float, min_size: float = 5.6):
    s, sz = fit_text_width(c_obj, text, font_name, base_size, max_width, min_size)
    c_obj.setFont(font_name, sz)
    c_obj.drawCentredString(cx, y, s)


def draw_single_company_page(
    c: canvas.Canvas,
    row: pd.Series,
    font_reg: str,
    font_bold: str,
    media_store: dict[str, bytes],
    kobo_token: str = "",
    lang: str = "TR",
):
    is_en = (lang == "EN")
    w_page, h_page = A4
    margin = 28
    usable_w = w_page - 2 * margin

    # --- 1. HEADER BANNER (badge strictly reserved on right; left text auto-fits) ---
    banner_h = 50
    c.setFillColorRGB(0.059, 0.125, 0.243)
    c.rect(margin, h_page - margin - banner_h, usable_w, banner_h, fill=1, stroke=0)
    c.setFillColorRGB(0.051, 0.580, 0.533)
    c.rect(margin, h_page - margin - banner_h, usable_w, 2.5, fill=1, stroke=0)

    rec_raw = safe_str(row, "final_recommendation", safe_str(row, "_system_recommendation", "conditional", lang="EN"), lang="EN").lower()
    if rec_raw == "ready":
        badge_rgb, badge_txt = (0.051, 0.580, 0.533), ("READY" if is_en else "HAZIR")
    elif rec_raw == "proceed":
        badge_rgb, badge_txt = (0.086, 0.639, 0.290), ("ELIGIBLE" if is_en else "UYGUN")
    elif rec_raw == "do_not_proceed":
        badge_rgb, badge_txt = (0.863, 0.149, 0.149), ("NOT ELIGIBLE" if is_en else "UYGUN DEĞİL")
    elif rec_raw == "not_assessed":
        badge_rgb, badge_txt = (0.392, 0.455, 0.545), ("NOT ASSESSED" if is_en else "DEĞERLENDİRİLMEDİ")
    else:
        badge_rgb, badge_txt = (0.851, 0.467, 0.024), ("CONDITIONAL" if is_en else "ŞARTLI UYGUN")

    badge_w = 104
    badge_h = 26
    badge_x = w_page - margin - 10 - badge_w
    badge_y = h_page - margin - 38
    c.setFillColorRGB(*badge_rgb)
    c.roundRect(badge_x, badge_y, badge_w, badge_h, 4, fill=1, stroke=0)
    c.setFillColorRGB(1, 1, 1)
    draw_fitted_center(c, badge_x + badge_w / 2.0, badge_y + 9.5, badge_txt, font_bold, 8.2, badge_w - 8, min_size=6.2)

    hdr_max_w = (badge_x - 10) - (margin + 10)
    c.setFillColorRGB(0.576, 0.773, 0.992)
    header_sub = (
        "IOM ENTERPRISE DEVELOPMENT FUND (EDF) – FIELD VERIFICATION & ASSESSMENT SHEET"
        if is_en
        else "IOM ENTERPRISE DEVELOPMENT FUND (EDF) – SAHA DOĞRULAMA VE DEĞERLENDİRME FİŞİ"
    )
    draw_fitted_left(c, margin + 10, h_page - margin - 16, header_sub, font_bold, 7.6, hdr_max_w, min_size=6.0)

    comp_name = safe_str(row, "_comp", safe_str(row, "company_name", "Company Name" if is_en else "Firma Adı", lang=lang), lang=lang)
    app_id = safe_str(row, "_app_id", safe_str(row, "application_id", "-", lang=lang), lang=lang)
    c.setFillColorRGB(1, 1, 1)
    draw_fitted_left(c, margin + 10, h_page - margin - 35, f"{app_id} | {comp_name}", font_bold, 11.5, hdr_max_w, min_size=8.0)

    y = h_page - margin - 62

    # --- 2. FIRM & EMPLOYMENT SUMMARY BOX (Kobo v6 enhanced, zero overflow) ---
    info_h = 82
    c.setFillColorRGB(0.945, 0.961, 0.976)
    c.setStrokeColorRGB(0.796, 0.835, 0.882)
    c.rect(margin, y - info_h, usable_w, info_h, fill=1, stroke=1)

    prov = safe_str(row, "_prov", safe_str(row, "province", "-", lang=lang), lang=lang)
    dist = safe_str(row, "_dist", safe_str(row, "district", "-", lang=lang), lang=lang)
    team = safe_str(row, "_team", safe_str(row, "team_code", "-", lang=lang), lang=lang)
    assessor = safe_str(row, "assessor_name", "-", lang=lang)
    v_time = safe_str(row, "_time_str", "-", lang=lang)
    lat_v, lon_v = row.get("_lat"), row.get("_lon")
    gps_s = f"{float(lat_v):.5f}, {float(lon_v):.5f}" if pd.notna(lat_v) and pd.notna(lon_v) else "-"

    c1_name = safe_str(row, "interviewee_name", "-", lang=lang)
    c1_title = safe_str(row, "interviewee_title", "-", lang=lang)
    c1_phone = safe_str(row, "contact_phone", "-", lang=lang)
    c2_name = safe_str(row, "contact2_name", "-", lang=lang)
    c2_title = safe_str(row, "contact2_title", "-", lang=lang)
    c2_phone = safe_str(row, "contact2_phone", "-", lang=lang)
    c2_email = safe_str(row, "contact2_email", "", lang=lang)

    w_tot = safe_str(row, "workers_total", "-", lang=lang)
    w_ssi = safe_str(row, "ssi_workers", "-", lang=lang)
    w_new = safe_str(row, "committed_new_hires", "-", lang=lang)
    w_sutp = get_sutp_value(row, lang=lang)

    box_inner_w = usable_w - 16
    c.setFillColorRGB(0.118, 0.161, 0.231)
    if is_en:
        line1 = f"Province / District: {prov} / {dist}  |  Team: {team} ({assessor})  |  Visit: {v_time}  |  GPS: {gps_s}"
        line2 = f"1st Contact: {c1_name} ({c1_title}) – Tel: {c1_phone}"
        line3 = f"2nd Contact: {c2_name} ({c2_title}) – Tel: {c2_phone}" + (f"  |  Email: {c2_email}" if c2_email and c2_email != "-" else "")
        line4 = f"Existing Staff: {w_tot}  |  SSI Registered: {w_ssi}  |  New Hiring Commitment: +{w_new} (Temporary Protection / SuTP Target: {w_sutp})"
    else:
        line1 = f"İl / İlçe: {prov} / {dist}  |  Ekip: {team} ({assessor})  |  Ziyaret: {v_time}  |  GPS: {gps_s}"
        line2 = f"1. Yetkili: {c1_name} ({c1_title}) – Tel: {c1_phone}"
        line3 = f"2. Yetkili: {c2_name} ({c2_title}) – Tel: {c2_phone}" + (f"  |  E-posta: {c2_email}" if c2_email and c2_email != "-" else "")
        line4 = f"Mevcut Çalışan: {w_tot}  |  SGK Kayıtlı: {w_ssi}  |  Yeni İstihdam Taahhüdü: +{w_new} Kişi (Geçici Koruma / SuTP Hedefi: {w_sutp})"

    reg_no = safe_str(row, "company_registry_no", "-", lang=lang)
    c_type_raw = str(row.get("company_type") or "").strip().lower()
    c_type = COMPANY_TYPE_LABELS[lang].get(c_type_raw, safe_str(row, "company_type", "-", lang=lang))
    has_br = safe_str(row, "has_branch", "-", lang=lang)
    plan6_raw = str(row.get("six_month_plan") or "").strip().lower()
    plan6 = SIX_MONTH_PLAN_LABELS[lang].get(plan6_raw, safe_str(row, "six_month_plan", "-", lang=lang))
    w_env = safe_str(row, "work_env_conditions_ok", "-", lang=lang)
    mazen_yes = int(row.get("_mazen_yes_cnt", 0) or 0)
    if is_en:
        line5 = f"Type: {c_type} | Reg: {reg_no} | Branch: {has_br} | 6m Plan: {plan6} | Env: {w_env} | IOM I01–I07: {mazen_yes}/7 Yes"
    else:
        line5 = f"Tür: {c_type} | Sicil: {reg_no} | Şube: {has_br} | 6 Ay: {plan6} | Koşul: {w_env} | IOM I01–I07: {mazen_yes}/7 Evet"

    draw_fitted_left(c, margin + 8, y - 14, line1, font_bold, 7.6, box_inner_w, min_size=6.0)
    draw_fitted_left(c, margin + 8, y - 28, line2, font_reg, 7.6, box_inner_w, min_size=6.0)
    draw_fitted_left(c, margin + 8, y - 42, line3, font_reg, 7.6, box_inner_w, min_size=6.0)
    draw_fitted_left(c, margin + 8, y - 56, line4, font_bold, 7.6, box_inner_w, min_size=6.0)
    c.setFillColorRGB(0.051, 0.450, 0.420)
    draw_fitted_left(c, margin + 8, y - 71, line5, font_bold, 7.3, box_inner_w, min_size=5.8)

    y -= (info_h + 10)

    # --- 3. FOUR SCORE CARDS (30% / 40% / 30%, STRICTLY FITTED INSIDE EACH CARD) ---
    sp_e = float(row.get("_score_physical_emp", 0) or 0)
    si_r = float(row.get("_score_investment_readiness", 0) or 0)
    sf_o = float(row.get("_score_financial_ohs", 0) or 0)
    ov_s = float(row.get("_overall_score", 0) or 0)
    c_flg = int(row.get("_critical_flag_count", 0) or 0)

    box_w = (usable_w - 18) / 4.0
    if is_en:
        score_cards = [
            ("PHYSICAL & EMPLOYMENT (30%)", f"{sp_e} / 100", (0.922, 0.953, 0.980)),
            ("INVESTMENT & READINESS (40%)", f"{si_r} / 100", (0.922, 0.953, 0.980)),
            ("FINANCIAL & OHS (30%)", f"{sf_o} / 100", (0.922, 0.953, 0.980)),
            ("OVERALL SCORE / RISK", f"{ov_s} / 100  (Risk: {c_flg})", (0.902, 0.957, 0.918) if c_flg == 0 and ov_s >= 75 else (0.996, 0.949, 0.949)),
        ]
    else:
        score_cards = [
            ("FİZİKSEL & İSTİHDAM (%30)", f"{sp_e} / 100", (0.922, 0.953, 0.980)),
            ("YATIRIM & HAZIRLIK (%40)", f"{si_r} / 100", (0.922, 0.953, 0.980)),
            ("MALİ & İSG UYUMU (%30)", f"{sf_o} / 100", (0.922, 0.953, 0.980)),
            ("GENEL PUAN / KRİTİK RİSK", f"{ov_s} / 100  (Risk: {c_flg})", (0.902, 0.957, 0.918) if c_flg == 0 and ov_s >= 75 else (0.996, 0.949, 0.949)),
        ]
    for idx, (s_lbl, s_val, bg_rgb) in enumerate(score_cards):
        bx = margin + idx * (box_w + 6)
        c.setFillColorRGB(*bg_rgb)
        c.setStrokeColorRGB(0.796, 0.835, 0.882)
        c.rect(bx, y - 40, box_w, 40, fill=1, stroke=1)
        c.setFillColorRGB(0.278, 0.333, 0.412)
        draw_fitted_center(c, bx + box_w / 2.0, y - 14, s_lbl, font_bold, 6.6, box_w - 8, min_size=5.4)
        c.setFillColorRGB(0.106, 0.212, 0.365)
        draw_fitted_center(c, bx + box_w / 2.0, y - 31, s_val, font_bold, 10.0, box_w - 8, min_size=7.5)

    y -= 52

    # --- 4. READINESS BANNER ---
    r_code = str(row.get("readiness_emp_machinery") or "-").strip()
    r_text = READINESS_LABELS[lang].get(r_code, safe_str(row, "readiness_emp_machinery", "-", lang=lang))
    g_code = str(row.get("readiness_gap_type") or "").strip()
    g_text = GAP_LABELS[lang].get(g_code, safe_str(row, "readiness_gap_type", "", lang=lang))
    act_note = safe_str(row, "readiness_action_note", "", lang=lang)

    c.setFillColorRGB(0.996, 0.969, 0.878)
    c.setStrokeColorRGB(0.961, 0.620, 0.043)
    c.rect(margin, y - 44, usable_w, 44, fill=1, stroke=1)
    c.setFillColorRGB(0.573, 0.251, 0.055)
    if is_en:
        r_hdr = f"Formal Employment & Machinery Readiness: {r_text}"
        gap_line = f"Bottleneck / Gap Area: {g_text}" if (g_text and g_text != "-") else "Bottleneck / Gap Area: None – Ready for immediate implementation"
        if act_note and act_note != "-":
            gap_line += f" | Note: {act_note}"
    else:
        r_hdr = f"Düzenli İstihdam & Makine Alımı Hazırlığı: {r_text}"
        gap_line = f"Darboğaz / Eksik Alanı: {g_text}" if (g_text and g_text != "-") else "Darboğaz / Eksik Alanı: Yok – Doğrudan uygulamaya hazır"
        if act_note and act_note != "-":
            gap_line += f" | Not: {act_note}"
    draw_fitted_left(c, margin + 8, y - 15, r_hdr, font_bold, 8.2, box_inner_w, min_size=6.5)
    c.setFillColorRGB(0.118, 0.161, 0.231)
    draw_fitted_left(c, margin + 8, y - 31, gap_line, font_reg, 7.8, box_inner_w, min_size=6.2)

    y -= 56

    # --- 5. TECHNICAL, OPERATIONAL & COMPLIANCE TABLE (ZERO COLLISION GUARANTEED) ---
    c.setFillColorRGB(0.106, 0.212, 0.365)
    c.setFont(font_bold, 9)
    c.drawString(margin, y - 10, "TECHNICAL, OPERATIONAL AND COMPLIANCE INDICATORS" if is_en else "TEKNİK, OPERASYONEL VE UYUM GÖSTERGELERİ")
    y -= 16

    if is_en:
        kv_pairs = [
            ("Physical Presence / Signage", f"{safe_str(row,'physical_presence',lang='EN')} / {safe_str(row,'signage_address_match',lang='EN')}"),
            ("Operational / Activity Obs.", f"{safe_str(row,'operational_status',lang='EN')} / {safe_str(row,'activity_observed',lang='EN')}"),
            ("SSI Match / Informal Ind.", f"{safe_str(row,'ssi_observation_match',lang='EN')} / {safe_str(row,'informal_indicator',lang='EN')}"),
            ("HR-Payroll / Retention Cap.", f"{safe_str(row,'hr_payroll_readiness',lang='EN')} / {safe_str(row,'workload_retention_capacity',lang='EN')}"),
            ("Investment Plan / Activity Fit", f"{safe_str(row,'investment_plan_status',lang='EN')} / {safe_str(row,'investment_activity_fit',lang='EN')}"),
            ("Space-Utilities / Co-Financing", f"{safe_str(row,'space_and_utilities_adequacy',lang='EN')} / {safe_str(row,'cofinancing_readiness',lang='EN')}"),
            ("Demand / Finance / Tax-SSI", f"{safe_str(row,'post_investment_demand',lang='EN')} / {safe_str(row,'financial_health',lang='EN')} / Issue: {safe_str(row,'tax_ssi_legal_issue',lang='EN')}"),
            ("OHS / Acute Risk / Safeg.", f"{safe_str(row,'ohs_standards_ok',lang='EN')} / Acute: {safe_str(row,'acute_ohs_risk',lang='EN')} / Flag: {safe_str(row,'safeguarding_fraud_flag',lang='EN')}"),
        ]
    else:
        kv_pairs = [
            ("Fiziksel Varlık / Tabela", f"{safe_str(row,'physical_presence')} / {safe_str(row,'signage_address_match')}"),
            ("Faaliyet / Üretim Gözlemi", f"{safe_str(row,'operational_status')} / {safe_str(row,'activity_observed')}"),
            ("SGK Uyumu / Kayıt Dışı", f"{safe_str(row,'ssi_observation_match')} / {safe_str(row,'informal_indicator')}"),
            ("İK-Bordro / Tutma Kap.", f"{safe_str(row,'hr_payroll_readiness')} / {safe_str(row,'workload_retention_capacity')}"),
            ("Yatırım Planı / Süreç Uyumu", f"{safe_str(row,'investment_plan_status')} / {safe_str(row,'investment_activity_fit')}"),
            ("Alan-Altyapı / Eş Finansman", f"{safe_str(row,'space_and_utilities_adequacy')} / {safe_str(row,'cofinancing_readiness')}"),
            ("Talep / Mali / Vergi-SGK", f"{safe_str(row,'post_investment_demand')} / {safe_str(row,'financial_health')} / Sorun: {safe_str(row,'tax_ssi_legal_issue')}"),
            ("İSG / Acil Risk / Koruma", f"{safe_str(row,'ohs_standards_ok')} / Acil: {safe_str(row,'acute_ohs_risk')} / Bayrak: {safe_str(row,'safeguarding_fraud_flag')}"),
        ]

    row_h = 18
    col_w_half = usable_w / 2.0
    for i, (k_lbl, v_lbl) in enumerate(kv_pairs):
        col_i, row_i = i % 2, i // 2
        rx = margin + col_i * col_w_half
        ry = y - (row_i + 1) * row_h
        c.setFillColorRGB(0.973, 0.980, 0.988) if row_i % 2 == 0 else c.setFillColorRGB(1, 1, 1)
        c.setStrokeColorRGB(0.820, 0.855, 0.898)
        c.rect(rx, ry, col_w_half, row_h, fill=1, stroke=1)

        k_str = f"{k_lbl}:"
        v_str = str(v_lbl)
        cell_inner = col_w_half - 10
        min_gap = 8.0
        sz = 7.2
        while sz > 5.8 and (c.stringWidth(k_str, font_bold, sz) + min_gap + c.stringWidth(v_str, font_reg, sz)) > cell_inner:
            sz = round(sz - 0.2, 2)

        k_w = c.stringWidth(k_str, font_bold, sz)
        avail_v_w = max(40.0, cell_inner - k_w - min_gap)
        v_fit, _ = fit_text_width(c, v_str, font_reg, sz, avail_v_w, min_size=sz)

        c.setFillColorRGB(0.118, 0.161, 0.231)
        c.setFont(font_bold, sz)
        c.drawString(rx + 5, ry + 5.5, k_str)
        c.setFont(font_reg, sz)
        c.drawRightString(rx + col_w_half - 5, ry + 5.5, v_fit)

    y -= (4 * row_h + 12)

    # --- 6. ASSESSOR COMMENTARY BOX ---
    c.setFillColorRGB(0.106, 0.212, 0.365)
    c.setFont(font_bold, 9)
    c.drawString(margin, y - 10, "ASSESSOR EVALUATION COMMENTARY & DECISION RATIONALE" if is_en else "DEĞERLENDİRME YORUMU VE KARAR GEREKÇESİ")
    y -= 15

    default_reason = (
        "Technical field verification completed based on on-site observation, document check, and management interviews."
        if is_en
        else "Saha gözlemi ve görüşme bulgularına göre teknik değerlendirme tamamlanmıştır."
    )
    reason_txt = safe_str(row, "final_recommendation_reason", default_reason, lang=lang)
    cond_txt = safe_str(row, "conditions_required", "", lang=lang)
    risk_txt = safe_str(row, "safeguarding_fraud_note", safe_str(row, "tax_ssi_legal_note", "", lang=lang), lang=lang)
    full_comment = reason_txt
    if cond_txt and cond_txt != "-":
        full_comment += f" | {'Conditions' if is_en else 'Şartlar'}: {cond_txt}"
    if risk_txt and risk_txt != "-":
        full_comment += f" | {'Critical Note' if is_en else 'Kritik Not'}: {risk_txt}"

    c.setFillColorRGB(0.973, 0.980, 0.988)
    c.setStrokeColorRGB(0.796, 0.835, 0.882)
    c.rect(margin, y - 54, usable_w, 54, fill=1, stroke=1)
    c.setFillColorRGB(0.118, 0.161, 0.231)
    c.setFont(font_reg, 7.8)
    wrapped = wrap_text_lines(c, full_comment, font_reg, 7.8, usable_w - 16)[:4]
    for li, line_s in enumerate(wrapped):
        c.drawString(margin + 8, y - 13 - li * 11.5, line_s)

    y -= 66

    # --- 7. PHOTOGRAPHIC EVIDENCE ---
    c.setFillColorRGB(0.106, 0.212, 0.365)
    c.setFont(font_bold, 9)
    c.drawString(margin, y - 10, "FIELD VERIFICATION PHOTOGRAPHIC EVIDENCE" if is_en else "SAHA DOĞRULAMA KANIT GÖRSELLERİ")
    y -= 16

    photos = resolve_row_images(row, media_store, kobo_token, lang=lang)
    img_gap = 8
    img_box_w = (usable_w - 2 * img_gap) / 3.0
    img_box_h = max(125.0, y - margin - 24)

    for idx, (p_title, pil_img) in enumerate(photos):
        px = margin + idx * (img_box_w + img_gap)
        py = y - img_box_h
        c.setStrokeColorRGB(0.796, 0.835, 0.882)
        c.rect(px, py, img_box_w, img_box_h, fill=0, stroke=1)

        avail_h = img_box_h - 18
        avail_w = img_box_w - 6
        iw, ih = pil_img.size
        scale = min(avail_w / max(iw, 1), avail_h / max(ih, 1))
        draw_w, draw_h = iw * scale, ih * scale
        dx = px + (img_box_w - draw_w) / 2.0
        dy = py + 16 + (avail_h - draw_h) / 2.0

        img_buf = io.BytesIO()
        pil_img.save(img_buf, format="JPEG", quality=85)
        img_buf.seek(0)
        c.drawImage(ImageReader(img_buf), dx, dy, width=draw_w, height=draw_h)

        c.setFillColorRGB(0.945, 0.961, 0.976)
        c.rect(px, py, img_box_w, 15, fill=1, stroke=0)
        c.setFillColorRGB(0.118, 0.161, 0.231)
        draw_fitted_center(c, px + img_box_w / 2.0, py + 4.5, p_title, font_bold, 6.8, img_box_w - 6, min_size=5.5)

    # --- 8. FOOTER (ZERO COLLISION) ---
    c.setFillColorRGB(0.392, 0.455, 0.545)
    raw_prime = safe_str(row, "_is_prime_candidate", "-", lang=lang)
    disp_prime = PRIME_CLASS_EN.get(raw_prime, raw_prime) if is_en else raw_prime
    if is_en:
        f_left = f"ALPS Consultancy – IOM EDF Field Verification (RFP 30000032247) | {datetime.datetime.now().strftime('%d.%m.%Y %H:%M')}"
        f_right = f"Class: {disp_prime} | Final Decision: IOM"
    else:
        f_left = f"ALPS Danışmanlık – IOM EDF Saha Doğrulama (RFP 30000032247) | {datetime.datetime.now().strftime('%d.%m.%Y %H:%M')}"
        f_right = f"Sınıf: {disp_prime} | Nihai Karar: IOM"

    draw_fitted_left(c, margin, margin - 12, f_left, font_reg, 6.8, usable_w * 0.58, min_size=5.6)
    fr_s, fr_sz = fit_text_width(c, f_right, font_reg, 6.8, usable_w * 0.38, min_size=5.6)
    c.setFont(font_reg, fr_sz)
    c.drawRightString(w_page - margin, margin - 12, fr_s)

def build_companies_pdf(df_rows: pd.DataFrame, media_store: dict[str, bytes], kobo_token: str = "", lang: str = "TR") -> bytes:
    f_reg, f_bold = register_tr_fonts()
    buf = io.BytesIO()
    c = canvas.Canvas(buf, pagesize=A4)
    for idx, (_, r) in enumerate(df_rows.iterrows()):
        if idx > 0:
            c.showPage()
        draw_single_company_page(c, r, f_reg, f_bold, media_store, kobo_token, lang=lang)
    c.save()
    return buf.getvalue()


def build_companies_zip(df_rows: pd.DataFrame, media_store: dict[str, bytes], kobo_token: str = "", lang: str = "TR") -> bytes:
    f_reg, f_bold = register_tr_fonts()
    zip_buf = io.BytesIO()
    suffix = "Assessment_Report" if lang == "EN" else "Degerlendirme_Raporu"
    with zipfile.ZipFile(zip_buf, "w", zipfile.ZIP_DEFLATED) as zf:
        for idx, (_, r) in enumerate(df_rows.iterrows()):
            one_buf = io.BytesIO()
            c = canvas.Canvas(one_buf, pagesize=A4)
            draw_single_company_page(c, r, f_reg, f_bold, media_store, kobo_token, lang=lang)
            c.save()
            aid = safe_str(r, "_app_id", f"Firm_{idx+1}" if lang == "EN" else f"Firma_{idx+1}", lang=lang).replace("/", "_")
            cname = safe_str(r, "_comp", "Report" if lang == "EN" else "Rapor", lang=lang).replace("/", "_")[:28]
            zf.writestr(f"{aid}_{cname}_{suffix}.pdf", one_buf.getvalue())
    return zip_buf.getvalue()


# ---------------------------------------------------------
# HAFTALIK FAALİYET RAPORU ŞABLONU (WORD .DOCX & MARKDOWN - TR / EN)
# ---------------------------------------------------------
def build_weekly_report_docx(
    lang: str,
    week_no: int,
    period_start: datetime.date,
    period_end: datetime.date,
    proc_kobo: pd.DataFrame,
    tm_df: pd.DataFrame,
    det_df: pd.DataFrame,
    challenges_txt: str,
    next_week_txt: str,
) -> bytes:
    is_en = (lang == "EN")
    doc = Document()
    NAVY = RGBColor(15, 23, 42)
    TEAL = RGBColor(13, 148, 136)
    SLATE = RGBColor(51, 65, 85)
    BODY = RGBColor(28, 32, 38)

    for sec in doc.sections:
        sec.top_margin = Inches(0.85)
        sec.bottom_margin = Inches(0.85)
        sec.left_margin = Inches(1.0)
        sec.right_margin = Inches(0.85)

    def _bg(cell, hx):
        cell._tc.get_or_add_tcPr().append(parse_xml(f'<w:shd {nsdecls("w")} w:fill="{hx}"/>'))

    def _pad(cell, t=75, b=75, l=95, r=95):
        cell._tc.get_or_add_tcPr().append(parse_xml(
            f'<w:tcMar {nsdecls("w")}><w:top w:w="{t}" w:type="dxa"/><w:bottom w:w="{b}" w:type="dxa"/>'
            f'<w:left w:w="{l}" w:type="dxa"/><w:right w:w="{r}" w:type="dxa"/></w:tcMar>'
        ))

    def _run(p, txt, sz=10.5, bold=False, italic=False, clr=BODY):
        r = p.add_run(txt)
        r.font.name = "Times New Roman"
        r.font.size = Pt(sz)
        r.bold = bold
        r.italic = italic
        r.font.color.rgb = clr
        return r

    # Banner
    btbl = doc.add_table(rows=1, cols=1)
    btbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    bc = btbl.rows[0].cells[0]
    bc.width = Inches(6.6)
    _bg(bc, "0F172A")
    _pad(bc, 140, 140, 150, 150)
    bp1 = bc.paragraphs[0]
    bp1.paragraph_format.space_after = Pt(3)
    _run(bp1, "IOM ENTERPRISE DEVELOPMENT FUND (EDF) – FIELD VERIFICATION SERVICES" if is_en else "IOM ENTERPRISE DEVELOPMENT FUND (EDF) – SAHA DOĞRULAMA HİZMETLERİ", sz=9.5, bold=True, clr=RGBColor(147, 197, 253))
    bp2 = bc.add_paragraph()
    bp2.paragraph_format.space_after = Pt(2)
    _run(bp2, f"WEEKLY PROGRESS & QUALITY ASSURANCE REPORT (WEEK {week_no})" if is_en else f"HAFTALIK SAHA FAALİYET VE KALİTE KONTROL RAPORU (HAFTA {week_no})", sz=14, bold=True, clr=RGBColor(255, 255, 255))
    bp3 = bc.add_paragraph()
    bp3.paragraph_format.space_after = Pt(0)
    _run(
        bp3,
        f"Contract Ref: RFP 30000032247  |  Reporting Period: {period_start.strftime('%d.%m.%Y')} – {period_end.strftime('%d.%m.%Y')}  |  Contractor: ALPS Consultancy"
        if is_en
        else f"Sözleşme Ref: RFP 30000032247  |  Raporlama Dönemi: {period_start.strftime('%d.%m.%Y')} – {period_end.strftime('%d.%m.%Y')}  |  Yüklenici: ALPS Danışmanlık",
        sz=9,
        italic=True,
        clr=RGBColor(226, 232, 240),
    )

    doc.add_paragraph().paragraph_format.space_after = Pt(4)

    # Filter weekly slice from proc_kobo
    if not proc_kobo.empty and "_dt" in proc_kobo.columns:
        dt_dates = proc_kobo["_dt"].dt.date
        wk_df = proc_kobo[(dt_dates >= period_start) & (dt_dates <= period_end)].copy()
    else:
        wk_df = pd.DataFrame()

    tot_plan = int(det_df["Ziyaret"].sum()) if not det_df.empty else 0
    cum_done = len(proc_kobo)
    wk_done = len(wk_df)
    wk_ready = int((wk_df["_is_prime_candidate"] == "EVET_ONCELIKLI").sum()) if not wk_df.empty else 0
    cum_ready = int((proc_kobo["_is_prime_candidate"] == "EVET_ONCELIKLI").sum()) if not proc_kobo.empty else 0
    wk_crit = int((wk_df["_critical_flag_count"] > 0).sum()) if not wk_df.empty else 0
    cum_crit = int((proc_kobo["_critical_flag_count"] > 0).sum()) if not proc_kobo.empty else 0
    cum_dup = int(proc_kobo["_is_duplicate"].sum()) if not proc_kobo.empty else 0
    avg_sc = round(float(proc_kobo["_overall_score"].mean()), 1) if not proc_kobo.empty else 0.0

    def _h2(txt):
        p = doc.add_paragraph()
        p.paragraph_format.space_before = Pt(10)
        p.paragraph_format.space_after = Pt(4)
        p._p.get_or_add_pPr().append(parse_xml(f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="8" w:space="2" w:color="0D9488"/></w:pBdr>'))
        _run(p, txt, sz=11.5, bold=True, clr=NAVY)

    def _tbl(headers, rows, widths):
        t = doc.add_table(rows=len(rows) + 1, cols=len(headers))
        t.alignment = WD_TABLE_ALIGNMENT.CENTER
        t.style = "Table Grid"
        for ci, h in enumerate(headers):
            c = t.rows[0].cells[ci]
            c.width = Inches(widths[ci])
            _bg(c, "0F172A")
            _pad(c, 70, 70, 85, 85)
            p = c.paragraphs[0]
            p.paragraph_format.space_after = Pt(0)
            _run(p, h, sz=9.5, bold=True, clr=RGBColor(255, 255, 255))
        for ri, rv in enumerate(rows):
            bg = "F8FAFC" if ri % 2 == 1 else "FFFFFF"
            for ci, val in enumerate(rv):
                c = t.rows[ri + 1].cells[ci]
                c.width = Inches(widths[ci])
                _bg(c, bg)
                _pad(c, 55, 55, 85, 85)
                p = c.paragraphs[0]
                p.paragraph_format.space_after = Pt(0)
                _run(p, str(val), sz=9.5, bold=(ci == 0), clr=NAVY if ci == 0 else BODY)
        sp = doc.add_paragraph()
        sp.paragraph_format.space_after = Pt(4)

    # Section 1: Executive KPIs
    _h2("1. Executive Progress & Operational KPIs" if is_en else "1. Yönetici Özeti ve Operasyonel İlerleme Göstergeleri")
    if is_en:
        _tbl(
            ["Indicator", "This Week", "Cumulative", "Notes / Target Reference"],
            [
                ["Completed Field Verifications", str(wk_done), f"{cum_done} / {tot_plan}", f"Completion rate: %{(cum_done / max(tot_plan, 1) * 100):.1f}"],
                ["Priority Ready Firms (Employment + Machinery)", str(wk_ready), str(cum_ready), "Meets >=2 new hires & >=1 SuTP condition"],
                ["Average Technical Readiness Score", "-", f"{avg_sc} / 100", "Weighted rubric (30% / 40% / 30%)"],
                ["Critical Risk / Escalation Flags", str(wk_crit), str(cum_crit), "Reported to IOM within 24 hours (urgent safeguarding immediately)"],
                ["Duplicate Applicant ID Checks", "-", str(cum_dup), "Deduplicated across E1–E8 teams"],
            ],
            [2.4, 1.0, 1.1, 2.1],
        )
    else:
        _tbl(
            ["Gösterge", "Bu Hafta", "Kümülatif", "Not / Hedef Referansı"],
            [
                ["Tamamlanan Saha Doğrulaması", str(wk_done), f"{cum_done} / {tot_plan}", f"Genel gerçekleşme oranı: %{(cum_done / max(tot_plan, 1) * 100):.1f}"],
                ["Öncelikli Hazır Firma (İstihdam + Makine)", str(wk_ready), str(cum_ready), "En az 2 yeni istihdam + 1 SuTP koşulunu sağlar"],
                ["Ortalama Teknik Hazırlık Puanı", "-", f"{avg_sc} / 100", "Ağırlıklı puanlama (%30 / %40 / %30)"],
                ["Kritik Risk / Eskalasyon Bayrağı", str(wk_crit), str(cum_crit), "En geç 24 saat içinde IOM kanalına bildirilir (acil koruma derhal)"],
                ["Mükerrer Başvuru (Applicant ID) Kontrolü", "-", str(cum_dup), "E1–E8 ekipleri arasında tekilleştirildi"],
            ],
            [2.4, 1.0, 1.1, 2.1],
        )

    # Section 2: Team-by-Team Progress
    _h2("2. Team-by-Team Deployment & Plan vs. Actual Status" if is_en else "2. Ekip Bazlı Saha Konuşlandırma ve Plan – Gerçekleşen Durumu")
    t_rows_doc = []
    if not tm_df.empty:
        done_all_map = match_kobo_counts_to_teams(tm_df, proc_kobo)
        done_wk_map = match_kobo_counts_to_teams(tm_df, wk_df)
        for _, tr in tm_df.iterrows():
            ek = str(tr["Ekip"]).strip()
            sor = str(tr["Sorumlu"]).strip()
            pln = int(tr["Toplam Firma"])
            w_c = int(done_wk_map.get(ek, 0))
            c_c = int(done_all_map.get(ek, 0))
            rem = max(0, pln - c_c)
            pct = f"%{(c_c / max(pln, 1) * 100):.1f}"
            t_rows_doc.append([ek, sor, str(pln), str(w_c), str(c_c), str(rem), pct])
    if is_en:
        _tbl(["Team", "Team Lead", "Target", "This Week", "Cumulative", "Remaining", "Progress"], t_rows_doc or [["E1–E8", "-", "800", "0", "0", "800", "%0.0"]], [0.6, 1.85, 0.75, 0.85, 0.9, 0.85, 0.8])
    else:
        _tbl(["Ekip", "Ekip Sorumlusu", "Hedef", "Bu Hafta", "Kümülatif", "Kalan", "İlerleme"], t_rows_doc or [["E1–E8", "-", "800", "0", "0", "800", "%0.0"]], [0.6, 1.85, 0.75, 0.85, 0.9, 0.85, 0.8])

    # Section 3: Provincial Breakdown
    _h2("3. Provincial Distribution & Quality Assurance Summary" if is_en else "3. İl Bazlı Gerçekleşme ve Kalite Güvence Özeti")
    p_rows_doc = []
    if not proc_kobo.empty:
        for prov_name, grp in proc_kobo.groupby("_prov"):
            w_p = int((wk_df["_prov"] == prov_name).sum()) if not wk_df.empty else 0
            c_p = len(grp)
            p_p = int((grp["_is_prime_candidate"] == "EVET_ONCELIKLI").sum())
            r_p = int((grp["_critical_flag_count"] > 0).sum())
            avg_p = round(float(grp["_overall_score"].mean()), 1)
            p_rows_doc.append([str(prov_name), str(w_p), str(c_p), str(p_p), str(r_p), f"{avg_p}/100"])
    if is_en:
        _tbl(["Province", "This Week", "Cumulative", "Priority Ready", "Critical Risk", "Avg. Score"], p_rows_doc or [["-", "0", "0", "0", "0", "-"]], [1.6, 0.95, 1.0, 1.05, 1.0, 1.0])
    else:
        _tbl(["İl", "Bu Hafta", "Kümülatif", "Öncelikli Hazır", "Kritik Risk", "Ort. Puan"], p_rows_doc or [["-", "0", "0", "0", "0", "-"]], [1.6, 0.95, 1.0, 1.05, 1.0, 1.0])

    # Section 4: QA & Safeguarding Checklist
    _h2("4. Second-Eye Quality Control, Safeguarding & Schedule Compliance" if is_en else "4. İkinci Göz Kalite Kontrolü, Koruma ve Takvim Uyumu")
    if is_en:
        _tbl(
            ["Control Dimension", "Weekly Verification Status"],
            [
                ["Independent Second-Eye Review", "All completed KoboToolbox records reviewed by a non-originating QA reviewer before batch delivery."],
                ["Evidence & Signed Minutes (Annex A-I)", "GPS coordinates, photo consent, 3 facility photo categories, and signed visit forms verified."],
                ["Safeguarding / PSEA / Child Labour / OHS", f"{wk_crit} critical flag(s) detected this week; escalated immediately to IOM focal point where applicable."],
                ["Schedule Delay Notification (Max 2 Days)", "No unmitigated delay exceeding the 2-day ToR notification threshold; reserve days maintained."],
            ],
            [2.3, 4.3],
        )
    else:
        _tbl(
            ["Kontrol Başlığı", "Haftalık Doğrulama Durumu"],
            [
                ["Bağımsız İkinci Göz Kontrolü", "Tamamlanan tüm KoboToolbox kayıtları, kaydı oluşturmayan incelemeci tarafından kontrol edilmektedir."],
                ["Kanıt ve İmzalı Tutanak (Ek A-I)", "GPS konumu, fotoğraf izni, 3 kategori saha görseli ve imzalı ziyaret tutanağı eşleşmesi doğrulandı."],
                ["Koruma / PSEA / Çocuk İşçiliği / İSG", f"Bu hafta {wk_crit} kritik risk bayrağı tespit edildi; ilgili vakalar derhal IOM odak kişisine bildirildi."],
                ["Gecikme Bildirim Sınırı (En Çok 2 Gün)", "İş tanımındaki 2 günlük yazılı bildirim sınırını aşan öngörülmemiş sapma bulunmamaktadır."],
            ],
            [2.3, 4.3],
        )

    # Section 5: Field Observations, Challenges & Next Week Plan
    _h2("5. Key Field Observations, Bottlenecks & Next Week Action Plan" if is_en else "5. Öne Çıkan Saha Bulguları, Darboğazlar ve Gelecek Hafta Planı")
    p_obs = doc.add_paragraph()
    p_obs.paragraph_format.space_after = Pt(6)
    _run(p_obs, ("Key Observations & Bottlenecks: " if is_en else "Öne Çıkan Saha Bulguları ve Darboğazlar: "), sz=10.5, bold=True, clr=NAVY)
    _run(p_obs, challenges_txt.strip() or ("No major operational bottlenecks reported during the period." if is_en else "Raporlama döneminde operasyonu aksatan kritik bir saha engeli yaşanmamıştır."), sz=10.5)

    p_nxt = doc.add_paragraph()
    p_nxt.paragraph_format.space_after = Pt(8)
    _run(p_nxt, ("Planned Activities for Next Week: " if is_en else "Gelecek Hafta Planlanan Faaliyetler: "), sz=10.5, bold=True, clr=NAVY)
    _run(p_nxt, next_week_txt.strip() or ("Continue scheduled field visits per Annex D routing, complete second-eye QA checks, and submit verified batch to IOM." if is_en else "Ek D takvimine uygun saha ziyaretlerinin sürdürülmesi, ikinci göz kalite kontrollerinin tamamlanması ve onaylı partinin IOM'a iletilmesi."), sz=10.5)

    p_f = doc.add_paragraph()
    p_f.paragraph_format.space_before = Pt(10)
    _run(
        p_f,
        "Prepared by: Mücahit Abdullah İlkdoğan – Project Lead & General Coordinator (ALPS Consultancy)  |  Final Beneficiary Decision Authority: IOM"
        if is_en
        else "Hazırlayan: Mücahit Abdullah İlkdoğan – Proje Sorumlusu ve Genel Koordinatör (ALPS Danışmanlık)  |  Nihai Hibe Karar Yetkisi: IOM",
        sz=9,
        italic=True,
        clr=SLATE,
    )

    out_buf = io.BytesIO()
    doc.save(out_buf)
    return out_buf.getvalue()



# ---------------------------------------------------------
# TEK TIKLA 5 SEKMELİ IOM D1-T2 EXCEL ÜRETİCİSİ (CANLI FORMÜLLÜ)
# ---------------------------------------------------------
def build_iom_d1_t2_excel(
    proc_kobo: pd.DataFrame,
    city_df: pd.DataFrame,
    det_df: pd.DataFrame,
    qa_state: dict,
    start_date: datetime.date,
) -> bytes:
    wb = openpyxl.Workbook()
    ws_dash = wb.active
    ws_dash.title = "Dashboard_Summary"
    ws_master = wb.create_sheet("Master_Firm_Tracker")
    ws_daily = wb.create_sheet("Daily_Progress_Update")
    ws_batch = wb.create_sheet("Weekly_Batch_Register")
    ws_crit = wb.create_sheet("Critical_Issues_24h_Log")
    ws_v6 = wb.create_sheet("Kobo_v6_Governance_Data")

    NAVY_FILL = XLFill("solid", fgColor="0F172A")
    TEAL_FILL = XLFill("solid", fgColor="0D9488")
    SOFT_BLUE = XLFill("solid", fgColor="E2E8F0")
    FORMULA_FILL = XLFill("solid", fgColor="DBEAFE")
    ZEBRA_FILL = XLFill("solid", fgColor="F8FAFC")
    GREEN_FILL = XLFill("solid", fgColor="DCFCE7")
    RED_FILL = XLFill("solid", fgColor="FEE2E2")
    WHITE_FILL = XLFill("solid", fgColor="FFFFFF")

    thin = XLSide(style="thin", color="CBD5E1")
    BDR = XLBorder(left=thin, right=thin, top=thin, bottom=thin)

    F_TITLE = XLFont(name="Calibri", size=13, bold=True, color="FFFFFF")
    F_SUB = XLFont(name="Calibri", size=9.5, italic=True, color="E2E8F0")
    F_HDR = XLFont(name="Calibri", size=10, bold=True, color="FFFFFF")
    F_BOLD = XLFont(name="Calibri", size=10, bold=True, color="0F172A")
    F_REG = XLFont(name="Calibri", size=10, color="1E293B")
    F_KPI = XLFont(name="Calibri", size=14, bold=True, color="0F172A")

    def _banner(ws, max_col, title, subtitle):
        ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=max_col)
        ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=max_col)
        ws.cell(1, 1, title).font = F_TITLE
        ws.cell(1, 1).fill = NAVY_FILL
        ws.cell(1, 1).alignment = XLAlignment(horizontal="left", vertical="center", indent=1)
        ws.row_dimensions[1].height = 28
        ws.cell(2, 1, subtitle).font = F_SUB
        ws.cell(2, 1).fill = TEAL_FILL
        ws.cell(2, 1).alignment = XLAlignment(horizontal="left", vertical="center", indent=1)
        ws.row_dimensions[2].height = 20

    m_headers = [
        "Application ID", "Legal Firm Name", "Province", "District", "Team Code", "Assessor Name",
        "Planned Date", "Actual Visit Date", "Visit Status", "Privacy Notice Lang", "Consent Obtained",
        "GPS Captured", "Facade Photo Taken", "Signed Record Attached", "SGK Record Seen",
        "Physical & Emp (30%)", "Investment & Read (40%)", "Financial & OHS (30%)", "Overall Score (Auto)",
        "New Hires Committed", "SuTP Committed", "Critical Risk Flags", "Ready <=7d?",
        "System Recommendation (Auto)", "Assessor Final Rec.", "2nd-Eye QA Status",
        "QA Reviewer & Date", "Weekly Batch ID", "Open Follow-Up / Notes",
    ]
    _banner(
        ws_master, len(m_headers),
        "MASTER FIRM VERIFICATION & ACCOUNTABILITY TRACKER (D1-T2 — LIVE EXPORT)",
        "Weights: 30% Physical & Employment | 40% Investment & Readiness | 30% Financial & OHS  •  Completed visits <55 are Not Eligible regardless of SGK availability",
    )
    ws_master.row_dimensions[4].height = 26
    for ci, h in enumerate(m_headers, 1):
        cell = ws_master.cell(4, ci, h)
        cell.font = F_HDR
        cell.fill = NAVY_FILL
        cell.alignment = XLAlignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = BDR

    def _batch_for_date(dt_val):
        try:
            d_only = pd.to_datetime(dt_val).date()
            diff_w = max(0, (d_only - start_date).days // 7) + 1
            diff_w = min(diff_w, 5)
            return f"W{diff_w}-B0{diff_w}"
        except Exception:
            return "W1-B01"

    crit_incidents = []
    if not proc_kobo.empty:
        for idx, (_, r) in enumerate(proc_kobo.iterrows()):
            rr = 5 + idx
            aid = safe_str(r, "_app_id", f"EDF-{idx+1:04d}", lang="EN")
            qa_rec = qa_state.get(aid, {})
            vstat_raw = str(r.get("_stat", "completed")).strip().lower()
            vstat_en = "Completed" if vstat_raw in ["completed", "tamamlandi", "tamamlandı", ""] else "Not Assessed"
            v_dt_str = r["_dt"].strftime("%d.%m.%Y") if pd.notna(r.get("_dt")) else "-"
            p_lang_raw = str(r.get("privacy_notice_language", "tr")).strip().lower()
            p_lang = "Arabic" if p_lang_raw == "ar" else "Turkish"
            cons = "No" if str(r.get("survey_consent", "yes")).strip().lower() == "no" else "Yes"
            gps_yes = "Yes" if (pd.notna(r.get("_lat")) and pd.notna(r.get("_lon"))) else "No"
            fac_yes = "Yes" if str(r.get("facade_photo", "") or "").strip() not in ["", "nan", "None", "-"] else "No"
            sig_yes = "Yes" if str(r.get("signed_visit_record", "") or "").strip() not in ["", "nan", "None", "-"] else "No"
            sgk_raw = str(r.get("ssi_document_seen", "")).strip().lower()
            sgk_yes = "No" if sgk_raw == "no" else ("Yes" if (sgk_raw == "yes" or pd.notna(r.get("ssi_workers"))) else "No")

            sp = float(r.get("_score_physical_emp", 0) or 0)
            si = float(r.get("_score_investment_readiness", 0) or 0)
            sf = float(r.get("_score_financial_ohs", 0) or 0)
            nh = int(float(r.get("committed_new_hires", 0) or 0))
            st_c = int(float(r.get("committed_sutp", r.get("committed_sutp_women", 0)) or 0))
            cf = int(r.get("_critical_flag_count", 0) or 0)
            r_emp_d = r.get("employment_ready_days")
            r_mch_d = r.get("machinery_ready_days")
            r_days_ok = (pd.isna(r_emp_d) or float(r_emp_d) <= 7) and (pd.isna(r_mch_d) or float(r_mch_d) <= 7)
            ready7 = "Yes" if (str(r.get("readiness_emp_machinery", "")).strip() == "ready_both" and r_days_ok) else "No"

            final_rec_map = {"ready": "Ready", "proceed": "Eligible", "conditional": "Conditionally Eligible", "do_not_proceed": "Not Eligible", "not_assessed": "Not Assessed"}
            f_rec = final_rec_map.get(str(r.get("final_recommendation", "")).strip().lower(), str(r.get("_rec_label_en", "Not Assessed")))

            qa_stat = qa_rec.get("status", "Pending")
            qa_rev = qa_rec.get("reviewer", "-")
            batch_id = qa_rec.get("batch", _batch_for_date(r.get("_dt")))
            notes = qa_rec.get("note") or safe_str(r, "final_recommendation_reason", "", lang="EN")[:180]

            row_vals = [
                aid, safe_str(r, "_comp", "-", lang="EN"), safe_str(r, "_prov", "-", lang="EN"),
                safe_str(r, "_dist", "-", lang="EN"), safe_str(r, "_team", "-", lang="EN"),
                safe_str(r, "assessor_name", "-", lang="EN"), v_dt_str, v_dt_str, vstat_en,
                p_lang, cons, gps_yes, fac_yes, sig_yes, sgk_yes, sp, si, sf,
                f'=IF(I{rr}="Completed", ROUND(N(P{rr})*0.30 + N(Q{rr})*0.40 + N(R{rr})*0.30, 1), "")',
                nh, st_c, cf, ready7,
                f'=IF(I{rr}="","",IF(I{rr}<>"Completed","Not Assessed",IF(OR(N(T{rr})<2,N(U{rr})<1,N(V{rr})>0,S{rr}<55),"Not Eligible",IF(AND(O{rr}="Yes",S{rr}>=75,W{rr}="Yes"),"Ready",IF(OR(O{rr}<>"Yes",S{rr}<75),"Conditionally Eligible","Eligible")))))',
                f_rec, qa_stat, qa_rev, batch_id, notes,
            ]
            for ci, val in enumerate(row_vals, 1):
                c = ws_master.cell(rr, ci, val)
                c.font = F_BOLD if ci in [1, 19, 24] else F_REG
                c.border = BDR
                if ci in [19, 24]:
                    c.fill = FORMULA_FILL
                elif cf > 0 and ci == 22:
                    c.fill = RED_FILL
                elif qa_stat == "Approved" and ci == 26:
                    c.fill = GREEN_FILL
                else:
                    c.fill = ZEBRA_FILL if idx % 2 == 1 else WHITE_FILL
                c.alignment = XLAlignment(horizontal="center" if ci not in [2, 6, 29] else "left", vertical="center")
                if ci in [16, 17, 18, 19]:
                    c.number_format = "0.0"

            if cf > 0:
                crit_incidents.append({
                    "id": f"INC-{len(crit_incidents)+1:03d}",
                    "dt": r["_dt"],
                    "aid": aid,
                    "prov": safe_str(r, "_prov", "-", lang="EN"),
                    "team": safe_str(r, "_team", "-", lang="EN"),
                    "cat": "Safeguarding / OHS / Informal Labour",
                    "note": safe_str(r, "safeguarding_fraud_note", safe_str(r, "readiness_action_note", "Critical risk flag detected on site.", lang="EN"), lang="EN"),
                })

    ws_master.freeze_panes = "C5"
    ws_master.auto_filter.ref = f"A4:AC{max(5, 4 + len(proc_kobo))}"
    for ci, w in enumerate([16, 30, 14, 14, 10, 18, 13, 13, 13, 12, 11, 10, 12, 12, 11, 13, 13, 13, 13, 12, 11, 11, 11, 20, 18, 14, 18, 12, 34], 1):
        ws_master.column_dimensions[get_column_letter(ci)].width = w

    # --- SHEET 1: DASHBOARD SUMMARY ---
    _banner(
        ws_dash, 10,
        "ALPS – IOM EDF FIELD VERIFICATION MONITORING & ACCOUNTABILITY DASHBOARD (D1-T2)",
        f"Contract Ref: RFP 30000032247  |  Weights: 30% / 40% / 30%  |  Exported: {datetime.datetime.now().strftime('%d.%m.%Y %H:%M')}  |  Live Formula-Driven",
    )
    kpi_hdrs = [
        "Target Firms", "Completed Visits", "Completion %", "Ready (<=7d)", "Eligible + Cond.",
        "Not Eligible", "2nd-Eye QA Approved", "Critical Risk (>0)", "24h Issues Logged", "Avg. Score",
    ]
    kpi_forms = [
        "=SUM(B10:B24)",
        '=COUNTIF(Master_Firm_Tracker!I5:I1004,"Completed")',
        "=IF(A6=0,0,B6/A6)",
        '=COUNTIF(Master_Firm_Tracker!X5:X1004,"Ready")',
        '=COUNTIF(Master_Firm_Tracker!X5:X1004,"Eligible")+COUNTIF(Master_Firm_Tracker!X5:X1004,"Conditionally Eligible")',
        '=COUNTIF(Master_Firm_Tracker!X5:X1004,"Not Eligible")',
        '=COUNTIF(Master_Firm_Tracker!Z5:Z1004,"Approved")',
        '=COUNTIF(Master_Firm_Tracker!V5:V1004,">0")',
        "=COUNTA(Critical_Issues_24h_Log!A5:A204)",
        '=IFERROR(AVERAGEIF(Master_Firm_Tracker!I5:I1004,"Completed",Master_Firm_Tracker!S5:S1004),0)',
    ]
    ws_dash.row_dimensions[5].height = 24
    ws_dash.row_dimensions[6].height = 28
    for ci, (kh, kf) in enumerate(zip(kpi_hdrs, kpi_forms), 1):
        c1 = ws_dash.cell(5, ci, kh)
        c1.font = F_HDR
        c1.fill = NAVY_FILL
        c1.alignment = XLAlignment(horizontal="center", vertical="center", wrap_text=True)
        c1.border = BDR
        c2 = ws_dash.cell(6, ci, kf)
        c2.font = F_KPI
        c2.fill = FORMULA_FILL
        c2.alignment = XLAlignment(horizontal="center", vertical="center")
        c2.border = BDR
        if ci == 3:
            c2.number_format = "0.0%"
        elif ci == 10:
            c2.number_format = "0.0"

    prov_hdrs = ["Province", "Target Quota", "Completed", "Remaining", "Progress %", "Ready", "Eligible", "Conditional", "Not Eligible", "Avg Score"]
    ws_dash.row_dimensions[9].height = 22
    for ci, ph in enumerate(prov_hdrs, 1):
        c = ws_dash.cell(9, ci, ph)
        c.font = F_HDR
        c.fill = TEAL_FILL
        c.alignment = XLAlignment(horizontal="center", vertical="center")
        c.border = BDR

    active_c = city_df[city_df["Aktif"] == True].copy() if "Aktif" in city_df.columns else city_df.copy()
    for p_i, (_, crow) in enumerate(active_c.head(15).iterrows()):
        rr = 10 + p_i
        pname = str(crow["İl"])
        pquota = int(crow["Firma_Sayisi"] or 0)
        pvals = [
            pname, pquota,
            f'=COUNTIFS(Master_Firm_Tracker!$C$5:$C$1004, A{rr}, Master_Firm_Tracker!$I$5:$I$1004, "Completed")',
            f"=MAX(0, B{rr}-C{rr})",
            f"=IF(B{rr}=0, 0, C{rr}/B{rr})",
            f'=COUNTIFS(Master_Firm_Tracker!$C$5:$C$1004, A{rr}, Master_Firm_Tracker!$X$5:$X$1004, "Ready")',
            f'=COUNTIFS(Master_Firm_Tracker!$C$5:$C$1004, A{rr}, Master_Firm_Tracker!$X$5:$X$1004, "Eligible")',
            f'=COUNTIFS(Master_Firm_Tracker!$C$5:$C$1004, A{rr}, Master_Firm_Tracker!$X$5:$X$1004, "Conditionally Eligible")',
            f'=COUNTIFS(Master_Firm_Tracker!$C$5:$C$1004, A{rr}, Master_Firm_Tracker!$X$5:$X$1004, "Not Eligible")',
            f'=IFERROR(AVERAGEIFS(Master_Firm_Tracker!$S$5:$S$1004, Master_Firm_Tracker!$C$5:$C$1004, A{rr}, Master_Firm_Tracker!$I$5:$I$1004, "Completed"), 0)',
        ]
        for ci, pv in enumerate(pvals, 1):
            c = ws_dash.cell(rr, ci, pv)
            c.font = F_BOLD if ci == 1 else F_REG
            c.fill = ZEBRA_FILL if p_i % 2 == 1 else WHITE_FILL
            c.border = BDR
            c.alignment = XLAlignment(horizontal="left" if ci == 1 else "center", vertical="center")
            if ci == 5:
                c.number_format = "0.0%"
            elif ci == 10:
                c.number_format = "0.0"

    tot_r = 10 + min(len(active_c), 15)
    ws_dash.cell(tot_r, 1, "TOTAL").font = F_BOLD
    ws_dash.cell(tot_r, 1).fill = SOFT_BLUE
    ws_dash.cell(tot_r, 1).border = BDR
    for ci in range(2, 11):
        col_l = get_column_letter(ci)
        c = ws_dash.cell(tot_r, ci)
        if ci == 5:
            c.value = f"=IF(B{tot_r}=0,0,C{tot_r}/B{tot_r})"
            c.number_format = "0.0%"
        elif ci == 10:
            c.value = "=J6"
            c.number_format = "0.0"
        else:
            c.value = f"=SUM({col_l}10:{col_l}{tot_r-1})"
        c.font = F_BOLD
        c.fill = SOFT_BLUE
        c.border = BDR
        c.alignment = XLAlignment(horizontal="center", vertical="center")
    for ci in range(1, 11):
        ws_dash.column_dimensions[get_column_letter(ci)].width = 16 if ci == 1 else 14

    # --- SHEET 3: DAILY PROGRESS UPDATE ---
    d_headers = ["Date", "Field Day #", "Active Teams", "Planned Visits Today", "Completed Unique Visits", "Cumulative Completed (Auto)", "Pending / Unreachable", "Critical Issues (<24h)", "Key Field Challenges & Mitigation Actions", "Submitted By"]
    _banner(ws_daily, len(d_headers), "DAILY FIELDWORK PROGRESS UPDATE LOG (END-OF-DAY IOM BRIEFING)", "Synced with ALPS Flexible Route Schedule & Live KoboToolbox Submissions")
    for ci, h in enumerate(d_headers, 1):
        c = ws_daily.cell(4, ci, h)
        c.font = F_HDR
        c.fill = NAVY_FILL
        c.alignment = XLAlignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = BDR

    daily_done_map = proc_kobo.groupby(proc_kobo["_dt"].dt.strftime("%d.%m.%Y")).size().to_dict() if not proc_kobo.empty else {}
    daily_crit_map = proc_kobo[proc_kobo["_critical_flag_count"] > 0].groupby(proc_kobo["_dt"].dt.strftime("%d.%m.%Y")).size().to_dict() if not proc_kobo.empty else {}
    if not det_df.empty:
        day_grp = det_df.groupby("Tarih", sort=False)["Ziyaret"].sum().reset_index()
        fday = 0
        for _, dr in day_grp.iterrows():
            dt_s = str(dr["Tarih"])
            pln_v = int(dr["Ziyaret"])
            if pln_v == 0:
                continue
            fday += 1
            rr = 4 + fday
            done_v = int(daily_done_map.get(dt_s, 0))
            crit_v = int(daily_crit_map.get(dt_s, 0))
            vals = [dt_s, f"Day {fday}", "E1–E8", pln_v, done_v if done_v > 0 else None, f'=IF(E{rr}="","",SUM($E$5:E{rr}))', 0, crit_v, "", "Mücahit A. İlkdoğan"]
            for ci, v in enumerate(vals, 1):
                c = ws_daily.cell(rr, ci, v)
                c.font = F_REG
                c.fill = FORMULA_FILL if ci == 6 else (ZEBRA_FILL if fday % 2 == 0 else WHITE_FILL)
                c.border = BDR
                c.alignment = XLAlignment(horizontal="center" if ci != 9 else "left", vertical="center")
    for ci, w in enumerate([13, 11, 12, 16, 16, 18, 15, 14, 38, 20], 1):
        ws_daily.column_dimensions[get_column_letter(ci)].width = w

    # --- SHEET 4: WEEKLY BATCH REGISTER ---
    b_headers = ["Batch ID", "Week #", "Reporting Period", "Target Date", "Total Firms (Auto)", "Ready (Auto)", "Eligible (Auto)", "Conditional (Auto)", "Not Eligible (Auto)", "2nd-Eye QA Verified?", "Evidence & D1-T1?", "IOM Channel", "Receipt Date", "Notes"]
    _banner(ws_batch, len(b_headers), "WEEKLY BATCHED SUBMISSION REGISTER (IOM DELIVERABLE HANDOVER LOG)", "Counts in Columns E–I pull automatically from Master_Firm_Tracker via Weekly Batch ID (Col AB)")
    for ci, h in enumerate(b_headers, 1):
        c = ws_batch.cell(4, ci, h)
        c.font = F_HDR
        c.fill = NAVY_FILL
        c.alignment = XLAlignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = BDR

    for w_i in range(1, 6):
        rr = 4 + w_i
        w_s = start_date + datetime.timedelta(days=(w_i - 1) * 7)
        w_e = w_s + datetime.timedelta(days=4)
        vals = [
            f"W{w_i}-B0{w_i}", f"Week {w_i}", f"{w_s.strftime('%d.%m.%Y')} – {w_e.strftime('%d.%m.%Y')}", w_e.strftime("%d.%m.%Y"),
            f'=COUNTIF(Master_Firm_Tracker!$AB$5:$AB$1004, A{rr})',
            f'=COUNTIFS(Master_Firm_Tracker!$AB$5:$AB$1004, A{rr}, Master_Firm_Tracker!$X$5:$X$1004, "Ready")',
            f'=COUNTIFS(Master_Firm_Tracker!$AB$5:$AB$1004, A{rr}, Master_Firm_Tracker!$X$5:$X$1004, "Eligible")',
            f'=COUNTIFS(Master_Firm_Tracker!$AB$5:$AB$1004, A{rr}, Master_Firm_Tracker!$X$5:$X$1004, "Conditionally Eligible")',
            f'=COUNTIFS(Master_Firm_Tracker!$AB$5:$AB$1004, A{rr}, Master_Firm_Tracker!$X$5:$X$1004, "Not Eligible")',
            "Pending", "Pending", "IOM Approved Secure Channel", "", "",
        ]
        for ci, v in enumerate(vals, 1):
            c = ws_batch.cell(rr, ci, v)
            c.font = F_BOLD if ci == 1 else F_REG
            c.fill = FORMULA_FILL if 5 <= ci <= 9 else (ZEBRA_FILL if w_i % 2 == 0 else WHITE_FILL)
            c.border = BDR
            c.alignment = XLAlignment(horizontal="center", vertical="center")
    for ci, w in enumerate([12, 10, 22, 13, 14, 12, 12, 14, 14, 16, 15, 24, 14, 24], 1):
        ws_batch.column_dimensions[get_column_letter(ci)].width = w

    # --- SHEET 5: CRITICAL ISSUES 24H LOG ---
    c_headers = ["Incident ID", "Identified Date/Time", "IOM Notified Date/Time", "SLA Check (<=24h Auto)", "Application ID", "Province", "Team", "Category", "Summary of Issue & Immediate Field Action", "IOM Channel / Hotline", "Resolution Status"]
    _banner(ws_crit, len(c_headers), "CRITICAL ISSUES, IRREGULARITIES & SAFEGUARDING ESCALATION LOG (24-HOUR SLA)", "All critical issues reported within 24h (urgent safeguarding immediately)  |  lvhjp@iom.int  |  0850 302 29 85")
    for ci, h in enumerate(c_headers, 1):
        c = ws_crit.cell(4, ci, h)
        c.font = F_HDR
        c.fill = NAVY_FILL
        c.alignment = XLAlignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = BDR

    for idx, inc in enumerate(crit_incidents):
        rr = 5 + idx
        id_dt = inc["dt"].to_pydatetime() if hasattr(inc["dt"], "to_pydatetime") else inc["dt"]
        vals = [
            inc["id"], id_dt, None,
            f'=IF(AND(B{rr}<>"",C{rr}<>""),IF((C{rr}-B{rr})*24<=24,"COMPLIANT (<=24h)","OVERDUE (>24h)"),"PENDING NOTIFICATION")',
            inc["aid"], inc["prov"], inc["team"], inc["cat"], inc["note"], "lvhjp@iom.int / 0850 302 29 85", "Open – Action Required",
        ]
        for ci, v in enumerate(vals, 1):
            c = ws_crit.cell(rr, ci, v)
            c.font = F_BOLD if ci in [1, 4] else F_REG
            c.fill = RED_FILL if ci == 4 else (ZEBRA_FILL if idx % 2 == 1 else WHITE_FILL)
            c.border = BDR
            c.alignment = XLAlignment(horizontal="center" if ci != 9 else "left", vertical="center", wrap_text=(ci == 9))
            if ci in [2, 3]:
                c.number_format = "dd.mm.yyyy hh:mm"
    for ci, w in enumerate([12, 18, 18, 22, 16, 13, 9, 24, 42, 26, 20], 1):
        ws_crit.column_dimensions[get_column_letter(ci)].width = w

    # --- SHEET 6: KOBO V6 + MAZEN GOVERNANCE FULL DATA ---
    v6_headers = [
        "Application ID", "Company Name", "Province", "Team", "Registry No", "Company Type",
        "Has Branch?", "Prior EDF App?", "6-Month Plan", "Work & Env OK?", "Evidence Lock",
        "Mazen Score (/7)", "I01 HR/SGK", "I02 Finance", "I03 Risks", "I04 Docs", "I05 Review", "I06 Chamber", "I07 Assets",
    ]
    _banner(ws_v6, len(v6_headers), "KOBO V6 SUPPLEMENTARY FIRM PROFILE & MAZEN I01–I07 GOVERNANCE DATA", "Includes all newly added firm registration questions and IOM institutional governance responses")
    for ci, h in enumerate(v6_headers, 1):
        c = ws_v6.cell(4, ci, h)
        c.font = F_HDR
        c.fill = TEAL_FILL
        c.alignment = XLAlignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = BDR

    if not proc_kobo.empty:
        for idx, (_, r) in enumerate(proc_kobo.iterrows()):
            rr = 5 + idx
            row_v6 = [
                safe_str(r, "_app_id", "-", lang="EN"),
                safe_str(r, "_comp", "-", lang="EN"),
                safe_str(r, "_prov", "-", lang="EN"),
                safe_str(r, "_team", "-", lang="EN"),
                safe_str(r, "company_registry_no", "-", lang="EN"),
                COMPANY_TYPE_LABELS["EN"].get(str(r.get("company_type", "")).lower(), safe_str(r, "company_type", "-", lang="EN")),
                safe_str(r, "has_branch", "-", lang="EN"),
                safe_str(r, "applied_edf_before", "-", lang="EN"),
                SIX_MONTH_PLAN_LABELS["EN"].get(str(r.get("six_month_plan", "")).lower(), safe_str(r, "six_month_plan", "-", lang="EN")),
                safe_str(r, "work_env_conditions_ok", "-", lang="EN"),
                str(r.get("_missing_evidence", "Complete")),
                int(r.get("_mazen_yes_cnt", 0) or 0),
                *[safe_str(r, col_k, "-", lang="EN") for col_k, _, _, _ in MAZEN_QUESTIONS],
            ]
            for ci, v in enumerate(row_v6, 1):
                c = ws_v6.cell(rr, ci, v)
                c.font = F_BOLD if ci in [1, 12] else F_REG
                c.fill = ZEBRA_FILL if idx % 2 == 1 else WHITE_FILL
                c.border = BDR
                c.alignment = XLAlignment(horizontal="center" if ci != 2 else "left", vertical="center")
    ws_v6.freeze_panes = "C5"
    for ci, w in enumerate([16, 28, 13, 9, 15, 20, 11, 13, 18, 13, 18, 14, 11, 11, 11, 11, 11, 11, 11], 1):
        ws_v6.column_dimensions[get_column_letter(ci)].width = w

    out_b = io.BytesIO()
    wb.save(out_b)
    return out_b.getvalue()


def build_24h_escalation_email(r: pd.Series) -> str:
    aid = safe_str(r, "_app_id", "-", lang="EN")
    comp = safe_str(r, "_comp", "-", lang="EN")
    prov = safe_str(r, "_prov", "-", lang="EN")
    dist = safe_str(r, "_dist", "-", lang="EN")
    team = safe_str(r, "_team", "-", lang="EN")
    assessor = safe_str(r, "assessor_name", "-", lang="EN")
    t_str = safe_str(r, "_time_str", "-", lang="EN")
    flags = int(r.get("_critical_flag_count", 0) or 0)
    note = safe_str(r, "safeguarding_fraud_note", safe_str(r, "tax_ssi_legal_note", safe_str(r, "readiness_action_note", "Critical risk detected during on-site verification.", lang="EN"), lang="EN"), lang="EN")
    return (
        f"Subject: [URGENT – 24H CRITICAL NOTIFICATION] IOM EDF Field Verification | {aid} ({prov})\n"
        f"To: lvhjp@iom.int (IOM EDF Focal Point)\n"
        f"Ref: RFP 30000032247 | Hotline: 0850 302 29 85\n\n"
        f"Dear IOM EDF Team,\n\n"
        f"In accordance with our 24-hour critical incident reporting protocol (Annex C.4 & Annex J), ALPS Consultancy hereby notifies IOM of a critical verification finding identified during on-site assessment:\n\n"
        f"- Application ID: {aid}\n"
        f"- Legal Firm Name: {comp}\n"
        f"- Location: {prov} / {dist}\n"
        f"- Field Team / Assessor: {team} ({assessor})\n"
        f"- Visit Date/Time: {t_str}\n"
        f"- Critical Risk Flags Triggered: {flags}\n"
        f"- Summary of Finding & Immediate Action Taken: {note}\n\n"
        f"The record has been held out of standard approval queues and flagged for Enhanced Coordinator Review. No personal/SGK documents were photographed. Please advise on IOM's preferred follow-up instruction.\n\n"
        f"Best regards,\n"
        f"Mücahit Abdullah İlkdoğan\n"
        f"Project Lead and General Coordinator | ALPS Consultancy"
    )


if not isinstance(st.session_state.get("city_df"), pd.DataFrame) or st.session_state.city_df.empty or "İl" not in st.session_state.city_df.columns:
    st.session_state.city_df = pd.DataFrame(
        [{"İl": k, "Firma_Sayisi": v, "Aktif": True} for k, v in DEFAULT_CITY_COUNTS.items()]
    )
if not isinstance(st.session_state.get("prov_districts"), dict):
    st.session_state.prov_districts = {k: list(v) for k, v in DEFAULT_PROVINCE_DISTRICTS.items()}

all_cities_list = sorted(
    set(st.session_state.city_df["İl"].dropna().astype(str).tolist())
    | set(st.session_state.prov_districts.keys())
)

sec_kobo_url, sec_kobo_uid, sec_kobo_tok, sec_kobo_auto, sec_kobo_cd = get_kobo_secrets()
db_active = bool(get_db_url())

with st.sidebar:
    st.header("📡 1. KoboToolbox Bağlantısı")
    st.caption(f"Kalıcı SQL Durumu: **{'Aktif' if db_active else 'Yerel Önbellek'}**")
    kobo_mode = st.radio("Veri kaynağı", ["Kobo REST API (Canlı Çek)", "CSV / XLSX / JSON Yükle", "Örnek Demo Verisi"])
    k_tok_val = sec_kobo_tok
    if kobo_mode == "Kobo REST API (Canlı Çek)":
        k_url = st.text_input("Kobo Sunucu URL", value=sec_kobo_url)
        k_uid = st.text_input("Form / Asset UID", value=sec_kobo_uid)
        k_tok_val = st.text_input("API Token", value=sec_kobo_tok, type="password")
        k_fmt = st.selectbox("Format", ["json", "csv"], index=0)
        if st.button("🔄 Kobo'dan Veriyi Çek", use_container_width=True):
            if k_uid.strip() and k_tok_val.strip():
                try:
                    fetched = fetch_kobo_submissions(k_url, k_uid, k_tok_val, k_fmt)
                    st.session_state.kobo_df = fetched
                    st.session_state.kobo_label = f"Kobo API ({datetime.datetime.now().strftime('%H:%M:%S')})"
                    save_kobo_cache(fetched, st.session_state.kobo_label)
                    _, msg_db = save_kobo_to_db(fetched, st.session_state.kobo_label)
                    st.success(f"{len(fetched)} kayıt çekildi. {msg_db}")
                except Exception as exc:
                    st.error(f"API Hatası: {exc}")
            else:
                st.warning("Asset UID ve API Token giriniz.")
    elif kobo_mode == "CSV / XLSX / JSON Yükle":
        k_up = st.file_uploader("Kobo Dışa Aktarım Dosyası", type=["csv", "xlsx", "json"])
        if k_up is not None:
            fn = k_up.name.lower()
            if fn.endswith(".csv"):
                df_up = normalize_kobo_columns(pd.read_csv(io.BytesIO(k_up.getvalue())))
            elif fn.endswith(".xlsx"):
                df_up = normalize_kobo_columns(pd.read_excel(io.BytesIO(k_up.getvalue())))
            else:
                jd = json.load(io.BytesIO(k_up.getvalue()))
                df_up = normalize_kobo_columns(pd.json_normalize(jd.get("results", jd if isinstance(jd, list) else [])))
            st.session_state.kobo_df = df_up
            st.session_state.kobo_label = f"Dosya: {k_up.name}"
            save_kobo_cache(df_up, st.session_state.kobo_label)
            _, msg_db = save_kobo_to_db(df_up, st.session_state.kobo_label)
            st.success(f"{len(df_up)} kayıt yüklendi. {msg_db}")
    else:
        if st.button("🧪 Demo Veriyi Yenile", use_container_width=True):
            clear_kobo_cache()
            clear_kobo_db()
            st.session_state.kobo_df = generate_demo_kobo()
            st.session_state.kobo_label = "Örnek Demo Saha Verisi (10 Firma – Kobo v6)"

    st.divider()
    st.header("⚙️ 2. Rota & Takvim Kuralları")
    start_date = st.date_input("Saha Başlangıcı", value=datetime.date(2026, 12, 22))
    daily_cap = st.slider("Günlük Ziyaret / Ekip-Gün", min_value=5, max_value=15, value=10, step=1)
    work_sat_def = st.checkbox("Varsayılan Cumartesi çalışması", value=False)
    sat_on = st.multiselect("Cumartesi ÇALIŞACAK iller (+)", options=all_cities_list, default=[])
    sat_off = st.multiselect("Cumartesi ÇALIŞMAYACAK iller (-)", options=all_cities_list, default=[])
    work_sun = st.checkbox("Pazar günleri çalışılsın", value=False)
    hol_1jan = st.checkbox("1 Ocak 2027 Yılbaşı tatili", value=True)
    hol_dt = datetime.date(2027, 1, 1) if hol_1jan else None
    trans_days_per_hop = st.number_input("Şehir Geçiş Süresi (Gün / İl Değişimi)", min_value=0, max_value=3, value=1, step=1)
    trans_day = trans_days_per_hop > 0
    dist_mode = st.checkbox("İlçe bazlı kapsam dağılımı", value=False)
    buf_days = st.slider("Rapor / teslim tampon günü", min_value=0, max_value=5, value=1, step=1)

    st.divider()
    st.header("🎨 3. Harita Sönme Ayarı")
    decay_h = st.slider("Sönme Penceresi (Saat)", min_value=1.0, max_value=168.0, value=24.0, step=1.0)
    show_path_lines = st.checkbox("Ekip güzergâh çizgileri", value=True)
    show_latest_halo = st.checkbox("Son noktalarda parlak halka", value=True)

    st.divider()
    cfg_json = json.dumps({
        "city_df": st.session_state.city_df.to_dict(orient="records"),
        "teams_df": st.session_state.teams_df.to_dict(orient="records"),
        "district_df": st.session_state.district_df.to_dict(orient="records"),
        "prov_districts": st.session_state.prov_districts,
    }, ensure_ascii=False, indent=2)
    st.download_button("📤 Yapılandırmayı JSON İndir", data=cfg_json, file_name="alps_iom_yapilandirma.json", mime="application/json")
    cfg_up = st.file_uploader("📥 JSON Yapılandırma Yükle", type=["json"], key="cfg_loader")
    if cfg_up is not None:
        loaded_cfg = json.load(cfg_up)
        if "city_df" in loaded_cfg and isinstance(loaded_cfg["city_df"], list) and loaded_cfg["city_df"]:
            tmp_c = pd.DataFrame(loaded_cfg["city_df"])
            if "İl" in tmp_c.columns:
                st.session_state.city_df = tmp_c
        if "teams_df" in loaded_cfg and isinstance(loaded_cfg["teams_df"], list) and loaded_cfg["teams_df"]:
            st.session_state.teams_df = pd.DataFrame(loaded_cfg["teams_df"])
        if "district_df" in loaded_cfg and isinstance(loaded_cfg["district_df"], list) and loaded_cfg["district_df"]:
            st.session_state.district_df = pd.DataFrame(loaded_cfg["district_df"])
        if "prov_districts" in loaded_cfg and isinstance(loaded_cfg["prov_districts"], dict):
            st.session_state.prov_districts = loaded_cfg["prov_districts"]

k_raw = normalize_kobo_columns(st.session_state.kobo_df) if not st.session_state.kobo_df.empty else st.session_state.kobo_df
k_cols = list(k_raw.columns) if not k_raw.empty else []
col_map = {}
if k_cols:
    col_map = {
        "team": find_col(k_cols, ["team_code", "ekip_kodu", "ekip", "team"]),
        "time": find_col(k_cols, ["_submission_time", "submission_time", "end", "meta_end"]),
        "geo": find_col(k_cols, ["firm_geopoint", "geopoint", "_geolocation", "gps"]),
        "prov": find_col(k_cols, ["province", "il", "a05"]),
        "dist": find_col(k_cols, ["district", "ilçe", "ilce", "a06"]),
        "comp": find_col(k_cols, ["company_name", "firma", "a04"]),
        "stat": find_col(k_cols, ["visit_status", "durum", "a09"]),
        "ready": find_col(k_cols, ["readiness_emp_machinery", "hazirlik", "d07"]),
        "id": find_col(k_cols, ["application_id", "firma_id", "id", "a03"]),
    }

proc_kobo = prepare_kobo_processed(k_raw, col_map, decay_h) if not k_raw.empty else pd.DataFrame()
queues_now = build_team_queues(st.session_state.teams_df, st.session_state.city_df, st.session_state.district_df, dist_mode)
mat_df, det_df, tm_df, end_vis_d, fin_del_d = run_route_simulation(
    queues=queues_now, start_date=start_date, daily_cap=daily_cap,
    work_sat_default=work_sat_def, sat_on_cities=set(sat_on), sat_off_cities=set(sat_off),
    work_sunday=work_sun, holiday_date=hol_dt, transition_day=trans_day, buffer_days=buf_days,
    trans_days_per_hop=int(trans_days_per_hop),
)

# Optional automatic Kobo sync if credentials & auto_sync are set in Streamlit Secrets
if sec_kobo_uid and sec_kobo_tok and sec_kobo_auto:
    last_ts = st.session_state.get("_last_auto_sync_ts", 0.0)
    now_ts = datetime.datetime.now().timestamp()
    if (now_ts - last_ts) >= sec_kobo_cd:
        try:
            auto_df = fetch_kobo_submissions(sec_kobo_url, sec_kobo_uid, sec_kobo_tok, "json")
            if not auto_df.empty:
                st.session_state.kobo_df = auto_df
                st.session_state.kobo_label = f"Kobo API Auto-Sync ({datetime.datetime.now().strftime('%H:%M:%S')})"
                save_kobo_cache(auto_df, st.session_state.kobo_label)
                save_kobo_to_db(auto_df, st.session_state.kobo_label)
                proc_kobo = prepare_kobo_processed(auto_df, col_map, decay_h)
            st.session_state["_last_auto_sync_ts"] = now_ts
        except Exception:
            st.session_state["_last_auto_sync_ts"] = now_ts

tab_labels = (
    [
        "🎯 Executive Cockpit",
        "✅ 2nd-Eye QA & 24h SLA",
        "📍 Live Field Map",
        "📄 Firm PDF Reports (TR/EN)",
        "📋 Weekly Report & D1-T2",
        "🗓️ Route & Transition Sim",
        "🏙️ Provinces & Districts",
        "👷 Field Teams",
    ]
    if UI_EN
    else [
        "🎯 Yönetici Kokpiti & Analitik",
        "✅ 2. Göz QA & 24s Eskalasyon",
        "📍 Canlı Ekip & Sönen Harita",
        "📄 Firma PDF Rapor (TR / EN)",
        "📋 Haftalık Rapor & D1-T2",
        "🗓️ Esnek Rota & Şehir Geçişi",
        "🏙️ İl & İlçe Yönetimi",
        "👷 Ekip Yönetimi",
    ]
)

tab_exec, tab_qa, tab_map, tab_firm_pdf, tab_weekly, tab_route, tab_city, tab_teams = st.tabs(tab_labels)

# ==============================================================================
# TAB 1: EXECUTIVE COCKPIT & INTERACTIVE ANALYTICS
# ==============================================================================
with tab_exec:
    tot_target = int(det_df["Ziyaret"].sum()) if not det_df.empty else 0
    tot_done = len(proc_kobo)
    comp_pct = (tot_done / max(tot_target, 1)) * 100.0
    ready_cnt = int((proc_kobo["_rec_label_en"] == "Ready").sum()) if not proc_kobo.empty else 0
    crit_cnt = int((proc_kobo["_critical_flag_count"] > 0).sum()) if not proc_kobo.empty else 0
    ev_gap_cnt = int((~proc_kobo["_evidence_ok"]).sum()) if not proc_kobo.empty else 0
    avg_score = round(float(proc_kobo["_overall_score"].mean()), 1) if not proc_kobo.empty else 0.0
    qa_approved_cnt = sum(1 for v in st.session_state.qa_state.values() if v.get("status") == "Approved")

    st.progress(min(1.0, tot_done / max(tot_target, 1)), text=(
        f"Overall Field Progress: {tot_done} / {tot_target} Firms ({comp_pct:.1f}%)  •  Active Source: {st.session_state.kobo_label}  •  Est. Field Close: {end_vis_d.strftime('%d.%m.%Y') if end_vis_d else '-'}"
        if UI_EN
        else f"Genel Saha İlerlemesi: {tot_done} / {tot_target} Firma (%{comp_pct:.1f})  •  Aktif Veri: {st.session_state.kobo_label}  •  Son Saha Ziyareti: {end_vis_d.strftime('%d.%m.%Y') if end_vis_d else '-'}"
    ))

    m1, m2, m3, m4, m5, m6 = st.columns(6)
    m1.metric("Completed / Target" if UI_EN else "Gerçekleşen / Hedef", f"{tot_done} / {tot_target}", f"%{comp_pct:.1f}")
    m2.metric("Ready (<=7 Days)" if UI_EN else "Hazır Firma (<=7 Gün)", ready_cnt, "SuTP + Machinery")
    m3.metric("Avg. 30/40/30 Score" if UI_EN else "Ortalama Puan", f"{avg_score} / 100")
    m4.metric("2nd-Eye QA Approved" if UI_EN else "2. Göz QA Onaylı", f"{qa_approved_cnt} / {tot_done}")
    m5.metric("Critical Risk (24h SLA)" if UI_EN else "Kritik Risk (24s SLA)", crit_cnt, delta_color="inverse")
    m6.metric("Evidence Lock Gaps" if UI_EN else "Eksik Kanıt Kilidi", ev_gap_cnt, delta_color="inverse")

    st.divider()

    ch1, ch2 = st.columns([1.15, 1.35])
    with ch1:
        st.markdown("#### 📊 Eligibility Classification Breakdown" if UI_EN else "#### 📊 Uygunluk Sınıflandırması Dağılımı")
        if not proc_kobo.empty:
            rec_order = ["Ready", "Eligible", "Conditionally Eligible", "Not Eligible", "Not Assessed"]
            rec_colors = ["#0D9488", "#16A34A", "#F59E0B", "#DC2626", "#64748B"]
            rc_df = proc_kobo["_rec_label_en"].value_counts().reindex(rec_order, fill_value=0).reset_index()
            rc_df.columns = ["Outcome", "Firms"]
            rc_df = rc_df[rc_df["Firms"] > 0]
            donut = alt.Chart(rc_df).mark_arc(innerRadius=52, outerRadius=95, cornerRadius=4).encode(
                theta=alt.Theta("Firms:Q"),
                color=alt.Color("Outcome:N", scale=alt.Scale(domain=rec_order, range=rec_colors), legend=alt.Legend(orient="right", title=None)),
                tooltip=["Outcome:N", "Firms:Q"],
            ).properties(height=230)
            st.altair_chart(donut, use_container_width=True)
        else:
            st.info("No submissions yet." if UI_EN else "Henüz gönderim yok.")

    with ch2:
        st.markdown("#### 🏙️ Provincial Verification Progress (Plan vs. Completed)" if UI_EN else "#### 🏙️ İl Bazlı İlerleme (Hedef ve Tamamlanan)")
        active_c_df = st.session_state.city_df[st.session_state.city_df["Aktif"] == True].copy()
        done_by_p = proc_kobo.groupby("_prov").size().to_dict() if not proc_kobo.empty else {}
        active_c_df["Completed"] = active_c_df["İl"].map(lambda x: int(done_by_p.get(str(x), 0)))
        active_c_df["Remaining"] = (active_c_df["Firma_Sayisi"] - active_c_df["Completed"]).clip(lower=0)
        p_melt = active_c_df.melt(id_vars=["İl"], value_vars=["Completed", "Remaining"], var_name="Status", value_name="Firms")
        p_chart = alt.Chart(p_melt).mark_bar(cornerRadiusEnd=3).encode(
            y=alt.Y("İl:N", sort="-x", title=None),
            x=alt.X("Firms:Q", title="Firms" if UI_EN else "Firma Sayısı"),
            color=alt.Color("Status:N", scale=alt.Scale(domain=["Completed", "Remaining"], range=["#0D9488", "#CBD5E1"]), legend=alt.Legend(orient="top", title=None)),
            tooltip=["İl:N", "Status:N", "Firms:Q"],
        ).properties(height=230)
        st.altair_chart(p_chart, use_container_width=True)

    ch3, ch4 = st.columns([1.0, 1.5])
    with ch3:
        st.markdown("#### 🎯 30% / 40% / 30% Rubric Dimension Averages" if UI_EN else "#### 🎯 %30 / %40 / %30 Boyut Puan Ortalamaları")
        if not proc_kobo.empty:
            dim_df = pd.DataFrame([
                {"Dimension": "Physical & Emp (30%)" if UI_EN else "Fiziksel & İstihdam (%30)", "Avg": round(float(proc_kobo["_score_physical_emp"].mean()), 1)},
                {"Dimension": "Investment & Read (40%)" if UI_EN else "Yatırım & Hazırlık (%40)", "Avg": round(float(proc_kobo["_score_investment_readiness"].mean()), 1)},
                {"Dimension": "Financial & OHS (30%)" if UI_EN else "Mali & İSG (%30)", "Avg": round(float(proc_kobo["_score_financial_ohs"].mean()), 1)},
                {"Dimension": "Overall Score" if UI_EN else "Genel Puan", "Avg": avg_score},
            ])
            d_bar = alt.Chart(dim_df).mark_bar(cornerRadiusEnd=4).encode(
                y=alt.Y("Dimension:N", sort=None, title=None),
                x=alt.X("Avg:Q", scale=alt.Scale(domain=[0, 100]), title="Score / 100"),
                color=alt.Color("Dimension:N", scale=alt.Scale(range=["#1E3A8A", "#0D9488", "#0284C7", "#0F172A"]), legend=None),
                tooltip=["Dimension:N", "Avg:Q"],
            ).properties(height=210)
            st.altair_chart(d_bar, use_container_width=True)

    with ch4:
        st.markdown("#### 🏛️ IOM Institutional Governance Compliance (Mazen I01–I07)" if UI_EN else "#### 🏛️ Kurumsal Yönetim ve Risk Uyumu (Mazen I01–I07)")
        if not proc_kobo.empty:
            m_rows = []
            for col_k, q_code, lbl_tr, lbl_en in MAZEN_QUESTIONS:
                if col_k in proc_kobo.columns:
                    yes_c = int((proc_kobo[col_k].astype(str).str.lower() == "yes").sum())
                    pct_y = round(yes_c / max(len(proc_kobo), 1) * 100.0, 1)
                else:
                    yes_c, pct_y = 0, 0.0
                m_rows.append({"Question": f"{q_code}. {lbl_en if UI_EN else lbl_tr}", "Yes_%": pct_y, "Yes_Count": yes_c})
            m_df_ch = pd.DataFrame(m_rows)
            m_chart = alt.Chart(m_df_ch).mark_bar(cornerRadiusEnd=4, color="#0D9488").encode(
                y=alt.Y("Question:N", sort=None, title=None, axis=alt.Axis(labelLimit=260)),
                x=alt.X("Yes_%:Q", scale=alt.Scale(domain=[0, 100]), title="% Yes" if UI_EN else "% Evet"),
                tooltip=["Question:N", "Yes_Count:Q", "Yes_%:Q"],
            ).properties(height=210)
            st.altair_chart(m_chart, use_container_width=True)

    st.divider()
    st.markdown("### 📝 Instant IOM Daily Briefing Copy-Paste" if UI_EN else "### 📝 Tek Tuşla IOM Gün Sonu İlerleme Özeti")
    if UI_EN:
        exec_summary_text = (
            f"IOM EDF Field Verification – Daily Progress Summary ({datetime.datetime.now().strftime('%d.%m.%Y %H:%M')}):\n"
            f"- Completed Unique Visits: {tot_done} / {tot_target} ({comp_pct:.1f}%)\n"
            f"- Priority Ready Candidates (<=7 Days, >=2 New Hires incl. >=1 SuTP): {ready_cnt}\n"
            f"- Average Weighted Readiness Score (30/40/30): {avg_score} / 100\n"
            f"- 2nd-Eye QA Approved: {qa_approved_cnt} / {tot_done} | Evidence Lock Gaps: {ev_gap_cnt}\n"
            f"- Critical Risk Flags (24h SLA Escalation): {crit_cnt}\n"
            f"- Projected Field Completion (incl. 1-day inter-city transitions): {end_vis_d.strftime('%d.%m.%Y') if end_vis_d else '-'} (Final Delivery: {fin_del_d.strftime('%d.%m.%Y') if fin_del_d else '-'})."
        )
    else:
        exec_summary_text = (
            f"IOM EDF Saha Doğrulama – Gün Sonu İlerleme Özeti ({datetime.datetime.now().strftime('%d.%m.%Y %H:%M')}):\n"
            f"- Tamamlanan Tekil Ziyaret: {tot_done} / {tot_target} (%{comp_pct:.1f})\n"
            f"- Hazır Aday Firma (<=7 Gün, >=2 Yeni İstihdam ve >=1 SuTP): {ready_cnt}\n"
            f"- Ortalama Ağırlıklı Hazırlık Puanı (%30/%40/%30): {avg_score} / 100\n"
            f"- 2. Göz QA Onaylı: {qa_approved_cnt} / {tot_done} | Eksik Kanıt Kilidi: {ev_gap_cnt}\n"
            f"- Kritik Risk Bayrağı (24 Saat SLA Eskalasyonu): {crit_cnt}\n"
            f"- Öngörülen Saha Bitişi (1 gün şehir geçişleri dahil): {end_vis_d.strftime('%d.%m.%Y') if end_vis_d else '-'} (Nihai Teslim: {fin_del_d.strftime('%d.%m.%Y') if fin_del_d else '-'})."
        )
    st.text_area("Daily Briefing Text", value=exec_summary_text, height=145, label_visibility="collapsed")

# ==============================================================================
# TAB 2: 2ND-EYE QA SIGN-OFF, EVIDENCE LOCK & 24-HOUR ESCALATION CENTER
# ==============================================================================
with tab_qa:
    qa_top1, qa_top2 = st.columns([1.45, 1.0])

    with qa_top1:
        st.markdown("### ✅ Independent 2nd-Eye QA Sign-Off & Batch Assignment" if UI_EN else "### ✅ Bağımsız 2. Göz Kalite Kontrolü (QA) ve Haftalık Parti Atama")
        st.caption(
            "Approve verified records and assign Weekly Batch IDs (`W1-B01`–`W5-B05`). Decisions automatically populate the 5-sheet `D1-T2` Excel workbook."
            if UI_EN
            else "İkinci göz incelemesini tamamlayıp haftalık parti kodunu (`W1-B01`–`W5-B05`) atayın. İşaretlenen kararlar tek tıkla indirilen 5 sekmeli `D1-T2` Excel dosyasına otomatik aktarılır."
        )
        if not proc_kobo.empty:
            qa_rows = []
            for _, r in proc_kobo.iterrows():
                aid = safe_str(r, "_app_id", "-", lang="EN")
                saved_q = st.session_state.qa_state.get(aid, {})
                qa_rows.append({
                    "Application ID": aid,
                    "Firma": safe_str(r, "_comp", "-", lang="TR"),
                    "Ekip": safe_str(r, "_team", "-", lang="TR"),
                    "Puan": float(r.get("_overall_score", 0) or 0),
                    "Sistem Önerisi": str(r.get("_rec_label_en", "-")),
                    "Kanıt Kilidi": str(r.get("_missing_evidence", "Tam / Complete")),
                    "QA Durumu": saved_q.get("status", "Pending"),
                    "İncelemeci": saved_q.get("reviewer", st.session_state.get("current_user", "QA-Lead")),
                    "Haftalık Parti": saved_q.get("batch", "W1-B01"),
                    "QA Notu": saved_q.get("note", ""),
                })
            qa_df_ed = st.data_editor(
                pd.DataFrame(qa_rows),
                use_container_width=True,
                hide_index=True,
                disabled=["Application ID", "Firma", "Ekip", "Puan", "Sistem Önerisi", "Kanıt Kilidi"],
                column_config={
                    "QA Durumu": st.column_config.SelectboxColumn("QA Durumu", options=["Pending", "Approved", "Revision Requested"], required=True),
                    "Haftalık Parti": st.column_config.SelectboxColumn("Haftalık Parti", options=["W1-B01", "W2-B02", "W3-B03", "W4-B04", "W5-B05"], required=True),
                },
                key="qa_signoff_editor",
            )
            if st.button("💾 QA Kararlarını Kaydet" if not UI_EN else "💾 Save 2nd-Eye QA Decisions", use_container_width=True):
                for _, qr in qa_df_ed.iterrows():
                    st.session_state.qa_state[str(qr["Application ID"])] = {
                        "status": str(qr["QA Durumu"]),
                        "reviewer": str(qr["İncelemeci"]),
                        "batch": str(qr["Haftalık Parti"]),
                        "note": str(qr["QA Notu"]),
                    }
                st.success("2. Göz QA kararları kaydedildi ve D1-T2 ihracına bağlandı!" if not UI_EN else "2nd-Eye QA decisions saved and synced to D1-T2 export!")

    with qa_top2:
        st.markdown("### 🚨 24-Hour Critical SLA Escalation Monitor" if UI_EN else "### 🚨 24 Saatlik Kritik Eskalasyon (SLA) Sayacı")
        if proc_kobo.empty:
            st.info("No records." if UI_EN else "Kayıt yok.")
        else:
            crit_df = proc_kobo[proc_kobo["_critical_flag_count"] > 0].copy()
            if crit_df.empty:
                st.markdown('<div class="sla-card sla-card-ok"><b>✅ Temiz / Clear:</b> Kritik risk veya acil koruma bayrağı tetiklenen firma bulunmamaktadır.</div>', unsafe_allow_html=True)
            else:
                now_dt = datetime.datetime.now()
                for _, cr in crit_df.iterrows():
                    elapsed_h = max(0.0, (now_dt - cr["_dt"].to_pydatetime()).total_seconds() / 3600.0) if pd.notna(cr.get("_dt")) else 0.0
                    rem_h = 24.0 - elapsed_h
                    cls_card = "sla-card" if rem_h <= 4.0 else "sla-card sla-card-warn"
                    sla_txt = f"OVERDUE ({abs(rem_h):.1f}h past 24h)" if rem_h < 0 else f"{rem_h:.1f} saat kaldı (24s SLA)"
                    st.markdown(
                        f'<div class="{cls_card}">'
                        f'<b>🚨 {safe_str(cr,"_app_id")} — {safe_str(cr,"_comp")}</b> ({safe_str(cr,"_prov")} / {safe_str(cr,"_team")})<br/>'
                        f'<span style="font-size:12px;">Kritik Risk: <b>{int(cr["_critical_flag_count"])}</b> | Puan: <b>{cr["_overall_score"]}/100</b> | SLA: <b>{sla_txt}</b></span><br/>'
                        f'<span style="font-size:11.5px;color:#475569;">{safe_str(cr,"safeguarding_fraud_note",safe_str(cr,"readiness_action_note","-"))}</span>'
                        f'</div>',
                        unsafe_allow_html=True,
                    )
                    with st.expander(f"📧 24 Saatlik İngilizce IOM Bildirim Maili ({safe_str(cr,'_app_id')})"):
                        st.code(build_24h_escalation_email(cr), language="text")

    st.divider()
    st.markdown("### 🔒 KVKK, Zorunlu Kanıt Kilidi ve Mükerrer Denetimi" if not UI_EN else "### 🔒 KVKK Consent, Mandatory Evidence Lock & Duplicate Audit")
    if not proc_kobo.empty:
        ev_issues = proc_kobo[(~proc_kobo["_evidence_ok"]) | (proc_kobo["_is_duplicate"])].copy()
        if ev_issues.empty:
            st.success("Tüm tamamlanan ziyaretlerde GPS, dış cephe fotoğrafı, KVKK onayı ve imzalı tutanak eksiksiz; 0 mükerrer kayıt." if not UI_EN else "All completed visits have mandatory GPS, façade photo, KVKK consent, and signed record; 0 duplicates.")
        else:
            st.warning(f"{len(ev_issues)} kayıtta eksik kanıt veya mükerrer başvuru tespit edildi!")
            st.dataframe(
                ev_issues[["_app_id", "_comp", "_team", "_prov", "_stat", "_missing_evidence", "_is_duplicate"]].rename(columns={
                    "_app_id": "Firma ID", "_comp": "Firma", "_team": "Ekip", "_prov": "İl",
                    "_stat": "Durum", "_missing_evidence": "Eksik Kanıt", "_is_duplicate": "Mükerrer",
                }),
                use_container_width=True,
                hide_index=True,
            )

# ==============================================================================
# TAB 3: LIVE TEAM & FADING MAP
# ==============================================================================
with tab_map:
    st.caption(f"Aktif Veri: **{st.session_state.kobo_label}** | Toplam Gönderim: **{len(proc_kobo)}**")
    if proc_kobo.empty:
        st.info("Görüntülenecek Kobo verisi yok.")
    else:
        avail_teams = sorted(proc_kobo["_team"].dropna().unique().tolist())
        chosen_teams = st.multiselect("Haritada Gösterilecek Ekipler", options=avail_teams, default=avail_teams, key="map_t_sel")
        f_kobo = proc_kobo[proc_kobo["_team"].isin(chosen_teams)].copy()

        l_cols = st.columns(max(len(chosen_teams), 1))
        for i, tc in enumerate(chosen_teams):
            hc = get_team_hex(tc)
            cnt_t = int((f_kobo["_team"] == tc).sum())
            l_cols[i].markdown(
                f"<span style='display:inline-block;width:12px;height:12px;border-radius:50%;background:{hc};margin-right:6px;'></span><b>{tc}</b> ({cnt_t})",
                unsafe_allow_html=True,
            )

        st.markdown("### 🕵️ Ekip Nerede, Ne Yapıyor?" if not UI_EN else "### 🕵️ Live Team Activity & Latest GPS Check-In")
        act_rows = []
        for tc in chosen_teams:
            sub_t = f_kobo[f_kobo["_team"] == tc].sort_values("_dt", ascending=False)
            if sub_t.empty:
                continue
            top_r = sub_t.iloc[0]
            where_s = f"{top_r['_prov']} / {top_r['_dist']}" if top_r["_dist"] else top_r["_prov"]
            what_s = f"{top_r['_comp']} (Puan: {top_r['_overall_score']} | {top_r['_rec_label_en']})"
            act_rows.append({
                "Ekip": tc, "Renk": get_team_hex(tc), "Gönderim": len(sub_t),
                "Bulunduğu Son Konum": where_s, "Son Yaptığı İşlem": what_s,
                "Son Kayıt": top_r["_time_str"], "Geçen Saat": top_r["_age_h"],
            })
        if act_rows:
            st.dataframe(pd.DataFrame(act_rows), use_container_width=True, hide_index=True)

        st.markdown("### 🗺️ Lokasyon Haritası (Son Eklenen Noktalar Parlak, Eskiler Sönük)" if not UI_EN else "### 🗺️ GPS Verification Map (Bright = Latest, Faded = Earlier)")
        m_df = f_kobo.dropna(subset=["_lat", "_lon"]).copy()
        if m_df.empty:
            st.warning("Geçerli GPS koordinatı bulunamadı.")
        else:
            layers = []
            if show_path_lines:
                p_data = []
                for tc, grp in m_df.groupby("_team"):
                    g_s = grp.sort_values("_dt", ascending=True)
                    coords = [[float(r["_lon"]), float(r["_lat"])] for _, r in g_s.iterrows()]
                    if len(coords) >= 2:
                        bc = get_team_rgba(tc)
                        p_data.append({"team": tc, "path": coords, "color": [bc[0], bc[1], bc[2], 140]})
                if p_data:
                    layers.append(pdk.Layer("PathLayer", data=p_data, get_path="path", get_color="color", width_scale=18, width_min_pixels=2))

            layers.append(pdk.Layer(
                "ScatterplotLayer", data=m_df, get_position=["_lon", "_lat"],
                get_fill_color="_rgba", get_radius="_rad", radius_min_pixels=5, radius_max_pixels=26, pickable=True, auto_highlight=True,
            ))

            if show_latest_halo:
                hi_df = m_df.sort_values("_dt", ascending=False).head(max(len(chosen_teams), 5)).copy()
                hi_df["_halo_c"] = hi_df["_team"].apply(lambda t: [get_team_rgba(t)[0], get_team_rgba(t)[1], get_team_rgba(t)[2], 95])
                hi_df["_halo_r"] = hi_df["_rad"] * 2.2
                layers.append(pdk.Layer("ScatterplotLayer", data=hi_df, get_position=["_lon", "_lat"], get_fill_color="_halo_c", get_radius="_halo_r", radius_min_pixels=12, radius_max_pixels=44))

            vs = pdk.ViewState(latitude=float(m_df["_lat"].mean()), longitude=float(m_df["_lon"].mean()), zoom=5.6)
            tt = {"html": "<b>Team:</b> {_team}<br/><b>Firm:</b> {_comp}<br/><b>Province:</b> {_prov} / {_dist}<br/><b>Score:</b> {_overall_score}/100 ({_rec_label_en})<br/><b>Time:</b> {_time_str}", "style": {"backgroundColor": "#0F172A", "color": "white", "fontSize": "12px"}}
            st.pydeck_chart(pdk.Deck(layers=layers, initial_view_state=vs, tooltip=tt), use_container_width=True)

# ==============================================================================
# TAB 4: ON-DEMAND ZERO-FREEZE FIRM PDF REPORTS (TR / EN, KOBO V6 ENHANCED)
# ==============================================================================
with tab_firm_pdf:
    st.markdown("### 📄 Firma Bazlı Tek Sayfalık Değerlendirme Fişi (PDF – TR / EN)" if not UI_EN else "### 📄 One-Page Firm Assessment Sheets (PDF – TR / EN)")
    st.caption(
        "Kobo v6 verilerini (sicil no, firma türü, şube, 6 aylık plan, çalışma koşulları ve Mazen I01–I07 özeti dahil) 1 sayfalık kurumsal fişe dönüştürür. 800+ firmada donmayı önlemek için toplu PDF/ZIP yalnızca butona bastığınızda üretilir."
        if not UI_EN
        else "Generates 1-page institutional firm sheets including Kobo v6 metadata and Mazen I01–I07 summary. On-demand rendering prevents slowdowns at 800–1,000 firms."
    )

    lang_choice = st.radio(
        "🌐 PDF Rapor Dili Seçimi (Output Language)",
        options=["Türkçe (TR)", "English (EN)"],
        index=1 if UI_EN else 0,
        horizontal=True,
        key="pdf_lang_selector",
    )
    pdf_lang = "EN" if "EN" in lang_choice else "TR"

    with st.expander("🖼️ Saha Fotoğraflarını Klasörden Yükle (Dosya adlarıyla otomatik eşleşir)"):
        up_imgs = st.file_uploader(
            "Fotoğrafları toplu seçin (.jpg, .jpeg, .png)",
            type=["jpg", "jpeg", "png"],
            accept_multiple_files=True,
        )
        if up_imgs:
            for uf in up_imgs:
                st.session_state.uploaded_media_bytes[os.path.basename(uf.name)] = uf.getvalue()
            st.success(f"{len(st.session_state.uploaded_media_bytes)} görsel hafızaya alındı ve raporlarla eşleştirildi.")

    if proc_kobo.empty:
        st.warning("PDF raporu oluşturmak için önce Kobo verisi yükleyin veya çekin.")
    else:
        sc_cols = [c for c in [
            "_app_id", "_comp", "_team", "_prov", "_dist",
            "_score_physical_emp", "_score_investment_readiness", "_score_financial_ohs",
            "_overall_score", "_critical_flag_count", "_mazen_yes_cnt", "_rec_label_en",
        ] if c in proc_kobo.columns]
        score_table = proc_kobo[sc_cols].rename(columns={
            "_app_id": "Firma ID", "_comp": "Firma Adı", "_team": "Ekip", "_prov": "İl", "_dist": "İlçe",
            "_score_physical_emp": "Fiziksel (%30)", "_score_investment_readiness": "Yatırım (%40)",
            "_score_financial_ohs": "Mali/İSG (%30)", "_overall_score": "Genel Puan",
            "_critical_flag_count": "Kritik Risk", "_mazen_yes_cnt": "Mazen (/7)", "_rec_label_en": "Sistem Kararı",
        })
        st.dataframe(score_table, use_container_width=True, hide_index=True)

        st.divider()
        col_pdf1, col_pdf2 = st.columns(2)

        with col_pdf1:
            st.markdown("#### 1️⃣ Tek Firma İçin PDF Raporu")
            firm_options = [
                f"{r.get('_app_id', '-')} – {r.get('_comp', 'Firma')} ({r.get('_prov', '-')} | Puan: {r.get('_overall_score', 0)} | {r.get('_rec_label_en', '-')})"
                for _, r in proc_kobo.iterrows()
            ]
            selected_idx = st.selectbox("Firma seçin", range(len(firm_options)), format_func=lambda i: firm_options[i])
            sel_row_df = proc_kobo.iloc[[selected_idx]]
            sel_aid = safe_str(sel_row_df.iloc[0], "_app_id", "Firma").replace("/", "_")
            single_key = f"single_{sel_aid}_{pdf_lang}_{len(st.session_state.uploaded_media_bytes)}"
            if st.button("⚡ Seçili Firma PDF'ini Hazırla", use_container_width=True, key="btn_gen_single_pdf"):
                with st.spinner("PDF hazırlanıyor..."):
                    st.session_state.pdf_cache_store[single_key] = build_companies_pdf(sel_row_df, st.session_state.uploaded_media_bytes, k_tok_val, lang=pdf_lang)
            if single_key in st.session_state.pdf_cache_store:
                fn_single = f"{sel_aid}_Assessment_Report_EN.pdf" if pdf_lang == "EN" else f"{sel_aid}_Degerlendirme_Raporu_TR.pdf"
                st.download_button(
                    label="📥 Tek Sayfa PDF İndir (Hazır)" if pdf_lang == "TR" else "📥 Download Single-Page PDF (Ready)",
                    data=st.session_state.pdf_cache_store[single_key],
                    file_name=fn_single,
                    mime="application/pdf",
                    use_container_width=True,
                )

        with col_pdf2:
            st.markdown("#### 2️⃣ Toplu Çıktı (Her Firma = 1 Sayfa • 800+ Firma Optimize)")
            filter_opt = st.selectbox(
                "Toplu çıktı kapsamı",
                ["Tüm Firmalar", "Sadece Hazır Firmalar (Ready)", "Uygun ve Şartlı Firmalar", "Kritik Risk İçeren Firmalar"],
            )
            if filter_opt == "Sadece Hazır Firmalar (Ready)":
                batch_df = proc_kobo[proc_kobo["_rec_label_en"] == "Ready"]
            elif filter_opt == "Uygun ve Şartlı Firmalar":
                batch_df = proc_kobo[proc_kobo["_rec_label_en"].isin(["Ready", "Eligible", "Conditionally Eligible"])]
            elif filter_opt == "Kritik Risk İçeren Firmalar":
                batch_df = proc_kobo[proc_kobo["_critical_flag_count"] > 0]
            else:
                batch_df = proc_kobo

            if batch_df.empty:
                st.info("Seçilen filtreye uygun firma bulunamadı.")
            else:
                batch_key = f"batch_{filter_opt}_{pdf_lang}_{len(batch_df)}_{len(st.session_state.uploaded_media_bytes)}"
                g_c1, g_c2 = st.columns(2)
                if g_c1.button(f"⚡ Tek PDF Hazırla ({len(batch_df)} Sayfa)", use_container_width=True, key="btn_gen_merged"):
                    with st.spinner(f"{len(batch_df)} sayfalık kitapçık üretiliyor..."):
                        st.session_state.pdf_cache_store[batch_key + "_pdf"] = build_companies_pdf(batch_df, st.session_state.uploaded_media_bytes, k_tok_val, lang=pdf_lang)
                if g_c2.button(f"⚡ Ayrı PDF ZIP Hazırla ({len(batch_df)} Adet)", use_container_width=True, key="btn_gen_zip"):
                    with st.spinner(f"{len(batch_df)} adet ayrı PDF paketleniyor..."):
                        st.session_state.pdf_cache_store[batch_key + "_zip"] = build_companies_zip(batch_df, st.session_state.uploaded_media_bytes, k_tok_val, lang=pdf_lang)

                dl_c1, dl_c2 = st.columns(2)
                if (batch_key + "_pdf") in st.session_state.pdf_cache_store:
                    fn_merged = f"ALPS_IOM_Firm_Assessment_Booklet_{len(batch_df)}Firms_{pdf_lang}.pdf"
                    dl_c1.download_button(
                        label=f"📚 Kitapçığı İndir ({len(batch_df)} Sayfa)",
                        data=st.session_state.pdf_cache_store[batch_key + "_pdf"],
                        file_name=fn_merged,
                        mime="application/pdf",
                        use_container_width=True,
                    )
                if (batch_key + "_zip") in st.session_state.pdf_cache_store:
                    fn_zip = f"ALPS_IOM_Individual_Firm_PDFs_{len(batch_df)}_{pdf_lang}.zip"
                    dl_c2.download_button(
                        label=f"🗜️ ZIP Arşivini İndir ({len(batch_df)} Adet)",
                        data=st.session_state.pdf_cache_store[batch_key + "_zip"],
                        file_name=fn_zip,
                        mime="application/zip",
                        use_container_width=True,
                    )

# ==============================================================================
# TAB 5: WEEKLY ACTIVITY REPORT (.DOCX) + NATIVE 5-SHEET IOM D1-T2 EXCEL
# ==============================================================================
with tab_weekly:
    st.markdown("### 📦 1. Tek Tıkla IOM Standart 5 Sekmeli D1-T2 Takip Kitabı (Canlı Formüllü Excel)" if not UI_EN else "### 📦 1. One-Click Native IOM D1-T2 Monitoring Workbook (Live Formulas)")
    st.caption(
        "IOM'a teslim edilen resmi D1-T2 formatındaki tüm sekmeleri (`Dashboard_Summary`, `Master_Firm_Tracker`, `Daily_Progress_Update`, `Weekly_Batch_Register`, `Critical_Issues_24h_Log`) ve Kobo v6 + Mazen I01–I07 sekmesini canlı veriden otomatik oluşturur."
        if not UI_EN
        else "Automatically compiles IOM's official 5-sheet formula-driven D1-T2 workbook plus Kobo v6 & Mazen I01–I07 governance data from live Kobo submissions and 2nd-Eye QA sign-offs."
    )
    d1t2_bytes = build_iom_d1_t2_excel(proc_kobo, st.session_state.city_df, det_df, st.session_state.qa_state, start_date)
    st.download_button(
        label="📊 Resmi IOM D1-T2 Excel Kitabını İndir (6 Sekmeli – Canlı Formüllü .xlsx)" if not UI_EN else "📊 Download Official IOM D1-T2 Excel Workbook (Live Formulas .xlsx)",
        data=d1t2_bytes,
        file_name=f"ALPS_IOM_D1-T2_Live_Monitoring_Tracker_{datetime.datetime.now().strftime('%Y%m%d_%H%M')}.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        use_container_width=True,
    )

    st.divider()
    st.markdown("### 📋 2. Haftalık Saha Faaliyet ve Kalite Kontrol Raporu (.docx — TR / EN)" if not UI_EN else "### 📋 2. Weekly Field Activity & QA Report (.docx — TR / EN)")
    wc1, wc2, wc3, wc4 = st.columns([1, 1, 1, 1.3])
    wk_num = wc1.number_input("Raporlama Haftası", min_value=1, max_value=20, value=1, step=1)
    wk_start = wc2.date_input("Hafta Başlangıcı", value=start_date, key="wk_s_dt")
    wk_end = wc3.date_input("Hafta Bitişi", value=start_date + datetime.timedelta(days=4), key="wk_e_dt")
    wk_lang_opt = wc4.radio("Rapor Dili", ["Türkçe (TR)", "English (EN)"], index=1 if UI_EN else 0, horizontal=True, key="wk_lang_sel")
    wk_lang = "EN" if "EN" in wk_lang_opt else "TR"

    obs_input = st.text_area(
        "5.1. Öne Çıkan Saha Bulguları, Randevu/Belge Darboğazları ve Alınan Önlemler",
        placeholder="Örn: Gaziantep, Adıyaman ve Kayseri ekiplerinde randevu teyitleri tamamlandı; 1 işletmede SGK eksikliği takip listesine alındı...",
        height=95,
    )
    nxt_input = st.text_area(
        "5.2. Gelecek Hafta Planlanan Saha Ziyaretleri, Şehir Geçişleri ve QA Hedefleri",
        placeholder="Örn: E1 ekibi Adıyaman ziyaretlerine geçiş yapacak; tamamlanan dosyaların bağımsız 2. göz kalite kontrolü tamamlanarak IOM'a sunulacaktır...",
        height=95,
    )

    wk_docx_bytes = build_weekly_report_docx(
        lang=wk_lang,
        week_no=int(wk_num),
        period_start=wk_start,
        period_end=wk_end,
        proc_kobo=proc_kobo,
        tm_df=tm_df,
        det_df=det_df,
        challenges_txt=obs_input,
        next_week_txt=nxt_input,
    )
    wk_fn = f"ALPS_IOM_Weekly_Activity_Report_Week{int(wk_num)}_EN.docx" if wk_lang == "EN" else f"ALPS_IOM_Haftalik_Faaliyet_Raporu_Hafta{int(wk_num)}_TR.docx"
    wk_btn_lbl = f"📥 Download Weekly Activity Report (.docx - Week {int(wk_num)} EN)" if wk_lang == "EN" else f"📥 Haftalık Faaliyet Raporunu İndir (.docx - Hafta {int(wk_num)} TR)"
    st.download_button(
        label=wk_btn_lbl,
        data=wk_docx_bytes,
        file_name=wk_fn,
        mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
        use_container_width=True,
    )

# ==============================================================================
# TAB 6: FLEXIBLE ROUTE & DYNAMIC 1-DAY CITY TRANSITION SIMULATOR
# ==============================================================================
with tab_route:
    tot_trans_days = int(tm_df["Şehir Geçişi (Gün)"].sum()) if (not tm_df.empty and "Şehir Geçişi (Gün)" in tm_df.columns) else 0
    max_team_days = int(tm_df["Tahmini Süre (İş Günü)"].max()) if (not tm_df.empty and "Tahmini Süre (İş Günü)" in tm_df.columns) else 0
    k1, k2, k3, k4, k5, k6 = st.columns(6)
    k1.metric("Planlanan Ziyaret", int(det_df["Ziyaret"].sum()) if not det_df.empty else 0)
    k2.metric("Gerçekleşen Kobo", len(proc_kobo))
    k3.metric("Şehir Geçişi (Toplam)", f"{tot_trans_days} gün", f"{int(trans_days_per_hop)} gün/geçiş")
    k4.metric("Kritik Yol (Maks. Ekip)", f"{max_team_days} iş günü")
    k5.metric("Son Saha Ziyareti", end_vis_d.strftime("%d.%m.%Y") if end_vis_d else "-")
    k6.metric("Tahmini Nihai Teslim", fin_del_d.strftime("%d.%m.%Y") if fin_del_d else "-")

    if not tm_df.empty:
        comp_tm = tm_df.copy()
        done_map = match_kobo_counts_to_teams(tm_df, proc_kobo)
        visited_provs_by_kobo = (
            proc_kobo.groupby("_team")["_prov"].apply(lambda s: {str(x).strip().lower() for x in s}).to_dict()
            if not proc_kobo.empty else {}
        )
        rem_trans_list, rem_days_list = [], []
        for _, r in comp_tm.iterrows():
            ek = str(r["Ekip"]).strip()
            kc = str(r.get("Kobo_Kodu", ek.split("-")[0])).strip().upper()
            done_c = int(done_map.get(ek, 0))
            rem_f = max(0, int(r["Toplam Firma"]) - done_c)
            route_cities = [p.split("(")[0].strip().lower() for p in str(r.get("Rota Özeti", "")).split("→") if p.strip() and p.strip() != "-"]
            v_set = visited_provs_by_kobo.get(kc, set())
            unvisited_cities = [c_nm for c_nm in route_cities if c_nm not in v_set]
            if rem_f == 0:
                rem_t = 0
                rem_d = 0
            else:
                if done_c == 0:
                    rem_t = int(r["Şehir Geçişi (Gün)"])
                else:
                    rem_t = len(unvisited_cities) * int(trans_days_per_hop)
                rem_d = int(np.ceil(rem_f / max(daily_cap, 1))) + rem_t
            rem_trans_list.append(rem_t)
            rem_days_list.append(rem_d)

        comp_tm["Gerçekleşen"] = comp_tm["Ekip"].map(lambda x: int(done_map.get(str(x).strip(), 0)))
        comp_tm["Kalan Firma"] = (comp_tm["Toplam Firma"] - comp_tm["Gerçekleşen"]).clip(lower=0)
        comp_tm["İlerleme_%"] = ((comp_tm["Gerçekleşen"] / comp_tm["Toplam Firma"].replace(0, 1)) * 100).round(1)
        comp_tm["Kalan Geçiş (Gün)"] = rem_trans_list
        comp_tm["Kalan Tahmini Süre (Gün)"] = rem_days_list

        st.markdown("### 👷 Ekip Bazlı Plan – Gerçekleşen ve Dinamik Tahmini Süre Özeti (Şehir Geçişleri Dahil)")
        st.caption(
            f"Hesaplama Kuralı: Her il değişimi için **{int(trans_days_per_hop)} tam iş günü** geçiş süresi eklenir. "
            f"Ekipler yeni illere geçtikçe tamamlanan geçiş günleri **Kalan Geçiş (Gün)** sütunundan otomatik düşülür."
        )
        st.dataframe(comp_tm, use_container_width=True, hide_index=True)

    st.markdown("### 📅 Günlük Ekip Rota Matrisi")
    st.dataframe(mat_df, use_container_width=True, hide_index=True)

    rep_buf = io.BytesIO()
    with pd.ExcelWriter(rep_buf, engine="openpyxl") as writer:
        tm_df.to_excel(writer, sheet_name="Ekip_Ozeti", index=False)
        mat_df.to_excel(writer, sheet_name="Gunluk_Matris", index=False)
        det_df.to_excel(writer, sheet_name="Gunluk_Detay", index=False)
        st.session_state.city_df.to_excel(writer, sheet_name="Il_Kapsami", index=False)
        if not proc_kobo.empty:
            proc_kobo.drop(columns=["_rgba", "_raw_attachments"], errors="ignore").to_excel(writer, sheet_name="Kobo_Puanli_Veri", index=False)
    st.download_button(
        label="📥 Rota Simülasyonu & Ham Kobo Excel İndir (.xlsx)",
        data=rep_buf.getvalue(),
        file_name=f"ALPS_IOM_Rota_ve_Kobo_Raporu_{datetime.datetime.now().strftime('%Y%m%d_%H%M')}.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )

# ==============================================================================
# TAB 7: PROVINCE & DISTRICT EDITOR
# ==============================================================================
with tab_city:
    st.markdown("### 1. İl Listesi ve Firma Sayıları")
    st.session_state.city_df = st.data_editor(
        st.session_state.city_df, num_rows="dynamic", use_container_width=True, hide_index=True,
        column_config={
            "İl": st.column_config.TextColumn("İl", required=True),
            "Firma_Sayisi": st.column_config.NumberColumn("Firma Sayısı", min_value=0, max_value=5000, step=1),
            "Aktif": st.column_config.CheckboxColumn("Aktif"),
        },
        key="ed_city_v4",
    )

    c_a, c_b, c_c = st.columns(3)
    np_name = c_a.text_input("Yeni İl Ekle", placeholder="Örn: Şırnak")
    np_cnt = c_b.number_input("Firma Sayısı", min_value=0, max_value=2000, value=10, step=1)
    if c_c.button("➕ İli Ekle") and np_name.strip():
        pn = np_name.strip()
        if pn not in st.session_state.city_df["İl"].values:
            st.session_state.city_df = pd.concat([st.session_state.city_df, pd.DataFrame([{"İl": pn, "Firma_Sayisi": int(np_cnt), "Aktif": True}])], ignore_index=True)
        st.session_state.prov_districts.setdefault(pn, ["Merkez"])
        st.rerun()

    st.divider()
    st.markdown("### 2. İlçe Bazlı Kapsam Editörü")
    f_p = st.selectbox("İl Seçin", options=["Tümü"] + all_cities_list, key="sel_p_dist_v4")
    d_sub = st.session_state.district_df if f_p == "Tümü" else st.session_state.district_df[st.session_state.district_df["İl"] == f_p]
    ed_d = st.data_editor(
        d_sub, num_rows="dynamic", use_container_width=True, hide_index=True,
        column_config={
            "İl": st.column_config.TextColumn("İl", required=True),
            "İlçe": st.column_config.TextColumn("İlçe", required=True),
            "Firma_Sayisi": st.column_config.NumberColumn("Firma Sayısı", min_value=0, max_value=2000, step=1),
            "Sira": st.column_config.NumberColumn("Sıra", min_value=1, max_value=100, step=1),
        },
        key="ed_dist_v4",
    )
    if f_p == "Tümü":
        st.session_state.district_df = ed_d
    else:
        st.session_state.district_df = pd.concat([st.session_state.district_df[st.session_state.district_df["İl"] != f_p], ed_d], ignore_index=True)

# ==============================================================================
# TAB 8: TEAM ROSTER & ROUTING MANAGEMENT
# ==============================================================================
with tab_teams:
    tm_hdr1, tm_hdr2 = st.columns([3.5, 1.5])
    with tm_hdr1:
        st.markdown("### 👷 Saha Ekipleri (Takım Listesi & Rota Yönetimi)")
        st.caption("Takım Listesi.xlsx yapısına göre güncellenmiştir. `E3-A` (Fuat Ünalmış) ve `E3-B` (Hasan Uluöz) paralel çalışırken Kobo'da aynı `E3` koduyla il bazlı otomatik eşleşir.")
    with tm_hdr2:
        st.write("")
        if st.button("🔄 Güncel Takım Listesine Sıfırla", use_container_width=True):
            st.session_state.teams_df = pd.DataFrame(DEFAULT_TEAMS_LIST)
            st.rerun()

    st.session_state.teams_df = st.data_editor(
        st.session_state.teams_df, num_rows="dynamic", use_container_width=True, hide_index=True,
        column_config={
            "Ekip": st.column_config.TextColumn("Ekip / Alt Ekip", required=True),
            "Kobo_Kodu": st.column_config.TextColumn("Kobo Kodu", required=True),
            "Sorumlu": st.column_config.TextColumn("Saha Personeli", required=True),
            "Iletisim": st.column_config.TextColumn("İletişim Numarası"),
            "Rota_Iller": st.column_config.TextColumn("Rota İlleri (Sırayla, Virgülle)"),
            "Destek_Firma": st.column_config.NumberColumn("Destek Firma", min_value=0, max_value=500, step=1),
            "Aktif": st.column_config.CheckboxColumn("Aktif"),
        },
        key="ed_teams_v4",
    )
