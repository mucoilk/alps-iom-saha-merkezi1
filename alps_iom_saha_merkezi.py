import datetime
import hmac
import io
import json
import os
import zipfile
import numpy as np
import pandas as pd
import pydeck as pdk
import requests
import streamlit as st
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
                Saha doğrulama verilerine, harita takibine ve firma PDF raporlarına erişmek için giriş yapın.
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

        st.caption(
            "Varsayılan giriş: `mucahit` / `ALPS2026!` veya `yonetici` / `IOM2026!` "
            "(Streamlit Cloud Secrets üzerinden değiştirebilirsiniz)."
        )
    return False


if not check_login():
    st.stop()

hdr_c1, hdr_c2 = st.columns([5, 1])
with hdr_c1:
    st.title("🛰️ ALPS – IOM EDF Yönetici Kontrol, Canlı Saha, Rota ve Firma Raporlama Merkezi")
    st.caption(
        "Canlı ekip takibi, sönen renkli harita, plan-gerçekleşen sapma/gecikme alarmları, Kobo puan cetveli analizi ve her firma için fotoğraflı tek sayfalık PDF değerlendirme raporu."
    )
with hdr_c2:
    st.write("")
    st.caption(f"👤 Kullanıcı: **{st.session_state.get('current_user', '-')}**")
    if st.button("🚪 Çıkış Yap", use_container_width=True):
        st.session_state["authenticated"] = False
        st.session_state.pop("current_user", None)
        st.rerun()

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
    "Adana": 84, "Adıyaman": 67, "Ankara": 17, "Bursa": 50, "Gaziantep": 82,
    "Hatay": 28, "İstanbul": 124, "İzmir": 17, "Kahramanmaraş": 45, "Kayseri": 165,
    "Kilis": 7, "Konya": 48, "Malatya": 15, "Mersin": 46, "Şanlıurfa": 15,
}

DEFAULT_TEAMS_LIST = [
    {"Ekip": "E1", "Sorumlu": "Mücahit İlkdoğan ve Gizem İlkdoğan", "Rota_Iller": "Adıyaman, Gaziantep, Kilis, Şanlıurfa", "Destek_Firma": 0, "Aktif": True},
    {"Ekip": "E2", "Sorumlu": "İbrahim Çakmak", "Rota_Iller": "İstanbul", "Destek_Firma": 0, "Aktif": True},
    {"Ekip": "E3", "Sorumlu": "Fuat Ünalmış", "Rota_Iller": "Adana, Mersin", "Destek_Firma": 0, "Aktif": True},
    {"Ekip": "E4", "Sorumlu": "Salih Levent Aksoydan", "Rota_Iller": "İzmir, Bursa", "Destek_Firma": 0, "Aktif": True},
    {"Ekip": "E5", "Sorumlu": "Yasin Bayraktar", "Rota_Iller": "Malatya, Kahramanmaraş, Hatay", "Destek_Firma": 18, "Aktif": True},
    {"Ekip": "E6", "Sorumlu": "Selahattin Demircan", "Rota_Iller": "Kayseri", "Destek_Firma": 0, "Aktif": True},
    {"Ekip": "E7", "Sorumlu": "İlkay Özenç", "Rota_Iller": "Ankara, Konya", "Destek_Firma": 21, "Aktif": True},
]

TEAM_COLORS_RGBA: dict[str, list[int]] = {
    "E1": [239, 68, 68, 255],
    "E2": [59, 130, 246, 255],
    "E3": [16, 185, 129, 255],
    "E4": [245, 158, 11, 255],
    "E5": [168, 85, 247, 255],
    "E6": [20, 184, 166, 255],
    "E7": [236, 72, 153, 255],
}

TEAM_COLORS_HEX: dict[str, str] = {
    "E1": "#EF4444", "E2": "#3B82F6", "E3": "#10B981", "E4": "#F59E0B",
    "E5": "#A855F7", "E6": "#14B8A6", "E7": "#EC4899",
}

FALLBACK_PALETTE = [[99, 102, 241, 255], [132, 204, 22, 255], [249, 115, 22, 255], [6, 182, 212, 255]]

READINESS_LABELS = {
    "ready_both": "Tam Hazır (Düzenli İstihdam + Makine Alımı)",
    "ready_with_minor_prep": "Büyük Ölçüde Hazır (Küçük Altyapı/İK Tamamlaması Gerekli)",
    "ready_machinery_only": "Yalnızca Makine Alımına Hazır",
    "ready_employment_only": "Yalnızca Düzenli İstihdama Hazır",
    "not_ready": "Hazır Değil",
}

GAP_LABELS = {
    "space_utility": "Fiziki alan / elektrik / havalandırma altyapısı eksik",
    "hr_ssi_payroll": "İK / SGK / bordro / sözleşme düzeni zayıf",
    "cofinancing_cashflow": "Eş finansman / nakit akışı / kurulum bütçesi yetersiz",
    "recruitment_pool": "Nitelikli aday havuzu / işe alım planı belirsiz",
    "equipment_mismatch": "Talep edilen makine mevcut üretim süreciyle uyumsuz",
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


def safe_str(row: pd.Series, col_name: str, default: str = "-") -> str:
    if not col_name or col_name not in row.index:
        return default
    val = row[col_name]
    if val is None or (isinstance(val, float) and np.isnan(val)):
        return default
    s = str(val).strip()
    if not s or s.lower() in {"nan", "none", "null"}:
        return default
    return VALUE_TR_MAP.get(s.lower(), s)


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
            "is_prime_candidate": "UYGUN_DEGIL_VEYA_BEKLEMEDE",
            "system_recommendation": "do_not_proceed",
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
        ov_s = round((sp_e * 0.35) + (si_r * 0.40) + (sf_o * 0.25), 1)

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

    prime = str(r.get("is_prime_candidate", "")).strip()
    if not prime or prime.lower() in ["nan", "none"]:
        if readiness_val == "ready_both" and c_flags == 0 and ov_s >= 75:
            prime = "EVET_ONCELIKLI"
        elif readiness_val in ["ready_both", "ready_with_minor_prep"] and c_flags == 0 and ov_s >= 60:
            prime = "KOSULLU_ADAY"
        else:
            prime = "UYGUN_DEGIL_VEYA_BEKLEMEDE"

    sys_rec = str(r.get("system_recommendation", "")).strip()
    if not sys_rec or sys_rec.lower() in ["nan", "none"]:
        if c_flags > 0 or ov_s < 55:
            sys_rec = "do_not_proceed"
        elif ov_s < 75 or readiness_val != "ready_both" or r.get("tax_ssi_legal_issue") == "yes":
            sys_rec = "conditional"
        else:
            sys_rec = "proceed"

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
        resp = requests.get(f"{clean_base}/api/v2/assets/{clean_uid}/data.csv", headers=headers, timeout=30)
        resp.raise_for_status()
        return normalize_kobo_columns(pd.read_csv(io.StringIO(resp.text)))
    resp = requests.get(f"{clean_base}/api/v2/assets/{clean_uid}/data.json", headers=headers, timeout=30)
    resp.raise_for_status()
    payload = resp.json()
    results = payload.get("results", payload if isinstance(payload, list) else [])
    df = pd.json_normalize(results)
    if isinstance(results, list) and len(results) == len(df):
        df["_raw_attachments"] = [item.get("_attachments", []) for item in results]
    return normalize_kobo_columns(df)


def generate_demo_kobo() -> pd.DataFrame:
    now = datetime.datetime.now()
    sample = [
        ("E1", "Mücahit İlkdoğan", "Adıyaman", "Merkez", "EDF-2026-0101", "Fırat Tekstil ve Konfeksiyon A.Ş.", "completed", "Ahmet Yılmaz", "Genel Müdür", "0532 111 22 33", "Ayşe Kaya", "İK Müdürü", "0532 444 55 66", "ik@firattekstil.example", "yes", "yes", "full", "yes", 42, 40, 42, "yes", "no", 12, 6, "yes", "yes", "strong", "valid", "yes", "good", "adequate", "yes", "yes", "ready_both", "", "", "increase", "strong", "adequate", "no", "yes", "yes", "no", "accessible", "yes", "no", "", "proceed", "Mevcut 42 SGK'lı çalışan, tam aktif üretim hattı, 380V altyapı hazır ve 12 yeni formal istihdam için yeterli sipariş hacmi doğrulandı.", 37.7648, 38.2786, -22),
        ("E1", "Gizem İlkdoğan", "Adıyaman", "Kahta", "EDF-2026-0102", "Kahta Gıda ve Paketleme San. Ltd.", "completed", "Mehmet Demir", "Şirket Ortağı", "0533 222 33 44", "Fatma Öz", "Muhasebe Sorumlusu", "0533 777 88 99", "muhasebe@kahtagida.example", "yes", "yes", "full", "yes", 18, 17, 18, "yes", "no", 6, 3, "yes", "partial", "adequate", "valid", "yes", "mixed", "partially_adequate", "yes", "yes", "ready_with_minor_prep", "space_utility", "Yeni paketleme hattı için ek havalandırma ve pano düzenlemesi 10 gün içinde tamamlanacak.", "stable", "reasonable", "adequate", "no", "yes", "yes", "no", "partial", "yes", "no", "", "conditional", "Üretim ve mali yapı güçlü; yeni makine alanı için havalandırma/elektrik panosu tamamlama şartıyla uygundur.", 37.7845, 38.6231, -8),
        ("E2", "İbrahim Çakmak", "İstanbul", "Başakşehir", "EDF-2026-0201", "İkitelli Hassas Metal ve Kalıp A.Ş.", "completed", "Kemal Arslan", "Yönetim Kurulu Bşk.", "0530 555 66 77", "Selin Yıldız", "Operasyon Müdürü", "0530 888 99 00", "selin@ikitellimetal.example", "yes", "yes", "full", "yes", 55, 53, 55, "yes", "no", 15, 7, "yes", "yes", "strong", "valid", "yes", "good", "adequate", "yes", "yes", "ready_both", "", "", "increase", "strong", "adequate", "no", "yes", "yes", "no", "accessible", "yes", "no", "", "proceed", "CNC parkuru modern, 15 yeni operatör için eğitim ve İSG altyapısı eksiksiz.", 41.0932, 28.8017, -15),
        ("E3", "Fuat Ünalmış", "Adana", "Seyhan", "EDF-2026-0301", "Çukurova Tarım ve Gıda İşleme Ltd.", "completed", "Hasan Öztürk", "Fabrika Müdürü", "0535 123 45 67", "Zeynep Ak", "İK Uzmanı", "0535 765 43 21", "ik@cukurovatarim.example", "yes", "yes", "full", "yes", 30, 29, 30, "yes", "no", 10, 5, "yes", "yes", "adequate", "valid", "yes", "good", "adequate", "yes", "yes", "ready_both", "", "", "increase", "strong", "adequate", "no", "yes", "yes", "no", "accessible", "yes", "no", "", "proceed", "Soğuk hava deposu ve paketleme bandı genişlemeye hazır; 10 yeni personel için SGK/bordro sistemi düzenli.", 36.9914, 35.3308, -10),
        ("E4", "Salih Levent Aksoydan", "İzmir", "Bornova", "EDF-2026-0401", "Ege Endüstriyel Otomasyon A.Ş.", "completed", "Burak Şahin", "Genel Müdür", "0532 987 65 43", "Elif Koç", "Mali İşler Müdürü", "0532 345 67 89", "elif@egeotomasyon.example", "yes", "yes", "full", "yes", 26, 26, 26, "yes", "no", 8, 4, "yes", "yes", "strong", "valid", "yes", "good", "adequate", "yes", "yes", "ready_both", "", "", "increase", "strong", "adequate", "no", "yes", "yes", "no", "accessible", "yes", "no", "", "proceed", "Tüm teknik, mali ve İSG kriterleri tam karşılanıyor.", 38.4622, 27.2177, -12),
        ("E5", "Yasin Bayraktar", "Malatya", "Battalgazi", "EDF-2026-0502", "Anadolu Teknik Yapı ve İnşaat Ltd.", "completed", "Ali Vural", "Firma Sahibi", "0536 444 11 22", "Murat Can", "Şantiye Şefi", "0536 333 22 11", "info@anadoluteknik.example", "yes", "partial", "partial", "yes", 14, 19, 12, "no", "yes", 8, 2, "yes", "no", "limited", "partial", "partial", "mixed", "inadequate", "partial", "no", "not_ready", "hr_ssi_payroll", "SGK dökümü (12) ile fiili çalışan (19) arasında fark tespit edildi; kayıt dışı işçi göstergesi mevcut ve yeni makine alanı yetersiz.", "decrease", "partial", "inadequate", "yes", "no", "partial", "yes", "not_accessible", "yes", "yes", "SGK-fiili çalışan uyumsuzluğu ve açık elektrik panosu İSG riski gözlemlendi.", "do_not_proceed", "Kayıt dışı istihdam göstergesi, SGK borcu ve ciddi İSG/fiziki alan yetersizliği nedeniyle uygun bulunmadı.", 38.3680, 38.3620, -1),
        ("E6", "Selahattin Demircan", "Kayseri", "Melikgazi", "EDF-2026-0601", "Erciyes Çelik Eşya ve Mobilya San.", "completed", "Osman Kılıç", "Genel Müdür", "0532 654 32 10", "Hülya Polat", "İdari İşler", "0532 012 34 56", "hulya@erciyescelik.example", "yes", "yes", "full", "yes", 48, 47, 48, "yes", "no", 14, 6, "yes", "yes", "strong", "valid", "yes", "good", "adequate", "yes", "yes", "ready_both", "", "", "increase", "strong", "adequate", "no", "yes", "yes", "no", "accessible", "yes", "no", "", "proceed", "Boya fırını ve sac işleme hattı tam kapasite çalışıyor; 14 yeni formal istihdam ve makine kurulumu için tüm koşullar hazır.", 38.7312, 35.4787, -6),
        ("E7", "İlkay Özenç", "Ankara", "Sincan", "EDF-2026-0701", "Başkent Makine ve Savunma Yan San.", "completed", "Serkan Aydın", "Yönetim Kurulu Üyesi", "0533 999 88 77", "Merve Tunç", "İK Yöneticisi", "0533 666 55 44", "merve@baskentmakine.example", "yes", "yes", "full", "yes", 34, 34, 34, "yes", "no", 9, 4, "yes", "yes", "strong", "valid", "yes", "good", "adequate", "yes", "yes", "ready_both", "", "", "increase", "strong", "adequate", "no", "yes", "yes", "no", "accessible", "yes", "no", "", "proceed", "AS9100 kalite süreçleri oturmuş, 9 yeni formal personel alımı ve CNC yatırımı doğrudan uyumlu.", 39.9696, 32.5819, -9),
    ]
    cols = [
        "team_code", "assessor_name", "province", "district", "application_id", "company_name", "visit_status",
        "interviewee_name", "interviewee_title", "contact_phone", "contact2_name", "contact2_title", "contact2_phone", "contact2_email",
        "physical_presence", "signage_address_match", "operational_status", "activity_observed",
        "workers_total", "workers_present", "ssi_workers", "ssi_observation_match", "informal_indicator",
        "committed_new_hires", "committed_sutp_women", "formal_employment_commitment", "hr_payroll_readiness", "workload_retention_capacity",
        "investment_plan_status", "investment_activity_fit", "existing_equipment_condition", "space_and_utilities_adequacy",
        "investment_employment_link", "cofinancing_readiness", "readiness_emp_machinery", "readiness_gap_type", "readiness_action_note",
        "sales_trend", "post_investment_demand", "financial_health", "tax_ssi_legal_issue", "ongoing_cost_capacity",
        "ohs_standards_ok", "acute_ohs_risk", "disability_accessibility", "inclusion_openness", "safeguarding_fraud_flag", "safeguarding_fraud_note",
        "final_recommendation", "final_recommendation_reason", "_lat_demo", "_lon_demo", "_mins_ago"
    ]
    rows = []
    for item in sample:
        d = dict(zip(cols, item))
        d["_submission_time"] = (now + datetime.timedelta(minutes=d.pop("_mins_ago"))).strftime("%Y-%m-%dT%H:%M:%S")
        la, lo = d.pop("_lat_demo"), d.pop("_lon_demo")
        d["firm_geopoint"] = f"{la} {lo} 850 4.2"
        d["photo_consent"] = "yes"
        d["facade_photo"] = "demo_facade.jpg"
        d["production_equipment_photo"] = "demo_production.jpg"
        d["investment_area_photo"] = "demo_investment.jpg"
        rows.append(d)
    return pd.DataFrame(rows)


def init_app_state():
    if "prov_districts" not in st.session_state or not isinstance(st.session_state.prov_districts, dict):
        st.session_state.prov_districts = {k: list(v) for k, v in DEFAULT_PROVINCE_DISTRICTS.items()}
    if not isinstance(st.session_state.get("city_df"), pd.DataFrame) or st.session_state.city_df.empty or "İl" not in st.session_state.city_df.columns:
        st.session_state.city_df = pd.DataFrame(
            [{"İl": k, "Firma_Sayisi": v, "Aktif": True} for k, v in DEFAULT_CITY_COUNTS.items()]
        )
    if not isinstance(st.session_state.get("teams_df"), pd.DataFrame) or st.session_state.teams_df.empty or "Ekip" not in st.session_state.teams_df.columns:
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
                st.session_state.kobo_label = "Örnek Demo Saha Verisi (8 Firma)"
    if "uploaded_media_bytes" not in st.session_state:
        st.session_state.uploaded_media_bytes = {}


init_app_state()


def build_team_queues(teams_df: pd.DataFrame, city_df: pd.DataFrame, district_df: pd.DataFrame, use_district: bool) -> dict[str, dict]:
    active_cities = city_df[city_df["Aktif"] == True].copy() if ("Aktif" in city_df.columns) else city_df.copy()
    city_totals = dict(zip(active_cities["İl"], active_cities["Firma_Sayisi"].fillna(0).astype(int)))
    active_teams = teams_df[teams_df["Aktif"] == True].copy() if ("Aktif" in teams_df.columns) else teams_df.copy()

    city_team_count: dict[str, int] = {}
    for _, trow in active_teams.iterrows():
        for c in [x.strip() for x in str(trow.get("Rota_Iller", "")).split(",") if x.strip()]:
            if c in city_totals:
                city_team_count[c] = city_team_count.get(c, 0) + 1

    queues: dict[str, dict] = {}
    for _, trow in active_teams.iterrows():
        tc = str(trow.get("Ekip", "")).strip()
        lead = str(trow.get("Sorumlu", "")).strip()
        sup_cnt = int(trow.get("Destek_Firma", 0) or 0)
        seq = []
        for c in [x.strip() for x in str(trow.get("Rota_Iller", "")).split(",") if x.strip()]:
            if c not in city_totals:
                continue
            share_div = max(city_team_count.get(c, 1), 1)
            if use_district and not district_df.empty and share_div == 1:
                sub_d = district_df[(district_df["İl"] == c) & (district_df["Firma_Sayisi"].fillna(0) > 0)].sort_values(["Sira", "İlçe"])
                if not sub_d.empty:
                    for _, dr in sub_d.iterrows():
                        seq.append((c, str(dr["İlçe"]), int(dr["Firma_Sayisi"]), False))
                    continue
            tot_c = city_totals[c]
            assigned = tot_c // share_div
            if assigned > 0:
                seq.append((c, "Tüm İlçeler" if share_div == 1 else "Paylaşımlı Kapsam", assigned, False))
        if sup_cnt > 0:
            seq.append(("Destek Havuzu", "Ek Destek Ziyareti", sup_cnt, True))
        queues[tc] = {"lead": lead, "seq": seq}
    return queues


def run_route_simulation(
    queues: dict[str, dict], start_date: datetime.date, daily_cap: int,
    work_sat_default: bool, sat_on_cities: set[str], sat_off_cities: set[str],
    work_sunday: bool, holiday_date: datetime.date | None, transition_day: bool, buffer_days: int, max_days: int = 180
) -> tuple[pd.DataFrame, pd.DataFrame, pd.DataFrame, datetime.date | None, datetime.date | None]:
    state = {}
    for tc, info in queues.items():
        seq = info["seq"]
        state[tc] = {
            "lead": info["lead"], "seq": seq, "idx": 0, "rem": seq[0][2] if seq else 0,
            "done": 0, "visit_days": 0, "trans_days": 0, "last_visit": None, "pending_trans": False, "logs": {},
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
            if s["pending_trans"] and transition_day:
                s["pending_trans"] = False
                s["trans_days"] += 1
                s["logs"][cur] = (cur_c, cur_d, 0, "Şehir Geçişi")
                continue
            cnt = min(daily_cap, s["rem"])
            s["rem"] -= cnt
            s["done"] += cnt
            s["visit_days"] += 1
            s["last_visit"] = cur
            end_visit = cur if (end_visit is None or cur > end_visit) else end_visit
            s["logs"][cur] = (cur_c, cur_d, cnt, "Destek Ziyareti" if is_sup else "Saha Ziyareti")
            if s["rem"] == 0:
                prev_c = cur_c
                s["idx"] += 1
                if s["idx"] < len(s["seq"]):
                    nxt_c, _, nxt_cnt, _ = s["seq"][s["idx"]]
                    s["rem"] = nxt_cnt
                    if nxt_c != prev_c and transition_day:
                        s["pending_trans"] = True
        cur += datetime.timedelta(days=1)

    last_act = end_visit or start_date
    for b in range(1, buffer_days + 1):
        bd = last_act + datetime.timedelta(days=b)
        for tc, s in state.items():
            s["logs"][bd] = (s["seq"][-1][0] if s["seq"] else "-", "-", 0, "IOM Nihai Teslim" if b == buffer_days else "Konsolidasyon ve QA")

    final_deliv = last_act + datetime.timedelta(days=buffer_days)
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
            loc_s = f"{c_n}/{d_n}" if d_n not in ["-", "Tüm İlçeler", "Paylaşımlı Kapsam"] else c_n
            mr[tc] = f"{loc_s} ({cnt})" if cnt > 0 else f"{loc_s} [{act}]"
            detail_rows.append({"Tarih": d.strftime("%d.%m.%Y"), "Gün": TR_DAYS_FULL[d.weekday()], "Ekip": tc, "Sorumlu": state[tc]["lead"], "İl": c_n, "İlçe / Kapsam": d_n, "Faaliyet": act, "Ziyaret": cnt})
        cum += day_tot
        mr["Günlük Ziyaret"] = day_tot
        mr["Kümülatif"] = cum
        matrix_rows.append(mr)

    team_rows = []
    for tc in t_codes:
        s = state[tc]
        team_rows.append({"Ekip": tc, "Sorumlu": s["lead"], "Toplam Firma": s["done"], "Ziyaret Günü": s["visit_days"], "Geçiş Günü": s["trans_days"], "Son Ziyaret": s["last_visit"].strftime("%d.%m.%Y") if s["last_visit"] else "-"})
    return pd.DataFrame(matrix_rows), pd.DataFrame(detail_rows), pd.DataFrame(team_rows), end_visit, final_deliv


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

    return df.sort_values("_dt", ascending=False).reset_index(drop=True)


def register_tr_fonts():
    base_dir = os.path.dirname(os.path.abspath(__file__)) if "__file__" in globals() else os.getcwd()
    font_candidates = [
        ("TRFont", "TRFontBold", os.path.join(base_dir, "fonts", "DejaVuSans.ttf"), os.path.join(base_dir, "fonts", "DejaVuSans-Bold.ttf")),
        ("TRFont", "TRFontBold", os.path.join(base_dir, "DejaVuSans.ttf"), os.path.join(base_dir, "DejaVuSans-Bold.ttf")),
        ("TRFont", "TRFontBold", "C:/Windows/Fonts/arial.ttf", "C:/Windows/Fonts/arialbd.ttf"),
        ("TRFont", "TRFontBold", "C:/Windows/Fonts/calibri.ttf", "C:/Windows/Fonts/calibrib.ttf"),
        ("TRFont", "TRFontBold", "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf", "/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf"),
        ("TRFont", "TRFontBold", "/usr/share/fonts/truetype/liberation/LiberationSans-Regular.ttf", "/usr/share/fonts/truetype/liberation/LiberationSans-Bold.ttf"),
    ]
    for reg_name, bold_name, p_reg, p_bold in font_candidates:
        if p_reg and os.path.exists(p_reg):
            try:
                if reg_name not in pdfmetrics.getRegisteredFontNames():
                    pdfmetrics.registerFont(TTFont(reg_name, p_reg))
                if p_bold and os.path.exists(p_bold) and bold_name not in pdfmetrics.getRegisteredFontNames():
                    pdfmetrics.registerFont(TTFont(bold_name, p_bold))
                elif bold_name not in pdfmetrics.getRegisteredFontNames():
                    pdfmetrics.registerFont(TTFont(bold_name, p_reg))
                return reg_name, bold_name
            except Exception:
                continue
    return "Helvetica", "Helvetica-Bold"


def make_placeholder_photo(title_txt: str, subtitle_txt: str) -> Image.Image:
    img = Image.new("RGB", (640, 420), color=(241, 245, 249))
    draw = ImageDraw.Draw(img)
    draw.rectangle([8, 8, 631, 411], outline=(203, 213, 225), width=3)
    draw.text((28, 175), title_txt[:45], fill=(51, 65, 85))
    draw.text((28, 215), subtitle_txt[:55], fill=(100, 116, 139))
    return img


def resolve_row_images(row: pd.Series, media_store: dict[str, bytes], kobo_token: str = "") -> list[tuple[str, Image.Image]]:
    photo_fields = [
        ("facade_photo", "Dış Cephe & Tabela"),
        ("production_equipment_photo", "Üretim Alanı & Mevcut Makine"),
        ("investment_area_photo", "Yeni Makine Kurulum Alanı"),
    ]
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
        val = safe_str(row, f_col, "")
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
            sub = f"Dosya: {val}" if (val and val != "-") else "Saha görseli eklenmedi / yüklenmedi"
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


def draw_single_company_page(
    c: canvas.Canvas,
    row: pd.Series,
    font_reg: str,
    font_bold: str,
    media_store: dict[str, bytes],
    kobo_token: str = "",
):
    w_page, h_page = A4
    margin = 28
    usable_w = w_page - 2 * margin

    c.setFillColorRGB(0.106, 0.212, 0.365)
    c.rect(margin, h_page - margin - 48, usable_w, 48, fill=1, stroke=0)

    c.setFillColorRGB(0.576, 0.773, 0.992)
    c.setFont(font_bold, 8)
    c.drawString(margin + 10, h_page - margin - 15, "IOM ENTERPRISE DEVELOPMENT FUND (EDF) – SAHA DOĞRULAMA VE TEKNİK DEĞERLENDİRME FİŞİ")

    comp_name = safe_str(row, "_comp", safe_str(row, "company_name", "Firma Adı"))
    app_id = safe_str(row, "_app_id", safe_str(row, "application_id", "-"))
    c.setFillColorRGB(1, 1, 1)
    c.setFont(font_bold, 12)
    c.drawString(margin + 10, h_page - margin - 33, f"{app_id} | {comp_name[:52]}")

    rec_raw = safe_str(row, "final_recommendation", safe_str(row, "_system_recommendation", "conditional")).lower()
    if rec_raw == "proceed":
        badge_rgb, badge_txt = (0.086, 0.639, 0.290), "PROCEED"
    elif rec_raw == "do_not_proceed":
        badge_rgb, badge_txt = (0.863, 0.149, 0.149), "DO NOT PROCEED"
    else:
        badge_rgb, badge_txt = (0.851, 0.467, 0.024), "CONDITIONAL"

    c.setFillColorRGB(*badge_rgb)
    c.roundRect(w_page - margin - 118, h_page - margin - 38, 108, 28, 4, fill=1, stroke=0)
    c.setFillColorRGB(1, 1, 1)
    c.setFont(font_bold, 8.5)
    c.drawCentredString(w_page - margin - 64, h_page - margin - 27, badge_txt)

    y = h_page - margin - 62

    c.setFillColorRGB(0.945, 0.961, 0.976)
    c.setStrokeColorRGB(0.796, 0.835, 0.882)
    c.rect(margin, y - 68, usable_w, 68, fill=1, stroke=1)

    prov = safe_str(row, "_prov", safe_str(row, "province", "-"))
    dist = safe_str(row, "_dist", safe_str(row, "district", "-"))
    team = safe_str(row, "_team", safe_str(row, "team_code", "-"))
    assessor = safe_str(row, "assessor_name", "-")
    v_time = safe_str(row, "_time_str", "-")
    lat_v, lon_v = row.get("_lat"), row.get("_lon")
    gps_s = f"{float(lat_v):.5f}, {float(lon_v):.5f}" if pd.notna(lat_v) and pd.notna(lon_v) else "-"

    c1_name = safe_str(row, "interviewee_name", "-")
    c1_title = safe_str(row, "interviewee_title", "-")
    c1_phone = safe_str(row, "contact_phone", "-")
    c2_name = safe_str(row, "contact2_name", "-")
    c2_title = safe_str(row, "contact2_title", "-")
    c2_phone = safe_str(row, "contact2_phone", "-")

    c.setFillColorRGB(0.118, 0.161, 0.231)
    c.setFont(font_bold, 8.5)
    c.drawString(margin + 8, y - 14, f"İl / İlçe: {prov} / {dist}   |   Ekip: {team} ({assessor[:24]})   |   Ziyaret: {v_time}   |   GPS: {gps_s}")
    c.setFont(font_reg, 8)
    c.drawString(margin + 8, y - 30, f"1. Yetkili: {c1_name} ({c1_title}) – Tel: {c1_phone}")
    c.drawString(margin + 8, y - 44, f"2. Yetkili: {c2_name} ({c2_title}) – Tel: {c2_phone}")

    w_tot = safe_str(row, "workers_total", "-")
    w_ssi = safe_str(row, "ssi_workers", "-")
    w_new = safe_str(row, "committed_new_hires", "-")
    w_sutp = safe_str(row, "committed_sutp_women", "-")
    c.setFont(font_bold, 8)
    c.drawString(margin + 8, y - 59, f"Mevcut Çalışan: {w_tot}   |   SGK Kayıtlı: {w_ssi}   |   Yeni İstihdam Taahhüdü: +{w_new} Kişi (SuTP/Kadın Hedefi: {w_sutp})")

    y -= 80

    sp_e = float(row.get("_score_physical_emp", 0) or 0)
    si_r = float(row.get("_score_investment_readiness", 0) or 0)
    sf_o = float(row.get("_score_financial_ohs", 0) or 0)
    ov_s = float(row.get("_overall_score", 0) or 0)
    c_flg = int(row.get("_critical_flag_count", 0) or 0)

    box_w = (usable_w - 18) / 4.0
    score_cards = [
        ("FİZİKSEL & İSTİHDAM (%35)", f"{sp_e} / 100", (0.922, 0.953, 0.980)),
        ("YATIRIM & HAZIRLIK (%40)", f"{si_r} / 100", (0.922, 0.953, 0.980)),
        ("MALİ & İSG UYUMU (%25)", f"{sf_o} / 100", (0.922, 0.953, 0.980)),
        ("GENEL PUAN / KRİTİK RİSK", f"{ov_s} / 100  (Risk: {c_flg})", (0.902, 0.957, 0.918) if c_flg == 0 and ov_s >= 75 else (0.996, 0.949, 0.949)),
    ]
    for idx, (s_lbl, s_val, bg_rgb) in enumerate(score_cards):
        bx = margin + idx * (box_w + 6)
        c.setFillColorRGB(*bg_rgb)
        c.setStrokeColorRGB(0.796, 0.835, 0.882)
        c.rect(bx, y - 40, box_w, 40, fill=1, stroke=1)
        c.setFillColorRGB(0.278, 0.333, 0.412)
        c.setFont(font_bold, 7)
        c.drawCentredString(bx + box_w / 2, y - 14, s_lbl)
        c.setFillColorRGB(0.106, 0.212, 0.365)
        c.setFont(font_bold, 10.5)
        c.drawCentredString(bx + box_w / 2, y - 31, s_val)

    y -= 52

    r_code = str(row.get("readiness_emp_machinery") or "-").strip()
    r_text = READINESS_LABELS.get(r_code, safe_str(row, "readiness_emp_machinery", "-"))
    g_code = str(row.get("readiness_gap_type") or "").strip()
    g_text = GAP_LABELS.get(g_code, safe_str(row, "readiness_gap_type", ""))
    act_note = safe_str(row, "readiness_action_note", "")

    c.setFillColorRGB(0.996, 0.969, 0.878)
    c.setStrokeColorRGB(0.961, 0.620, 0.043)
    c.rect(margin, y - 44, usable_w, 44, fill=1, stroke=1)
    c.setFillColorRGB(0.573, 0.251, 0.055)
    c.setFont(font_bold, 8.5)
    c.drawString(margin + 8, y - 14, f"Düzenli İstihdam & Makine Alımı Hazırlığı: {r_text}")
    c.setFillColorRGB(0.118, 0.161, 0.231)
    c.setFont(font_reg, 8)
    gap_line = f"Darboğaz / Eksik Alanı: {g_text}" if (g_text and g_text != "-") else "Darboğaz / Eksik Alanı: Yok – Doğrudan uygulamaya hazır"
    if act_note and act_note != "-":
        gap_line += f" | Not: {act_note[:75]}"
    c.drawString(margin + 8, y - 31, gap_line)

    y -= 56

    c.setFillColorRGB(0.106, 0.212, 0.365)
    c.setFont(font_bold, 9)
    c.drawString(margin, y - 10, "TEKNİK, OPERASYONEL VE UYUM GÖSTERGELERİ")
    y -= 16

    kv_pairs = [
        ("Fiziksel Varlık / Tabela-NACE", f"{safe_str(row,'physical_presence')} / {safe_str(row,'signage_address_match')}"),
        ("Faaliyet Durumu / Üretim Gözlemi", f"{safe_str(row,'operational_status')} / {safe_str(row,'activity_observed')}"),
        ("SGK Uyumu / Kayıt Dışı Gösterge", f"{safe_str(row,'ssi_observation_match')} / {safe_str(row,'informal_indicator')}"),
        ("İK-Bordro Düzeni / Tutma Kapasitesi", f"{safe_str(row,'hr_payroll_readiness')} / {safe_str(row,'workload_retention_capacity')}"),
        ("Yatırım Planı / Makine-Süreç Uyumu", f"{safe_str(row,'investment_plan_status')} / {safe_str(row,'investment_activity_fit')}"),
        ("Alan-Elektrik Altyapısı / Eş Finansman", f"{safe_str(row,'space_and_utilities_adequacy')} / {safe_str(row,'cofinancing_readiness')}"),
        ("Pazar Talebi / Mali Sağlık / Vergi-SGK", f"{safe_str(row,'post_investment_demand')} / {safe_str(row,'financial_health')} / Sorun: {safe_str(row,'tax_ssi_legal_issue')}"),
        ("İSG Standartları / Acil Risk / Koruma", f"{safe_str(row,'ohs_standards_ok')} / Acil: {safe_str(row,'acute_ohs_risk')} / Fraud-Koruma: {safe_str(row,'safeguarding_fraud_flag')}"),
    ]

    row_h = 17
    col_w_half = usable_w / 2.0
    for i, (k_lbl, v_lbl) in enumerate(kv_pairs):
        col_i, row_i = i % 2, i // 2
        rx = margin + col_i * col_w_half
        ry = y - (row_i + 1) * row_h
        c.setFillColorRGB(0.973, 0.980, 0.988) if row_i % 2 == 0 else c.setFillColorRGB(1, 1, 1)
        c.setStrokeColorRGB(0.820, 0.855, 0.898)
        c.rect(rx, ry, col_w_half, row_h, fill=1, stroke=1)
        c.setFillColorRGB(0.118, 0.161, 0.231)
        c.setFont(font_bold, 7.5)
        c.drawString(rx + 5, ry + 5, f"{k_lbl}:")
        c.setFont(font_reg, 7.5)
        c.drawRightString(rx + col_w_half - 5, ry + 5, str(v_lbl)[:32])

    y -= (4 * row_h + 12)

    c.setFillColorRGB(0.106, 0.212, 0.365)
    c.setFont(font_bold, 9)
    c.drawString(margin, y - 10, "ASSESSOR DEĞERLENDİRME YORUMU VE KARAR GEREKÇESİ")
    y -= 15

    reason_txt = safe_str(row, "final_recommendation_reason", "Saha gözlemi ve görüşme bulgularına göre teknik değerlendirme tamamlanmıştır.")
    cond_txt = safe_str(row, "conditions_required", "")
    risk_txt = safe_str(row, "safeguarding_fraud_note", safe_str(row, "tax_ssi_legal_note", ""))
    full_comment = reason_txt
    if cond_txt and cond_txt != "-":
        full_comment += f" | Şartlar: {cond_txt}"
    if risk_txt and risk_txt != "-":
        full_comment += f" | Kritik Not: {risk_txt}"

    c.setFillColorRGB(0.973, 0.980, 0.988)
    c.setStrokeColorRGB(0.796, 0.835, 0.882)
    c.rect(margin, y - 54, usable_w, 54, fill=1, stroke=1)
    c.setFillColorRGB(0.118, 0.161, 0.231)
    c.setFont(font_reg, 8)
    wrapped = wrap_text_lines(c, full_comment, font_reg, 8, usable_w - 16)[:4]
    for li, line_s in enumerate(wrapped):
        c.drawString(margin + 8, y - 13 - li * 11.5, line_s)

    y -= 66

    c.setFillColorRGB(0.106, 0.212, 0.365)
    c.setFont(font_bold, 9)
    c.drawString(margin, y - 10, "SAHA DOĞRULAMA KANIT GÖRSELLERİ")
    y -= 16

    photos = resolve_row_images(row, media_store, kobo_token)
    img_gap = 8
    img_box_w = (usable_w - 2 * img_gap) / 3.0
    img_box_h = max(135.0, y - margin - 24)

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
        c.setFont(font_bold, 7)
        c.drawCentredString(px + img_box_w / 2.0, py + 4.5, p_title[:34])

    c.setFillColorRGB(0.392, 0.455, 0.545)
    c.setFont(font_reg, 7)
    c.drawString(margin, margin - 12, f"ALPS Danışmanlık – IOM EDF Saha Doğrulama Raporu (Ref: 30000032247 / IS0224) | Oluşturulma: {datetime.datetime.now().strftime('%d.%m.%Y %H:%M')}")
    c.drawRightString(w_page - margin, margin - 12, f"Aday Sınıfı: {safe_str(row, '_is_prime_candidate', '-')}")


def build_companies_pdf(df_rows: pd.DataFrame, media_store: dict[str, bytes], kobo_token: str = "") -> bytes:
    f_reg, f_bold = register_tr_fonts()
    buf = io.BytesIO()
    c = canvas.Canvas(buf, pagesize=A4)
    for idx, (_, r) in enumerate(df_rows.iterrows()):
        if idx > 0:
            c.showPage()
        draw_single_company_page(c, r, f_reg, f_bold, media_store, kobo_token)
    c.save()
    return buf.getvalue()


def build_companies_zip(df_rows: pd.DataFrame, media_store: dict[str, bytes], kobo_token: str = "") -> bytes:
    f_reg, f_bold = register_tr_fonts()
    zip_buf = io.BytesIO()
    with zipfile.ZipFile(zip_buf, "w", zipfile.ZIP_DEFLATED) as zf:
        for idx, (_, r) in enumerate(df_rows.iterrows()):
            one_buf = io.BytesIO()
            c = canvas.Canvas(one_buf, pagesize=A4)
            draw_single_company_page(c, r, f_reg, f_bold, media_store, kobo_token)
            c.save()
            aid = safe_str(r, "_app_id", f"Firma_{idx+1}").replace("/", "_")
            cname = safe_str(r, "_comp", "Rapor").replace("/", "_")[:28]
            zf.writestr(f"{aid}_{cname}.pdf", one_buf.getvalue())
    return zip_buf.getvalue()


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
            st.session_state.kobo_label = "Örnek Demo Saha Verisi (8 Firma)"

    st.divider()
    st.header("⚙️ 2. Rota & Takvim Kuralları")
    start_date = st.date_input("Saha Başlangıcı", value=datetime.date(2026, 12, 22))
    daily_cap = st.slider("Günlük Ziyaret / Ekip-Gün", min_value=5, max_value=15, value=10, step=1)
    work_sat_def = st.checkbox("Varsayılan Cumartesi çalışması", value=False)
    sat_on = st.multiselect("Cumartesi ÇALIŞACAK iller (+)", options=all_cities_list, default=["Adıyaman"] if ("Adıyaman" in all_cities_list and not work_sat_def) else [])
    sat_off = st.multiselect("Cumartesi ÇALIŞMAYACAK iller (-)", options=all_cities_list, default=[])
    work_sun = st.checkbox("Pazar günleri çalışılsın", value=False)
    hol_1jan = st.checkbox("1 Ocak 2027 Yılbaşı tatili", value=True)
    hol_dt = datetime.date(2027, 1, 1) if hol_1jan else None
    trans_day = st.checkbox("İl değişiminde ayrı geçiş günü", value=True)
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
)

tab_exec, tab_map, tab_firm_pdf, tab_route, tab_city, tab_teams = st.tabs([
    "🎯 Yönetici Kokpiti & Alarmlar",
    "📍 Canlı Ekip & Sönen Harita",
    "📄 Firma Bazlı PDF Rapor & Görseller",
    "🗓️ Esnek Rota & Sapma Takibi",
    "🏙️ İl & İlçe Yönetimi",
    "👷 Ekip Yönetimi",
])

with tab_exec:
    tot_target = int(det_df["Ziyaret"].sum()) if not det_df.empty else 0
    tot_done = len(proc_kobo)
    prime_cnt = int((proc_kobo["_is_prime_candidate"] == "EVET_ONCELIKLI").sum()) if not proc_kobo.empty else 0
    crit_cnt = int((proc_kobo["_critical_flag_count"] > 0).sum()) if not proc_kobo.empty else 0
    dup_cnt = int(proc_kobo["_is_duplicate"].sum()) if not proc_kobo.empty else 0
    avg_score = round(float(proc_kobo["_overall_score"].mean()), 1) if not proc_kobo.empty else 0.0

    m1, m2, m3, m4, m5, m6 = st.columns(6)
    m1.metric("Hedef / Gerçekleşen", f"{tot_done} / {tot_target}", f"%{(tot_done / max(tot_target, 1) * 100):.1f}")
    m2.metric("Öncelikli Hazır Firma", prime_cnt, "İstihdam+Makine Hazır")
    m3.metric("Ortalama Puan", f"{avg_score} / 100")
    m4.metric("Kritik Risk / Eskalasyon", crit_cnt, delta_color="inverse")
    m5.metric("Mükerrer Kayıt", dup_cnt, delta_color="inverse")
    m6.metric("Tahmini Bitiş", fin_del_d.strftime("%d.%m.%Y") if fin_del_d else "-")

    st.divider()
    col_al1, col_al2 = st.columns(2)

    with col_al1:
        st.markdown("### 🚨 Kritik Risk, Eskalasyon ve Mükerrer Alarmları")
        if proc_kobo.empty:
            st.info("Henüz veri yok.")
        else:
            alerts_df = proc_kobo[(proc_kobo["_critical_flag_count"] > 0) | (proc_kobo["_is_duplicate"])].copy()
            if alerts_df.empty:
                st.success("Kritik risk bayrağı veya mükerrer firma kaydı tespit edilmedi.")
            else:
                st.error(f"Dikkat: {len(alerts_df)} kayıtta kritik risk veya mükerrer giriş tespit edildi!")
                al_base = [c for c in ["_team", "_prov", "_app_id", "_comp", "_overall_score", "_critical_flag_count", "_is_duplicate"] if c in alerts_df.columns]
                al_opt = [c for c in ["safeguarding_fraud_note", "tax_ssi_legal_note", "readiness_action_note"] if c in alerts_df.columns]
                show_al = alerts_df[al_base + al_opt].copy()
                if "_is_duplicate" in show_al.columns:
                    show_al["_is_duplicate"] = show_al["_is_duplicate"].map({True: "Evet", False: "Hayır"})
                show_al = show_al.rename(columns={
                    "_team": "Ekip", "_prov": "İl", "_app_id": "Firma ID", "_comp": "Firma",
                    "_overall_score": "Puan", "_critical_flag_count": "Kritik Risk", "_is_duplicate": "Mükerrer",
                    "safeguarding_fraud_note": "Alarm Notu", "tax_ssi_legal_note": "Mali/SGK Notu",
                    "readiness_action_note": "Hazırlık Notu",
                })
                st.dataframe(show_al, use_container_width=True, hide_index=True)

    with col_al2:
        st.markdown("### 🏆 Öncelikli Hazır Aday Havuzu (İstihdam + Makine Hazır)")
        if not proc_kobo.empty:
            prime_df = proc_kobo[proc_kobo["_is_prime_candidate"] == "EVET_ONCELIKLI"].copy()
            if prime_df.empty:
                st.warning("Henüz 'EVET_ONCELIKLI' kriterini sağlayan firma bulunmuyor.")
            else:
                pr_base = [c for c in ["_team", "_prov", "_app_id", "_comp", "_overall_score"] if c in prime_df.columns]
                pr_opt = [c for c in ["committed_new_hires", "readiness_emp_machinery"] if c in prime_df.columns]
                show_pr = prime_df[pr_base + pr_opt].rename(columns={
                    "_team": "Ekip", "_prov": "İl", "_app_id": "Firma ID", "_comp": "Firma",
                    "_overall_score": "Genel Puan", "committed_new_hires": "Yeni İstihdam",
                    "readiness_emp_machinery": "Hazırlık",
                })
                st.dataframe(show_pr, use_container_width=True, hide_index=True)

    st.divider()
    col_b1, col_b2 = st.columns(2)
    with col_b1:
        st.markdown("### 📊 İstihdam + Makine Hazırlık Dağılımı")
        if not proc_kobo.empty:
            r_counts = proc_kobo["_ready"].map(lambda x: READINESS_LABELS.get(x, x)).value_counts().reset_index()
            r_counts.columns = ["Hazırlık Durumu", "Firma Sayısı"]
            st.dataframe(r_counts, use_container_width=True, hide_index=True)
            st.bar_chart(r_counts.set_index("Hazırlık Durumu")["Firma Sayısı"])

    with col_b2:
        st.markdown("### 🔧 Darboğaz / Eksik Alanları (Tam Hazır Olmayanlar)")
        if not proc_kobo.empty and "readiness_gap_type" in proc_kobo.columns:
            gaps = proc_kobo["readiness_gap_type"].dropna().astype(str).str.strip()
            gaps = gaps[(gaps != "") & (gaps != "nan") & (gaps != "None")]
            if gaps.empty:
                st.info("Darboğaz bildirilen firma kaydı bulunmuyor.")
            else:
                g_counts = gaps.map(lambda x: GAP_LABELS.get(x, x)).value_counts().reset_index()
                g_counts.columns = ["Darboğaz Kategorisi", "Firma Sayısı"]
                st.dataframe(g_counts, use_container_width=True, hide_index=True)
                st.bar_chart(g_counts.set_index("Darboğaz Kategorisi")["Firma Sayısı"])

    st.divider()
    st.markdown("### 📝 Tek Tuşla IOM Yönetici Özeti Metni")
    exec_summary_text = (
        f"IOM EDF Saha Doğrulama Operasyonu Durum Özeti ({datetime.datetime.now().strftime('%d.%m.%Y %H:%M')}):\n"
        f"- Toplam {tot_target} hedef işletmeden {tot_done} işletmenin saha doğrulaması tamamlanmıştır (%{tot_done / max(tot_target, 1) * 100:.1f}).\n"
        f"- Değerlendirilen işletmelerin ortalama teknik hazırlık puanı {avg_score}/100 olup, {prime_cnt} işletme hem düzenli istihdam hem de makine alımı açısından doğrudan yatırıma hazır (Öncelikli Aday) olarak sınıflandırılmıştır.\n"
        f"- {crit_cnt} işletmede kritik risk/uyumsuzluk bayrağı tespit edilmiş ve eskalasyon listesine alınmıştır.\n"
        f"- Mevcut {daily_cap} ziyaret/ekip-gün temposu ile saha ziyaretlerinin {end_vis_d.strftime('%d.%m.%Y') if end_vis_d else '-'} tarihinde tamamlanması ve {fin_del_d.strftime('%d.%m.%Y') if fin_del_d else '-'} tarihinde nihai teslimatın yapılması öngörülmektedir."
    )
    st.text_area("IOM E-posta / Ara Rapor İçin Hazır Özet", value=exec_summary_text, height=130)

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

        st.markdown("### 🕵️ Ekip Nerede, Ne Yapıyor?")
        act_rows = []
        for tc in chosen_teams:
            sub_t = f_kobo[f_kobo["_team"] == tc].sort_values("_dt", ascending=False)
            if sub_t.empty:
                continue
            top_r = sub_t.iloc[0]
            where_s = f"{top_r['_prov']} / {top_r['_dist']}" if top_r["_dist"] else top_r["_prov"]
            what_s = f"{top_r['_comp']} (Puan: {top_r['_overall_score']} | {top_r['_ready']})"
            act_rows.append({
                "Ekip": tc, "Renk": get_team_hex(tc), "Gönderim": len(sub_t),
                "Bulunduğu Son Konum": where_s, "Son Yaptığı İşlem": what_s,
                "Son Kayıt": top_r["_time_str"], "Geçen Saat": top_r["_age_h"],
            })
        if act_rows:
            st.dataframe(pd.DataFrame(act_rows), use_container_width=True, hide_index=True)

        st.markdown("### 🗺️ Lokasyon Haritası (Son Eklenen Noktalar Parlak, Eskiler Sönük)")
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
            tt = {"html": "<b>Ekip:</b> {_team}<br/><b>Firma:</b> {_comp}<br/><b>İl/İlçe:</b> {_prov} / {_dist}<br/><b>Puan:</b> {_overall_score}/100<br/><b>Zaman:</b> {_time_str}", "style": {"backgroundColor": "#1E293B", "color": "white", "fontSize": "12px"}}
            st.pydeck_chart(pdk.Deck(layers=layers, initial_view_state=vs, tooltip=tt), use_container_width=True)

with tab_firm_pdf:
    st.markdown("### 📄 Firma Bazlı Tek Sayfalık Değerlendirme Raporu & Kanıt Görselleri (PDF)")
    st.caption(
        "KoboToolbox puan cetvelini kullanarak her firma için 1 sayfalık kurumsal değerlendirme fişi (puan dağılımı, istihdam+makine hazırlığı, teknik bulgular ve 3 saha fotoğrafı) üretir."
    )

    with st.expander("🖼️ Saha Fotoğraflarını Klasörden Yükle (Kobo CSV/XLSX kullanıyorsanız dosya adlarıyla otomatik eşleşir)"):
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
            "_overall_score", "_critical_flag_count", "_is_prime_candidate"
        ] if c in proc_kobo.columns]
        score_table = proc_kobo[sc_cols].rename(columns={
            "_app_id": "Firma ID", "_comp": "Firma Adı", "_team": "Ekip", "_prov": "İl", "_dist": "İlçe",
            "_score_physical_emp": "Fiziksel/İstihdam", "_score_investment_readiness": "Yatırım/Hazırlık",
            "_score_financial_ohs": "Mali/İSG", "_overall_score": "Genel Puan",
            "_critical_flag_count": "Kritik Risk", "_is_prime_candidate": "Aday Sınıfı",
        })
        st.dataframe(score_table, use_container_width=True, hide_index=True)

        st.divider()
        col_pdf1, col_pdf2 = st.columns(2)

        with col_pdf1:
            st.markdown("#### 1️⃣ Tek Firma İçin PDF Raporu İndir")
            firm_options = [
                f"{r.get('_app_id', '-')} – {r.get('_comp', 'Firma')} ({r.get('_prov', '-')} | Puan: {r.get('_overall_score', 0)})"
                for _, r in proc_kobo.iterrows()
            ]
            selected_idx = st.selectbox("Raporu oluşturulacak firmayı seçin", range(len(firm_options)), format_func=lambda i: firm_options[i])
            sel_row_df = proc_kobo.iloc[[selected_idx]]
            single_pdf_bytes = build_companies_pdf(sel_row_df, st.session_state.uploaded_media_bytes, k_tok_val)
            sel_aid = safe_str(sel_row_df.iloc[0], "_app_id", "Firma").replace("/", "_")
            st.download_button(
                label="📥 Seçili Firmanın Tek Sayfa PDF Raporunu İndir",
                data=single_pdf_bytes,
                file_name=f"{sel_aid}_Degerlendirme_Raporu.pdf",
                mime="application/pdf",
                use_container_width=True,
            )

        with col_pdf2:
            st.markdown("#### 2️⃣ Tüm Firmalar İçin Toplu Çıktı (Her Firma = 1 Sayfa)")
            filter_opt = st.selectbox(
                "Toplu çıktı kapsamı",
                ["Tüm Firmalar", "Sadece Öncelikli Hazır Firmalar (EVET_ONCELIKLI)", "Kritik Risk İçeren Firmalar"],
            )
            if filter_opt == "Sadece Öncelikli Hazır Firmalar (EVET_ONCELIKLI)":
                batch_df = proc_kobo[proc_kobo["_is_prime_candidate"] == "EVET_ONCELIKLI"]
            elif filter_opt == "Kritik Risk İçeren Firmalar":
                batch_df = proc_kobo[proc_kobo["_critical_flag_count"] > 0]
            else:
                batch_df = proc_kobo

            if batch_df.empty:
                st.info("Seçilen filtreye uygun firma bulunamadı.")
            else:
                b_c1, b_c2 = st.columns(2)
                merged_pdf = build_companies_pdf(batch_df, st.session_state.uploaded_media_bytes, k_tok_val)
                b_c1.download_button(
                    label=f"📚 Tek PDF Dosyası ({len(batch_df)} Sayfa)",
                    data=merged_pdf,
                    file_name=f"ALPS_IOM_Firma_Degerlendirme_Kitapcigi_{len(batch_df)}Firma.pdf",
                    mime="application/pdf",
                    use_container_width=True,
                )
                zip_pdfs = build_companies_zip(batch_df, st.session_state.uploaded_media_bytes, k_tok_val)
                b_c2.download_button(
                    label=f"🗜️ Ayrı Ayrı PDF'ler (ZIP - {len(batch_df)} Adet)",
                    data=zip_pdfs,
                    file_name=f"ALPS_IOM_Tekil_Firma_PDFleri_{len(batch_df)}Adet.zip",
                    mime="application/zip",
                    use_container_width=True,
                )

with tab_route:
    k1, k2, k3, k4 = st.columns(4)
    k1.metric("Toplam Planlanan Ziyaret", int(det_df["Ziyaret"].sum()) if not det_df.empty else 0)
    k2.metric("Gerçekleşen Kobo Gönderimi", len(proc_kobo))
    k3.metric("Son Saha Ziyareti", end_vis_d.strftime("%d.%m.%Y") if end_vis_d else "-")
    k4.metric("Tahmini Nihai Teslim", fin_del_d.strftime("%d.%m.%Y") if fin_del_d else "-")

    if not tm_df.empty:
        comp_tm = tm_df.copy()
        if not proc_kobo.empty:
            done_map = proc_kobo.groupby("_team").size().to_dict()
            comp_tm["Gerçekleşen"] = comp_tm["Ekip"].map(lambda x: int(done_map.get(str(x).strip().upper(), 0)))
            comp_tm["Kalan"] = (comp_tm["Toplam Firma"] - comp_tm["Gerçekleşen"]).clip(lower=0)
            comp_tm["İlerleme_%"] = ((comp_tm["Gerçekleşen"] / comp_tm["Toplam Firma"].replace(0, 1)) * 100).round(1)
        st.markdown("### 👷 Ekip Bazlı Plan – Gerçekleşen Durum")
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
        label="📥 Tüm Operasyon & Puan Cetveli Verilerini Excel (.xlsx) İndir",
        data=rep_buf.getvalue(),
        file_name=f"ALPS_IOM_Tam_Operasyon_Raporu_{datetime.datetime.now().strftime('%Y%m%d_%H%M')}.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )

with tab_city:
    st.markdown("### 1. İl Listesi ve Firma Sayıları")
    st.session_state.city_df = st.data_editor(
        st.session_state.city_df, num_rows="dynamic", use_container_width=True, hide_index=True,
        column_config={
            "İl": st.column_config.TextColumn("İl", required=True),
            "Firma_Sayisi": st.column_config.NumberColumn("Firma Sayısı", min_value=0, max_value=5000, step=1),
            "Aktif": st.column_config.CheckboxColumn("Aktif"),
        },
        key="ed_city_v2",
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
    f_p = st.selectbox("İl Seçin", options=["Tümü"] + all_cities_list, key="sel_p_dist_v2")
    d_sub = st.session_state.district_df if f_p == "Tümü" else st.session_state.district_df[st.session_state.district_df["İl"] == f_p]
    ed_d = st.data_editor(
        d_sub, num_rows="dynamic", use_container_width=True, hide_index=True,
        column_config={
            "İl": st.column_config.TextColumn("İl", required=True),
            "İlçe": st.column_config.TextColumn("İlçe", required=True),
            "Firma_Sayisi": st.column_config.NumberColumn("Firma Sayısı", min_value=0, max_value=2000, step=1),
            "Sira": st.column_config.NumberColumn("Sıra", min_value=1, max_value=100, step=1),
        },
        key="ed_dist_v2",
    )
    if f_p == "Tümü":
        st.session_state.district_df = ed_d
    else:
        st.session_state.district_df = pd.concat([st.session_state.district_df[st.session_state.district_df["İl"] != f_p], ed_d], ignore_index=True)

with tab_teams:
    st.markdown("### Saha Ekipleri (Ekle / Çıkar / Rota Değiştir)")
    st.session_state.teams_df = st.data_editor(
        st.session_state.teams_df, num_rows="dynamic", use_container_width=True, hide_index=True,
        column_config={
            "Ekip": st.column_config.TextColumn("Ekip Kodu", required=True),
            "Sorumlu": st.column_config.TextColumn("Ekip Sorumlusu", required=True),
            "Rota_Iller": st.column_config.TextColumn("Rota İlleri (Virgülle Ayırın)", required=True),
            "Destek_Firma": st.column_config.NumberColumn("Destek Firma", min_value=0, max_value=500, step=1),
            "Aktif": st.column_config.CheckboxColumn("Aktif"),
        },
        key="ed_teams_v2",
    )