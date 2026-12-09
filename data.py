"""Veri katmanı.

Uygulama yalnızca `data/` klasöründeki CSV'leri okur; bu yüzden anında açılır ve
API anahtarı olmadan da çalışır. CSV'ler `scripts/guncelle.py` ile EVDS
(EVDS_API_KEY) ve TÜİK SDMX'ten (TUIK_API_KEY) yenilenir.
"""
from __future__ import annotations

import os
from dataclasses import dataclass
from pathlib import Path

import pandas as pd
import requests
import streamlit as st

DATA_DIR = Path(__file__).parent / "data"
EVDS_URL = "https://evds3.tcmb.gov.tr/igmevdsms-dis/"

# kısa ad -> EVDS seri kodu
MAKRO_SERILER = {
    "sue_imalat": "TP.TSANAYTKVM2021.C",
    "yiufe_imalat": "TP.TUFE1YI.T15",
    "yiufe_genel": "TP.TUFE1YI.T1",
    "tufe": "TP.GENENDEKS.T1",
    "ydufe_imalat": "TP.UFEYD05",
    "kko": "TP.KKO2.IS.TOP",
    "rek": "TP.RK.U01.Y",
}

SEKTORLER = {
    "C10": ("Gıda ürünleri imalatı", "Gıda"),
    "C11": ("İçeceklerin imalatı", "İçecek"),
    "C12": ("Tütün ürünleri imalatı", "Tütün"),
    "C13": ("Tekstil ürünlerinin imalatı", "Tekstil"),
    "C14": ("Giyim eşyalarının imalatı", "Giyim"),
    "C15": ("Deri ve ilgili ürünlerin imalatı", "Deri"),
    "C16": ("Ağaç ve ağaç ürünleri imalatı", "Ağaç ürünleri"),
    "C17": ("Kâğıt ve kâğıt ürünlerinin imalatı", "Kâğıt"),
    "C19": ("Kok kömürü ve rafine petrol ürünleri imalatı", "Kok ve petrol"),
    "C20": ("Kimyasalların ve kimyasal ürünlerin imalatı", "Kimya"),
    "C21": ("Eczacılık ürünlerinin imalatı", "İlaç"),
    "C22": ("Kauçuk ve plastik ürünlerin imalatı", "Kauçuk ve plastik"),
    "C23": ("Metalik olmayan diğer mineral ürünlerin imalatı", "Metalik olmayan mineral"),
    "C24": ("Ana metal sanayii", "Ana metal"),
    "C25": ("Fabrikasyon metal ürünleri imalatı", "Metal ürünleri"),
    "C26": ("Bilgisayar, elektronik ve optik ürünlerin imalatı", "Elektronik ve optik"),
    "C27": ("Elektrikli teçhizat imalatı", "Elektrikli teçhizat"),
    "C28": ("Başka yerde sınıflandırılmamış makine ve ekipman imalatı", "Makine ve ekipman"),
    "C29": ("Motorlu kara taşıtları, treyler ve yarı treyler imalatı", "Motorlu taşıtlar"),
    "C30": ("Diğer ulaşım araçlarının imalatı", "Diğer ulaşım araçları"),
    "C31": ("Mobilya imalatı", "Mobilya"),
    "C32": ("Diğer imalatlar", "Diğer imalat"),
    "C33": ("Makine ve ekipmanların kurulumu ve onarımı", "Kurulum ve onarım"),
}


@dataclass
class Veri:
    makro: pd.DataFrame        # aylık, PeriodIndex
    sektor: pd.DataFrame       # aylık sektör SÜE endeksleri
    usd: pd.Series             # aylık ortalama USD/TRY
    kaynak: str                # "EVDS (canlı)" veya "Anlık görüntü"


def _api_key() -> str | None:
    key = os.environ.get("EVDS_API_KEY")
    if key:
        return key
    try:
        return st.secrets.get("EVDS_API_KEY")  # type: ignore[no-any-return]
    except Exception:
        return None


def _read_csv(name: str) -> pd.DataFrame:
    df = pd.read_csv(DATA_DIR / name)
    df["tarih"] = pd.PeriodIndex(df["tarih"], freq="M")
    return df.set_index("tarih").sort_index()


def evds_fetch(codes: list[str], start: str, key: str, extra: str = "") -> pd.DataFrame:
    """EVDS'den birden çok seriyi aylık olarak çeker; sütun adları seri kodudur."""
    url = (f"{EVDS_URL}series={'-'.join(codes)}&startDate={start}"
           f"&endDate=01-12-2030&type=json{extra}")
    r = requests.get(url, headers={"key": key}, timeout=30)
    r.raise_for_status()
    items = r.json()["items"]
    df = pd.DataFrame(items)
    df["tarih"] = pd.PeriodIndex(pd.to_datetime(df["Tarih"], format="%Y-%m"), freq="M")
    out = pd.DataFrame(index=df["tarih"])
    for c in codes:
        col = c.replace(".", "_")
        out[c] = pd.to_numeric(df[col].values, errors="coerce") if col in df else float("nan")
    return out.sort_index()


@st.cache_data(show_spinner=False)
def load(surum: float = 0) -> Veri:
    return Veri(_read_csv("makro.csv"), _read_csv("sektor_sue.csv"),
                _read_csv("usdtry.csv")["usdtry"], "EVDS")


def guncelleme_bilgisi() -> dict:
    import json
    p = DATA_DIR / "guncelleme.json"
    return json.loads(p.read_text()) if p.exists() else {}


def veri_surumu() -> float:
    """CSV'ler değiştiğinde önbelleği geçersiz kılmak için."""
    return max((f.stat().st_mtime for f in DATA_DIR.glob("*.csv")), default=0)


# ---------- hesap yardımcıları ----------

def yoy(s: pd.Series) -> pd.Series:
    return (s / s.shift(12) - 1) * 100


def son_gecerli(s: pd.Series) -> tuple[pd.Period, float]:
    s = s.dropna()
    return s.index[-1], float(s.iloc[-1])


AYLAR = ["Ocak", "Şubat", "Mart", "Nisan", "Mayıs", "Haziran", "Temmuz",
         "Ağustos", "Eylül", "Ekim", "Kasım", "Aralık"]
AYLAR_KISA = ["Oca", "Şub", "Mar", "Nis", "May", "Haz", "Tem", "Ağu", "Eyl", "Eki", "Kas", "Ara"]


def ay(p: pd.Period) -> str:
    return f"{AYLAR[p.month - 1]} {p.year}"


def ay_kisa(p: pd.Period) -> str:
    return f"{AYLAR_KISA[p.month - 1]} {str(p.year)[2:]}"


def num(x: float, d: int = 1) -> str:
    """Türkçe sayı biçimi: 1.234,5"""
    s = f"{abs(x):,.{d}f}".replace(",", "X").replace(".", ",").replace("X", ".")
    return ("−" if x < 0 else "") + s


def pct(x: float, d: int = 1, sign: bool = False) -> str:
    """%2,5 / −%2,5 / +%2,5"""
    s = f"%{num(abs(x), d)}"
    if x < 0:
        return "−" + s
    return ("+" + s) if sign and x > 0 else s


# ---------- TÜİK SDMX ----------

@dataclass
class TuikVeri:
    seriler: dict[str, pd.DataFrame]   # ad -> (ay x NACE)
    aciklama: dict[str, str]


@st.cache_data(show_spinner=False)
def load_tuik(surum: float = 0) -> TuikVeri:
    import tuik
    seriler, aciklama = {}, {}
    for ad, t in tuik.tanimlar().items():
        f = DATA_DIR / f"tuik_{ad}.csv"
        if f.exists():
            seriler[ad], aciklama[ad] = _read_csv(f.name), t.aciklama
    for ad, ac, dosya in (("ihracat", "İhracat (bin $)", "dt_ihracat.csv"),
                          ("ithalat", "İthalat (bin $)", "dt_ithalat.csv"),
                          ("kko", "Kapasite kullanım oranı (%)", "kko_sektor.csv"),
                          ("yiufe34", "Yİ-ÜFE, NACE 3'lü/4'lü", "tuik_yiufe34.csv"),
                          ("ydufe34", "YD-ÜFE, NACE 3'lü/4'lü", "tuik_ydufe34.csv")):
        f = DATA_DIR / dosya
        if f.exists():
            seriler[ad], aciklama[ad] = _read_csv(f.name), ac
    return TuikVeri(seriler, aciklama)


@st.cache_data(show_spinner=False)
def load_yillik_uretim(surum: float = 0) -> pd.DataFrame:
    """Yıllık Sanayi ve Hizmet İstatistikleri: üretim değeri (TL), satır = yıl, sütun = NACE (C, C10, C101 …)."""
    f = DATA_DIR / "tuik_yillik_uretim_degeri.csv"
    if not f.exists():
        return pd.DataFrame()
    return pd.read_csv(f, index_col=0).sort_index()


@st.cache_data(show_spinner=False)
def load_nace34(surum: float = 0) -> tuple[pd.DataFrame, dict[str, str]]:
    f = DATA_DIR / "tuik_nace34.csv"
    if not f.exists():
        return pd.DataFrame(), {}
    adlar_f = DATA_DIR / "nace_adlari.csv"
    adlar = pd.read_csv(adlar_f, dtype=str).set_index("kod")["ad"].to_dict() if adlar_f.exists() else {}
    return _read_csv(f.name), adlar


# ---------- haberler (Google News RSS) ----------

HABER_SORGU = {
    "C": '"imalat sanayi" OR "sanayi üretimi" OR "kapasite kullanım"',
    "C10": '"gıda sanayi" OR "gıda üreticileri"', "C11": '"içecek sektörü" OR "meşrubat"',
    "C12": '"tütün sektörü" OR "sigara üretimi"', "C13": '"tekstil sektörü" OR "tekstil ihracatı"',
    "C14": '"hazır giyim" sektör', "C15": '"deri sektörü" OR "ayakkabı sektörü"',
    "C16": '"orman ürünleri" OR "ağaç ürünleri" sanayi', "C17": '"kağıt sektörü" OR "ambalaj sanayi"',
    "C19": 'rafineri OR "akaryakıt üretimi"', "C20": '"kimya sektörü" OR "kimya ihracatı"',
    "C21": '"ilaç sektörü" OR "ilaç sanayi"', "C22": '"plastik sektörü" OR "kauçuk sektörü"',
    "C23": '"çimento sektörü" OR "seramik sektörü" OR "cam sanayi"',
    "C24": '"çelik üretimi" OR "demir çelik" OR "alüminyum sektörü"', "C25": '"metal sektörü" sanayi',
    "C26": '"elektronik sektörü" OR "elektronik üretimi"', "C27": '"beyaz eşya" OR "elektrikli teçhizat"',
    "C28": '"makine sektörü" OR "makine ihracatı"', "C29": '"otomotiv sektörü" OR "otomotiv üretimi"',
    "C30": '"savunma sanayi" OR "gemi inşa" OR "havacılık sanayi"', "C31": '"mobilya sektörü" OR "mobilya ihracatı"',
    "C32": '"mücevher sektörü" OR "oyuncak sektörü"', "C33": '"bakım onarım" sanayi',
}


HABER_EN = {
    "C": "manufacturing industry", "C10": "food industry", "C11": "beverage industry", "C12": "tobacco industry",
    "C13": "textile industry", "C14": "apparel industry", "C15": "leather footwear industry",
    "C16": "wood products industry", "C17": "paper packaging industry", "C19": "oil refining industry",
    "C20": "chemical industry", "C21": "pharmaceutical industry", "C22": "plastics industry",
    "C23": "cement glass ceramics industry", "C24": "steel industry", "C25": "metal fabrication industry",
    "C26": "electronics industry", "C27": "electrical equipment industry", "C28": "machinery industry",
    "C29": "automotive industry", "C30": "aerospace shipbuilding industry", "C31": "furniture industry",
    "C32": "jewelry toys industry", "C33": "industrial maintenance repair",
}


def ilk_terim(sorgu: str) -> str:
    """'"a" OR "b"' biçimindeki sorgudan ilk tırnaklı terimi döndürür."""
    import re as _re
    m = _re.search(r'"[^"]+"', sorgu)
    return m.group(0) if m else sorgu.split(" OR ")[0]


@st.cache_data(ttl=3600, show_spinner=False)
def haberler(sorgu: str, gun: int = 90, adet: int = 20, dil: str = "tr", tarih_sirali: bool = False) -> list[dict]:
    """Google Haberler RSS. Varsayılan sıra Google'ın öne çıkarma (ilgi/popülerlik) sırasıdır;
    okunma sayısı yayımlanmadığı için 'en çok okunan' yerine bu sıra kullanılır."""
    import time as _time
    import xml.etree.ElementTree as ET
    from email.utils import parsedate_to_datetime
    from urllib.parse import quote
    yer = "hl=tr&gl=TR&ceid=TR:tr" if dil == "tr" else "hl=en-US&gl=US&ceid=US:en"
    url = f"https://news.google.com/rss/search?q={quote(sorgu + f' when:{gun}d')}&{yer}"
    root = None
    for deneme in range(2):
        try:
            r = requests.get(url, timeout=20, headers={"User-Agent": "Mozilla/5.0 (sektor-atlasi)"})
            if r.status_code == 200:
                root = ET.fromstring(r.content)
                break
        except Exception:
            pass
        _time.sleep(2)
    if root is None:
        return []
    out, gorulen = [], set()
    for it in root.iter("item"):
        kaynak = it.findtext("source") or ""
        baslik = (it.findtext("title") or "").removesuffix(f" - {kaynak}")
        anahtar = baslik.lower()[:70]
        if anahtar in gorulen:  # aynı haberin farklı sitelerdeki kopyaları
            continue
        gorulen.add(anahtar)
        try:
            tarih = parsedate_to_datetime(it.findtext("pubDate"))
        except Exception:
            tarih = None
        out.append({"baslik": baslik, "link": it.findtext("link"), "kaynak": kaynak, "tarih": tarih})
    if tarih_sirali:
        out.sort(key=lambda x: x["tarih"] or pd.Timestamp(0, tz="UTC"), reverse=True)
    return out[:adet]


@st.cache_data(show_spinner=False)
def load_iso500(surum: float = 0) -> pd.DataFrame:
    f = DATA_DIR / "iso500.csv"
    if not f.exists():
        return pd.DataFrame()
    d = pd.read_csv(f, dtype={"nace": str})
    d["nace"] = "C" + d["nace"].astype(str).str.split(".").str[0].str.zfill(2)
    d.loc[d["unvan"].fillna("-").str.strip().isin(["-", ""]), "unvan"] = "Adını açıklamayan kuruluş"
    return d


# ---------- ürünler (PRODTR + GTİP + Comtrade) ----------

@dataclass
class Urunler:
    bilgi: pd.DataFrame        # kalem -> kod, ad, nace, nace4, gizli
    deger: pd.DataFrame        # kalem x yıl, satış değeri TL
    miktar: pd.DataFrame       # PRODTR kodu x yıl, satış miktarı
    birim: pd.Series           # PRODTR kodu -> ölçü birimi
    grup: pd.DataFrame         # prodtr, hs6, grup
    ticaret: pd.DataFrame      # yil, akis, hs6, deger_usd
    eslesme: pd.DataFrame      # gtip, gtip_ad, prodtr, prodtr_ad, hs6
    deger_prodtr: pd.DataFrame # PRODTR kodu x yıl (gizliler NaN)


@st.cache_data(show_spinner=False)
def load_urunler(surum: float = 0) -> Urunler | None:
    if not (DATA_DIR / "urun_deger.csv").exists():
        return None
    bilgi = pd.read_csv(DATA_DIR / "urun_bilgi.csv", dtype=str).set_index("kalem")
    bilgi["gizli"] = bilgi["gizli"] == "True"
    deger = pd.read_csv(DATA_DIR / "urun_deger.csv", index_col=0)
    miktar = pd.read_csv(DATA_DIR / "prodtr_satis_miktar.csv", index_col=0)
    urn = pd.read_csv(DATA_DIR / "prodtr_urunler.csv", dtype=str).set_index("kod")
    grup = pd.read_csv(DATA_DIR / "pazar_grup.csv", dtype=str)
    tic_f = DATA_DIR / "comtrade_hs6.csv"
    ticaret = pd.read_csv(tic_f, dtype={"hs6": str}) if tic_f.exists() else pd.DataFrame(
        columns=["yil", "akis", "hs6", "deger_usd"])
    esl = pd.read_csv(DATA_DIR / "gtip_prodtr.csv", dtype=str)
    dp = pd.read_csv(DATA_DIR / "prodtr_deger.csv", index_col=0)
    return Urunler(bilgi, deger, miktar, urn["birim"], grup, ticaret, esl, dp)


def pazar_tablosu(U: Urunler, yil: int, usd_ort: float) -> pd.DataFrame:
    """Pazar grubu başına: yurt içi satış ($), ihracat, ithalat, iç pazar, ithalat payı."""
    y = str(yil)
    pg = U.grup[["prodtr", "grup"]].drop_duplicates()
    pg = pg.assign(v=U.deger_prodtr[y].reindex(pg["prodtr"]).values if y in U.deger_prodtr else np.nan)
    a = pg.groupby("grup").agg(
        n=("prodtr", "size"),
        satis=("v", lambda s: s.sum() if s.notna().all() else np.nan),
        kod=("v", lambda s: pg.loc[s.fillna(-1).idxmax(), "prodtr"]))
    t = U.ticaret[U.ticaret["yil"] == yil].pivot_table(index="hs6", columns="akis", values="deger_usd",
                                                        aggfunc="sum")
    for c in ("M", "X"):
        if c not in t:
            t[c] = 0.0
    hg = U.grup[["hs6", "grup"]].drop_duplicates().join(t[["M", "X"]].fillna(0), on="hs6").fillna({"M": 0, "X": 0})
    a = a.join(hg.groupby("grup")[["M", "X"]].sum())
    a["satis_usd"] = a["satis"] / usd_ort
    a["pazar"] = a["satis_usd"] - a["X"] + a["M"]
    a["ithalat_payi"] = a["M"] / a["pazar"] * 100
    a.loc[a["pazar"] <= 0, ["pazar", "ithalat_payi"]] = np.nan
    a["ticaret_var"] = (a["M"] + a["X"]) > 0
    return a


import numpy as np  # noqa: E402  (pazar_tablosu için)


@dataclass
class Urunler6:
    """6 haneli (CPA) sanayi ürün istatistikleri; gizli (c) değerler NaN."""
    bilgi: pd.DataFrame        # kod -> ad, birim, nace, nace4
    deger: pd.DataFrame        # kod x yıl, satış değeri TL
    miktar: pd.DataFrame       # kod x yıl, satış miktarı
    gizli: pd.DataFrame        # kod x yıl, True = gizli


@st.cache_data(show_spinner=False)
def load_urun6(surum: float = 0) -> Urunler6 | None:
    if not (DATA_DIR / "urun6_deger.csv").exists():
        return None
    oku = lambda ad: pd.read_csv(DATA_DIR / ad, index_col=0, dtype={"kod": str})  # noqa: E731
    bilgi = pd.read_csv(DATA_DIR / "urun6_bilgi.csv", dtype=str).set_index("kod")
    deger, miktar, gizli = oku("urun6_deger.csv"), oku("urun6_miktar.csv"), oku("urun6_gizli.csv").astype(bool)
    for d in (deger, miktar, gizli):
        d.index = d.index.astype(str)
    return Urunler6(bilgi, deger, miktar.reindex(deger.index), gizli.reindex(deger.index).fillna(False))


@st.cache_data(show_spinner=False)
def load_kredi(surum: float = 0) -> pd.DataFrame:
    """Sektör kredileri (TCMB sektör bilançoları): yil, seri (eski/yeni), sektor, nakdi, sorunlu (bin TL)."""
    f = DATA_DIR / "kredi_sektor.csv"
    return pd.read_csv(f) if f.exists() else pd.DataFrame(columns=["yil", "seri", "sektor", "nakdi", "sorunlu"])


@st.cache_data(show_spinner=False)
def load_geojson() -> dict | None:
    """Türkiye il sınırları (Turkey-Maps-GeoJSON, Apache-2.0)."""
    import json
    f = DATA_DIR / "tr_iller.geojson"
    return json.loads(f.read_text(encoding="utf-8")) if f.exists() else None


# ---------- seçili kaynaklardan haber ve raporlar (sunum) ----------
# Başlıkta aranacak terimler (TR, EN); Google Haberler'de intitle: ile kullanılır
BASLIK_TERIM = {
    "C": (["sanayi", "imalat"], ["manufacturing", "industrial"]),
    "C10": (["gıda"], ["food industry", "food prices"]), "C11": (["içecek", "meşrubat"], ["beverage"]),
    "C12": (["tütün", "sigara"], ["tobacco"]), "C13": (["tekstil", "iplik"], ["textile", "yarn"]),
    "C14": (["hazır giyim", "konfeksiyon"], ["apparel", "garment"]), "C15": (["deri", "ayakkabı"], ["leather", "footwear"]),
    "C16": (["orman ürünleri", "kereste"], ["timber", "lumber"]), "C17": (["kağıt", "ambalaj"], ["paper", "packaging"]),
    "C18": (["matbaa", "basım"], ["printing"]), "C19": (["rafineri", "akaryakıt"], ["refinery", "refining"]),
    "C20": (["kimya"], ["chemical"]), "C21": (["ilaç"], ["pharmaceutical", "drugmaker"]),
    "C22": (["plastik", "kauçuk"], ["plastics", "rubber"]), "C23": (["çimento", "seramik", "cam sanayi"], ["cement", "glass", "ceramics"]),
    "C24": (["çelik", "demir", "alüminyum"], ["steel", "aluminium", "aluminum"]), "C25": (["metal"], ["metal"]),
    "C26": (["elektronik", "çip"], ["electronics", "semiconductor"]), "C27": (["beyaz eşya", "elektrikli"], ["appliance", "electrical equipment"]),
    "C28": (["makine"], ["machinery"]), "C29": (["otomotiv", "otomobil"], ["automotive", "carmaker"]),
    "C30": (["savunma", "gemi", "havacılık"], ["defence", "shipbuilding", "aerospace"]),
    "C31": (["mobilya"], ["furniture"]), "C32": (["mücevher", "oyuncak"], ["jewellery", "jewelry", "toy"]),
    "C33": (["bakım onarım"], ["maintenance repair"]),
}
KAYNAK_TR = {"bloomberght.com": "Bloomberg HT", "dunya.com": "Dünya", "ekonomim.com": "Ekonomim",
             "forbes.com.tr": "Forbes Türkiye", "cnbce.com": "CNBC-e", "ekonomist.com.tr": "Ekonomist",
             "tcmb.gov.tr": "TCMB"}
KAYNAK_EN = {"bloomberg.com": "Bloomberg", "ft.com": "Financial Times", "wsj.com": "Wall Street Journal",
             "economist.com": "The Economist", "forbes.com": "Forbes", "oecd.org": "OECD", "imf.org": "IMF",
             "un.org": "Birleşmiş Milletler", "unctad.org": "UNCTAD (BM)", "unido.org": "UNIDO (BM)"}
KURUMSAL = {"tcmb.gov.tr", "oecd.org", "imf.org", "un.org", "unctad.org", "unido.org"}
RAPOR_KELIME = ("rapor", "araştırma", "görünüm", "endeks", "anket", "report", "outlook", "survey", "index",
                "study", "review", "working paper")


@st.cache_data(ttl=3600, show_spinner=False)
def secili_kaynak_haberleri(kod: str, gun: int = 90, kurumsal_gun: int | None = 365) -> list[dict]:
    """Yalnızca seçili kaynaklardan (site:) başlığında sektör terimi geçen haber ve raporlar.
    Kurumsal kaynaklarda (TCMB, OECD, IMF, BM) rapor seyrek olduğundan 365 güne bakılır."""
    import re as _re
    import time as _time
    import xml.etree.ElementTree as ET
    from concurrent.futures import ThreadPoolExecutor
    from email.utils import parsedate_to_datetime
    from urllib.parse import quote
    tr_t, en_t = BASLIK_TERIM.get(kod, BASLIK_TERIM["C"])

    def sorgu(alan: str, dil: str) -> list[dict]:
        terimler = tr_t if dil == "tr" else en_t
        it_ = " OR ".join(f'intitle:"{t}"' if " " in t else f"intitle:{t}" for t in terimler)
        g = (kurumsal_gun or gun) if alan in KURUMSAL else gun
        yer = "hl=tr&gl=TR&ceid=TR:tr" if dil == "tr" else "hl=en-US&gl=US&ceid=US:en"
        url = f"https://news.google.com/rss/search?q={quote(f'({it_}) site:{alan} when:{g}d')}&{yer}"
        for deneme in range(3):
            try:
                r = requests.get(url, timeout=20, headers={"User-Agent": "Mozilla/5.0 (sektor-atlasi)"})
                if r.status_code == 200 and "xml" in r.headers.get("content-type", ""):
                    root = ET.fromstring(r.content)
                    break
            except Exception:
                pass
            _time.sleep(1.5 * (deneme + 1))
        else:
            return []
        ad = (KAYNAK_TR if dil == "tr" else KAYNAK_EN)[alan]
        out = []
        for it in root.iter("item"):
            kaynak = it.findtext("source") or ""
            baslik = (it.findtext("title") or "").removesuffix(f" - {kaynak}").strip()
            # liste/etiket sayfaları, KAP bildirimleri ve borsa kodu sayfaları
            if (not baslik or "Sayfa:" in baslik or "KAP Haberleri" in baslik or " | " in baslik
                    or "Stock Price Quote" in baslik or _re.fullmatch(r"[A-ZÇĞİÖŞÜ0-9 .\-]+", baslik)):
                continue
            try:
                tarih = parsedate_to_datetime(it.findtext("pubDate"))
            except Exception:
                tarih = None
            # Google'ın "when:" süzgeci kesin değil: yayın tarihi pencerenin dışında kalanlar elenir
            if tarih is None or tarih < pd.Timestamp.now(tz="UTC") - pd.Timedelta(days=g + 1):
                continue
            kurumsal = alan in KURUMSAL
            out.append({"baslik": baslik, "link": it.findtext("link"), "kaynak": ad, "tarih": tarih, "dil": dil,
                        "rapor": kurumsal or any(k in baslik.lower() for k in RAPOR_KELIME)})
        return out

    isler = [(a, "tr") for a in KAYNAK_TR] + [(a, "en") for a in KAYNAK_EN]
    with ThreadPoolExecutor(max_workers=4) as ex:
        sonuc = list(ex.map(lambda x: sorgu(*x), isler))
    hepsi, gorulen = [], set()
    for liste in sonuc:
        for h in liste:
            k = h["baslik"].lower()[:70]
            if k not in gorulen:
                gorulen.add(k)
                hepsi.append(h)
    return hepsi
