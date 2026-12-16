"""Sektör veri atlası — TÜİK/TCMB verileriyle imalat sanayii panosu."""
from __future__ import annotations

import io
import re

import numpy as np
import pandas as pd
import plotly.graph_objects as go
import streamlit as st

# Streamlit Cloud, depo güncellenince app.py'yi yeniden çalıştırır ama içe aktarılmış yardımcı modülleri bellekteki
# eski halleriyle tutabilir (yeni eklenen bir fonksiyon "ImportError" verir). Projenin kendi modülleri, dosyaları
# bellektekinden yeniyse içe aktarmadan önce yeniden yüklenir.
import importlib as _importlib
import os as _os
import sys as _sys
import time as _time

_YEREL = ("tuik", "data", "bolgeler", "riskler", "ulkeler", "pptx_sunum", "sunum_js")
for _ad in _YEREL:
    _mod = _sys.modules.get(_ad)
    _dosya = getattr(_mod, "__file__", None)
    if _mod is None or not _dosya or not _os.path.exists(_dosya):
        continue
    if _os.path.getmtime(_dosya) > getattr(_mod, "_yuklenme_zamani", 0):
        try:
            _importlib.reload(_mod)
        except Exception:
            pass
    _mod._yuklenme_zamani = _time.time()

from data import (SEKTORLER, ay, ay_kisa, guncelleme_bilgisi, load, load_geojson, load_iso500, load_kredi, load_urunler, load_urun6, pazar_tablosu, load_nace34, load_tuik, load_yillik_uretim, num, pct, son_gecerli,
                  veri_surumu, yoy)

st.set_page_config(page_title="Sektör veri atlası", page_icon="📊", layout="wide",
                   initial_sidebar_state="collapsed")

# ---------------------------------------------------------------- tema
# Palet ve yazı tipi: 'İmalat Sanayii Görünüm Raporu' sunumunun teması (Calibri; lacivert/mavi, beyaz zemin)
INK, NAVY, RED, TEAL, OCHRE = "#262626", "#203764", "#C0504D", "#305496", "#8EA9DB"
MUTED, LINE, BG, CARD = "#595959", "#D9D9D9", "#FFFFFF", "#F2F2F2"
BLUE, DARK, PALE, CARD2, NOTR = "#305496", "#222A35", "#D9E1F2", "#E7E6E6", "#F2F2F2"
FONT = "Calibri, Carlito, 'Segoe UI', Arial, sans-serif"

st.markdown(f"""
<style>
@import url('https://fonts.googleapis.com/css2?family=Carlito:ital,wght@0,400;0,700;1,400&display=swap');
/* Tipografi ve renkler: Kalkınma Yatırım Bankası 'İmalat Sanayii Görünüm Raporu' sunum stiline göre
   (Calibri; başlık 20pt, metin 12pt, not 8pt, kaynak 7pt; lacivert/mavi palet, beyaz zemin, gri paneller) */
html, body, [data-testid="stAppViewContainer"], [data-testid="stHeader"] {{ background:{BG}; }}
[data-testid="stAppViewContainer"] *:not([data-testid="stIconMaterial"]):not([class*="material"]) {{ font-family: {FONT}; }}
[data-testid="stAppViewContainer"] {{ color:{INK}; font-size:16px; }}
.block-container {{ max-width: 1180px; padding-top: 3.2rem; }}
/* PPTX yakalama sırasında (sunum_js.py) geniş düzen: slaytlar aynı genişlikte ve 16:9'a yakın */
body.sunum-cekim .block-container {{ max-width:none !important; width:1640px !important; }}
body.sunum-cekim .secd {{ max-width:none; }}
h1,h2,h3,.serif {{ color:{INK}; font-weight:700; }}
.brand {{ font-size: 1.5rem; font-weight:700; color:{NAVY}; margin:0 0 .5rem 0; padding-bottom:.35rem;
          border-bottom:2px solid {NAVY}; }}
.eyebrow {{ color:{BLUE}; letter-spacing:.08em; font-size:.75rem; text-transform:uppercase; font-weight:700; }}
.hero {{ color:{INK}; font-size:clamp(1.6rem,2.6vw,1.75rem); line-height:1.15; margin:.35rem 0 .25rem 0; font-weight:700; }}
.sub {{ color:{MUTED}; font-size:.86rem; }}
.big {{ font-size:clamp(2.6rem,5vw,3.4rem); line-height:1; font-weight:700; }}
.big .p {{ font-size:.55em; vertical-align:.3em; margin-right:.05em; }}
.neg {{ color:{RED}; }} .pos {{ color:{TEAL}; }} .neu {{ color:{NAVY}; }}
.lead {{ font-size:1rem; line-height:1.55; color:{INK}; }}
.kpi {{ background:{CARD}; border-radius:8px; border-top:3px solid transparent; padding:.7rem .7rem .55rem .7rem; height:100%; }}
.kpi.sel {{ background:{PALE}; border-top:3px solid {NAVY}; }}
.kpi .l {{ font-size:.8rem; color:{MUTED}; font-weight:700; }}
.kpi .v {{ font-size:1.55rem; font-weight:700; margin:.2rem 0 .1rem 0; }}
.kpi .v .p {{ font-size:.65em; }}
.kpi .n {{ font-size:.72rem; color:{MUTED}; }}
.secno, .sbas {{ display:flex; align-items:center; gap:.6rem; background:{DARK}; color:#fff; font-weight:700; font-size:1rem;
          border-radius:7px; padding:.42rem .9rem .42rem .5rem; margin-top:2.2rem; margin-bottom:.6rem;
          box-shadow:0 1px 3px rgba(0,0,0,.18); }}
.secno .no, .sbas .no {{ display:inline-flex; align-items:center; justify-content:center; min-width:1.55rem; height:1.55rem;
              border-radius:50%; border:1.5px solid #fff; font-size:.78rem; }}
.secd {{ color:{INK}; font-size:1rem; line-height:1.55; margin-bottom:.9rem; max-width:900px; background:#F7F8F5;
        padding:.55rem .8rem; border-radius:4px; }}
.stat .l {{ font-size:.8rem; color:{MUTED}; font-weight:700; }}
.stat .v {{ font-size:1.45rem; font-weight:700; color:{NAVY}; }}
.stat .n {{ font-size:.72rem; color:{MUTED}; }}
.src {{ font-size:.66rem; color:{MUTED}; font-style:italic; margin-top:.2rem; }}
.grid {{ display:grid; grid-template-columns:repeat(auto-fill,minmax(200px,1fr)); gap:6px; }}
.tile {{ border-radius:7px; padding:.65rem .8rem; min-height:98px; }}
.tile .c {{ font-size:.72rem; opacity:.8; font-weight:700; }}
.tile .t {{ font-size:.92rem; margin:.3rem 0 .25rem 0; }}
.tile .v {{ font-size:1.35rem; font-weight:700; }}
.tile.tot {{ outline:2px solid {NAVY}; outline-offset:-2px; }}
.legend {{ display:flex; align-items:center; gap:8px; font-size:.74rem; color:{MUTED}; justify-content:flex-end; white-space:nowrap; }}
.legend .bar {{ width:160px; height:6px; border-radius:3px; background:linear-gradient(90deg,{RED},{NOTR},{TEAL}); }}
.stTabs [data-baseweb="tab-list"] {{ gap:0; border:1px solid {LINE}; border-radius:6px; width:fit-content; overflow:hidden; }}
.stTabs [data-baseweb="tab"] {{ padding:.4rem 1rem; border-right:1px solid {LINE}; height:auto; font-weight:700; }}
.stTabs [aria-selected="true"] {{ background:{NAVY}; }}
.stTabs [aria-selected="true"] p {{ color:#fff !important; }}
.stTabs [data-baseweb="tab-highlight"], .stTabs [data-baseweb="tab-border"] {{ display:none; }}
[data-testid="stToolbar"] {{ display:none; }}
[data-testid="stDataFrame"] {{ border-radius:6px; }}
[class*="st-key-kpi_"], [class*="st-key-tile_"] {{ position:relative; gap:0; }}
[class*="st-key-tileb_"], [class*="st-key-kpib_"] {{ position:absolute; inset:0; z-index:3; margin:0;
  width:100% !important; height:100% !important; }}
[class*="st-key-tileb_"] *, [class*="st-key-kpib_"] * {{ width:100% !important; height:100% !important; }}
[class*="st-key-tileb_"] > div, [class*="st-key-tileb_"] .stButton,
[class*="st-key-tileb_"] div[data-testid="stTooltipHoverTarget"] {{ width:100% !important; height:100% !important; }}
[class*="st-key-tileb_"] button {{ width:100% !important; height:100% !important; opacity:0; cursor:pointer; }}
[class*="st-key-tile_"]:hover .tile {{ filter:brightness(.96); }}
[class*="st-key-kpib_"] {{ position:absolute; inset:0; z-index:3; margin:0; }}
[class*="st-key-kpib_"] > div, [class*="st-key-kpib_"] .stButton, [class*="st-key-kpib_"] .stTooltipIcon,
[class*="st-key-kpib_"] div[data-testid="stTooltipHoverTarget"] {{ width:100% !important; height:100% !important; }}
[class*="st-key-kpib_"] button {{ width:100% !important; height:100% !important; opacity:0; cursor:pointer; }}
[class*="st-key-kpi_"]:hover .kpi {{ background:{CARD2}; }}
.kpi {{ transition:background .15s; }}
div[data-testid="stSegmentedControl"] button {{ font-size:.82rem; }}
[class*="st-key-slayt_"] .sbas {{ margin-top:0; }}
.ek-baslik {{ font-size:1.6rem; font-weight:700; color:{NAVY}; border-bottom:3px solid {NAVY}; padding:.4rem 0 .3rem 0;
             margin:1.2rem 0 .4rem 0; }}
[class*="st-key-slayt_"] .kpi {{ min-height:182px; box-sizing:border-box; }}
.sno {{ display:inline-flex; align-items:center; justify-content:center; min-width:1.35rem; height:1.35rem;
        border-radius:50%; background:{DARK}; color:#fff; font-size:.72rem; letter-spacing:0; margin-right:.5rem; }}
hr.slayt-ayrac {{ border:none; border-top:1.5px solid {LINE}; margin:2.4rem 0 1.6rem 0; }}
.slayt-no {{ font-size:.7rem; color:{MUTED}; text-align:right; letter-spacing:.06em; }}
</style>
""", unsafe_allow_html=True)

_SURUM = veri_surumu()
V = load(_SURUM)
T = load_tuik(_SURUM)
TS = T.seriler
M, S, USD = V.makro, V.sektor, V.usd

# ---------------------------------------------------------------- yardımcılar

def duz_metin(t: str) -> str:
    import html as _h
    return _h.unescape(re.sub(r"<[^>]+>", "", str(t)))


def secd_yaz(html: str, hedef=None, stil: str = "") -> None:
    """Açıklama paragrafı: ekrana yazar ve Sunum kaydına ekler."""
    (hedef or st).markdown(f'<div class="secd"{stil}>{html}</div>', unsafe_allow_html=True)
    if PS is not None:
        PS.paragraf(html)


def cls(x: float) -> str:
    return "neg" if x < 0 else "pos"


def big_pct(x: float, color: str | None = None) -> str:
    c = color or ("neg" if x < 0 else "neu")
    sign = "−" if x < 0 else ""
    return f'<div class="big {c}">{sign}<span class="p">%</span>{num(abs(x))}</div>'


def kpi_val(x: float, unit: str = "%", sign: bool = False) -> str:
    s = "−" if x < 0 else ("+" if sign and x > 0 else "")
    return f'{s}<span class="p">{unit}</span>{num(abs(x))}' if unit else f"{s}{num(abs(x))}"


def sparkline(s: pd.Series, color: str, w: int = 150, h: int = 34) -> str:
    v = s.dropna().values[-48:]
    if len(v) < 2:
        return ""
    lo, hi = np.percentile(v, 2), np.percentile(v, 98)
    v = np.clip(v, lo, hi)
    xs = np.linspace(0, w, len(v))
    ys = h - (v - lo) / (hi - lo + 1e-9) * (h - 4) - 2
    pts = " ".join(f"{x:.1f},{y:.1f}" for x, y in zip(xs, ys))
    return (f'<svg width="100%" viewBox="0 0 {w} {h}" preserveAspectRatio="none" style="height:{h}px">'
            f'<polyline points="{pts}" fill="none" stroke="{color}" stroke-width="1.4"/></svg>')


def mix(c1: str, c2: str, t: float) -> str:
    a = [int(c1[i:i + 2], 16) for i in (1, 3, 5)]
    b = [int(c2[i:i + 2], 16) for i in (1, 3, 5)]
    return "#" + "".join(f"{round(x + (y - x) * t):02x}" for x, y in zip(a, b))


def div_color(x: float, lim: float = 15) -> str:
    t = max(-1.0, min(1.0, x / lim))
    return mix(NOTR, RED, -t * .55) if t < 0 else mix(NOTR, TEAL, t * .55)


# ---- sunum: her sekmenin üstünde, ekrandaki sekmeyi slaytlara çeviren PPTX düğmesi (bkz. sunum_js.py)
def senkron(key: str, secenekler: list, cevir=lambda c: c) -> None:
    """Atlas'ta seçilen sektör değişince, sekmenin sektör seçimini (key) ona eşitler.

    Kullanıcı sekmede sonradan elle seçim yaparsa, Atlas'ta yeni bir seçim yapılana kadar korunur.
    """
    hedef = st.session_state.get("atlas_sektor", "C")
    if st.session_state.get(f"_senk_{key}") == hedef:
        return
    st.session_state[f"_senk_{key}"] = hedef
    deger = cevir(hedef)
    if deger in secenekler:
        st.session_state[key] = deger
    elif hedef == "C" and secenekler and key in st.session_state:
        st.session_state[key] = secenekler[0]


def sunum_basla(anahtar: str):
    """Sekmenin başında çağrılır; indirme düğmesi için üstte bir alan döndürür."""
    return st.container()


def sunum_dugme(alan, anahtar: str, sekme_adi: str, sektor_adi: str | None = None, hepsi: bool = False) -> None:
    """Sekmenin sonunda çağrılır; üst alana, ekrandaki sekmeyi slaytlara çeviren PPTX düğmesini koyar."""
    from sunum_js import sunum_dugmesi
    baslik = sekme_adi + (f" · {sektor_adi}" if sektor_adi else "")
    dosya = re.sub(r"[^A-Za-z0-9]+", "_", trk(baslik).translate(str.maketrans("çğıöşü", "cgiosu"))).strip("_")
    with alan:
        if hepsi:  # Atlas: bu sekme + seçili sektörün tüm sekmeleri tek sunumda
            from sunum_js import tum_sekmeler_dugmesi
            _, orta_, sag_ = st.columns([3, 1.1, 1.1])
            with orta_:
                sunum_dugmesi(f"{dosya}.pptx")
            with sag_:
                ad_ = sektor_adi or "İmalat sanayii"
                d2 = re.sub(r"[^A-Za-z0-9]+", "_", trk("Sektor atlasi " + ad_).translate(
                    str.maketrans("çğıöşü", "cgiosu"))).strip("_")
                tum_sekmeler_dugmesi(f"{d2}.pptx", ad_)
        else:
            _, sag_ = st.columns([4, 1])
            with sag_:
                sunum_dugmesi(f"{dosya}.pptx")


def grafik(fig, **kw) -> None:
    st.plotly_chart(fig, **kw)


NEG_LEJANT = "neg_lejant"   # negatif değer lejantı için eklenen boş izin işareti (PPTX'te atlanır)


def negatif_lejant(fig) -> None:
    """Negatif değerleri kırmızı tonla boyanmış çubuk grafiklerine bu rengin lejantını ekler; sütun dışındaki veri
    etiketleri de kırmızı yazılır (grafik yerinde değiştirilir; ikinci kez eklenmez)."""
    from pptx_sunum import negatif_renkler
    if not isinstance(fig, go.Figure) or any(getattr(t, "meta", None) == NEG_LEJANT for t in fig.data):
        return
    gruplar = []
    for t in fig.data:
        if t.type != "bar":
            continue
        deg = t.x if (t.orientation or "v") == "h" else t.y
        rk = t.marker.color
        if deg is None or not isinstance(rk, (list, tuple)):
            continue
        neg, nr = negatif_renkler(list(deg), list(rk))
        if not neg:
            continue
        gruplar.append((t.name or "", nr))
        yigin = (fig.layout.barmode or "") == "stack"
        if t.text is not None and not isinstance(t.text, str) and not yigin \
                and t.textposition in ("outside", "inside", "auto", None):
            tc = t.textfont.color
            renk = list(tc) if isinstance(tc, (list, tuple)) else [tc or INK] * len(deg)
            for i in neg:
                renk[i] = RED
            t.textfont.color = renk
            if t.textposition != "outside":   # sütun içindeki etiket: negatiflerde kırmızı, sütunun dışında
                t.textposition = ["outside" if i in neg else (t.textposition or "auto") for i in range(len(deg))]
                t.cliponaxis = False
    if not gruplar:
        return
    renkler = list(dict.fromkeys(nr for _, nr in gruplar))
    adli = [t for t in fig.data if t.showlegend is not False and t.name]
    if fig.layout.showlegend is False or len(adli) < 2:   # grafikte lejant yoktu: yalnızca negatif lejantı
        for t in fig.data:
            t.showlegend = False
        fig.update_layout(showlegend=True, legend=dict(orientation="h", yanchor="bottom", y=1.0, xanchor="right", x=1,
                                                       font=dict(size=10, color=INK), bgcolor="rgba(0,0,0,0)"))
        if (fig.layout.margin.t or 0) < 30:
            fig.update_layout(margin=dict(t=30))
    for nr in renkler:
        n_bar = sum(1 for t in fig.data if t.type == "bar" and getattr(t, "meta", None) != NEG_LEJANT)
        g_ad = [g for g, r in gruplar if r == nr][0]
        ad = f"{g_ad}: negatif" if (len(renkler) > 1 or n_bar > 1) and g_ad else "Negatif değer"
        fig.add_scatter(x=[None], y=[None], mode="markers", marker=dict(symbol="square", size=10, color=nr), name=ad,
                        meta=NEG_LEJANT, hoverinfo="skip", showlegend=True)


# st.plotly_chart (ve sütun/kapsayıcı içindeki .plotly_chart) her grafikte negatif_lejant'ı uygular
from streamlit.delta_generator import DeltaGenerator as _DG  # noqa: E402
if not getattr(_DG.plotly_chart, "_negatif", False):
    _DG._plotly_chart_ozgun = _DG.plotly_chart
_pc_ozgun = _DG._plotly_chart_ozgun


def _plotly_chart(self, figure_or_data, *a, **kw):
    try:
        negatif_lejant(figure_or_data)
    except Exception:
        pass
    return _pc_ozgun(self, figure_or_data, *a, **kw)


_plotly_chart._negatif = True
_DG.plotly_chart = _plotly_chart
st.plotly_chart = _plotly_chart.__get__(st._main)


def section(no: str, title: str, desc: str = "") -> None:
    rozet = f'<span class="no">{int(no)}</span>' if str(no).strip().isdigit() else ""
    st.markdown(f'<div class="secno">{rozet}<span>{title}</span></div>'
                + (f'<div class="secd">{desc}</div>' if desc else ""), unsafe_allow_html=True)


PS = None          # Sunum sekmesi çizilirken pptx_sunum.Sunum kaydı (düzenlenebilir PPTX için)
KS = ""            # Sunum öğelerinin anahtar soneki: Sunum ve Sunum toplu sekmeleri (ve toplu sunumdaki her sektör)
                   # aynı slaytları çizdiği için anahtarlar çakışmasın diye
SIRA = None        # Sunum toplu: slayt numaraları sıra ile verilir (None: slaytın kendi numarası)


def stats(items: list[tuple[str, str, str]]) -> None:
    if PS is not None:
        PS.kartlar(items)
    cols = st.columns(len(items))
    for c, (l, v, n) in zip(cols, items):
        c.markdown(f'<div class="stat"><div class="l">{l}</div><div class="v">{v}</div>'
                   f'<div class="n">{n}</div></div>', unsafe_allow_html=True)


def src(t: str) -> None:
    if PS is not None:
        PS.kaynak(duz_metin(t))
    st.markdown(f'<div class="src">Kaynak: {t}</div>', unsafe_allow_html=True)


def base_fig(h: int = 340) -> go.Figure:
    f = go.Figure()
    f.update_layout(height=h, margin=dict(l=4, r=64, t=10, b=24), paper_bgcolor="rgba(0,0,0,0)",
                    plot_bgcolor="rgba(0,0,0,0)", font=dict(family=FONT, size=11, color=MUTED),
                    showlegend=False, hovermode="x unified",
                    hoverlabel=dict(bgcolor="#FFFFFF", bordercolor=LINE, font_color=INK))
    f.update_xaxes(showgrid=False, linecolor=LINE, ticks="", dtick="M12", tickformat="%Y")
    f.update_yaxes(gridcolor="#E7E6E6", zeroline=True, zerolinecolor="#A6A6A6", side="right",
                   ticksuffix="", tickformat=",.0f")
    return f


def ts(s: pd.Series) -> pd.Series:
    s = s.dropna()
    return pd.Series(s.values, index=s.index.to_timestamp())


IMALAT_RENK = "#7F7F7F"  # karşılaştırma çizgisi (imalat sanayii toplamı)


def line_chart(series: list[tuple[str, pd.Series, str]], h: int = 340, pctaxis: bool = True,
               clip: bool = False, fill: bool = False) -> go.Figure:
    f = base_fig(h)
    allv = []
    for i, (name, s, color) in enumerate(series):
        s = ts(s)
        allv.extend(s.values)
        f.add_scatter(x=s.index, y=s.values, name=name, mode="lines",
                      line=dict(color=color, width=2 if i == 0 else 1.4,
                                dash="dot" if "ortalama" in name.lower()
                                else ("dash" if name.startswith("İmalat sanayii") else None)),
                      fill="tozeroy" if (fill and i == 0) else None,
                      fillcolor="rgba(32,55,100,.08)",
                      hovertemplate="%{y:.1f}<extra>" + name + "</extra>")
        if i == 0 and len(s):
            f.add_scatter(x=[s.index[-1]], y=[s.values[-1]], mode="markers+text",
                          marker=dict(size=7, color=color, line=dict(color=BG, width=2)),
                          text=[(pct(s.values[-1]) if pctaxis else num(s.values[-1]))],
                          textposition="middle right", textfont=dict(color=color, size=11),
                          hoverinfo="skip", showlegend=False)
    if clip and len(allv) > 24:
        lo, hi = np.nanpercentile(allv, 1.5), np.nanpercentile(allv, 98.5)
        pad = (hi - lo) * .12
        f.update_yaxes(range=[lo - pad, hi + pad])
        s0 = ts(series[0][1])
        mx, mn = s0.idxmax(), s0.idxmin()
        if s0[mx] > hi + pad:
            f.add_annotation(x=mx, y=hi + pad, text=f"▲ {pct(s0[mx])} · {ay(pd.Period(mx, 'M'))}",
                             showarrow=False, yanchor="bottom", font=dict(size=10, color=MUTED))
        if s0[mn] < lo - pad:
            f.add_annotation(x=mn, y=lo - pad, text=f"▼ {pct(s0[mn])} · {ay(pd.Period(mn, 'M'))}",
                             showarrow=False, yanchor="top", font=dict(size=10, color=MUTED))
    if pctaxis:
        f.update_yaxes(tickprefix="%")
    if len(series) > 1:
        f.update_layout(showlegend=True, margin=dict(t=34),
                        legend=dict(orientation="h", y=1.0, yanchor="bottom", x=0,
                                    font=dict(color=INK, size=11)))
    return f


CFG = {"displayModeBar": False}

KISA_NACE4 = {
    # NACE 3'lü (alt sektörler slaytı varsayılan olarak 3'lü düzeyi gösterir)
    "C101": "Et ve et ürünleri", "C102": "Su ürünleri", "C103": "Meyve ve sebze işleme", "C104": "Bitkisel ve hayvansal yağlar",
    "C105": "Süt ürünleri", "C106": "Değirmencilik ve nişasta", "C107": "Fırın ve unlu mamuller",
    "C108": "Diğer gıda ürünleri", "C109": "Hayvan yemleri", "C110": "İçecekler", "C120": "Tütün ürünleri",
    "C131": "İplik", "C132": "Dokuma", "C133": "Tekstil terbiyesi", "C139": "Diğer tekstil ürünleri",
    "C141": "Giyim eşyası (kürk hariç)", "C142": "Kürkten eşya", "C143": "Örme giyim",
    "C151": "Deri ve çanta, saraciye", "C152": "Ayakkabı", "C161": "Kereste", "C162": "Ağaç ürünleri",
    "C171": "Kâğıt hamuru, kâğıt ve karton", "C172": "Kâğıt ve karton ürünleri", "C181": "Basım",
    "C191": "Kok fırını ürünleri", "C192": "Rafine petrol ürünleri",
    "C201": "Temel kimyasallar", "C202": "Zirai kimyasallar", "C203": "Boya ve vernik", "C204": "Sabun, deterjan, kozmetik",
    "C205": "Diğer kimyasal ürünler", "C206": "Suni ve sentetik elyaf", "C211": "Temel eczacılık ürünleri",
    "C212": "İlaç", "C221": "Kauçuk ürünleri", "C222": "Plastik ürünleri",
    "C231": "Cam ve cam ürünleri", "C232": "Refrakter ürünler", "C233": "Kilden inşaat malzemeleri",
    "C234": "Porselen ve seramik", "C235": "Çimento, kireç ve alçı", "C236": "Beton ve çimento ürünleri",
    "C237": "Taş ve mermer", "C239": "Diğer mineral ürünler",
    "C241": "Demir-çelik", "C242": "Çelik borular", "C243": "Çeliğin ilk işlenmesi", "C244": "Demir dışı metaller",
    "C245": "Metal döküm",
    "C251": "Metal yapı malzemeleri", "C252": "Metal tank ve kaplar", "C253": "Buhar jeneratörleri",
    "C254": "Silah ve mühimmat", "C255": "Metal dövme ve presleme", "C256": "Metal işleme ve kaplama",
    "C257": "Kesici aletler ve hırdavat", "C259": "Diğer metal ürünler",
    "C261": "Elektronik bileşenler", "C262": "Bilgisayarlar", "C263": "İletişim ekipmanı",
    "C264": "Tüketici elektroniği", "C265": "Ölçme cihazları ve saat", "C266": "Elektromedikal cihazlar",
    "C267": "Optik aletler", "C271": "Elektrik motoru ve trafo", "C272": "Akü ve pil", "C273": "Kablo ve teller",
    "C274": "Aydınlatma ekipmanı", "C275": "Ev aletleri", "C279": "Diğer elektrikli ekipman",
    "C281": "Genel amaçlı makineler", "C282": "Diğer genel amaçlı makineler", "C283": "Tarım ve ormancılık makineleri",
    "C284": "Takım tezgâhları", "C289": "Özel amaçlı makineler",
    "C291": "Motorlu kara taşıtları", "C292": "Karoser ve römork", "C293": "Taşıt parça ve aksesuarları",
    "C301": "Gemi ve tekne", "C302": "Raylı taşıtlar", "C303": "Hava ve uzay taşıtları", "C304": "Askeri taşıtlar",
    "C309": "Diğer ulaşım araçları", "C310": "Mobilya",
    "C321": "Mücevher", "C322": "Müzik aletleri", "C323": "Spor malzemeleri", "C324": "Oyun ve oyuncak",
    "C325": "Tıbbi ve dişçilik araçları", "C329": "Diğer imalat",
    "C1310": "İplik", "C1320": "Dokuma kumaş", "C1330": "Tekstil terbiyesi", "C1391": "Örme kumaş",
    "C1392": "Ev tekstili", "C1393": "Halı ve kilim", "C1394": "Halat ve ip", "C1395": "Dokusuz kumaşlar",
    "C1396": "Teknik tekstiller", "C1399": "Diğer tekstiller",
    "C1411": "Deri giyim", "C1412": "İş kıyafeti", "C1413": "Dış giyim", "C1414": "İç giyim",
    "C1419": "Diğer giyim", "C1431": "Çorap", "C1439": "Örme giyim",
    "C1011": "Kırmızı et", "C1012": "Kümes hayvanı eti", "C1013": "Et ürünleri", "C1020": "Su ürünleri",
    "C1031": "Patates işleme", "C1032": "Meyve ve sebze suyu", "C1039": "Meyve ve sebze işleme",
    "C1041": "Sıvı ve katı yağlar", "C1051": "Süt ürünleri", "C1052": "Dondurma", "C1061": "Değirmencilik",
    "C1062": "Nişasta", "C1071": "Ekmek ve taze pastane", "C1072": "Bisküvi ve kuru pastane",
    "C1073": "Makarna", "C1081": "Şeker", "C1082": "Çikolata ve şekerleme", "C1083": "Çay ve kahve",
    "C1084": "Baharat ve sos", "C1085": "Hazır yemek", "C1086": "Bebek ve diyet gıdaları",
    "C1089": "Diğer gıda", "C1091": "Çiftlik hayvanı yemi", "C1092": "Evcil hayvan yemi",
    "C1101": "Damıtılmış alkollü içkiler", "C1102": "Şarap", "C1105": "Bira", "C1107": "Alkolsüz içecekler",
    "C1511": "Deri tabaklama", "C1512": "Bavul ve çanta", "C1520": "Ayakkabı",
    "C2211": "Lastik", "C2219": "Diğer kauçuk ürünleri", "C2221": "Plastik levha ve boru",
    "C2222": "Plastik ambalaj", "C2223": "Plastik inşaat malzemesi", "C2229": "Diğer plastik ürünler",
    "C2311": "Düz cam", "C2313": "Cam ambalaj ve ev eşyası", "C2331": "Seramik karo", "C2342": "Seramik sağlık gereçleri",
    "C2351": "Çimento", "C2361": "Beton ürünleri", "C2363": "Hazır beton", "C2370": "Mermer ve taş",
    "C2410": "Demir çelik", "C2420": "Çelik boru", "C2442": "Alüminyum", "C2444": "Bakır",
    "C2451": "Demir döküm", "C2453": "Hafif metal döküm",
    "C2511": "Metal yapı", "C2512": "Metal kapı ve pencere", "C2521": "Kalorifer radyatörü ve kazanı",
    "C2550": "Metal dövme ve presleme", "C2562": "Metal işleme", "C2572": "Kilit ve menteşe",
    "C2573": "El aletleri", "C2592": "Hafif metal ambalaj", "C2599": "Diğer metal ürünler",
    "C2711": "Motor, jeneratör, trafo", "C2712": "Elektrik dağıtım ve kontrol cihazı", "C2720": "Akü ve pil",
    "C2732": "Elektrik kablosu", "C2740": "Aydınlatma", "C2751": "Beyaz eşya", "C2752": "Elektriksiz ev aletleri",
    "C2790": "Diğer elektrikli teçhizat", "C2811": "Motor ve türbin", "C2813": "Pompa ve kompresör",
    "C2814": "Musluk ve vana", "C2815": "Rulman ve dişli", "C2822": "Kaldırma ve taşıma ekipmanı",
    "C2825": "Soğutma ve havalandırma", "C2829": "Diğer genel amaçlı makine", "C2830": "Tarım makineleri",
    "C2841": "Metal işleme makineleri", "C2892": "Madencilik ve inşaat makineleri", "C2893": "Gıda makineleri",
    "C2894": "Tekstil makineleri", "C2910": "Motorlu kara taşıtları", "C2920": "Karoser ve treyler",
    "C2932": "Taşıt yan sanayi", "C2931": "Taşıt elektrik ekipmanı", "C3011": "Gemi inşası",
    "C3020": "Raylı taşıtlar", "C3030": "Hava ve uzay araçları", "C3040": "Askeri savaş araçları",
    "C3091": "Motosiklet", "C3092": "Bisiklet", "C3101": "Büro mobilyası", "C3102": "Mutfak mobilyası",
    "C3103": "Yatak", "C3109": "Diğer mobilya",
}
from data import AYLAR_KISA as AYLAR_KISA_
from data import AYLAR as AYLAR_
ADLAR = {**SEKTORLER, "C18": ("Kayıtlı medyanın basılması ve çoğaltılması", "Basım")}


def trk(t: str) -> str:
    """Türkçe küçük harf: İ -> i, I -> ı (str.lower 'İ' harfini bozuk 'i̇' yapar)."""
    return str(t).replace("İ", "i").replace("I", "ı").lower()


def kisa_nace4(c: str, nadi: dict) -> str:
    """NACE 4'lü kodun kısa Türkçe adı (KISA_NACE4, yoksa resmi addan kısaltılmış)."""
    if c in KISA_NACE4:
        return KISA_NACE4[c]
    a_ = nadi.get(c, c)
    a_ = re.split(r" \(|, |; | ile | hariç", a_)[0]
    a_ = a_.replace("Başka yerde sınıflandırılmamış ", "Diğer ").replace("diğer diğer", "diğer")
    for ek in (" imalatı", " üretimi", "nin", "nın", "lerin", "ların"):
        if a_.endswith(ek):
            a_ = a_[: -len(ek)]
    a_ = a_.strip()
    return kisalt({"i": "İ", "ı": "I"}.get(a_[:1], a_[:1].upper()) + a_[1:], 40)


def kisalt(t: str, n: int = 110) -> str:
    t = str(t)
    return t if len(t) <= n else t[:n - 1] + "…"




def hbar(vals: pd.Series, renk_pos: str, renk_neg: str, secili: str | None = None,
         hover: str = "Yıllık") -> go.Figure:
    srt = vals.dropna().sort_values()
    renk = [(renk_pos if v > 0 else renk_neg) for v in srt.values]
    if secili and secili != "C":
        renk = [c if k == secili else c + "66" for k, c in zip(srt.index, renk)]
    fb = go.Figure(go.Bar(
        x=srt.values, y=[ADLAR.get(k, (k, k))[1] for k in srt.index], orientation="h", marker_color=renk,
        text=[pct(v, sign=True) for v in srt.values], textposition="outside",
        textfont=dict(size=10, color=INK), cliponaxis=False,
        customdata=[ADLAR.get(k, (k, k))[0] for k in srt.index],
        hovertemplate="<b>%{customdata}</b><br>" + hover + ": %{x:.1f}<extra></extra>"))
    fb.update_layout(height=max(380, 26 * len(srt)), margin=dict(l=4, r=56, t=6, b=6),
                     paper_bgcolor="rgba(0,0,0,0)", plot_bgcolor="rgba(0,0,0,0)",
                     font=dict(family=FONT, size=11, color=INK), bargap=.38,
                     hoverlabel=dict(bgcolor="#FFFFFF"))
    lo, hi = min(srt.min(), 0), max(srt.max(), 0)
    pad = (hi - lo) * .22
    fb.update_xaxes(visible=False, range=[lo - (pad if lo < 0 else 0), hi + pad])
    fb.update_yaxes(showgrid=False, ticks="")
    return fb

# ---------------------------------------------------------------- türetilmiş seriler
sue = M["sue_imalat"]
sue_y = yoy(sue)
p_sue, v_sue = son_gecerli(sue_y)
yiufe_y, tufe_y, ydufe_y = yoy(M["yiufe_imalat"]), yoy(M["tufe"]), yoy(M["ydufe_imalat"])
kko = M["kko"]
rek = M["rek"]
usd_y = yoy(USD)
sek_y = S.apply(yoy)
son_sek = sek_y.dropna(how="all").iloc[-1].dropna()
son_sek_p = sek_y.dropna(how="all").index[-1]

# ---------------------------------------------------------------- kenar çubuğu
with st.sidebar:
    import os, subprocess, sys
    import tuik as _tuik
    st.markdown("#### Veri")
    gb = guncelleme_bilgisi()
    st.caption(f"En güncel üretim verisi: **{ay(p_sue)}**")
    st.caption(f"EVDS son güncelleme: **{gb.get('evds', '—').replace('T', ' ')}**")
    st.caption(f"TÜİK son güncelleme: **{gb.get('tuik', '—').replace('T', ' ')}**")
    evds_var, tuik_var = bool(os.environ.get("EVDS_API_KEY")), bool(_tuik.api_key())
    st.caption(f"EVDS anahtarı: {'✓' if evds_var else '✗'} · TÜİK anahtarı: {'✓' if tuik_var else '✗'}")
    if evds_var or tuik_var:
        if st.button("Verileri şimdi güncelle", help="EVDS ve TÜİK'ten çeker (3–5 dk sürebilir)"):
            with st.spinner("EVDS ve TÜİK'ten veriler çekiliyor…"):
                r = subprocess.run([sys.executable, "scripts/guncelle.py"], capture_output=True, text=True,
                                   cwd=os.path.dirname(os.path.abspath(__file__)), timeout=900)
            if r.returncode == 0:
                st.cache_data.clear()
                st.rerun()
            else:
                st.error("Güncelleme başarısız.")
                st.code(r.stdout[-1500:] + r.stderr[-1500:])
    else:
        st.info("Verileri yenilemek için `EVDS_API_KEY` ve `TUIK_API_KEY` tanımlayın.", icon="ℹ️")
    for k, v in gb.get("tuik_hatalar", {}).items():
        st.caption(f"TÜİK {k}: {v[:140]}")

# ---------------------------------------------------------------- başlık
st.markdown('<div class="brand">Sektör veri atlası</div>', unsafe_allow_html=True)
(tab_atlas, tab_uretim, tab_ist, tab_tcmb, tab_haber, tab_urun, tab_nace, tab_firma, tab_kod, tab_sunum,
 tab_toplu, tab_veri) = st.tabs(["Atlas", "Üretim ve fiyat", "İstihdam ve ciro", "TCMB", "Haber", "Ürünler",
                                 "NACE 4'lü", "Firmalar", "Kod analizi", "Sunum", "Sunum toplu", "Veri"])

# ================================================================ ATLAS
p_kko, v_kko = son_gecerli(kko)
p_uf, v_uf = son_gecerli(yiufe_y)
p_yd, v_yd = son_gecerli(ydufe_y)
p_rk, v_rk = son_gecerli(rek)
p_us, v_us = son_gecerli(USD)


def _sektor(df: pd.DataFrame | None, fn) -> pd.DataFrame:
    if df is None:
        return pd.DataFrame()
    d = df.drop(columns="C", errors="ignore")
    d = d[[c for c in d.columns if c in ADLAR]]
    return d.apply(fn)


def _yoy12(s: pd.Series) -> pd.Series:
    return yoy(s.rolling(12).sum())


# Atlas göstergeleri: kart, büyük grafik ve sektör haritası aynı tanımdan beslenir.
# merkez=None -> renk ölçeği 0 etrafında (artış/düşüş); "imalat" -> imalat toplamına göre (üstünde/altında)
ATLAS = {
    "uretim": dict(kart="Üretim, yıllık", baslik="Sanayi üretim endeksi, yıllık değişim",
                   seri=sue_y, sektor=_sektor(S, yoy), seviye=False, lim=15, merkez=None,
                   kaynak="TÜİK, sanayi üretim endeksi (takvim etkisinden arındırılmış, 2021=100) · TCMB EVDS üzerinden"),
}
if "ciro" in TS:
    ATLAS["ciro"] = dict(kart="Ciro, yıllık", baslik="Ciro endeksi, yıllık değişim (nominal)",
                         seri=yoy(TS["ciro"]["C"]), sektor=_sektor(TS["ciro"], yoy), seviye=False, lim=20,
                         merkez="imalat",
                         kaynak="TÜİK SDMX, ciro endeksi · takvim etkisinden arındırılmış, 2021=100 · "
                                "renk: imalat toplamına göre")
ATLAS["kapasite"] = dict(kart="Kapasite kullanımı", baslik="Kapasite kullanım oranı",
                         seri=kko, sektor=TS["kko"].copy() if "kko" in TS else pd.DataFrame(), seviye=True,
                         lim=10, merkez="imalat",
                         kaynak="TCMB EVDS, imalat sanayi kapasite kullanım oranı · renk: imalat ortalamasına göre")
if "ihracat" in TS:
    ATLAS["ihracat"] = dict(kart="İhracat ($), 12 ay", baslik="İhracat ($), son 12 ay, bir önceki 12 aya göre",
                            seri=_yoy12(TS["ihracat"]["C"]), sektor=_sektor(TS["ihracat"], _yoy12), seviye=False,
                            lim=15, merkez=None, tutar=TS["ihracat"].rolling(12).sum(),
                            kaynak="TÜİK, ISIC Rev.4'e göre dış ticaret · TCMB EVDS üzerinden · 12 aylık toplam")
if "ithalat" in TS:
    ATLAS["ithalat"] = dict(kart="İthalat ($), 12 ay", baslik="İthalat ($), son 12 ay, bir önceki 12 aya göre",
                            seri=_yoy12(TS["ithalat"]["C"]), sektor=_sektor(TS["ithalat"], _yoy12), seviye=False,
                            lim=15, merkez=None, tutar=TS["ithalat"].rolling(12).sum(),
                            kaynak="TÜİK, ISIC Rev.4'e göre dış ticaret · TCMB EVDS üzerinden · 12 aylık toplam")
if "ucretli_calisan" in TS:
    ATLAS["calisan"] = dict(kart="Ücretli çalışan", baslik="Ücretli çalışan sayısı, yıllık değişim",
                            seri=yoy(TS["ucretli_calisan"]["C"]), sektor=_sektor(TS["ucretli_calisan"], yoy),
                            seviye=False, lim=8, merkez=None, tutar=TS["ucretli_calisan"],
                            tutar_fmt=lambda x: f"{num(x, 0)} kişi", tutar_etiket="Çalışan sayısı",
                            kaynak="TÜİK SDMX, ücretli çalışan istatistikleri · takvim etkisinden arındırılmış")
ATLAS["ufe"] = dict(kart="Yİ-ÜFE, yıllık", baslik="Yurt içi üretici fiyatları, yıllık değişim",
                    seri=yiufe_y, sektor=_sektor(TS.get("yiufe"), yoy), seviye=False, lim=15, merkez="imalat",
                    kaynak="TÜİK, Yİ-ÜFE (2003=100) · renk: imalat toplamına göre")


def _atlas_sec(k: str) -> None:
    st.session_state["atlas_sec"] = k


def _atlas_sektor(kod: str) -> None:
    st.session_state["atlas_sektor"] = kod


def atlas_seri(k: str, kod: str) -> pd.Series | None:
    """Gösterge k'nın seçili sektördeki (kod) serisi; C = imalat toplamı."""
    g = ATLAS[k]
    if kod == "C":
        return g["seri"]
    s_ = g["sektor"].get(kod) if not g["sektor"].empty else None
    return s_ if s_ is not None and s_.notna().any() else None


def atlas_tutar(k: str, kod: str, donem=None) -> float | None:
    """Dış ticaret kartları için son 12 ay toplamı (bin $); yoksa None."""
    t = ATLAS[k].get("tutar")
    if t is None or kod not in t:
        return None
    s_ = t[kod].dropna()
    if s_.empty:
        return None
    return float(s_.get(donem, np.nan)) if donem is not None else float(s_.iloc[-1])


def mn_usd(bin_usd: float) -> str:
    return f"{num(bin_usd / 1000, 0)} mn $"


def tutar_txt(k: str, x: float) -> str:
    """Kartlardaki tutar satırı: dış ticarette mn $, ücretli çalışanda kişi sayısı."""
    return ATLAS[k].get("tutar_fmt", mn_usd)(x)


def kpi_pptx(k: str, ser: pd.Series, kod: str, sec: bool, ek: str = "", kart: str | None = None,
             donem: str | None = None) -> tuple:
    """KPI kartının PPTX karşılığı: (etiket, değer, not, son 48 ay seri, renk, seçili).
    kart/donem: kartın başlığı ve dönem yazısı (verilmezse göstergenin kendi başlığı ve son ay)."""
    g = ATLAS[k]
    p_k, last = son_gecerli(ser)
    ay = (lambda _p: donem) if donem else globals()["ay"]
    color = TEAL if (g["seviye"] or last >= 0) else RED
    k_tut = atlas_tutar(k, kod, p_k)
    if k_tut is not None and not np.isnan(k_tut):   # ek: düz metin, aynı satırda tarihle (kart taşmasın)
        not_ = f"<b>{tutar_txt(k, k_tut)}</b><br>" + (f"{ek}, {ay(p_k)}" if ek else ay(p_k))
    else:
        not_ = ay(p_k)
    v = ser.dropna().values[-48:]
    if len(v) > 2:
        lo, hi = np.percentile(v, 2), np.percentile(v, 98)
        v = np.clip(v, lo, hi)
    return (kart or g["kart"], kpi_val(last), not_, list(v), color, sec)


def kpi_kart(k: str, ser: pd.Series, kod: str, sec: bool, ek: str = "", kart: str | None = None,
             donem: str | None = None) -> str:
    """Atlas KPI kartının HTML'i (Atlas şeridi ve Sunum slaytı ortak kullanır)."""
    g = ATLAS[k]
    p_k, last = son_gecerli(ser)
    ay = (lambda _p: donem) if donem else globals()["ay"]
    color = TEAL if (g["seviye"] or last >= 0) else RED
    vcls = "neg" if color == RED else "pos"
    k_tut = atlas_tutar(k, kod, p_k)
    not_ = f"<b>{tutar_txt(k, k_tut)}</b>{ek}<br>{ay(p_k)}" if k_tut is not None and not np.isnan(k_tut) else ay(p_k)
    return (f'<div class="kpi{" sel" if sec else ""}"><div class="l">{kart or g["kart"]}</div>'
            f'<div class="v {vcls}">{kpi_val(last)}</div>{sparkline(ser, color)}'
            f'<div class="n">{not_}</div></div>')


with tab_atlas:
    _ust = sunum_basla("atlas")
    sek_kod = st.session_state.get("atlas_sektor", "C")
    mevcut = {k: atlas_seri(k, sek_kod) for k in ATLAS}
    mevcut = {k: v for k, v in mevcut.items() if v is not None}
    if not mevcut:  # bu sektörde hiç veri yoksa toplama dön
        sek_kod, mevcut = "C", {k: ATLAS[k]["seri"] for k in ATLAS}
    secili = st.session_state.get("atlas_sec", "uretim")
    if secili not in mevcut:
        secili = next(iter(mevcut))
    A = ATLAS[secili]
    A_seri = mevcut[secili]
    a_p, a_v = son_gecerli(A_seri)
    a_once = A_seri.get(a_p - 12, np.nan)
    a_fark = a_v - a_once
    if sek_kod == "C":
        s_ad, s_alt = "İmalat sanayii", "Bölüm C · imalat, toplam"
    else:
        s_ad = ADLAR[sek_kod][0]
        s_alt = f"NACE {sek_kod} · {ADLAR[sek_kod][1]}"

    l, r = st.columns([1, 1.15], gap="large")
    with l:
        if A["seviye"]:
            buyuk = f'<div class="big neu"><span class="p">%</span>{num(a_v)}</div>'
        else:
            buyuk = big_pct(a_v, "neg" if a_v < 0 else "pos")
        boy = "" if len(s_ad) < 22 else ' style="font-size:1.5rem"'
        st.markdown(f'<div class="eyebrow" lang="tr">Aylık sanayi göstergeleri</div>'
                    f'<div class="hero"{boy}>{s_ad}</div>'
                    f'<div class="sub">{s_alt}</div>'
                    f'<p style="margin:1.4rem 0 .2rem 0;font-weight:600;font-size:.92rem">{A["baslik"]}</p>' + buyuk,
                    unsafe_allow_html=True)
        once_txt = pct(a_once) if not np.isnan(a_once) else "—"
        fark_txt = "" if np.isnan(a_fark) else \
            f' · <b class="{cls(a_fark)}">{num(a_fark, 1) if a_fark < 0 else "+" + num(a_fark)} puan</b>'
        st.markdown(f'<div class="sub" style="margin-top:.8rem">{ay(a_p)} · bir yıl önce '
                    f'<b style="color:{INK}">{once_txt}</b>{fark_txt}</div>', unsafe_allow_html=True)
        a_tut = atlas_tutar(secili, sek_kod, a_p)
        if a_tut is not None and not np.isnan(a_tut):
            a_tut0 = atlas_tutar(secili, sek_kod, a_p - 12)
            onceki = (f" · bir yıl önce {tutar_txt(secili, a_tut0)}"
                      if a_tut0 is not None and not np.isnan(a_tut0) else "")
            st.markdown(f'<div style="margin-top:.5rem;font-size:.95rem">{A.get("tutar_etiket", "Son 12 ay toplamı")} '
                        f'<b style="font-weight:700;font-size:1.25rem;color:{NAVY}">{tutar_txt(secili, a_tut)}</b>'
                        f'<span class="sub" style="white-space:nowrap">{onceki}</span></div>', unsafe_allow_html=True)
        if sek_kod != "C":
            st.button("← İmalat sanayii (toplam)", key="atlas_geri", on_click=_atlas_sektor, args=("C",))
    with r:
        st.markdown(f'<div class="sub" style="text-align:right">● Veri {ay(a_p)} · TÜİK, TCMB</div>',
                    unsafe_allow_html=True)
        f = line_chart([(A["kart"], A_seri["2021-07":], NAVY)], h=320, fill=not A["seviye"])
        if A["seviye"]:
            f.update_yaxes(tickformat=".0f")
        st.plotly_chart(f, width="stretch", config=CFG, key=f"atlas_grafik_{secili}_{sek_kod}")

    # KPI şeridi: her kart tıklanabilir; seçili sektörün serileri
    cols = st.columns(len(mevcut), gap="small")
    for c, (k, ser) in zip(cols, mevcut.items()):
        with c.container(key=f"kpi_{k}"):
            st.markdown(kpi_kart(k, ser, sek_kod, k == secili), unsafe_allow_html=True)
            st.button(ATLAS[k]["kart"], key=f"kpib_{k}", on_click=_atlas_sec, args=(k,))

    # Sektör haritası: seçili göstergeye göre; karoya tıklanınca Atlas o sektöre geçer
    section("01", "Sektör haritası")
    sek = A["sektor"].dropna(how="all")
    if sek.empty:
        st.caption("Bu gösterge için sektör kırılımı yok.")
    else:
        sp = sek.index[-1]
        son = sek.loc[sp].dropna()
        toplam = A["seri"].get(sp, ATLAS[secili]["seri"].dropna().iloc[-1])
        merkez = toplam if A["merkez"] == "imalat" else 0.0
        aa, bb = st.columns([2, 1])
        aa.markdown(f'<div class="secd">{A["baslik"]} · {ay(sp)} · ayrıntı için bir sektöre tıklayın</div>',
                    unsafe_allow_html=True)
        if A["merkez"] == "imalat":
            bb.markdown('<div class="legend">imalatın altında <div class="bar"></div> üstünde</div>',
                        unsafe_allow_html=True)
        else:
            bb.markdown('<div class="legend">düşüş <div class="bar"></div> artış</div>', unsafe_allow_html=True)
        fmt = (lambda v: pct(v)) if A["seviye"] else (lambda v: pct(v, sign=True))
        karolar = [("C", "C · toplam", "İmalat sanayii", toplam)] + [
            (code, code, ADLAR[code][1], val)
            for code, val in son.sort_index(key=lambda i: i.str[1:].astype(int)).items()]
        for i in range(0, len(karolar), 4):
            satir = st.columns(4, gap="small")
            for c, (code, etiket, ad_, val) in zip(satir, karolar[i:i + 4]):
                secik = " tot" if code == sek_kod else ""
                t_tut = atlas_tutar(secili, code, sp)
                t_ek = (f'<div class="n" style="font-size:.74rem;opacity:.75">{tutar_txt(secili, t_tut)}</div>'
                        if t_tut is not None and not np.isnan(t_tut) else "")
                with c.container(key=f"tile_{code}"):
                    st.markdown(f'<div class="tile{secik}" style="background:{div_color(val - merkez, A["lim"])}">'
                                f'<div class="c">{etiket}</div><div class="t">{ad_}</div>'
                                f'<div class="v">{fmt(val)}</div>{t_ek}</div>', unsafe_allow_html=True)
                    st.button(ad_, key=f"tileb_{code}", on_click=_atlas_sektor, args=(code,))
        src(A["kaynak"])
    sunum_dugme(_ust, "atlas", "Atlas", s_ad if sek_kod != "C" else "İmalat sanayii", hepsi=True)

# ================================================================ ÜRETİM VE FİYAT
with tab_uretim:
    _ust = sunum_basla("uretim")
    secenek = ["C · İmalat sanayii (toplam)"] + [f"{k} · {v[0]}" for k, v in SEKTORLER.items()]
    c1, c2 = st.columns([3, 1])
    senkron("uretim_sektor", secenek, lambda c: next((o for o in secenek if o.startswith(c + " ·")), None))
    secim = c1.selectbox("Sektör", secenek, index=0, key="uretim_sektor")
    kod = secim.split(" · ")[0]
    ad = "İmalat sanayii" if kod == "C" else SEKTORLER[kod][0]
    endeks = sue if kod == "C" else S[kod]
    ey = yoy(endeks)
    pe, ve = son_gecerli(ey)

    hl, hr = st.columns([1, 1.6], gap="large")
    with hl:
        _bas = ad if len(ad) < 28 else SEKTORLER[kod][1]
        _boy = "" if len(_bas) < 16 else ' style="font-size:1.5rem"'
        st.markdown(f'<div class="eyebrow" lang="tr">Üretim ve fiyat</div><div class="hero"{_boy}>{_bas}</div>'
                    f'<p style="margin:1rem 0 .2rem 0;font-weight:600;font-size:.88rem">Sanayi üretimi, yıllık değişim · {ay(pe)}</p>'
                    + big_pct(ve, "neg" if ve < 0 else "pos"), unsafe_allow_html=True)
        if kod != "C":
            v_im = sue_y.get(pe, np.nan)
            st.markdown(f'<div class="sub" style="margin-top:.6rem">Karşılaştırma: imalat sanayii '
                        f'<b class="{cls(v_im)}">{pct(v_im, sign=True)}</b> · fark '
                        f'<b class="{cls(ve - v_im)}" style="white-space:nowrap">{num(ve - v_im) if ve - v_im < 0 else "+" + num(ve - v_im)} puan</b></div>',
                        unsafe_allow_html=True)
    with hr:
        yon = "geriliyor" if ve < 0 else "artıyor"
        fiy = ("altında" if v_uf < son_gecerli(tufe_y)[1] else "üzerinde")
        ihr = "hızlı" if v_yd > v_uf else "yavaş"
        st.markdown(f'<p class="lead" style="margin-top:2.6rem">Üretim bir yıl önceye göre {yon}. '
                    f'İmalat üretici fiyatları tüketici enflasyonunun (TÜFE {pct(son_gecerli(tufe_y)[1])}) '
                    f'{fiy} artıyor; yurt dışı satış fiyatları yurt içinden {ihr} yükseliyor.</p>',
                    unsafe_allow_html=True)
    stats([("Yİ-ÜFE imalat, yıllık", pct(v_uf), f"{ay(p_uf)} · yurt içi üretici fiyatı"),
           ("YD-ÜFE imalat, yıllık", pct(v_yd), f"{ay(p_yd)} · yurt dışı satış fiyatı (TL)"),
           ("TÜFE, yıllık", pct(son_gecerli(tufe_y)[1]), ay(son_gecerli(tufe_y)[0])),
           ("Kapasite kullanımı", pct(v_kko), ay(p_kko))])

    # 01 üretim
    yonfiil = "azaldı" if ve < 0 else "arttı"
    section("01", "Sanayi üretim endeksi",
            f"{ay(pe)} itibarıyla imalat sanayiinde üretim geçen yılın aynı ayına göre "
            f"{pct(abs(ve))} {yonfiil}." if kod == "C" else
            f"{ay(pe)} itibarıyla {trk(ad)} sektöründe üretim geçen yılın aynı ayına göre {pct(abs(ve))} {yonfiil}.")
    gor = st.segmented_control("Görünüm", ["Yıllık %", "12 ay ortalama, yıllık %", "Endeks"],
                               default="Yıllık %", label_visibility="collapsed", key="g1")
    ort12 = ey.rolling(12).mean()
    son3 = ey.dropna().iloc[-3:].mean() - ey.dropna().iloc[-6:-3].mean()
    st_items = [("Bir yıl önce", pct(ey.get(pe - 12, np.nan)), ay(pe - 12)),
                ("Son 12 ay ortalaması", pct(ort12.dropna().iloc[-1]) if ort12.notna().any() else "—", ""),
                ("Son 3 ay, önceki 3 aya göre", f'<span class="{cls(son3)}">{num(son3) if son3 < 0 else "+" + num(son3)} puan</span>', "ortalamalar")]
    karsi = kod != "C"
    if karsi:
        st_items.append(("İmalat sanayii", pct(sue_y.get(pe, np.nan), sign=True),
                         f"{ay(pe)} · 12 ay ort. {pct(sue_y.rolling(12).mean().get(pe, np.nan))}"))
    stats(st_items)
    if gor == "Endeks":
        f = line_chart([(f"{SEKTORLER[kod][1] if karsi else 'Endeks'} (2021=100)", endeks, NAVY)]
                       + ([("İmalat sanayii (2021=100)", sue, IMALAT_RENK)] if karsi else []), pctaxis=False)
    elif gor == "12 ay ortalama, yıllık %":
        f = line_chart([("12 ay ortalama, yıllık %", ort12, NAVY)]
                       + ([("İmalat sanayii, 12 ay ort.", sue_y.rolling(12).mean(), IMALAT_RENK)] if karsi else []))
    else:
        f = line_chart([("Yıllık %", ey, NAVY), ("12 ay ortalama", ort12, OCHRE)]
                       + ([("İmalat sanayii, yıllık %", sue_y, IMALAT_RENK)] if karsi else []))
    grafik(f, width="stretch", config=CFG)
    src("TÜİK, sanayi üretim endeksi · takvim etkisinden arındırılmış"
        + (" · kesikli çizgi: imalat sanayii toplamı" if karsi else ""))
    with st.expander("Veri tablosu"):
        st.dataframe(pd.DataFrame({"Endeks": endeks, "Yıllık %": ey.round(1), "12 ay ort. %": ort12.round(1)})
                     .dropna(how="all").iloc[::-1].rename(index=str), width="stretch")

    if kod == "C":
        # 02 sektörler
        n_art = int((son_sek > 0).sum())
        en_y, en_d = son_sek.idxmax(), son_sek.idxmin()
        section("02", "Sektörler",
                f"{ay(son_sek_p)} itibarıyla {len(son_sek)} sektörden {n_art} tanesinde üretim bir yıl öncesine göre arttı. "
                f"En güçlü artış {SEKTORLER[en_y][0]} ({pct(son_sek[en_y], sign=True)}), en sert düşüş "
                f"{SEKTORLER[en_d][0]} ({pct(son_sek[en_d])}) sektöründe.")
        bl, br = st.columns(2, gap="large")
        with bl:
            st.markdown(f'<div class="eyebrow" lang="tr" style="margin:.4rem 0">Üretim, yıllık değişim · {ay(son_sek_p)}</div>',
                        unsafe_allow_html=True)
            grafik(hbar(son_sek, TEAL, RED, kod), width="stretch", config=CFG)
        with br:
            if "yiufe" in TS:
                uf = TS["yiufe"].drop(columns="C", errors="ignore").apply(yoy)
                uf_p = uf.dropna(how="all").index[-1]
                st.markdown(f'<div class="eyebrow" lang="tr" style="margin:.4rem 0">Üretici fiyatları, yıllık · {ay(uf_p)}</div>',
                            unsafe_allow_html=True)
                grafik(hbar(uf.loc[uf_p], OCHRE, TEAL, kod, "Yİ-ÜFE yıllık"), width="stretch", config=CFG)
            else:
                st.caption("Sektörel üretici fiyatları için TÜİK verisi yok (`scripts/guncelle.py --tuik`).")

        # ısı haritası
        st.markdown('<p style="font-weight:600;margin-top:1rem">Üretimin yıllık değişimi, son 24 ay</p>',
                    unsafe_allow_html=True)
        hm = sek_y.dropna(how="all").iloc[-24:]
        order = son_sek.sort_values(ascending=False).index
        z = hm[order].T.values
        fh = go.Figure(go.Heatmap(
            z=np.clip(z, -30, 30), x=[ay_kisa(p) for p in hm.index], y=[SEKTORLER[k][1] for k in order],
            customdata=z, colorscale=[[0, RED], [.5, NOTR], [1, TEAL]], zmid=0, zmin=-30, zmax=30,
            xgap=2, ygap=2, hovertemplate="%{y} · %{x}<br>%{customdata:.1f}%<extra></extra>",
            colorbar=dict(thickness=8, len=.8, ticksuffix="%", outlinewidth=0)))
        fh.update_layout(height=640, margin=dict(l=4, r=4, t=6, b=6), paper_bgcolor="rgba(0,0,0,0)",
                         plot_bgcolor="rgba(0,0,0,0)", font=dict(family=FONT, size=10.5, color=INK))
        fh.update_yaxes(autorange="reversed", ticks="")
        fh.update_xaxes(ticks="", tickangle=0, nticks=8)
        grafik(fh, width="stretch", config=CFG)
        src("TÜİK, sanayi üretim endeksi · renk ölçeği ±%30'da kesildi")
    else:
        # 02 alt sektörler (NACE 4'lü): üretim, üretici fiyatları, son 24 ay
        N4_, NADI4 = load_nace34(_SURUM)
        alt = [c for c in N4_.columns if len(c) == 5 and c.startswith(kod)] if not N4_.empty else []
        if not alt:
            section("02", "Alt sektörler", "Bu sektör için alt sektör (NACE 4'lü) üretim verisi yok.")
        else:
            def kisa_ad(c: str) -> str:
                return kisa_nace4(c, NADI4)

            a_y = N4_[alt].apply(yoy)
            a_p = a_y.dropna(how="all").index[-1]
            a_son = a_y.loc[a_p].dropna()
            a_12 = a_y.rolling(12).mean().loc[a_p]
            # satış payları: sanayi ürün istatistikleri, son yıl
            U_ = load_urun6(_SURUM)   # 6 haneli (CPA) düzey
            pay = pd.Series(dtype=float)
            if U_ is not None:
                sy_ = [c for c in U_.deger.columns if U_.deger[c].notna().any()][-1]
                bi_ = U_.bilgi[U_.bilgi["nace"] == kod]
                sat = U_.deger.loc[bi_.index, sy_].groupby(bi_["nace4"]).sum()
                pay = sat / sat.sum() * 100 if sat.sum() > 0 else pay
            # üretici fiyatları (4'lü)
            uf34 = TS.get("yiufe34")
            yd34 = TS.get("ydufe34")
            uf_son = pd.Series(dtype=float)
            if uf34 is not None:
                uf_k = uf34[[c for c in uf34.columns if c in alt]].apply(yoy)
                if not uf_k.dropna(how="all").empty:
                    uf_p4 = uf_k.dropna(how="all").index[-1]
                    uf_son = uf_k.loc[uf_p4].dropna()
            yd_son = pd.Series(dtype=float)
            if yd34 is not None:
                yd_k = yd34[[c for c in yd34.columns if c in alt]].apply(yoy)
                if not yd_k.dropna(how="all").empty:
                    yd_son = yd_k.loc[yd_k.dropna(how="all").index[-1]].dropna()

            n_art = int((a_son > 0).sum())
            ac = (f"{ay(a_p)} itibarıyla {len(a_son)} alt sektörden {n_art} tanesinde üretim bir yıl öncesine göre arttı. "
                  f"En güçlü artış {kisa_ad(a_son.idxmax())} ({pct(a_son.max(), sign=True)}), en sert düşüş "
                  f"{kisa_ad(a_son.idxmin())} ({pct(a_son.min(), sign=True)}) alt sektöründe.")
            pay_v = pay.reindex(a_son.index).dropna()
            if len(pay_v):
                eb = pay_v.idxmax()
                ac += (f" Satışların %{num(pay_v.max(), 0)} kadarını oluşturan en büyük alt sektör {kisa_ad(eb)}; "
                       f"burada üretim {pct(a_son[eb], sign=True)}, son on iki ayın ortalaması "
                       f"{pct(a_12.get(eb, np.nan), sign=True)}.")
            if len(uf_son):
                ac += (f" Üretici fiyatlarında en hızlı artış {kisa_ad(uf_son.idxmax())} ({pct(uf_son.max())}), "
                       f"en yavaş {kisa_ad(uf_son.idxmin())} ({pct(uf_son.min())}).")
            section("02", "Alt sektörler", ac)

            def alt_bar(vals: pd.Series, alt_satir: dict, renk_pos: str, renk_neg: str, imza: bool) -> go.Figure:
                srt = vals.sort_values()
                etiket = [f"{kisa_ad(c)}<br><span style='font-size:10px;color:{MUTED}'>{alt_satir.get(c, '')}</span>"
                          for c in srt.index]
                fb_ = go.Figure(go.Bar(
                    x=srt.values, y=etiket, orientation="h",
                    marker_color=[renk_pos if v >= 0 else renk_neg for v in srt.values],
                    text=[pct(v, sign=imza) for v in srt.values], textposition="outside",
                    textfont=dict(size=11, color=INK), cliponaxis=False,
                    customdata=[NADI4.get(c, c) for c in srt.index],
                    hovertemplate="<b>%{customdata}</b><br>%{x:.1f}%<extra></extra>"))
                lo_, hi_ = min(srt.min(), 0), max(srt.max(), 0)
                pad_ = (hi_ - lo_) * .3 or 1
                fb_.update_layout(height=max(260, 62 * len(srt)), margin=dict(l=4, r=56, t=6, b=6),
                                  paper_bgcolor="rgba(0,0,0,0)", plot_bgcolor="rgba(0,0,0,0)",
                                  font=dict(family=FONT, size=12, color=INK), bargap=.55,
                                  hoverlabel=dict(bgcolor="#FFFFFF"))
                fb_.update_xaxes(visible=False, range=[lo_ - (pad_ * 1.6 if lo_ < 0 else pad_ * .15), hi_ + pad_])
                fb_.update_yaxes(showgrid=False, ticks="")
                return fb_

            bl, br = st.columns(2, gap="large")
            with bl:
                st.markdown(f'<div class="eyebrow" lang="tr" style="margin:.4rem 0">Üretim, yıllık değişim · {ay(a_p)}</div>',
                            unsafe_allow_html=True)
                alt_s = {c: (f"satışların %{num(pay.get(c), 0)} · " if c in pay.index else "")
                         + f"12 ay ort. {pct(a_12.get(c, np.nan), sign=True)}" for c in a_son.index}
                grafik(alt_bar(a_son, alt_s, TEAL, RED, True), width="stretch", config=CFG)
            with br:
                if len(uf_son):
                    st.markdown(f'<div class="eyebrow" lang="tr" style="margin:.4rem 0">Üretici fiyatları, yıllık · '
                                f'{ay(uf_p4)}</div>', unsafe_allow_html=True)
                    alt_f = {c: f"yurt dışı satış fiyatı {pct(yd_son[c])}" for c in uf_son.index if c in yd_son.index}
                    grafik(alt_bar(uf_son, alt_f, OCHRE, TEAL, False), width="stretch", config=CFG)
                else:
                    st.caption("Bu alt sektörler için üretici fiyat endeksi yayımlanmıyor.")

            # alt sektörlerin son 24 ayı
            st.markdown('<p style="font-weight:600;margin-top:1rem">Üretimin yıllık değişimi, son 24 ay</p>',
                        unsafe_allow_html=True)
            hm4 = a_y.dropna(how="all").iloc[-24:]
            order4 = a_son.sort_values(ascending=False).index
            z4 = hm4[order4].T.values
            fh4 = go.Figure(go.Heatmap(
                z=np.clip(z4, -20, 20), x=[ay(p) for p in hm4.index], y=[kisa_ad(c) for c in order4],
                customdata=z4, colorscale=[[0, RED], [.5, NOTR], [1, TEAL]], zmid=0, zmin=-20, zmax=20,
                xgap=2, ygap=2, hovertemplate="%{y} · %{x}<br>%{customdata:.1f}%<extra></extra>",
                colorbar=dict(thickness=8, len=.8, ticksuffix="%", outlinewidth=0)))
            fh4.update_layout(height=max(240, 60 * len(order4) + 60), margin=dict(l=4, r=4, t=6, b=6),
                              paper_bgcolor="rgba(0,0,0,0)", plot_bgcolor="rgba(0,0,0,0)",
                              font=dict(family=FONT, size=11, color=INK))
            fh4.update_yaxes(autorange="reversed", ticks="")
            fh4.update_xaxes(ticks="", tickangle=0, nticks=8)
            grafik(fh4, width="stretch", config=CFG)
            src("TÜİK, sanayi üretim endeksi (NACE 4'lü) ve üretici fiyat endeksi; satış payları: sanayi ürün "
                "istatistikleri · renk ölçeği ±%20'de kesildi")

    # 03 fiyatlar
    yi_s, yd_s = M["yiufe_imalat"], M["ydufe_imalat"]
    if kod != "C" and "yiufe" in TS and kod in TS["yiufe"]:
        yi_s = TS["yiufe"][kod]
        yd_s = TS["ydufe"][kod] if "ydufe" in TS and kod in TS["ydufe"] else yd_s
    yiufe_y, ydufe_y = yoy(yi_s), yoy(yd_s)
    p_uf, v_uf = son_gecerli(yiufe_y)
    gap = v_uf - son_gecerli(tufe_y)[1]
    yer = "imalat sanayiinde" if kod == "C" else f"{trk(ad)} sektöründe"
    section("03", "Üretici fiyatları",
            f"{ay(p_uf)} itibarıyla {yer} yurt içi üretici fiyatları geçen yılın aynı ayına göre {pct(v_uf)} arttı.")
    gor3 = st.segmented_control("Görünüm", ["Yıllık %", "Endeks"], default="Yıllık %",
                                label_visibility="collapsed", key="g3")
    stats([("Bir yıl önce", pct(yiufe_y.get(p_uf - 12, np.nan)), ay(p_uf - 12)),
           ("Son 12 ay ortalaması", pct(yiufe_y.rolling(12).mean().dropna().iloc[-1]), ""),
           ("TÜFE ile fark", f'<span class="{cls(-gap)}">{num(gap) if gap < 0 else "+" + num(gap)} puan</span>',
            f"TÜFE (genel) {pct(son_gecerli(tufe_y)[1])}")]
          + ([("İmalat sanayii Yİ-ÜFE", pct(yoy(M["yiufe_imalat"]).get(p_uf, np.nan)), ay(p_uf))] if karsi else []))
    if gor3 == "Endeks":
        f = line_chart([("Yİ-ÜFE (2003=100)", yi_s, NAVY),
                        ("TÜFE genel (2003=100)", M["tufe"], OCHRE)]
                       + ([("İmalat sanayii Yİ-ÜFE (2003=100)", M["yiufe_imalat"], IMALAT_RENK)] if karsi else []),
                       pctaxis=False)
    else:
        f = line_chart([("Yİ-ÜFE", yiufe_y, NAVY), ("TÜFE genel", tufe_y, OCHRE),
                        ("YD-ÜFE", ydufe_y, "#7F7F7F")]
                       + ([("İmalat sanayii Yİ-ÜFE", yoy(M["yiufe_imalat"]), IMALAT_RENK)] if karsi else []))
    grafik(f, width="stretch", config=CFG)
    src("TÜİK, Yİ-ÜFE (2003=100), YD-ÜFE (2010=100), TÜFE (2003=100)")

    # 04 dış ticaret
    if "ihracat" in TS and "ithalat" in TS and kod in TS["ihracat"]:
        ex, im = TS["ihracat"][kod].dropna(), TS["ithalat"][kod].dropna()
        ex12, im12 = ex.rolling(12).sum(), im.rolling(12).sum()
        ex12y, im12y = yoy(ex12), yoy(im12)
        pdt = ex.index[-1]
        kap = ex12.iloc[-1] / im12.iloc[-1] * 100
        section("04", "Dış ticaret",
                f"Son 12 ayda ({ay(pdt)} itibarıyla) {yer} ihracat {num(ex12.iloc[-1] / 1e6, 1)} milyar $, "
                f"ithalat {num(im12.iloc[-1] / 1e6, 1)} milyar $. İhracat bir önceki 12 aya göre "
                f"{pct(ex12y.iloc[-1], sign=True)} değişti; ihracatın ithalatı karşılama oranı {pct(kap, 0)}.")
        stats([("İhracat, son 12 ay", f"{num(ex12.iloc[-1] / 1e6, 1)} mlr $", pct(ex12y.iloc[-1], sign=True) + " yıllık"),
               ("İthalat, son 12 ay", f"{num(im12.iloc[-1] / 1e6, 1)} mlr $", pct(im12y.iloc[-1], sign=True) + " yıllık"),
               ("Dış ticaret dengesi", f"{num((ex12.iloc[-1] - im12.iloc[-1]) / 1e6, 1)} mlr $", "son 12 ay"),
               ("Karşılama oranı", pct(kap, 0), "ihracat / ithalat")])
        g4 = st.segmented_control("Görünüm", ["12 aylık toplam, yıllık %", "12 aylık toplam (mlr $)", "Aylık (mlr $)"],
                                  default="12 aylık toplam, yıllık %", label_visibility="collapsed", key="g4")
        if g4 == "12 aylık toplam (mlr $)":
            f = line_chart([("İhracat", ex12["2015":] / 1e6, TEAL), ("İthalat", im12["2015":] / 1e6, RED)],
                           pctaxis=False, clip=False)
        elif g4 == "Aylık (mlr $)":
            f = line_chart([("İhracat", ex["2015":] / 1e6, TEAL), ("İthalat", im["2015":] / 1e6, RED)],
                           pctaxis=False, clip=False)
        else:
            ex_im = yoy(TS["ihracat"]["C"].rolling(12).sum())
            f = line_chart([("İhracat", ex12y["2015":], TEAL), ("İthalat", im12y["2015":], RED)]
                           + ([("İmalat sanayii ihracatı", ex_im["2015":], IMALAT_RENK)] if karsi else []))
        grafik(f, width="stretch", config=CFG)
        exa = TS["ihracat"].drop(columns="C", errors="ignore")
        exa12 = exa.rolling(12).sum()
        g12 = yoy(exa12).iloc[-1]
        pay = (exa12.iloc[-1] / TS["ihracat"]["C"].rolling(12).sum().iloc[-1] * 100)
        c_l, c_r = st.columns(2, gap="large")
        with c_l:
            st.markdown(f'<div class="eyebrow" lang="tr" style="margin:.4rem 0">İhracat, son 12 ay, yıllık · {ay(pdt)}</div>',
                        unsafe_allow_html=True)
            grafik(hbar(g12, TEAL, RED, kod, "12 ay yıllık"), width="stretch", config=CFG)
        with c_r:
            st.markdown(f'<div class="eyebrow" lang="tr" style="margin:.4rem 0">İmalat ihracatındaki pay · son 12 ay</div>',
                        unsafe_allow_html=True)
            fp = hbar(pay, NAVY, NAVY, kod, "Pay")
            fp.update_traces(text=[pct(v) for v in pay.dropna().sort_values().values])
            grafik(fp, width="stretch", config=CFG)
        src("TÜİK, genel ticaret sistemine göre dış ticaret, ISIC Rev.4 · TCMB EVDS üzerinden · bin ABD doları")

        # yıllık değişim: tam yıllar, yılbaşından bu yana, son ay
        def yillik_degisim(m: pd.Series, ilk_yil: int = 2019) -> pd.Series:
            m = m.dropna()
            son_p = m.index[-1]
            yil = m.groupby(m.index.year).agg(["sum", "size"])
            tam = yil[yil["size"] == 12]["sum"]
            out = {}
            for y in tam.index:
                if y >= ilk_yil and (y - 1) in tam.index:
                    out[str(y)] = (tam[y] / tam[y - 1] - 1) * 100
            if son_p.month < 12:
                bu = m[(m.index.year == son_p.year)].sum()
                once = m[(m.index.year == son_p.year - 1) & (m.index.month <= son_p.month)].sum()
                if once > 0:
                    out[f"{son_p.year} Ocak – {AYLAR_[son_p.month - 1]}"] = (bu / once - 1) * 100
            onceki = m.get(son_p - 12, np.nan)
            out[f"{son_p.year} {AYLAR_[son_p.month - 1]}"] = (m[son_p] / onceki - 1) * 100
            return pd.Series(out)

        def degisim_bar(v: pd.Series, renk_pos: str) -> go.Figure:
            fy = go.Figure(go.Bar(x=v.values, y=list(v.index), orientation="h",
                                  marker_color=[renk_pos if x_ >= 0 else RED for x_ in v.values],
                                  text=[pct(x_, sign=True) for x_ in v.values], textposition="outside",
                                  textfont=dict(size=11, color=INK), cliponaxis=False,
                                  hovertemplate="%{y}: %{x:.1f}%<extra></extra>"))
            lo_, hi_ = min(v.min(), 0), max(v.max(), 0)
            pad_ = (hi_ - lo_) * .25 or 1
            fy.update_layout(height=40 * len(v) + 40, margin=dict(l=4, r=56, t=6, b=6),
                             paper_bgcolor="rgba(0,0,0,0)", plot_bgcolor="rgba(0,0,0,0)",
                             font=dict(family=FONT, size=12, color=INK), bargap=.5)
            fy.update_xaxes(visible=False, range=[lo_ - (pad_ if lo_ < 0 else 0), hi_ + pad_])
            fy.update_yaxes(showgrid=False, ticks="", autorange="reversed")  # en eski yıl üstte
            return fy

        st.markdown('<p style="font-weight:600;margin-top:1.4rem">Yıllık değişim: yıl, yılbaşından bu yana, son ay</p>',
                    unsafe_allow_html=True)
        y_l, y_r = st.columns(2, gap="large")
        with y_l:
            st.markdown('<div class="eyebrow" lang="tr" style="margin:.4rem 0">İhracat ($)</div>', unsafe_allow_html=True)
            grafik(degisim_bar(yillik_degisim(ex), TEAL), width="stretch", config=CFG)
        with y_r:
            st.markdown('<div class="eyebrow" lang="tr" style="margin:.4rem 0">İthalat ($)</div>', unsafe_allow_html=True)
            grafik(degisim_bar(yillik_degisim(im), OCHRE), width="stretch", config=CFG)
        src("TÜİK, ekonomik faaliyetlere göre dış ticaret (ISIC Rev.4), TCMB EVDS üzerinden · yıllık toplamlar, "
            "geçen yılın aynı dönemine göre")
    sunum_dugme(_ust, "uretim", "Üretim ve fiyat", ad)

# ================================================================ İSTİHDAM VE CİRO (TÜİK SDMX)
def seri_bolumu(no: str, baslik: str, s_: pd.Series, yer: str, fiil: str, kaynak: str, key: str,
                endeks_adi: str = "Endeks", endeks_var: bool = True) -> None:
    sy = yoy(s_)
    p_, v_ = son_gecerli(sy)
    section(no, baslik, f"{ay(p_)} itibarıyla {yer} {fiil} geçen yılın aynı ayına göre "
                        f"{pct(abs(v_))} {'azaldı' if v_ < 0 else 'arttı'}.")
    secenek = ["Yıllık %", "12 ay ortalama, yıllık %"] + ([endeks_adi] if endeks_var else [])
    g = st.segmented_control("Görünüm", secenek, default="Yıllık %", label_visibility="collapsed", key=key)
    o12 = sy.rolling(12).mean()
    d3 = sy.dropna().iloc[-3:].mean() - sy.dropna().iloc[-6:-3].mean()
    stats([("Bir yıl önce", pct(sy.get(p_ - 12, np.nan)), ay(p_ - 12)),
           ("Son 12 ay ortalaması", pct(o12.dropna().iloc[-1]), ""),
           ("Son 3 ay, önceki 3 aya göre",
            f'<span class="{cls(d3)}">{num(d3) if d3 < 0 else "+" + num(d3)} puan</span>', "ortalamalar")])
    if g == endeks_adi:
        f = line_chart([(endeks_adi, s_["2015":], NAVY)], pctaxis=False, clip=False)
    elif g == "12 ay ortalama, yıllık %":
        f = line_chart([("12 ay ortalama, yıllık %", o12["2015":], NAVY)], clip=False)
    else:
        f = line_chart([("Yıllık %", sy["2015":], NAVY), ("12 ay ortalama", o12["2015":], OCHRE)])
    grafik(f, width="stretch", config=CFG)
    src(kaynak)


with tab_ist:
    _ust = sunum_basla("ist")
    gerekli = {"ucretli_calisan", "ciro"}
    if not gerekli <= set(TS):
        st.info("Bu sekme TÜİK SDMX verisi gerektiriyor. `TUIK_API_KEY` tanımlayıp "
                "`python scripts/guncelle.py --tuik` çalıştırın.", icon="ℹ️")
    else:
        ortak = [c for c in TS["ciro"].columns if c in TS["ucretli_calisan"].columns]
        senkron("ist_sektor", ortak)
        sec = st.selectbox("Sektör", ortak, format_func=lambda c: "C · İmalat sanayii (toplam)" if c == "C"
                           else f"{c} · {ADLAR.get(c, (c,))[0]}", key="ist_sektor")
        ad_i = "İmalat sanayii" if sec == "C" else ADLAR.get(sec, (sec, sec))[0]
        yer = "imalat sanayiinde" if sec == "C" else f"{trk(ad_i)} sektöründe"
        uc = TS["ucretli_calisan"][sec]
        ci = TS["ciro"][sec]
        uf_kaynak = TS["yiufe"][sec] if "yiufe" in TS and sec in TS["yiufe"] else M["yiufe_imalat"]
        reel = (ci / uf_kaynak.reindex(ci.index)).dropna()
        reel = reel / reel["2021"].mean() * 100
        uc_y, ci_y, re_y = yoy(uc), yoy(ci), yoy(reel)
        p_uc, v_uc = son_gecerli(uc_y)
        p_ci, v_ci = son_gecerli(ci_y)
        v_re = son_gecerli(re_y)[1]
        sue_s = sue if sec == "C" else (S[sec] if sec in S else None)

        hl, hr = st.columns([1, 1.6], gap="large")
        with hl:
            st.markdown(f'<div class="eyebrow" lang="tr">İstihdam ve ciro</div>'
                        f'<div class="hero">{ad_i if len(ad_i) < 28 else ADLAR[sec][1]}</div>'
                        f'<p style="margin:1rem 0 .2rem 0;font-weight:600;font-size:.88rem">'
                        f'Ücretli çalışan, yıllık değişim · {ay(p_uc)}</p>' + big_pct(v_uc, "neg" if v_uc < 0 else "pos"),
                        unsafe_allow_html=True)
        with hr:
            verim = "yükseliyor; bu, emek verimliliğinde artışa işaret eder" if v_re > v_uc else \
                    "geriliyor; bu, emek verimliliğinde zayıflamaya işaret eder"
            st.markdown(f'<p class="lead" style="margin-top:2.6rem">Ücretli çalışan sayısı bir yıl önceye göre '
                        f'{"azalıyor" if v_uc < 0 else "artıyor"}. Reel ciro istihdamdan '
                        f'{"hızlı" if v_re > v_uc else "yavaş"} seyrettiği için çalışan başına reel ciro {verim}.</p>',
                        unsafe_allow_html=True)
        items = [("Ciro, yıllık (nominal)", pct(v_ci, sign=True), ay(p_ci)),
                 ("Ciro, yıllık (reel)", pct(v_re, sign=True), "Yİ-ÜFE ile arındırılmış"),
                 ("Ücretli çalışan", num(uc.dropna().iloc[-1] / 1000, 0) + " bin", ay(uc.dropna().index[-1]))]
        if sue_s is not None and yoy(sue_s).notna().any():
            items.append(("Üretim, yıllık", pct(son_gecerli(yoy(sue_s))[1], sign=True), "karşılaştırma için"))
        stats(items)

        seri_bolumu("01", "Ücretli çalışan", uc, yer, "ücretli çalışan sayısı",
                    "TÜİK SDMX, ücretli çalışan istatistikleri · takvim etkisinden arındırılmış",
                    "ist_uc", "Çalışan sayısı")
        seri_bolumu("02", "Ciro endeksi (nominal)", ci, yer, "ciro",
                    "TÜİK SDMX, ciro endeksi · takvim etkisinden arındırılmış, 2021=100", "ist_ci")
        seri_bolumu("03", "Reel ciro", reel, yer, "reel ciro",
                    "TÜİK SDMX, ciro endeksi ve Yİ-ÜFE (hesaplama) · 2021=100", "ist_re")

        if "ciro_yurtici" in TS and "ciro_yurtdisi" in TS and sec in TS["ciro_yurtdisi"]:
            yi_, yd_ = yoy(TS["ciro_yurtici"][sec]), yoy(TS["ciro_yurtdisi"][sec])
            p4 = yd_.dropna().index[-1]
            section("04", "Yurt içi ve yurt dışı ciro",
                    f"{ay(p4)} itibarıyla yurt içi satışlardan elde edilen ciro {pct(yi_.dropna().iloc[-1], sign=True)}, "
                    f"yurt dışı satışlardan elde edilen ciro {pct(yd_.dropna().iloc[-1], sign=True)} değişti (yıllık, nominal TL).")
            f = line_chart([("Yurt dışı ciro, yıllık %", yd_["2015":], TEAL),
                            ("Yurt içi ciro, yıllık %", yi_["2015":], OCHRE)], clip=False)
            grafik(f, width="stretch", config=CFG)
            src("TÜİK SDMX, ciro endeksi · yurt içi / yurt dışı kırılımı")

        # sektör karşılaştırması
        section("05", "Sektörler", "Son açıklanan ayda ücretli çalışan ve nominal ciro, yıllık değişim.")
        c_l, c_r = st.columns(2, gap="large")
        uc_all = TS["ucretli_calisan"].drop(columns="C", errors="ignore").apply(yoy)
        ci_all = TS["ciro"].drop(columns="C", errors="ignore").apply(yoy)
        with c_l:
            pu = uc_all.dropna(how="all").index[-1]
            st.markdown(f'<div class="eyebrow" lang="tr" style="margin:.4rem 0">Ücretli çalışan, yıllık · {ay(pu)}</div>',
                        unsafe_allow_html=True)
            grafik(hbar(uc_all.loc[pu], TEAL, RED, sec), width="stretch", config=CFG)
        with c_r:
            pc = ci_all.dropna(how="all").index[-1]
            st.markdown(f'<div class="eyebrow" lang="tr" style="margin:.4rem 0">Ciro (nominal), yıllık · {ay(pc)}</div>',
                        unsafe_allow_html=True)
            grafik(hbar(ci_all.loc[pc], NAVY, RED, sec, "Ciro yıllık"), width="stretch", config=CFG)
    sunum_dugme(_ust, "ist", "İstihdam ve ciro", globals().get("ad_i"))

# ================================================================ TCMB
KR = load_kredi(_SURUM)


def kredi_deger(sek: str, yil: int, alan: str = "nakdi") -> float:
    """Yıl sonu kredi (bin TL); seri değişikliği nedeniyle varsa yeni seri tercih edilir."""
    d = KR[(KR["sektor"] == sek) & (KR["yil"] == yil)]
    if d.empty:
        return np.nan
    d = d.sort_values("seri", key=lambda s_: s_.map({"yeni": 0, "eski": 1}))
    return float(d.iloc[0][alan])


def kredi_buyume(sek: str, yil: int) -> float:
    """Aynı seri içinde yıllık büyüme; 2023 seri değişikliği nedeniyle hesaplanmaz."""
    if yil == 2023:
        return np.nan
    seri = "yeni" if yil >= 2024 else "eski"
    d = KR[(KR["sektor"] == sek) & (KR["seri"] == seri)].set_index("yil")["nakdi"]
    if yil in d.index and (yil - 1) in d.index and d[yil - 1] > 0:
        return (d[yil] / d[yil - 1] - 1) * 100
    return np.nan


def kredi_oran(sek: str, yil: int) -> float:
    """Tahsili gecikmiş alacak oranı: sorunlu / (nakdi + sorunlu)."""
    n, s_ = kredi_deger(sek, yil), kredi_deger(sek, yil, "sorunlu")
    return s_ / (n + s_) * 100 if pd.notna(n) and pd.notna(s_) and n + s_ > 0 else np.nan


def grup_bar(yillar: list[int], seriler: list[tuple[str, list[float], str]], h: int = 380) -> go.Figure:
    fg = go.Figure()
    for ad_, vals, renk in seriler:
        fg.add_bar(x=[str(y) for y in yillar], y=vals, name=ad_, marker_color=renk,
                   text=[pct(v) if pd.notna(v) else "" for v in vals], textposition="outside",
                   textfont=dict(size=11, color=INK), cliponaxis=False, constraintext="none", textangle=0,
                   hovertemplate="%{x}: %{y:.1f}%<extra>" + ad_ + "</extra>")
    fg.update_layout(height=h, barmode="group", bargap=.3, bargroupgap=.06, margin=dict(l=4, r=8, t=40, b=24),
                     paper_bgcolor="rgba(0,0,0,0)", plot_bgcolor="rgba(0,0,0,0)",
                     font=dict(family=FONT, size=11, color=MUTED),
                     legend=dict(orientation="h", y=1.02, yanchor="bottom", x=0, font=dict(color=INK, size=11)),
                     showlegend=len(seriler) > 1)
    fg.update_xaxes(type="category", showgrid=False, linecolor=LINE)
    fg.update_yaxes(gridcolor="#E7E6E6", tickprefix="%", zeroline=True, zerolinecolor="#A6A6A6")
    return fg


with tab_tcmb:
    _ust = sunum_basla("tcmb")
    kko_s = TS.get("kko", pd.DataFrame())
    t_ops = ["C"] + [k for k in ADLAR if k in kko_s.columns or k in set(KR["sektor"])]
    t1, t2 = st.columns([4, 1])
    senkron("t_sektor", t_ops)
    t_kod = t1.selectbox("Sektör", t_ops, key="t_sektor",
                         format_func=lambda c: "C · İmalat sanayii (toplam)" if c == "C" else f"{c} · {ADLAR[c][0]}")
    son_yil = int(USD.index[-1].year)
    with t2.popover(f"⚙ {st.session_state.get('t_yil', (2015, son_yil))[0]}–"
                    f"{st.session_state.get('t_yil', (2015, son_yil))[1]} · "
                    f"{'₺' if st.session_state.get('t_para', '₺') == '₺' else '$'}", width="stretch"):
        st.slider("Dönem", 2010, son_yil, (2015, son_yil), key="t_yil")
        st.radio("Kredi tutarı", ["₺", "$"], horizontal=True, key="t_para")
    y0, y1 = st.session_state.get("t_yil", (2015, son_yil))
    para = st.session_state.get("t_para", "₺")
    donem = slice(str(y0), str(y1))
    t_ad = "İmalat sanayii" if t_kod == "C" else ADLAR[t_kod][0]
    t_kisa = "İmalat sanayii" if t_kod == "C" else ADLAR[t_kod][1]
    kko_t = kko if t_kod == "C" else (kko_s[t_kod] if t_kod in kko_s else None)
    karsi_t = t_kod != "C"

    if kko_t is not None and kko_t.notna().any():
        p_kt, v_kt = son_gecerli(kko_t)
        big_t = f'<div class="big neu"><span class="p">%</span>{num(v_kt)}</div>'
        bas_t = f"Kapasite kullanım oranı · {ay(p_kt)}"
    else:
        big_t, bas_t = "", "Bu sektör için kapasite kullanım oranı yayımlanmıyor"
    _boy = "" if len(t_kisa) < 16 else ' style="font-size:1.5rem"'
    st.markdown(f'<div class="eyebrow" lang="tr">TCMB göstergeleri</div><div class="hero"{_boy}>{t_kisa}</div>'
                f'<p style="margin:1rem 0 .2rem 0;font-weight:600;font-size:.88rem">{bas_t}</p>{big_t}',
                unsafe_allow_html=True)
    if karsi_t and big_t:
        st.markdown(f'<div class="sub">Karşılaştırma: imalat sanayii {pct(kko.get(p_kt, v_kko))}</div>',
                    unsafe_allow_html=True)
    rk_y = yoy(rek)
    st.markdown(f'<p class="lead" style="margin:1rem 0">Reel efektif kur bir yıl öncesinin '
                f'{"üzerinde" if rk_y.dropna().iloc[-1] > 0 else "altında"}: Türk lirasının reel olarak '
                f'{"değer kazanması ihracatçının fiyat rekabetini zorlaştırır." if rk_y.dropna().iloc[-1] > 0 else "değer kaybetmesi ihracatçının fiyat rekabetini destekler."}</p>',
                unsafe_allow_html=True)
    kr_son = int(KR["yil"].max()) if not KR.empty else None
    ust = [("Reel efektif kur", num(v_rk), f"{ay(p_rk)} · 2025=100"),
           ("USD/TRY", num(v_us, 2), f"yıllık {pct(usd_y.dropna().iloc[-1], sign=True)}")]
    if kko_t is not None and kko_t.notna().any():
        ust.append(("Kapasite kullanımı, 12 ay ort.", pct(kko_t.rolling(12).mean().dropna().iloc[-1]), t_kisa))
    if kr_son and pd.notna(kredi_deger(t_kod, kr_son)):
        ust.append(("Nakdi kredi", f"{num(kredi_deger(t_kod, kr_son) / 1e6, 1)} mlr ₺", f"{kr_son} yıl sonu"))
    stats(ust)

    # 01 kapasite kullanımı
    if kko_t is not None and kko_t.notna().any():
        k12 = kko_t.rolling(12).mean()
        section("01", "Kapasite kullanım oranı",
                f"{ay(p_kt)} itibarıyla {'imalat sanayii' if t_kod == 'C' else trk(t_ad) + ' sektörü'}nde kapasite "
                f"kullanım oranı {pct(v_kt)}." + (f" İmalat sanayii ortalaması {pct(kko.get(p_kt, v_kko))}." if karsi_t else ""))
        stats([("Bir yıl önce", pct(kko_t.get(p_kt - 12, np.nan)), ay(p_kt - 12)),
               ("Son 12 ay ortalaması", pct(k12.dropna().iloc[-1]), ""),
               ("Son 3 ay, önceki 3 aya göre",
                f"{num(kko_t.dropna().iloc[-3:].mean() - kko_t.dropna().iloc[-6:-3].mean(), 1)} puan", "ortalamalar")]
              + ([("İmalat sanayii", pct(kko.get(p_kt, v_kko)), ay(p_kt))] if karsi_t else []))
        f = line_chart([("Aylık", kko_t[donem], NAVY), ("12 aylık ortalama", k12[donem], OCHRE)]
                       + ([("İmalat sanayii", kko[donem], IMALAT_RENK)] if karsi_t else []))
        f.update_yaxes(tickformat=".0f")
        grafik(f, width="stretch", config=CFG)
        src("TCMB EVDS, imalat sanayi kapasite kullanım oranı" + (" · kesikli çizgi: imalat sanayii" if karsi_t else ""))

    section("02", "Reel efektif döviz kuru",
            f"{ay(p_rk)} itibarıyla Yİ-ÜFE bazlı reel efektif kur endeksi {num(v_rk)}; bir yıl öncesine göre "
            f"{pct(abs(rk_y.dropna().iloc[-1]))} {'yükseldi' if rk_y.dropna().iloc[-1] > 0 else 'düştü'}.")
    f = line_chart([("Reel efektif kur", rek[donem], NAVY)], pctaxis=False)
    f.add_hline(y=100, line=dict(color=LINE, dash="dot"))
    grafik(f, width="stretch", config=CFG)
    src("TCMB EVDS, Yİ-ÜFE bazlı reel efektif kur · 2025=100; yükseliş TL'nin reel değer kazandığını gösterir")

    section("03", "Dolar kuru",
            f"{ay(p_us)} itibarıyla aylık ortalama dolar kuru {num(v_us)}; bir yıl öncesine göre "
            f"{pct(usd_y.dropna().iloc[-1])} yükseldi.")
    g = st.segmented_control("Görünüm", ["Düzey", "Yıllık %"], default="Düzey",
                             label_visibility="collapsed", key="g_usd")
    if g == "Yıllık %":
        f = line_chart([("USD/TRY, yıllık %", usd_y[donem], NAVY)])
    else:
        f = line_chart([("USD/TRY", USD[donem], NAVY)], pctaxis=False)
    grafik(f, width="stretch", config=CFG)
    src("TCMB EVDS, USD/TRY döviz satış kuru · aylık ortalama")

    # 04 kredi
    if kr_son and pd.notna(kredi_deger(t_kod, kr_son)):
        n_s = kredi_deger(t_kod, kr_son)
        n_c = kredi_deger("C", kr_son)
        b_s, b_c = kredi_buyume(t_kod, kr_son), kredi_buyume("C", kr_son)
        tufe_a = M["tufe"].dropna()
        tufe_dec = (tufe_a[pd.Period(f"{kr_son}-12", "M")] / tufe_a[pd.Period(f"{kr_son - 1}-12", "M")] - 1) * 100
        reel_k = ((1 + b_s / 100) / (1 + tufe_dec / 100) - 1) * 100
        o_s, o_c = kredi_oran(t_kod, kr_son), kredi_oran("C", kr_son)
        ort_y = [y for y in range(kr_son - 2, kr_son + 1)]
        o_s_ort = np.nanmean([kredi_oran(t_kod, y) for y in ort_y])
        o_c_ort = np.nanmean([kredi_oran("C", y) for y in ort_y])
        usd_ara = float(USD.get(pd.Period(f"{kr_son}-12", "M"), USD.dropna().iloc[-1]))
        tut = (f"{num(n_s / 1e6, 1)} milyar TL" if para == "₺" else f"{num(n_s * 1000 / usd_ara / 1e9, 1)} milyar $")
        if karsi_t:
            ac = (f"{kr_son} yıl sonunda imalat sanayii kredilerinin %{num(n_s / n_c * 100)}'si {trk(t_ad)} "
                  f"sektörüne gitti. Sektörün nakdi kredisi {kr_son} yılında {pct(b_s)} "
                  f"{'arttı' if b_s > 0 else 'azaldı'} ve {tut} oldu. İmalat sanayii kredisi aynı dönemde "
                  f"{pct(b_c)} {'arttı' if b_c > 0 else 'azaldı'}. Aralık TÜFE artışı {pct(tufe_dec)} iken reel "
                  f"değişim {pct(reel_k, sign=True)}. {ort_y[0]}-{ort_y[-1]} ortalamasında tahsili gecikmiş alacak "
                  f"oranı {trk(t_ad)} sektöründe {pct(o_s_ort)}, imalat sanayiinde {pct(o_c_ort)}. "
                  f"{kr_son} yıl sonunda sektörde oran {pct(o_s)}.")
        else:
            ac = (f"İmalat sanayiinin nakdi kredisi {kr_son} yılında {pct(b_s)} {'arttı' if b_s > 0 else 'azaldı'} "
                  f"ve {tut} oldu. Aralık TÜFE artışı {pct(tufe_dec)} iken reel değişim {pct(reel_k, sign=True)}. "
                  f"{kr_son} yıl sonunda tahsili gecikmiş alacak oranı {pct(o_s)}.")
        section("04", "Kredi", ac)
        tut_k = (f'{num(n_s / 1e6, 1)}<span class="p" style="font-size:.5em"> mlr ₺</span>' if para == "₺"
                 else f'{num(n_s * 1000 / usd_ara / 1e9, 1)}<span class="p" style="font-size:.5em"> mlr $</span>')
        stats([(f"Nakdi kredi, {kr_son}", tut_k, "yıl sonu"),
               ("Yıllık büyüme (nominal)", f'<span class="pos">{pct(b_s, sign=True)}</span>',
                f"reel {pct(reel_k, sign=True)} · Aralık TÜFE {pct(tufe_dec)}")]
              + ([("İmalat kredileri içindeki pay", pct(n_s / n_c * 100), "")] if karsi_t else [])
              + [("Tahsili gecikmiş alacak oranı", pct(o_s), "sorunlu / toplam")])
        yillar_k = [y for y in sorted(KR["yil"].unique()) if max(y0, 2010) <= y <= y1][-6:]  # okunabilirlik için son 6 yıl
        yb = [y for y in yillar_k if y != 2023 and pd.notna(kredi_buyume("C", y))]
        k_l, k_r = st.columns(2, gap="large")
        with k_l:
            st.markdown('<p style="font-weight:600;margin:1.4rem 0 0 0">Kredi büyümesi, yıllık %</p>', unsafe_allow_html=True)
            sr = [(t_ad if karsi_t else "İmalat sanayii", [kredi_buyume(t_kod, y) for y in yb], NAVY)]
            if karsi_t:
                sr.append(("İmalat sanayii", [kredi_buyume("C", y) for y in yb], OCHRE))
            grafik(grup_bar(yb, sr), width="stretch", config=CFG)
        with k_r:
            st.markdown('<p style="font-weight:600;margin:1.4rem 0 0 0">Tahsili gecikmiş alacak oranı, %</p>',
                        unsafe_allow_html=True)
            sr = [(t_ad if karsi_t else "İmalat sanayii", [kredi_oran(t_kod, y) for y in yillar_k], NAVY)]
            if karsi_t:
                sr.append(("İmalat sanayii", [kredi_oran("C", y) for y in yillar_k], OCHRE))
            grafik(grup_bar(yillar_k, sr), width="stretch", config=CFG)
        if not karsi_t:
            ks = pd.Series({k: kredi_deger(k, kr_son) for k in ADLAR}).dropna()
            ko = pd.Series({k: kredi_oran(k, kr_son) for k in ADLAR}).dropna()
            s_l, s_r = st.columns(2, gap="large")
            with s_l:
                st.markdown(f'<div class="eyebrow" lang="tr" style="margin:.6rem 0">İmalat kredileri içindeki pay · {kr_son}</div>',
                            unsafe_allow_html=True)
                fp = hbar(ks / n_c * 100, NAVY, NAVY, None, "Pay")
                fp.update_traces(text=[pct(v) for v in (ks / n_c * 100).sort_values().values])
                grafik(fp, width="stretch", config=CFG)
            with s_r:
                st.markdown(f'<div class="eyebrow" lang="tr" style="margin:.6rem 0">Tahsili gecikmiş alacak oranı · {kr_son}</div>',
                            unsafe_allow_html=True)
                fo = hbar(ko, RED, RED, None, "Oran")
                fo.update_traces(text=[pct(v) for v in ko.sort_values().values])
                grafik(fo, width="stretch", config=CFG)
        src("TCMB, sektör bilançoları (yıl sonu nakdi kredi: TL + YP; tahsili gecikmiş: tasfiye olunacak krediler) · "
            "2023 seri değişikliği nedeniyle 2023 büyümesi gösterilmiyor · grafikler seçili dönemin son 6 yılı"
            + (f" · $ dönüşümü Aralık {kr_son} ortalama kuruyla" if para == "$" else ""))
    sunum_dugme(_ust, "tcmb", "TCMB göstergeleri", t_ad)

# ================================================================ HABER
def haber_kartlari(liste: list[dict], numarali: bool = False, basla: int = 1) -> str:
    import html as _h
    kart = []
    for i, h in enumerate(liste, start=basla):
        t = h["tarih"].tz_convert("Europe/Istanbul") if hasattr(h["tarih"], "tz_convert") else h["tarih"]
        tstr = f"{t.day} {AYLAR_KISA_[t.month - 1]} {t.year}" if t else ""
        no = (f'<span style="font-weight:700;color:{RED};font-size:.8rem;'
              f'min-width:1.8rem;display:inline-block">{i:02d}</span>' if numarali else "")
        kart.append(f'<div style="border-top:1px solid {LINE};padding:.7rem 0;display:flex;gap:.4rem">{no}<div>'
                    f'<div class="sub" style="font-size:.74rem">{_h.escape(h["kaynak"])} · {tstr}</div>'
                    f'<a href="{_h.escape(h["link"] or "#")}" target="_blank" '
                    f'style="font-weight:700;font-size:1.08rem;color:{INK};text-decoration:none">'
                    f'{_h.escape(h["baslik"])}</a></div></div>')
    return "".join(kart)


with tab_haber:
    _ust = sunum_basla("haber")
    import html as _html
    from data import HABER_EN, HABER_SORGU, haberler, ilk_terim
    st.markdown('<div class="eyebrow" lang="tr">Haber</div><div class="hero">Sektör gündemi</div>'
                '<div class="sub">Google Haberler · son 3 ay · saatlik yenilenir</div>', unsafe_allow_html=True)
    h1, h2 = st.columns([3, 1])
    senkron("h_sektor", list(HABER_SORGU))
    h_sec = h1.selectbox("Sektör", list(HABER_SORGU), key="h_sektor",
                         format_func=lambda c: "C · İmalat sanayii (toplam)" if c == "C" else f"{c} · {ADLAR[c][0]}")
    ek = h2.text_input("Ek arama terimi", key="h_ek", placeholder="ör. ihracat")
    ek_ = f" {ek.strip()}" if ek.strip() else ""
    sorgu = HABER_SORGU[h_sec] + ek_

    # 01 öne çıkan 20 haber (son 90 gün)
    liste = haberler(sorgu, gun=90, adet=20)
    section("01", "Son 3 ayın öne çıkan 20 haberi",
            "Haber sitelerinin okunma sayıları açık değil; sıralama Google Haberler'in son 90 gündeki öne çıkarma "
            "sırasıdır (ilgi ve yaygınlık). Aynı haberin farklı sitelerdeki kopyaları tek sayılır.")
    if not liste:
        st.info("Haber bulunamadı ya da haber kaynağına şu an erişilemedi. Birkaç dakika sonra tekrar deneyin.", icon="ℹ️")
    else:
        kaynaklar = pd.Series([h["kaynak"] for h in liste]).value_counts()
        st.markdown(f'<div class="sub" style="margin-bottom:.4rem">En sık kaynaklar: '
                    + ", ".join(f"{_html.escape(k)} ({v})" for k, v in kaynaklar.head(4).items()) + "</div>",
                    unsafe_allow_html=True)
        sol, sag = st.columns(2, gap="large")
        sol.markdown(haber_kartlari(liste[:10], numarali=True), unsafe_allow_html=True)
        sag.markdown(haber_kartlari(liste[10:20], numarali=True, basla=11), unsafe_allow_html=True)
    src(f"Google Haberler RSS · arama: {_html.escape(sorgu)}")

    # 02 raporlar
    section("02", "Sektör raporları",
            "Son 3 ayda sektörle ilgili yayımlanan raporlar ve araştırmalar: yurt içinde Türkçe, yurt dışında İngilizce "
            "haber kaynaklarında başlığında rapor, araştırma, anket, endeks gibi ifadeler geçen içerikler, en yeni üstte.")
    RAPOR_TR = ("rapor", "araştırma", "anket", "endeks", "analiz", "görünüm", "değerlendirme", "çalışma")
    RAPOR_EN = ("report", "study", "outlook", "survey", "index", "analysis", "forecast", "market size", "review")

    def rapor_sec(liste_: list[dict], kelimeler: tuple) -> list[dict]:
        return [h for h in liste_ if any(k in trk(h["baslik"]) for k in kelimeler)]

    ilk_ = ilk_terim(HABER_SORGU[h_sec])
    r_tr = rapor_sec(haberler(f"{ilk_} rapor{ek_}", gun=90, adet=60)
                     + haberler(f"{ilk_} araştırması{ek_}", gun=90, adet=40), RAPOR_TR)
    r_tr = sorted({h["baslik"]: h for h in r_tr}.values(),
                  key=lambda x: x["tarih"] or pd.Timestamp(0, tz="UTC"), reverse=True)[:10]
    r_en = rapor_sec(haberler(f'"{HABER_EN[h_sec]}" report{ek_}', gun=90, adet=60, dil="en"), RAPOR_EN)
    r_en = sorted(r_en, key=lambda x: x["tarih"] or pd.Timestamp(0, tz="UTC"), reverse=True)[:10]
    rl, rr = st.columns(2, gap="large")
    with rl:
        st.markdown('<div class="eyebrow" lang="tr" style="margin:.4rem 0">Yurt içi</div>', unsafe_allow_html=True)
        st.markdown(haber_kartlari(r_tr) if r_tr else '<div class="sub">Rapor bulunamadı.</div>', unsafe_allow_html=True)
    with rr:
        st.markdown('<div class="eyebrow" lang="tr" style="margin:.4rem 0">Yurt dışı</div>', unsafe_allow_html=True)
        st.markdown(haber_kartlari(r_en) if r_en else '<div class="sub">Rapor bulunamadı.</div>', unsafe_allow_html=True)
    src(f"Google Haberler RSS · yurt içi: {_html.escape(ilk_terim(HABER_SORGU[h_sec]))} rapor · "
        f"yurt dışı: \"{_html.escape(HABER_EN[h_sec])}\" report")
    sunum_dugme(_ust, "haber", "Haber", "İmalat sanayii" if h_sec == "C" else ADLAR[h_sec][0])

# ================================================================ NACE 4'LÜ
with tab_nace:
    _ust = sunum_basla("nace")
    N4, NADI = load_nace34(_SURUM)
    if N4.empty:
        st.info("NACE 3'lü/4'lü verisi yok. `python scripts/guncelle.py --tuik` çalıştırın.", icon="ℹ️")
    else:
        st.markdown("<div class=\"eyebrow\" lang=\"tr\">NACE 4'lü</div><div class=\"hero\">Alt sektörler</div>"
                    "<div class=\"sub\">Sanayi üretim endeksi, sınıf (4'lü) ve grup (3'lü) düzeyi · TÜİK SDMX</div>",
                    unsafe_allow_html=True)
        bolumler = sorted({c[:3] for c in N4.columns})
        senkron("n4_bolum", bolumler)
        b_sec = st.selectbox("Bölüm (NACE 2'li)", bolumler, key="n4_bolum",
                             format_func=lambda b: f"{b} · {ADLAR.get(b, (NADI.get(b, b),))[0]}")
        alt = [c for c in N4.columns if c.startswith(b_sec)]
        n4y = N4[alt].apply(yoy)
        son_p = n4y.dropna(how="all").index[-1]
        tablo = pd.DataFrame({
            "Kod": alt,
            "Ad": [NADI.get(c, c) for c in alt],
            "Düzey": ["4'lü" if len(c) == 5 else "3'lü" for c in alt],
            "Yıllık %": [n4y[c].get(son_p, np.nan) for c in alt],
            "12 ay ort. %": [n4y[c].rolling(12).mean().get(son_p, np.nan) for c in alt],
            "Son 36 ay": [N4[c].dropna().iloc[-36:].tolist() for c in alt],
        })
        g_ = tablo[tablo["Düzey"] == "4'lü"].dropna(subset=["Yıllık %"])
        if len(g_):
            n_art = int((g_["Yıllık %"] > 0).sum())
            en_y, en_d = g_.loc[g_["Yıllık %"].idxmax()], g_.loc[g_["Yıllık %"].idxmin()]
            section("01", f"{b_sec} altındaki sınıflar",
                    f"{ay(son_p)} itibarıyla {len(g_)} sınıftan {n_art} tanesinde üretim bir yıl öncesine göre arttı. "
                    f"En güçlü artış {en_y['Ad']} ({pct(en_y['Yıllık %'], sign=True)}), en sert düşüş "
                    f"{en_d['Ad']} ({pct(en_d['Yıllık %'])}).")
        st.dataframe(
            tablo, hide_index=True, width="stretch", height=min(38 * (len(tablo) + 1), 640),
            column_config={
                "Yıllık %": st.column_config.NumberColumn(format="%.1f"),
                "12 ay ort. %": st.column_config.NumberColumn(format="%.1f"),
                "Son 36 ay": st.column_config.LineChartColumn("Endeks, son 36 ay", width="medium"),
            })
        src(f"TÜİK SDMX, sanayi üretim endeksi alt endeksleri · takvim etkisinden arındırılmış · son dönem {ay(son_p)}")

        k_sec = st.selectbox("Sınıf", alt, key="n4_sinif", format_func=lambda c: f"{c} · {NADI.get(c, c)}")
        seri_bolumu("02", NADI.get(k_sec, k_sec), N4[k_sec], f"{trk(NADI.get(k_sec, k_sec))} faaliyetinde",
                    "üretim", "TÜİK SDMX, sanayi üretim endeksi alt endeksleri · 2021=100", "n4_g")
    sunum_dugme(_ust, "nace", "NACE 4'lü", globals().get("b_sec"))

# ================================================================ FİRMALAR (İSO 500)
def tl_buyuk(x: float) -> str:
    if abs(x) >= 1e12:
        return f"{num(x / 1e12, 1)} trilyon ₺"
    if abs(x) >= 1e9:
        return f"{num(x / 1e9, 1)} mlr ₺"
    return f"{num(x / 1e6, 1)} mn ₺"


with tab_firma:
    _ust = sunum_basla("firma")
    F = load_iso500(_SURUM)
    if F.empty:
        st.info("İSO 500 verisi yok. `python scripts/guncelle.py --iso` çalıştırın.", icon="ℹ️")
    else:
        f1, f2, f3 = st.columns([1, 1.2, 2.4])
        yillar = sorted(F["yil"].unique(), reverse=True)
        yil = f1.selectbox("Yıl", yillar, key="f_yil")
        liste = f2.segmented_control("Liste", ["Tümü", "İSO 500", "İkinci 500"], default="Tümü", key="f_liste")
        sek_ops = ["C"] + sorted(c for c in F["nace"].dropna().unique() if 10 <= int(c[1:]) <= 33)
        senkron("f_sektor", sek_ops)
        f_sek = f3.selectbox("Sektör", sek_ops, key="f_sektor",
                             format_func=lambda c: "İmalat sanayii (toplam)" if c == "C"
                             else f"{c} · {ADLAR.get(c, (c,))[0]}")
        Fx = F[F["nace"].str[1:].astype(int).between(10, 33)].copy()  # yalnızca imalat (NACE 10–33)
        if liste == "İSO 500":
            Fx = Fx[Fx["liste"] == 1]
        elif liste == "İkinci 500":
            Fx = Fx[Fx["liste"] == 2]
        if f_sek != "C":
            Fx = Fx[Fx["nace"] == f_sek]
        cur, prev = Fx[Fx["yil"] == yil], Fx[Fx["yil"] == yil - 1]
        ad_f = "İmalat sanayii (toplam)" if f_sek == "C" else ADLAR.get(f_sek, (f_sek,))[0]
        if cur.empty:
            st.info("Bu seçimde firma yok.")
        else:
            top = cur["uretimden_satislar"].sum()
            # aynı firmaların satış büyümesi (iki yıl da listede olanlar)
            ortak = cur.merge(prev[["firma_id", "uretimden_satislar"]], on="firma_id", suffixes=("", "_once"))
            buy = ortak["uretimden_satislar"].sum() / ortak["uretimden_satislar_once"].sum() * 100 - 100 \
                if len(ortak) else np.nan
            uf_yil = M["yiufe_imalat"]
            fiyat = uf_yil[str(yil)].mean() / uf_yil[str(yil - 1)].mean() * 100 - 100
            reel = ((1 + buy / 100) / (1 + fiyat / 100) - 1) * 100 if not np.isnan(buy) else np.nan
            st.markdown(f'<div class="eyebrow" lang="tr">Firmalar · İSO 500 / İkinci 500 · {yil}</div>'
                        f'<div class="hero">{ad_f if len(ad_f) < 30 else ADLAR[f_sek][1]}</div>'
                        f'<p style="margin:1rem 0 .2rem 0;font-weight:600;font-size:.88rem">Üretimden satışlar, toplam (₺)</p>'
                        f'<div class="big neu" style="font-size:clamp(2.2rem,4vw,2.8rem)">{tl_buyuk(top)}</div>',
                        unsafe_allow_html=True)
            if not np.isnan(buy):
                st.markdown(f'<p class="lead" style="margin:1rem 0">Bir önceki yıl da listede olan {len(ortak)} firmanın '
                            f'satışları {pct(buy)} {"arttı" if buy > 0 else "azaldı"}; imalat Yİ-ÜFE yıllık ortalama artışı '
                            f'({pct(fiyat)}) düşüldüğünde reel değişim {pct(reel, sign=True)}.</p>', unsafe_allow_html=True)
            pay = cur.sort_values("uretimden_satislar", ascending=False)
            p5 = pay["uretimden_satislar"].head(5).sum() / top * 100
            hhi = ((pay["uretimden_satislar"] / top * 100) ** 2).sum()
            fv = cur.dropna(subset=["favok", "net_satislar"])
            fv = fv[fv["net_satislar"] > 0]
            ih = cur.dropna(subset=["ihracat_bin_usd", "net_satislar"])
            usd_yil = USD[str(yil)].mean()
            ih_oran = (ih["ihracat_bin_usd"].sum() * 1000 * usd_yil) / ih["net_satislar"].sum() * 100 if len(ih) else np.nan
            cal = cur["calisan"].dropna()
            stats([("Firma sayısı", num(len(cur), 0), f"{liste} · {yil}"),
                   ("İlk 5 firmanın payı", pct(p5), f"HHI {num(hhi, 0)}"),
                   ("FAVÖK marjı", pct(fv["favok"].sum() / fv["net_satislar"].sum() * 100) if len(fv) else "—",
                    f"{len(fv)} firmanın verisi"),
                   ("İhracat / net satış", pct(ih_oran) if len(ih) else "—", f"{len(ih)} firmanın verisi"),
                   ("Çalışan", num(cal.sum(), 0), f"{len(cal)} firmanın verisi")])

            # 01 pazar yapısı
            p10 = pay["uretimden_satislar"].head(10).sum() / top * 100
            ilk = pay.iloc[0]
            section("01", "Pazar yapısı",
                    f"Listedeki en büyük firma {ilk['unvan']}; satışlar içindeki payı {pct(ilk['uretimden_satislar'] / top * 100)}. "
                    f"İlk on firmanın toplam payı {pct(p10)}.")
                    
            m_l, m_r = st.columns([1.1, 1], gap="large")
            with m_l:
                rows = []
                for _, r in pay.head(12).iterrows():
                    rows.append(f'<div style="border-top:1px solid {LINE};padding:.5rem 0;display:flex;justify-content:space-between;gap:1rem">'
                                f'<div><div style="font-size:.92rem">{r["unvan"]}</div>'
                                f'<div class="sub" style="font-size:.74rem">{"İSO 500" if r["liste"] == 1 else "İkinci 500"} · '
                                f'sıra {int(r["sira"])} · {r["il"]}</div></div>'
                                f'<div style="font-weight:700;font-size:1.2rem;color:{NAVY}">'
                                f'{pct(r["uretimden_satislar"] / top * 100)}</div></div>')
                st.markdown("".join(rows), unsafe_allow_html=True)
            with m_r:
                kum = pay["uretimden_satislar"].cumsum().values / top * 100
                fc = base_fig(380)
                fc.add_scatter(x=np.arange(1, len(kum) + 1), y=kum, mode="lines", line=dict(color=NAVY, width=2),
                               fill="tozeroy", fillcolor="rgba(32,55,100,.08)",
                               hovertemplate="İlk %{x} firma: %{y:.1f}%<extra></extra>")
                for n_ in (10, 50, 100):
                    if n_ <= len(kum):
                        fc.add_annotation(x=n_, y=kum[n_ - 1], text=f"İlk {n_} · {pct(kum[n_ - 1])}", showarrow=True,
                                          arrowhead=0, ax=40, ay=20, font=dict(size=10, color=INK))
                fc.update_xaxes(dtick=None, tickformat=",d")
                fc.update_yaxes(tickprefix="%", range=[0, 102])
                st.markdown('<div class="sub">İlk n firmanın satışlardaki toplam payı</div>', unsafe_allow_html=True)
                grafik(fc, width="stretch", config=CFG)

            # 02 iller: harita + ilk 8 il
            fv_il = cur.dropna(subset=["favok", "net_satislar"])
            fv_il = fv_il[fv_il["net_satislar"] > 0]
            il_g = cur.groupby("il").agg(satis=("uretimden_satislar", "sum"), firma=("unvan", "count"),
                                         calisan=("calisan", "sum"), ihracat=("ihracat_bin_usd", "sum"))
            il_g["favok"] = (fv_il.groupby("il")["favok"].sum() / fv_il.groupby("il")["net_satislar"].sum() * 100)
            if len(ortak):
                og = ortak.groupby("il")[["uretimden_satislar", "uretimden_satislar_once"]].sum()
                il_g["degisim"] = (og["uretimden_satislar"] / og["uretimden_satislar_once"] - 1) * 100
            else:
                il_g["degisim"] = np.nan
            il_g = il_g.drop(index="Belirtilmemiş", errors="ignore").sort_values("satis", ascending=False)
            il_pay = il_g["satis"] / top * 100
            en_fv = il_g["favok"].dropna()
            section("02", "İllere göre dağılım",
                    f"Firmalar {len(il_g)} ilde toplanıyor; en büyük il {il_g.index[0]} (satışların {pct(il_pay.iloc[0])}). "
                    f"İlk üç ilin toplam payı {pct(il_pay.head(3).sum())}."
                    + (f" FAVÖK marjı en yüksek il {en_fv.idxmax()} ({pct(en_fv.max())})." if len(en_fv) else ""))
            GOST = {"Üretimden satışlar": ("satis", lambda v: tl_buyuk(v)),
                    "Firma sayısı": ("firma", lambda v: num(v, 0)),
                    "Çalışan sayısı": ("calisan", lambda v: num(v, 0)),
                    "İhracat": ("ihracat", lambda v: f"{num(v / 1e6, 2 if v < 1e6 else 1)} mlr $"),
                    "FAVÖK marjı": ("favok", lambda v: pct(v)),
                    "Satış değişimi (önceki yıl)": ("degisim", lambda v: pct(v, sign=True))}
            olcu = st.segmented_control("Gösterge", list(GOST), default="Üretimden satışlar", key="f_il_olcu",
                                        label_visibility="collapsed") or "Üretimden satışlar"
            kol, fmt_il = GOST[olcu]
            iv = il_g[kol].replace(0, np.nan).dropna() if kol in ("calisan", "ihracat") else il_g[kol].dropna()
            m_l, m_r = st.columns([1.8, 1], gap="large")
            with m_r:
                il_sec = st.selectbox("İl", ["Tümü"] + list(il_g.index), key="f_il_sec")
            with m_l:
                geo = load_geojson()
                if geo and len(iv):
                    ad_map = {"Afyonkarahisar": "Afyon"}
                    tum = [f_["properties"]["name"] for f_ in geo["features"]]
                    fm = go.Figure(go.Choropleth(geojson=geo, locations=tum, z=[0] * len(tum),
                                                 featureidkey="properties.name", showscale=False,
                                                 colorscale=[[0, "#E7E6E6"], [1, "#E7E6E6"]],
                                                 marker_line_color="#FFFFFF", marker_line_width=.6, hoverinfo="skip"))
                    loc = [ad_map.get(k, k) for k in iv.index]
                    diverj = kol == "degisim"
                    renk = ([[0, RED], [.5, NOTR], [1, TEAL]] if diverj else [[0, PALE], [1, NAVY]])
                    fm.add_trace(go.Choropleth(
                        geojson=geo, locations=loc, z=iv.values, featureidkey="properties.name",
                        colorscale=renk, zmid=0 if diverj else None,
                        marker_line_color="#FFFFFF", marker_line_width=.6,
                        customdata=[[k, fmt_il(v), int(il_g.loc[k, "firma"])] for k, v in iv.items()],
                        hovertemplate="<b>%{customdata[0]}</b><br>%{customdata[1]}<br>%{customdata[2]} firma<extra></extra>",
                        colorbar=dict(orientation="h", thickness=8, len=.6, y=-.02, x=.5, xanchor="center",
                                      outlinewidth=0, tickvals=[iv.min(), iv.max()],
                                      ticktext=[fmt_il(iv.min()), fmt_il(iv.max())])))
                    # ilk 10 ilin adı haritada
                    mrk = {}
                    for f_ in geo["features"]:
                        g_ = f_["geometry"]
                        pts = []
                        polys = g_["coordinates"] if g_["type"] == "MultiPolygon" else [g_["coordinates"]]
                        en_buyuk = max(polys, key=lambda pl: len(pl[0]))
                        pts = en_buyuk[0]
                        mrk[f_["properties"]["name"]] = (np.mean([p_[0] for p_ in pts]), np.mean([p_[1] for p_ in pts]))
                    ilk = [ad_map.get(k, k) for k in iv.sort_values(ascending=False).index[:10]]
                    fm.add_scattergeo(lon=[mrk[k][0] for k in ilk if k in mrk], lat=[mrk[k][1] for k in ilk if k in mrk],
                                      text=[k for k in ilk if k in mrk], mode="text", hoverinfo="skip",
                                      textfont=dict(size=10.5, color=INK, family=FONT))
                    fm.update_geos(fitbounds="geojson", visible=False, bgcolor="rgba(0,0,0,0)")
                    fm.update_layout(height=420, margin=dict(l=0, r=0, t=0, b=0), paper_bgcolor="rgba(0,0,0,0)",
                                     showlegend=False)
                    grafik(fm, width="stretch", config=CFG)
                stats([("İlk 3 ilin payı", pct(il_pay.head(3).sum()), "üretimden satışlar"),
                       ("İlk 10 ilin payı", pct(il_pay.head(10).sum()), "üretimden satışlar"),
                       ("Firması olan il", num(len(il_g), 0), "81 ilin içinde")])
            with m_r:
                if il_sec == "Tümü":
                    st.markdown(f'<p style="font-weight:600;font-weight:700;font-size:1.25rem;margin:.6rem 0">'
                                f'{olcu} · ilk 8 il</p>', unsafe_allow_html=True)
                    top8 = iv.sort_values(ascending=False).head(8)
                    mx = top8.abs().max() or 1
                    h_ = ""
                    for k, v in top8.items():
                        w_ = max(abs(v) / mx * 100, 2)
                        renk_b = (RED if v < 0 else NAVY)
                        h_ += (f'<div style="margin:.55rem 0"><div style="font-size:.95rem">{k}</div>'
                               f'<div class="sub" style="font-size:.76rem">{int(il_g.loc[k, "firma"])} firma</div>'
                               f'<div style="display:flex;align-items:center;gap:.8rem">'
                               f'<div style="flex:1"><div style="height:9px;border-radius:3px;background:{renk_b};width:{w_}%"></div></div>'
                               f'<div style="font-weight:600;font-size:.88rem;white-space:nowrap">{fmt_il(v)}</div></div></div>')
                    st.markdown(h_, unsafe_allow_html=True)
                else:
                    fi = cur[cur["il"] == il_sec].sort_values("uretimden_satislar", ascending=False)
                    r_il = il_g.loc[il_sec]
                    st.markdown(f'<p style="font-weight:600;font-weight:700;font-size:1.25rem;margin:.6rem 0">'
                                f'{il_sec} · {int(r_il["firma"])} firma</p>'
                                f'<div class="sub">Satışlar {tl_buyuk(r_il["satis"])} · payı {pct(il_pay[il_sec])}'
                                + (f' · FAVÖK marjı {pct(r_il["favok"])}' if pd.notna(r_il["favok"]) else "") + '</div>',
                                unsafe_allow_html=True)
                    h_ = ""
                    for r in fi.head(12).itertuples():
                        h_ += (f'<div style="border-top:1px solid {LINE};padding:.45rem 0;display:flex;justify-content:space-between;gap:.8rem">'
                               f'<div style="font-size:.86rem">{r.unvan}<div class="sub" style="font-size:.72rem">'
                               f'{"İSO 500" if r.liste == 1 else "İkinci 500"} · sıra {int(r.sira)} · {r.nace}</div></div>'
                               f'<div style="font-weight:600;font-size:.84rem;white-space:nowrap">{tl_buyuk(r.uretimden_satislar)}</div></div>')
                    st.markdown(h_, unsafe_allow_html=True)
            src("İstanbul Sanayi Odası, İSO 500 ve İkinci 500 · il: firmanın bağlı olduğu sanayi/ticaret odasının ili "
                "(genel merkez ili değil) · il sınırları: Turkey-Maps-GeoJSON (Apache-2.0) · bej: listede firma yok ya da "
                "gösterge için yeterli veri yok")

            # 03 büyüme
            if len(ortak):
                ortak = ortak.assign(buyume=(ortak["uretimden_satislar"] / ortak["uretimden_satislar_once"] - 1) * 100)
                ortak = ortak[ortak["uretimden_satislar_once"] > 0]
                section("03", "Büyüme",
                        f"İki yıl da listede olan {len(ortak)} firma içinde satışlarını en çok artıran "
                        f"{ortak.loc[ortak['buyume'].idxmax(), 'unvan']} ({pct(ortak['buyume'].max(), 0, sign=True)}).")
                b_l, b_r = st.columns(2, gap="large")
                cols_ = ["unvan", "il", "buyume", "uretimden_satislar"]
                cfg_ = {"unvan": "Firma", "il": "İl", "buyume": st.column_config.NumberColumn("Satış değişimi %", format="%.1f"),
                        "uretimden_satislar": st.column_config.NumberColumn("Üretimden satışlar (₺)", format="%,.0f")}
                b_l.markdown("**En hızlı büyüyenler**")
                b_l.dataframe(ortak.nlargest(10, "buyume")[cols_], hide_index=True, width="stretch", column_config=cfg_)
                b_r.markdown("**En çok gerileyenler**")
                b_r.dataframe(ortak.nsmallest(10, "buyume")[cols_], hide_index=True, width="stretch", column_config=cfg_)

            # 04 tüm firmalar
            section("04", "Firma listesi")
            goster = cur.sort_values("uretimden_satislar", ascending=False)[
                ["sira", "unvan", "nace", "il", "uretimden_satislar", "favok", "ihracat_bin_usd", "calisan"]]
            st.dataframe(goster, hide_index=True, width="stretch", height=420, column_config={
                "sira": "Sıra", "unvan": "Firma", "nace": "NACE", "il": "İl",
                "uretimden_satislar": st.column_config.NumberColumn("Üretimden satışlar (₺)", format="%,.0f"),
                "favok": st.column_config.NumberColumn("FAVÖK (₺)", format="%,.0f"),
                "ihracat_bin_usd": st.column_config.NumberColumn("İhracat (bin $)", format="%,.0f"),
                "calisan": st.column_config.NumberColumn("Çalışan", format="%,d")})
            src("İstanbul Sanayi Odası, İSO 500 ve İkinci 500 (iso500.org.tr)")
    sunum_dugme(_ust, "firma", "Firmalar", globals().get("ad_f"))

# ================================================================ ÜRÜNLER (PRODTR)
def yillik_ort(s: pd.Series) -> pd.Series:
    s = s.dropna()
    g = s.groupby(s.index.year)
    return g.mean()[g.size() == 12].rename(lambda y: str(y))


def ufe_yillik(nace: str) -> pd.Series:
    if nace != "C" and "yiufe" in TS and nace in TS["yiufe"]:
        return yillik_ort(TS["yiufe"][nace])
    return yillik_ort(M["yiufe_imalat"])


USD_YIL = yillik_ort(USD)
U = load_urunler(_SURUM)
U6 = load_urun6(_SURUM)          # 6 haneli (CPA) ürün istatistikleri: sektör/alt sektör toplamları bu düzeyden
_, NADI_ = load_nace34(_SURUM)


def sbs_uretim(kod: str) -> pd.Series:
    """Yıllık Sanayi ve Hizmet İstatistikleri: üretim değeri (TL), yıl (str) -> değer; gizli yıllar yok."""
    d = load_yillik_uretim(_SURUM)
    if d.empty or kod not in d:
        return pd.Series(dtype=float)
    s_ = d[kod].dropna()
    s_.index = s_.index.astype(str)
    return s_


def sbs_son_yil(kod: str, en_gec: str) -> str | None:
    """Sektörün üretim değeri yayımlanmış en son yılı (en_gec ve öncesi)."""
    yl = [y_ for y_ in sbs_uretim(kod).index if int(y_) <= int(en_gec)]
    return yl[-1] if yl else None


def urun6_toplam(yil: str) -> pd.Series:
    """6 haneli ürün istatistiklerinden NACE 2'li sektör toplamları (TL); C = imalat toplamı."""
    if U6 is None or yil not in U6.deger:
        return pd.Series(dtype=float)
    t = U6.deger[yil].groupby(U6.bilgi["nace"].reindex(U6.deger.index)).sum(min_count=1)
    t["C"] = U6.deger[yil].sum(min_count=1)
    return t


def liste_html(baslik: str, satirlar: list[tuple[str, str, str]]) -> str:
    h = f'<div class="eyebrow" lang="tr" style="margin:.6rem 0 .3rem 0">{baslik}</div>'
    for ad_, alt_, deger_ in satirlar:
        h += (f'<div style="border-top:1px solid {LINE};padding:.5rem 0;display:flex;justify-content:space-between;gap:1rem">'
              f'<div><div style="font-size:.88rem">{ad_}</div><div class="sub" style="font-size:.74rem">{alt_}</div></div>'
              f'<div style="font-weight:700;font-size:1.15rem;color:{NAVY};white-space:nowrap">{deger_}</div></div>')
    return h


def mlr_usd(x: float) -> str:
    return f"{num(x / 1e9, 2 if abs(x) < 1e9 else 1)} mlr $"


def sektor_pazar_yillik(kod: str, son_yil: str) -> pd.DataFrame:
    """Yıllık (milyar $): üretim değeri (Yıllık Sanayi ve Hizmet İstatistikleri), ihracat, ithalat, yerli üretimden
    iç piyasa, yurt içi pazar, ithalatın pazardaki ve ihracatın üretimdeki payı. Üretim değeri gizli yıllar yoktur."""
    if "ihracat" not in TS or "ithalat" not in TS or kod not in TS["ihracat"]:
        return pd.DataFrame()
    sat = sbs_uretim(kod)

    def yil_top(s_):
        s_ = s_.dropna()
        g_ = s_.groupby(s_.index.year)
        return g_.sum()[g_.size() == 12].rename(lambda y_: str(y_)) / 1e6  # bin $ -> milyar $
    ex_y, im_y = yil_top(TS["ihracat"][kod]), yil_top(TS["ithalat"][kod])
    yl = [y_ for y_ in sat.index if y_ in ex_y.index and y_ in im_y.index and y_ in USD_YIL.index
          and int(y_) <= int(son_yil)]
    d_ = pd.DataFrame(index=yl)
    d_["satis"] = [sat[y_] / USD_YIL[y_] / 1e9 for y_ in yl]
    d_["ihracat"], d_["ithalat"] = ex_y.reindex(yl), im_y.reindex(yl)
    d_["yerli"] = (d_["satis"] - d_["ihracat"]).clip(lower=0)
    d_["pazar"] = d_["yerli"] + d_["ithalat"]
    d_["pazar_tl"] = d_["pazar"] * USD_YIL.reindex(yl).values
    d_["ith_pay"] = d_["ithalat"] / d_["pazar"] * 100
    d_["ihr_pay"] = d_["ihracat"] / d_["satis"] * 100
    return d_


def urun_ozet(kod: str, yil: str) -> dict:
    """Ürün sayısı, ilk 10 payı, nominal değişim, hacim, birim fiyat (6 haneli CPA ürün istatistikleri) ve
    Yİ-ÜFE; üretim değeri ve yıllık değişimi Yıllık Sanayi ve Hizmet İstatistikleri'nden."""
    y0 = str(int(yil) - 1)
    B = U6.bilgi if kod == "C" else U6.bilgi[U6.bilgi["nace"] == kod]
    yok = pd.Series(np.nan, index=B.index)
    V1 = U6.deger[yil].reindex(B.index) if yil in U6.deger else yok
    V0 = U6.deger[y0].reindex(B.index) if y0 in U6.deger else yok
    top_u = V1.sum()
    nom = (top_u / V0.sum() - 1) * 100 if V0.sum() > 0 else np.nan
    q1 = U6.miktar[yil].reindex(B.index) if yil in U6.miktar else yok
    q0 = U6.miktar[y0].reindex(B.index) if y0 in U6.miktar else yok
    ok = (q1 > 0) & (q0 > 0) & (V0 > 0) & (V1 > 0)
    hacim = ((V0[ok] * (q1[ok] / q0[ok])).sum() / V0[ok].sum() - 1) * 100 if ok.any() else np.nan
    kapsam = V1[ok].sum() / top_u * 100 if ok.any() else np.nan
    fiyat = ((1 + nom / 100) / (1 + hacim / 100) - 1) * 100 if not np.isnan(hacim) else np.nan
    uf_ = ufe_yillik(kod)
    sb = sbs_uretim(kod)
    ys = sbs_son_yil(kod, yil)
    ys0 = str(int(ys) - 1) if ys else None
    return dict(top=top_u, nom=nom, hacim=hacim, kapsam=kapsam, fiyat=fiyat,
                ufe=(uf_.get(yil, np.nan) / uf_.get(y0, np.nan) - 1) * 100,
                n=int((V1 > 0).sum()),
                n_gizli=int(U6.gizli[yil].reindex(B.index).fillna(False).sum()) if yil in U6.gizli else 0,
                ilk10=V1.nlargest(10).sum() / top_u * 100 if top_u else np.nan,
                uy=ys, uretim=sb.get(ys, np.nan) if ys else np.nan,
                u_nom=(sb[ys] / sb[ys0] - 1) * 100 if ys and ys0 in sb.index else np.nan,
                u_ufe=(uf_.get(ys, np.nan) / uf_.get(ys0, np.nan) - 1) * 100 if ys else np.nan)


with tab_urun:
    _ust = sunum_basla("urun")
    if U is None:
        st.info("Ürün verisi yok. `data/ham/` klasörüne TÜİK dosyalarını koyup `python scripts/urunler.py` çalıştırın.",
                icon="ℹ️")
    else:
        yillar_u = [c for c in U.deger.columns if U.deger[c].notna().any()]
        u1, u2 = st.columns([1, 3])
        yil_u = u1.selectbox("Yıl", yillar_u[::-1], key="u_yil")
        nace_ops = ["C"] + sorted(U.bilgi["nace"].unique())
        senkron("u_sektor", nace_ops)
        u_sek = u2.selectbox("Sektör", nace_ops, key="u_sektor",
                             format_func=lambda c: "C · İmalat sanayii (toplam)" if c == "C"
                             else f"{c} · {ADLAR.get(c, (c,))[0]}")
        y0 = str(int(yil_u) - 1)
        B = U.bilgi if u_sek == "C" else U.bilgi[U.bilgi["nace"] == u_sek]
        V1 = U.deger.loc[B.index, yil_u]
        V0 = U.deger.loc[B.index, y0] if y0 in U.deger else pd.Series(np.nan, index=B.index)
        top_u = V1.sum()
        nom = (top_u / V0.sum() - 1) * 100 if V0.sum() > 0 else np.nan
        # hacim: iki yılda da değeri ve miktarı olan PRODTR kalemleri (önceki yıl fiyatlarıyla)
        kodlar_ = [k for k in B.index if not B.loc[k, "gizli"]]
        q1 = U.miktar.reindex(kodlar_)[yil_u] if yil_u in U.miktar else pd.Series(dtype=float)
        q0 = U.miktar.reindex(kodlar_)[y0] if y0 in U.miktar else pd.Series(dtype=float)
        ok = (q1 > 0) & (q0 > 0) & (V0.reindex(kodlar_) > 0) & (V1.reindex(kodlar_) > 0)
        hacim = ((V0.reindex(kodlar_)[ok] * (q1[ok] / q0[ok])).sum() / V0.reindex(kodlar_)[ok].sum() - 1) * 100 \
            if ok.any() else np.nan
        kapsam = V1.reindex(kodlar_)[ok].sum() / top_u * 100 if ok.any() else np.nan
        fiyat_u = ((1 + nom / 100) / (1 + hacim / 100) - 1) * 100 if not np.isnan(hacim) else np.nan
        uf_ = ufe_yillik(u_sek)
        ufe_art = (uf_.get(yil_u, np.nan) / uf_.get(y0, np.nan) - 1) * 100
        ad_u = "İmalat sanayii" if u_sek == "C" else ADLAR.get(u_sek, (u_sek, u_sek))[0]

        usd_k = USD_YIL.get(yil_u, np.nan)
        dolar_txt = (f'<div class="sub" style="margin-top:.3rem">≈ <b style="font-weight:700;font-size:1.5rem;'
                     f'color:{NAVY}">{num(top_u / usd_k / 1e9, 1)} mlr $</b> · {yil_u} ortalama kuru {num(usd_k, 2)} ₺</div>'
                     if pd.notna(usd_k) else "")
        st.markdown(f'<div class="eyebrow" lang="tr">Ürünler · sanayi ürün istatistikleri · {yil_u}</div>'
                    f'<div class="hero">{ad_u if len(ad_u) < 30 else ADLAR[u_sek][1]}</div>'
                    f'<p style="margin:1rem 0 .2rem 0;font-weight:600;font-size:.88rem">Satış değeri, toplam (₺)</p>'
                    f'<div class="big neu" style="font-size:clamp(2.2rem,4vw,2.8rem)">{tl_buyuk(top_u)}</div>' + dolar_txt,
                    unsafe_allow_html=True)
        if not np.isnan(nom):
            reel_ = "reel olarak büyüdü" if nom > ufe_art else "reel olarak geriledi"
            ust = "üzerinde" if nom > ufe_art else "altında"
            cumle = (f"Satış değeri bir önceki yıla göre {'arttı' if nom > 0 else 'azaldı'}; üretici fiyatlarındaki "
                     f"artışın ({pct(ufe_art)}) {ust} kaldığı için {reel_}.")
            if not np.isnan(hacim):
                cumle += (" Miktarı izlenebilen ürünlerde artışın neredeyse tamamı fiyattan geldi."
                          if abs(hacim) < 2 else
                          f" Miktarı izlenebilen ürünlerde hacim {pct(hacim, sign=True)} değişti.")
            st.markdown(f'<p class="lead" style="margin:1rem 0">{cumle}</p>', unsafe_allow_html=True)
        n_urun = int((V1 > 0).sum())
        stats([("Satış verisi olan ürün", num(n_urun, 0), yil_u),
               ("İlk 10 ürünün payı", pct(V1.nlargest(10).sum() / top_u * 100), ""),
               ("Satış değeri, yıllık", pct(nom, sign=True), "nominal ₺"),
               ("Miktar (hacim)", pct(hacim, sign=True) if not np.isnan(hacim) else "—",
                f"satış değerinin %{num(kapsam, 0)} kadarı" if not np.isnan(kapsam) else ""),
               ("Birim fiyat", pct(fiyat_u, sign=True) if not np.isnan(fiyat_u) else "—",
                f"Yİ-ÜFE yıllık ort. {pct(ufe_art)}")])

        # 01 yurt içi pazar: sektör toplamı (yıllar) + ürün bazında listeler
        def sektor_pazar(kod: str) -> pd.DataFrame:
            return sektor_pazar_yillik(kod, yil_u)

        SP = sektor_pazar(u_sek)
        tic_yillari = set(U.ticaret["yil"].unique())
        if not SP.empty and yil_u in SP.index:
            r_ = SP.loc[yil_u]
            onceki_y = str(int(yil_u) - 1)
            uf_s = ufe_yillik(u_sek)
            reel_p = ((SP.loc[yil_u, "pazar_tl"] / SP.loc[onceki_y, "pazar_tl"])
                      / (uf_s.get(yil_u, np.nan) / uf_s.get(onceki_y, np.nan)) - 1) * 100 if onceki_y in SP.index else np.nan
            bas_y = str(max(int(SP.index[0]), int(yil_u) - 5))
            n_y = int(yil_u) - int(bas_y)
            cagr = lambda col: ((SP.loc[yil_u, col] / SP.loc[bas_y, col]) ** (1 / n_y) - 1) * 100 if n_y > 0 else np.nan
            c_p, c_y, c_i = cagr("pazar"), cagr("yerli"), cagr("ithalat")
            fark_pay = r_["ith_pay"] - SP.loc[bas_y, "ith_pay"]
            pay_yon = (f"%{num(r_['ith_pay'], 0)} civarında yatay seyretti" if abs(fark_pay) < 2 else
                       f"{num(SP.loc[bas_y, 'ith_pay'], 0)}'den %{num(r_['ith_pay'], 0)}'e "
                       f"{'yükseldi' if fark_pay > 0 else 'geriledi'}")
            net = (f"Sektör net ihracatçı; ihracatı ithalatının {num(r_['ihracat'] / r_['ithalat'], 1)} katı, "
                   if r_["ihracat"] > r_["ithalat"] else
                   f"Sektör net ithalatçı; ithalatı ihracatının {num(r_['ithalat'] / max(r_['ihracat'], 1e-9), 1)} katı, ")
            ad_k = trk(ad_u) if u_sek != "C" else "imalat sanayii"
            section("01", "Yurt içi pazar",
                    f"{yil_u} yılında {ad_k} iç pazarı {num(r_['pazar'], 1)} mlr $ ({num(r_['pazar_tl'], 1)} mlr ₺); "
                    f"bir önceki yıla göre reel olarak %{num(abs(reel_p), 1)} {'büyüdü' if reel_p > 0 else 'daraldı'}. "
                    f"{bas_y}–{yil_u} arasında pazar dolar bazında yılda ortalama %{num(abs(c_p), 1)} "
                    f"{'büyüdü' if c_p > 0 else 'daraldı'}. İthalatın pazardaki payı {pay_yon}. "
                    f"{net}üretimin %{num(r_['ihr_pay'], 0)} kadarı yurt dışına satılıyor.")
            stats([("Pazar büyüklüğü", f'{num(r_["pazar_tl"], 1)}<span class="p" style="font-size:.5em"> mlr ₺</span>',
                    f"{yil_u} · {num(r_['pazar'], 1)} mlr $"),
                   ("Reel değişim", f'<span class="{cls(reel_p)}">{pct(reel_p, sign=True)}</span>', "bir önceki yıla göre"),
                   ("Yıllık ortalama büyüme ($)", f'<span class="{cls(c_p)}">{pct(c_p, sign=True)}</span>', f"{bas_y}–{yil_u}"),
                   ("İthalatın pazardaki payı", pct(r_['ith_pay']), f"{bas_y}: {pct(SP.loc[bas_y, 'ith_pay'])}"),
                   ("İhracatın üretimdeki payı", pct(r_["ihr_pay"]), "")])
            fpz = go.Figure()
            fpz.add_bar(x=SP.index, y=SP["yerli"], name="Yerli üretimden iç piyasaya", marker_color=NAVY,
                        hovertemplate="%{x}: %{y:.1f} mlr $<extra>Yerli üretimden iç piyasaya</extra>")
            fpz.add_bar(x=SP.index, y=SP["ithalat"], name="İthalat", marker_color=OCHRE,
                        hovertemplate="%{x}: %{y:.1f} mlr $<extra>İthalat</extra>")
            fpz.add_scatter(x=SP.index, y=SP["ith_pay"], name="İthalat nüfuzu (%, sağ eksen)", yaxis="y2",
                            mode="lines+markers", line=dict(color=RED, width=2), marker=dict(size=6),
                            hovertemplate="%{x}: %{y:.1f}%<extra>İthalat nüfuzu</extra>")
            fpz.update_layout(height=420, barmode="stack", bargap=.35, margin=dict(l=4, r=8, t=40, b=24),
                              paper_bgcolor="rgba(0,0,0,0)", plot_bgcolor="rgba(0,0,0,0)",
                              font=dict(family=FONT, size=11, color=MUTED),
                              legend=dict(orientation="h", y=1.02, yanchor="bottom", x=0, font=dict(color=INK, size=11)),
                              yaxis=dict(title="milyar $", gridcolor="#E7E6E6", rangemode="tozero"),
                              yaxis2=dict(overlaying="y", side="right", ticksuffix="%", showgrid=False, tickformat=".0f",
                                          range=[0, max(SP["ith_pay"].max() * 1.25, 10)]))
            fpz.update_xaxes(type="category", showgrid=False, linecolor=LINE)
            grafik(fpz, width="stretch", config=CFG)
            src("TÜİK Yıllık Sanayi ve Hizmet İstatistikleri (üretim değeri), TÜİK ISIC Rev.4 dış ticaret (TCMB EVDS), "
                "TCMB kur · milyar dolar · pazar = üretim değeri − ihracat + ithalat")
            st.markdown(f'<div class="secd" style="margin-top:.6rem">{bas_y}–{yil_u} arasında yerli üreticilerin iç piyasa '
                        f'satışları dolar bazında yılda ortalama {pct(c_y, sign=True)}, ithalat {pct(c_i, sign=True)} '
                        f'değişti.</div>', unsafe_allow_html=True)
        if int(yil_u) in tic_yillari and yil_u in USD_YIL:
            if SP.empty or yil_u not in SP.index:
                section("01", "Yurt içi pazar")
            st.markdown('<p style="font-weight:600;margin-top:1.2rem">Ürün bazında iç pazar</p>'
                        f'<div class="secd">İç pazar = yurt içi satış − ihracat + ithalat. Birbirine GTİP üzerinden bağlı '
                        f'PRODTR kodları tek pazar olarak toplanır; (+n) birlikte sayılan ek ürün sayısıdır.</div>',
                        unsafe_allow_html=True)
            P1 = pazar_tablosu(U, int(yil_u), USD_YIL[yil_u])
            if int(y0) in tic_yillari and y0 in USD_YIL:
                P0 = pazar_tablosu(U, int(y0), USD_YIL[y0])
                P1["buyume"] = (P1["pazar"] / P0["pazar"].reindex(P1.index) - 1) * 100
            else:
                P1["buyume"] = np.nan
            P1["nace"] = "C" + P1["kod"].str[:2]
            Px = P1 if u_sek == "C" else P1[P1["nace"] == u_sek]
            Px = Px[Px["ticaret_var"]].dropna(subset=["pazar"])
            # ihracatı yurt içi satıştan büyük görünen gruplar eşleme tutarsızlığına işaret eder
            Px = Px[Px["X"] <= Px["satis_usd"] * 1.05]
            Px = Px.assign(ad=[kisalt(U.bilgi["ad"].get(k, k)) + (f" (+{n - 1})" if n > 1 else "")
                               for k, n in zip(Px["kod"], Px["n"])])
            buyuk = Px.nlargest(min(100, len(Px)), "pazar")
            bb_ = buyuk.dropna(subset=["buyume"])
            c1_, c2_ = st.columns(2, gap="large")
            c1_.markdown(liste_html("Pazarı en büyük ürünler", [
                (r.ad, f"ithalatın payı %{num(r.ithalat_payi, 0)} · yıllık {pct(r.buyume, sign=True)}", mlr_usd(r.pazar))
                for r in Px.nlargest(8, "pazar").itertuples()]), unsafe_allow_html=True)
            c2_.markdown(liste_html("İthalata en bağımlı ürünler", [
                (r.ad, f"pazar {mlr_usd(r.pazar)}", f"%{num(min(r.ithalat_payi, 100), 0)}")
                for r in buyuk.nlargest(8, "ithalat_payi").itertuples()]), unsafe_allow_html=True)
            c3_, c4_ = st.columns(2, gap="large")
            c3_.markdown(liste_html("Pazarı en hızlı büyüyenler ($)", [
                (r.ad, f"pazar {mlr_usd(r.pazar)} · ithalatın payı %{num(r.ithalat_payi, 0)}", pct(r.buyume, sign=True))
                for r in bb_[bb_["buyume"] > 0].nlargest(8, "buyume").itertuples()]), unsafe_allow_html=True)
            c4_.markdown(liste_html("Pazarı en hızlı daralanlar ($)", [
                (r.ad, f"pazar {mlr_usd(r.pazar)} · ithalatın payı %{num(r.ithalat_payi, 0)}", pct(r.buyume, sign=True))
                for r in bb_[bb_["buyume"] < 0].nsmallest(8, "buyume").itertuples()]), unsafe_allow_html=True)
            src(f"TÜİK sanayi ürün istatistikleri (PRODTR) ve GTİP–PRODTR eşlemesi · dış ticaret: UN Comtrade (HS6) · "
                f"TL→$ dönüşümü {yil_u} ortalama kuru ({num(USD_YIL[yil_u], 2)}) · listeler en büyük 100 pazar içinden · ihracatı satıştan büyük görünen gruplar hariç")
        else:
            st.caption("Bu yıl için ürün bazında dış ticaret verisi yok; ürün listeleri hesaplanmadı.")

        # 02 en büyük ürünler
        section("02", "En büyük ürünler", f"{yil_u} satış değerine göre ilk 15 ürün ve yıllık değişimleri.")
        ilk15 = V1.nlargest(15)
        deg_ = ((ilk15 / V0.reindex(ilk15.index) - 1) * 100)
        fu = go.Figure(go.Bar(
            x=ilk15.values[::-1] / 1e9, y=[kisalt(U.bilgi.loc[k, "ad"], 60) for k in ilk15.index[::-1]],
            orientation="h", marker_color=NAVY,
            text=[f"{num(v / 1e9, 0)} mlr ₺ · {pct(d, sign=True)}" for v, d in zip(ilk15.values[::-1], deg_.values[::-1])],
            textposition="outside", textfont=dict(size=10, color=INK), cliponaxis=False,
            customdata=[U.bilgi.loc[k, "ad"] for k in ilk15.index[::-1]],
            hovertemplate="%{customdata}<br>%{x:,.1f} mlr ₺<extra></extra>"))
        fu.update_layout(height=560, margin=dict(l=4, r=140, t=6, b=6), paper_bgcolor="rgba(0,0,0,0)",
                         plot_bgcolor="rgba(0,0,0,0)", font=dict(family=FONT, size=11, color=INK), bargap=.35)
        fu.update_xaxes(visible=False)
        grafik(fu, width="stretch", config=CFG)

        # 03 ürün tablosu
        section("03", "Ürün tablosu")
        son10 = [c for c in U.deger.columns if c.isdigit() and int(c) > int(yil_u) - 10 and int(c) <= int(yil_u)]
        tab_ = pd.DataFrame({
            "Kod": B.index, "Ürün": B["ad"].values,
            "Satış değeri (mn ₺)": (V1 / 1e6).round(1).values,
            "Yıllık %": ((V1 / V0 - 1) * 100).round(1).values,
            "Miktar yıllık %": [((q1.get(k) / q0.get(k) - 1) * 100) if k in q1.index and q0.get(k, 0) > 0 else np.nan
                                for k in B.index],
            "Son 10 yıl": [U.deger.loc[k, son10].fillna(0).tolist() for k in B.index],
        }).dropna(subset=["Satış değeri (mn ₺)"]).sort_values("Satış değeri (mn ₺)", ascending=False)
        st.dataframe(tab_, hide_index=True, width="stretch", height=480, column_config={
            "Yıllık %": st.column_config.NumberColumn(format="%.1f"),
            "Miktar yıllık %": st.column_config.NumberColumn(format="%.1f"),
            "Satış değeri (mn ₺)": st.column_config.NumberColumn(format="%,.1f"),
            "Son 10 yıl": st.column_config.LineChartColumn("Satış değeri, son 10 yıl")})
        src("TÜİK, Sanayi Ürün İstatistikleri Veri Tabanı 2005–2025 · gizli (c) PRODTR değerleri, açıklanan PRODCOM "
            "toplamından kalan fark olarak '(gizli alt kalemler)' satırında gösterilir")
    sunum_dugme(_ust, "urun", "Ürünler", globals().get("ad_u"))

# ================================================================ KOD ANALİZİ
with tab_kod:
    _ust = sunum_basla("kod")
    if U is None:
        st.info("Ürün verisi yok. `python scripts/urunler.py` çalıştırın.", icon="ℹ️")
    else:
        st.markdown('<div class="eyebrow" lang="tr">Kod analizi</div><div class="hero">PRODTR ↔ GTİP</div>'
                    '<div class="sub">Eşleşen ürünün TL, dolar ve reel büyümesi; NACE sınıfı ve sektör içindeki yeri.</div>',
                    unsafe_allow_html=True)
        ornek = st.segmented_control("Örnekler", ["Transformatör", "Taşıt parçaları", "Çelik boru", "Çikolata"],
                                     key="k_ornek", label_visibility="collapsed")
        ara = st.text_input("PRODTR ya da GTİP kodu veya ürün adı", value=ornek or "",
                            key=f"k_ara_{ornek}", placeholder="ör. 27.11.41, 850421, transformatör")
        q_ = ara.strip()
        if q_:
            qd = q_.replace(".", "").replace(" ", "")
            kod_ad = U.bilgi[~U.bilgi["gizli"]][["kod", "ad"]].drop_duplicates("kod")
            m1 = kod_ad[kod_ad["kod"].str.replace(".", "", regex=False).str.startswith(qd) |
                        kod_ad["ad"].str.contains(q_, case=False, na=False, regex=False)]["kod"].tolist()
            e_ = U.eslesme
            m2 = e_[e_["gtip"].str.startswith(qd) | e_["gtip_ad"].str.contains(q_, case=False, na=False, regex=False)][
                "prodtr"].tolist()
            adaylar = list(dict.fromkeys([k for k in m1 + m2 if k in U.deger.index]))
            if not adaylar:
                st.warning("Eşleşen PRODTR kodu bulunamadı.")
            else:
                son_y = [c for c in U.deger.columns if U.deger[c].notna().any()][-1]
                adaylar.sort(key=lambda k: -(U.deger.loc[k, son_y] if pd.notna(U.deger.loc[k, son_y]) else -1))
                k_sec = st.selectbox(f"{len(adaylar)} eşleşen ürün", adaylar[:80], key="k_sec",
                                     format_func=lambda k: f"{k} · {kisalt(U.bilgi.loc[k, 'ad'], 120)}")
                bi = U.bilgi.loc[k_sec]
                seri = U.deger.loc[k_sec].dropna()
                seri.index = seri.index.astype(str)
                uf_k = ufe_yillik(bi["nace"])
                usd_s = seri / USD_YIL.reindex(seri.index)
                reel_s = seri / uf_k.reindex(seri.index) * uf_k.get(seri.index[-1], np.nan)
                gy = lambda s: (s.iloc[-1] / s.iloc[-2] - 1) * 100 if len(s.dropna()) > 1 else np.nan
                sek_v = U.deger.loc[U.bilgi.index[U.bilgi["nace"] == bi["nace"]], son_y]
                sira = int((sek_v > seri.get(son_y, 0)).sum()) + 1 if son_y in seri else None
                st.markdown(f'<p class="lead" style="margin:1rem 0"><b>{k_sec}</b> · {bi["ad"]}</p>',
                            unsafe_allow_html=True)
                stats([("Satış değeri", tl_buyuk(seri.iloc[-1]) if len(seri) else "—", seri.index[-1] if len(seri) else ""),
                       ("TL büyümesi", pct(gy(seri), sign=True), "yıllık, nominal"),
                       ("Dolar büyümesi", pct(gy(usd_s.dropna()), sign=True), "yıllık ortalama kurla"),
                       ("Reel büyüme", pct(gy(reel_s.dropna()), sign=True), "sektör Yİ-ÜFE ile arındırılmış")])
                n4 = bi["nace4"]
                stats([("NACE sınıfı", n4, kisalt(NADI_.get(n4, ""), 70)),
                       ("Sektör", bi["nace"], ADLAR.get(bi["nace"], ("",))[0]),
                       ("Sektör içindeki sırası", f"{sira}." if sira else "—", f"{int(sek_v.notna().sum())} ürün içinde"),
                       ("Sektördeki payı", pct(seri.get(son_y, np.nan) / sek_v.sum() * 100, 2), f"satış değeri, {son_y}")])
                gk = st.segmented_control("Görünüm", ["TL", "Dolar", "Reel TL"], default="TL",
                                          key="k_gor", label_visibility="collapsed")
                s_ = {"TL": seri / 1e6, "Dolar": usd_s / 1e6, "Reel TL": reel_s / 1e6}[gk]
                fk = base_fig(320)
                fk.add_bar(x=s_.index, y=s_.values, marker_color=NAVY,
                           hovertemplate="%{x}: %{y:,.1f} mn<extra></extra>")
                fk.update_xaxes(dtick=1, tickformat=None, type="category")
                fk.update_yaxes(tickformat=",.0f", ticksuffix=" mn")
                grafik(fk, width="stretch", config=CFG)
                mq = U.miktar.loc[k_sec].dropna() if k_sec in U.miktar.index else pd.Series(dtype=float)
                if len(mq) > 1:
                    mq.index = mq.index.astype(str)
                    bf = (U.deger_prodtr.loc[k_sec].reindex(mq.index) / mq).dropna()
                    st.caption(f"Satış miktarı ({U.birim.get(k_sec, '')}): son yıl {num(mq.iloc[-1], 0)}, yıllık "
                               f"{pct(gy(mq), sign=True)} · birim fiyat yıllık {pct(gy(bf), sign=True)}")
                src("TÜİK, Sanayi Ürün İstatistikleri Veri Tabanı · reel: sektör Yİ-ÜFE yıllık ortalaması · "
                    "dolar: yıllık ortalama USD/TRY")

                # bağlı GTİP kodları
                gt = U.eslesme[U.eslesme["prodtr"] == k_sec][["gtip", "gtip_ad", "hs6"]]
                if len(gt):
                    section("", "Eşleşen GTİP kodları",
                            f"{len(gt)} GTİP kodu bu PRODTR koduna eşleniyor. Dış ticaret HS6 düzeyindedir; aynı HS6 "
                            "başka ürünlerle paylaşılıyorsa tutar o ürünleri de kapsar.")
                    tic_ = U.ticaret.pivot_table(index="hs6", columns=["akis", "yil"], values="deger_usd", aggfunc="sum")
                    for yy in sorted(U.ticaret["yil"].unique())[-1:]:
                        gt[f"İthalat {yy} (mn $)"] = (gt["hs6"].map(tic_.get(("M", yy), pd.Series(dtype=float))) / 1e6).round(1)
                        gt[f"İhracat {yy} (mn $)"] = (gt["hs6"].map(tic_.get(("X", yy), pd.Series(dtype=float))) / 1e6).round(1)
                    st.dataframe(gt.rename(columns={"gtip": "GTİP", "gtip_ad": "Tanım", "hs6": "HS6"}),
                                 hide_index=True, width="stretch")
                    src("TÜİK GTİP 2018–PRODTR 2018 eşleme tablosu · UN Comtrade (HS6)")
    sunum_dugme(_ust, "kod", "Kod analizi", globals().get("q_") or None)

# ================================================================ VERİ
with tab_veri:
    section("", "Veri ve indirme", "Panodaki tüm seriler. Tablolar en yeni dönem üstte olacak şekilde sıralıdır.")
    makro = M.copy()
    makro["usdtry"] = USD
    makro.index = makro.index.astype(str)
    st.markdown("**Makro göstergeler (düzey)**")
    st.dataframe(makro.iloc[::-1], width="stretch", height=320)
    sek = S.rename(columns={k: f"{k} {v[1]}" for k, v in SEKTORLER.items()})
    sek.index = sek.index.astype(str)
    st.markdown("**Sektör üretim endeksleri (2021=100)**")
    st.dataframe(sek.iloc[::-1], width="stretch", height=320)

    for ad_, df_ in TS.items():
        d_ = df_.copy(); d_.index = d_.index.astype(str)
        st.markdown(f"**TÜİK · {T.aciklama[ad_]}**")
        st.dataframe(d_.iloc[::-1], width="stretch", height=240)
    buf = io.BytesIO()
    with pd.ExcelWriter(buf) as xw:
        makro.to_excel(xw, sheet_name="makro")
        sek.to_excel(xw, sheet_name="sektor_uretim")
        for ad_, df_ in TS.items():
            d_ = df_.copy(); d_.index = d_.index.astype(str)
            d_.to_excel(xw, sheet_name=f"tuik_{ad_}"[:31])
    c1, c2, c3 = st.columns(3)
    c1.download_button("Makro (CSV)", makro.to_csv().encode("utf-8-sig"), "makro.csv", "text/csv")
    c2.download_button("Sektörler (CSV)", sek.to_csv().encode("utf-8-sig"), "sektor_uretim.csv", "text/csv")
    c3.download_button("Tümü (Excel)", buf.getvalue(), "sektor_atlasi.xlsx",
                       "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
    src("TÜİK ve TCMB, EVDS üzerinden · seri kodları `data.py` içinde")



# Yurt içi pazar ($): Yıllık Sanayi ve Hizmet İstatistikleri üretim değeri (yıllık ortalama kurla $) − ihracat + ithalat.
# Yerli üretimden iç piyasa negatifse 0 alınır.
PAZAR_YILI = (str(max(int(c) for c in U.deger.columns if U.deger[c].notna().any())) if U is not None else "")


def yurtici_pazar(kod: str, yil: str) -> float:
    """Yurt içi pazar ($) = max(üretim değeri / ortalama kur − ihracat, 0) + ithalat; üretim değeri Yıllık Sanayi ve
    Hizmet İstatistikleri'nden (gizli ya da yayımlanmamışsa NaN)."""
    if "ihracat" not in TS or "ithalat" not in TS or yil not in USD_YIL.index:
        return np.nan
    sat = sbs_uretim(kod).get(yil, np.nan)

    def yil_top(s_):
        s_ = s_.dropna()
        s_ = s_[s_.index.year == int(yil)]
        return s_.sum() * 1000 if len(s_) == 12 else np.nan  # bin $ -> $
    if kod in TS["ihracat"] and kod in TS["ithalat"]:
        ex, im = yil_top(TS["ihracat"][kod]), yil_top(TS["ithalat"][kod])
    else:  # dış ticareti olmayan hizmet sektörü (C33 kurulum ve onarım): pazar = satış
        ex = im = 0.0
    if np.isnan(sat) or np.isnan(ex) or np.isnan(im):
        return np.nan
    return max(sat / USD_YIL[yil] - ex, 0) + im


def mlr_usd_kisa(x: float) -> str:
    return f"{num(x / 1e9, 1)} mlr $"


def il_haritasi(iv: pd.Series, fmt, h: int = 340, etiket_n: int = 8, hover_ek: dict | None = None) -> go.Figure | None:
    """İl choropleth'i (iv: il -> değer); boş iller gri, ilk n ilin adı haritada."""
    geo = load_geojson()
    if not geo or not len(iv):
        return None
    ad_map = {"Afyonkarahisar": "Afyon"}
    tum = [f_["properties"]["name"] for f_ in geo["features"]]
    fm = go.Figure(go.Choropleth(geojson=geo, locations=tum, z=[0] * len(tum), featureidkey="properties.name",
                                 showscale=False, colorscale=[[0, "#E7E6E6"], [1, "#E7E6E6"]],
                                 marker_line_color="#FFFFFF", marker_line_width=.5, hoverinfo="skip"))
    fm.add_trace(go.Choropleth(
        geojson=geo, locations=[ad_map.get(k, k) for k in iv.index], z=iv.values, featureidkey="properties.name",
        colorscale=[[0, PALE], [1, NAVY]], marker_line_color="#FFFFFF", marker_line_width=.5,
        customdata=[[k, fmt(v), (hover_ek or {}).get(k, "")] for k, v in iv.items()],
        hovertemplate="<b>%{customdata[0]}</b><br>%{customdata[1]}<br>%{customdata[2]}<extra></extra>",
        colorbar=dict(orientation="h", thickness=7, len=.6, y=-.02, x=.5, xanchor="center", outlinewidth=0,
                      tickvals=[iv.min(), iv.max()], ticktext=[fmt(iv.min()), fmt(iv.max())],
                      tickfont=dict(size=10))))
    mrk = {}
    for f_ in geo["features"]:
        g_ = f_["geometry"]
        polys = g_["coordinates"] if g_["type"] == "MultiPolygon" else [g_["coordinates"]]
        pts = max(polys, key=lambda pl: len(pl[0]))[0]
        mrk[f_["properties"]["name"]] = (np.mean([p_[0] for p_ in pts]), np.mean([p_[1] for p_ in pts]))
    ilk = [ad_map.get(k, k) for k in iv.sort_values(ascending=False).index[:etiket_n]]
    ilk = [k for k in ilk if k in mrk]
    fm.add_scattergeo(lon=[mrk[k][0] for k in ilk], lat=[mrk[k][1] for k in ilk], text=ilk, mode="text",
                      hoverinfo="skip", textfont=dict(size=9.5, color=INK, family=FONT))
    fm.update_geos(fitbounds="geojson", visible=False, bgcolor="rgba(0,0,0,0)")
    fm.update_layout(height=h, margin=dict(l=0, r=0, t=0, b=0), paper_bgcolor="rgba(0,0,0,0)", showlegend=False)
    return fm


@st.cache_data(show_spinner=False)
def bddk_kredi(surum: float = 0) -> pd.DataFrame:
    """BDDK sektörel kredi dağılımı, imalat alt kalemleri (bin TL); scripts/bddk.py üretir."""
    from pathlib import Path
    f = Path(__file__).parent / "data" / "bddk_sektor_kredi.csv"
    return pd.read_csv(f) if f.exists() else pd.DataFrame()


@st.cache_data(show_spinner=False)
def tim_ulke_yillik(surum: float = 0) -> pd.DataFrame:
    """TİM ülkelere göre yıllık ihracat (1000 $): tam yıllar ve son yılın yılbaşından bugüne; scripts/tim.py üretir."""
    from pathlib import Path
    f = Path(__file__).parent / "data" / "tim_ulke_yillik.csv"
    return pd.read_csv(f) if f.exists() else pd.DataFrame()


@st.cache_data(show_spinner=False)
def tim_sektor_ulke(surum: float = 0) -> pd.DataFrame:
    """TİM ülkelere göre sektörel ihracat (1000 $): son iki tam yıl ve son yılın yılbaşından bugüne."""
    from pathlib import Path
    f = Path(__file__).parent / "data" / "tim_sektor_ulke.csv"
    return pd.read_csv(f) if f.exists() else pd.DataFrame()


@st.cache_data(show_spinner=False)
def imf_tur_ithalat(surum: float = 0) -> pd.DataFrame:
    """IMF IMTS: Türkiye'nin ortak ülkelere göre aylık ithalatı ($); scripts/imf.py üretir."""
    from pathlib import Path
    f = Path(__file__).parent / "data" / "imf_tur_ithalat_ulke.csv"
    return pd.read_csv(f) if f.exists() else pd.DataFrame()


@st.cache_data(show_spinner=False)
def imf_weo(surum: float = 0) -> pd.DataFrame:
    """IMF WEO: ülke gruplarının ve Türkiye'nin reel GSYH büyümesi ve tahminleri (%); scripts/imf.py üretir."""
    from pathlib import Path
    f = Path(__file__).parent / "data" / "imf_weo_buyume.csv"
    return pd.read_csv(f) if f.exists() else pd.DataFrame()


@st.cache_data(show_spinner=False)
def imf_dis_ticaret(surum: float = 0) -> pd.DataFrame:
    """IMF ITG: seçili yükselen piyasaların aylık mal ihracatı ve ithalatı ($); scripts/imf.py üretir."""
    from pathlib import Path
    f = Path(__file__).parent / "data" / "imf_dis_ticaret.csv"
    return pd.read_csv(f) if f.exists() else pd.DataFrame()


@st.cache_data(show_spinner=False)
def tim_ulke(surum: float = 0) -> pd.DataFrame:
    """TİM ülkelere göre ihracat: son 12 ay ve önceki 12 ay (1000 $); scripts/tim.py üretir."""
    from pathlib import Path
    f = Path(__file__).parent / "data" / "tim_ulke_ihracat.csv"
    return pd.read_csv(f, index_col=0) if f.exists() else pd.DataFrame()


def ihracat_haritasi(tim: pd.DataFrame, h: int = 480) -> go.Figure:
    """Ülkelere göre son 12 ay ihracatın dünya haritası (renk: tutar, logaritmik); Türkiye koyu."""
    from ulkeler import ISO3
    d = tim[~tim["serbest_bolge"]].copy()
    d["iso"] = [ISO3.get(u) for u in d.index]
    d = d[d["iso"].notna() & (d["son12"] > 0)]
    d["deg"] = (d["son12"] / d["onceki12"].where(d["onceki12"] > 0) - 1) * 100
    d["ad"] = [ulke_adi(u) for u in d.index]
    d["metin"] = [f"{num(v / 1e6, 2)} mlr $" + (f" · {pct(g, sign=True)}" if pd.notna(g) else "")
                  for v, g in zip(d["son12"], d["deg"])]
    log = np.log10(d["son12"] * 1000)  # $ cinsinden
    ticks = [7, 8, 9, 10]  # 10 mn $, 100 mn $, 1 mlr $, 10 mlr $
    f = go.Figure(go.Choropleth(
        locations=d["iso"], z=log, locationmode="ISO-3", customdata=np.c_[d["ad"], d["metin"]],
        colorscale=[[0, "#EEF2F9"], [.35, "#B4C6E7"], [.7, BLUE], [1, NAVY]], zmin=6.5, zmax=log.max(),
        marker_line_color="#FFFFFF", marker_line_width=.4,
        hovertemplate="<b>%{customdata[0]}</b><br>%{customdata[1]}<extra></extra>",
        colorbar=dict(title=dict(text="", side="right"), tickvals=ticks,
                      ticktext=["10 mn $", "100 mn $", "1 mlr $", "10 mlr $"], thickness=8, len=.55,
                      x=.0, xanchor="left", y=.08, yanchor="bottom", orientation="h",
                      tickfont=dict(size=9, color=MUTED), outlinewidth=0)))
    f.add_trace(go.Choropleth(locations=["TUR"], z=[1], locationmode="ISO-3", showscale=False,
                              colorscale=[[0, DARK], [1, DARK]], marker_line_color="#FFFFFF",
                              hovertemplate="Türkiye<extra></extra>"))
    f.update_geos(projection_type="natural earth", showframe=False, showcoastlines=False,
                  showland=True, landcolor="#F2F2F2", showcountries=False, showocean=False,
                  lataxis_range=[-58, 84], bgcolor="rgba(0,0,0,0)")
    f.update_layout(height=h, margin=dict(l=0, r=0, t=0, b=0), paper_bgcolor="rgba(0,0,0,0)",
                    font=dict(family=FONT, size=11, color=INK), hoverlabel=dict(bgcolor="#FFFFFF"))
    return f


def ulke_adi(u: str) -> str:
    """TİM'in büyük harfli ülke adı -> 'Birleşik Krallık' (kısaltmalar olduğu gibi: ABD, BAE)."""
    if u in ("ABD", "BAE", "KKTC"):
        return u
    ust = {"i": "İ", "ı": "I"}
    kel = [w[:1].replace(w[:1], ust.get(w[:1], w[:1].upper())) + w[1:] for w in trk(u).split()]
    return " ".join(kel).replace("Federasyonu", "Fed.")


# ================================================================ SUNUM
# Her slayt yatay çizgiyle (hr.slayt-ayrac) ayrılır; PPTX düğmesi bu çizgilerden keserek her birini bir slayt yapar.
def yillik_buyume(seviye: pd.Series) -> tuple[pd.Series, bool, int]:
    """Aylık endeksin yıllık ortalamasının bir önceki yıla göre değişimi (%).

    Son yıl eksikse (yılbaşından bugüne), o yılın mevcut ayları önceki yılın aynı aylarıyla karşılaştırılır.
    Döner: (yıl -> değişim), son yıl eksik mi, son yılın son ayı.
    """
    s_ = seviye.dropna()
    yillar = sorted(set(s_.index.year))
    son_yil, son_ay = yillar[-1], int(s_.index[-1].month)
    out = {}
    for y in yillar[1:]:
        cur, prev = s_[s_.index.year == y], s_[s_.index.year == y - 1]
        if len(prev) < 12:
            continue
        if y == son_yil and len(cur) < 12:
            aylar = set(cur.index.month)
            prev = prev[prev.index.month.isin(aylar)]
        elif len(cur) < 12:
            continue
        out[y] = (cur.mean() / prev.mean() - 1) * 100
    return pd.Series(out, dtype=float), son_ay < 12, son_ay


REF_RENK, REF_ACIK = "#9AA3AF", "#C9CED6"  # karşılaştırma (imalat sanayii) barları


def yillik_bar(b: pd.Series, ytd: bool, son_ay: int, h: int = 330, ref: pd.Series | None = None,
               ad: str = "", ref_ad: str = "İmalat sanayii") -> go.Figure:
    """Yıllık büyüme barları; ref verilirse (imalat sanayii) yanına gri barlarla eklenir."""
    etiket = [str(y) for y in b.index]
    if ytd:
        etiket[-1] = f"{b.index[-1]}<br><span style='font-size:10px'>Oca–{AYLAR_KISA_[son_ay - 1]}</span>"
    renk = [TEAL if v >= 0 else RED for v in b.values]
    if ytd:  # yılbaşından bugüne: açık ton
        renk[-1] = OCHRE if b.iloc[-1] >= 0 else "#E6B9B8"
    yazi = 12 if ref is None else 10.5
    f = go.Figure(go.Bar(
        x=etiket, y=b.values, marker=dict(color=renk), name=ad,
        text=[pct(v) for v in b.values], textposition="outside", cliponaxis=False,
        textfont=dict(size=yazi, color=INK, family=FONT),
        hovertemplate=(ad + " · " if ad else "") + "%{x}: %{y:.1f}<extra></extra>"))
    lo, hi = min(b.min(), 0), max(b.max(), 0)
    if ref is not None:
        r_ = ref.reindex(b.index)
        r_renk = [REF_RENK] * len(r_)
        if ytd:
            r_renk[-1] = REF_ACIK
        f.add_bar(x=etiket, y=r_.values, marker=dict(color=r_renk), name=ref_ad,
                  text=[pct(v) if pd.notna(v) else "" for v in r_.values], textposition="outside",
                  cliponaxis=False, textfont=dict(size=yazi, color=MUTED, family=FONT),
                  hovertemplate=ref_ad + " · %{x}: %{y:.1f}<extra></extra>")
        f.update_layout(barmode="group", bargroupgap=.08)
        lo, hi = min(lo, r_.min()), max(hi, r_.max())
    pad = (hi - lo) * .14
    f.update_layout(height=h, margin=dict(l=4, r=8, t=18, b=8), paper_bgcolor="rgba(0,0,0,0)",
                    plot_bgcolor="rgba(0,0,0,0)", font=dict(family=FONT, size=11, color=MUTED), bargap=.32,
                    showlegend=False, hoverlabel=dict(bgcolor="#FFFFFF", bordercolor=LINE, font_color=INK))
    f.update_xaxes(showgrid=False, linecolor=LINE, ticks="", type="category", tickfont=dict(color=INK, size=11))
    f.update_yaxes(visible=False, range=[lo - (pad if lo < 0 else 0), hi + pad], zeroline=True,
                   zerolinecolor="#A6A6A6")
    return f


def slayt_ayrac() -> None:
    st.markdown('<hr class="slayt-ayrac">', unsafe_allow_html=True)


def deg_fiil(x: float) -> str:
    """Raporlama dili: '%5,0 artmıştır' / '%3,2 azalmıştır' / 'değişmemiştir'."""
    if x is None or np.isnan(x):
        return "hesaplanamamıştır"
    if abs(x) < .05:
        return "değişmemiştir"
    return f"%{num(abs(x))} {'artmıştır' if x > 0 else 'azalmıştır'}"


def iyelik(n: float) -> str:
    """Sayının iyelik eki ("%79'u", "%46'sı", "%40'ı"): tam kısmın okunuşuna göre."""
    n = abs(int(round(n)))
    birler = {1: "i", 2: "si", 3: "ü", 4: "ü", 5: "i", 6: "sı", 7: "si", 8: "i", 9: "u"}
    onlar = {1: "u", 2: "si", 3: "u", 4: "ı", 5: "si", 6: "ı", 7: "i", 8: "i", 9: "ı"}
    if n == 0:
        return "ı"
    if n % 10:
        return birler[n % 10]
    if n % 100:
        return onlar[(n // 10) % 10]
    return "ü" if n % 1000 else "i"  # yüz / bin


def iyelik_metin(sayi: str) -> str:
    """Biçimlenmiş sayının ('9,2', '46', '12,0') iyelik eki: okunan son rakama göre ('9,2' -> 'si')."""
    tam, _, ond = sayi.replace(".", "").partition(",")
    ond = ond.rstrip("0")
    if ond:
        return iyelik(int(ond[-1]) if ond[-1] != "0" else 10)
    return iyelik(int(tam or 0))


def deg_isim(x: float) -> str:
    """'%5,0 artış' / '%3,2 düşüş'."""
    return f"%{num(abs(x))} {'artış' if x >= 0 else 'düşüş'}"


def slayt_baslik(no: int, metin: str) -> None:
    """Numaralı slayt başlık şeridi (Sunum kaydına da yeni slayt olarak girer)."""
    global SIRA
    if SIRA is not None:   # toplu sunum: sektör slaytları art arda geldiği için numaralar sıradan verilir
        SIRA += 1
        no = SIRA
    if PS is not None:
        PS.slayt(no, duz_metin(metin))
    st.markdown(f'<div class="sbas"><span class="no">{no}</span><span>{metin}</span></div>', unsafe_allow_html=True)


def ham(baslik: str, df, islem: str = "", turet: list | None = None, kaynak: str = "", ozet: list | None = None) -> None:
    """Verinin özgün hali ve yapılan işlemler: slayta çizilmez, indirilen Excel'de slaytın sayfasına yazılır."""
    if PS is not None and df is not None and len(df):
        PS.ham(baslik, df, islem, turet, kaynak, ozet)


def ham_sutunlar(sutunlar: list[str], *turler) -> list[tuple]:
    """Her sütun için aynı türetme listesi: turler = ("degisim", 12) / ("yillik",) / ("toplam", 12) …"""
    out = []
    for c in sutunlar:
        for t in turler:
            ad_ = {"degisim": "yıllık değişim (%)" if (len(t) > 1 and t[1] == 12) else "değişim (%)",
                   "yillik": "yıllık hesap", "toplam": f"{t[1] if len(t) > 1 else ''} aylık toplam",
                   "ort": f"{t[1] if len(t) > 1 else ''} aylık ortalama", "pay": "pay (%)"}[t[0]]
            out.append((f"{c}: {ad_}", t[0], c) + tuple(t[1:]))
    return out


def ytd_buyume(seviye: pd.Series, yil: int, ay_: int) -> float:
    """Yılbaşından ay_. aya kadar ortalama, geçen yılın aynı aylarının ortalamasına göre (%)."""
    s_ = seviye.dropna()
    cur = s_[(s_.index.year == yil) & (s_.index.month <= ay_)]
    prev = s_[(s_.index.year == yil - 1) & (s_.index.month <= ay_)]
    if len(cur) < ay_ or len(prev) < ay_ or prev.mean() == 0:
        return np.nan
    return (cur.mean() / prev.mean() - 1) * 100


def yil_ort(seviye: pd.Series) -> pd.Series:
    """Tam yılların (12 ay) yıllık ortalaması; indeks: yıl (int)."""
    s_ = seviye.dropna()
    g = s_.groupby(s_.index.year)
    return g.mean()[g.size() == 12]


def kisa_sektor(k: str) -> str:
    return "İmalat sanayii" if k == "C" else ADLAR[k][1].replace("Metalik olmayan mineral", "Mineral ürünler")


def uretim_degeri() -> pd.DataFrame:
    """Yıllık Sanayi ve Hizmet İstatistikleri: imalat sanayii (C) ve 2'li NACE sektörlerinin üretim değeri (TL),
    yıl x sektör. TÜİK'in gizli tuttuğu değerler boştur."""
    d = load_yillik_uretim(_SURUM)
    if d.empty or "C" not in d:
        return pd.DataFrame()
    return d[["C"] + [k for k in d.columns if k in ADLAR]].dropna(subset=["C"])


def uretim_payi() -> pd.DataFrame:
    """2'li NACE sektörlerinin imalat sanayii üretim değeri içindeki payı (%), yıl x sektör (Yıllık Sanayi ve
    Hizmet İstatistikleri; pay = sektörün üretim değeri / imalat sanayii toplamı × 100, gizli değerler boş)."""
    d = uretim_degeri()
    if d.empty:
        return pd.DataFrame()
    return d.drop(columns="C").div(d["C"], axis=0) * 100


def ytd_seri(seviye: pd.Series) -> pd.Series:
    """Aylık seri: her ay için o yılın Ocak–ay ortalamasının geçen yılın aynı aylarının ortalamasına göre değişimi (%)."""
    s_ = seviye.dropna()
    if s_.empty:
        return s_
    ort = s_.groupby(s_.index.year).cumsum() / (s_.groupby(s_.index.year).cumcount() + 1)
    adet = s_.groupby(s_.index.year).cumcount() + 1
    ort = ort[adet == s_.index.month]          # yılın başından beri eksiksiz aylar
    once = ort.copy()
    once.index = (once.index + 12 if isinstance(once.index, pd.PeriodIndex)   # aylık dönem dizini
                  else once.index + pd.DateOffset(years=1))
    return ((ort / once.reindex(ort.index) - 1) * 100).dropna()


def uretim_slayti(no: int, kod: str, ad: str, bant: bool = False, siralama: bool = False,
                  ytd_kart: bool = False) -> None:
    """Sanayi üretimi slaytı: son ay yıllık değişim, yıllık ortalama büyüme (bar) ve gösterge kartları.
    ytd_kart: üretim kartı ve altındaki sıralama son ayın yıllık değişimi yerine yılbaşından bugüne değişimi gösterir.

    kod = "C" imalat toplamı ya da NACE 2'li sektör (C13 …); ekranda kod ve NACE adı gösterilmez, yalnızca `ad`.
    """
    seviye = sue if kod == "C" else S[kod]
    with st.container(key=f"slayt_{no}{KS}"):
        s_y = yoy(seviye)
        u_p, u_v = son_gecerli(s_y)
        u_once = s_y.get(u_p - 12, np.nan)
        u_fark = u_v - u_once
        b_y, b_ytd, b_ay = yillik_buyume(seviye)
        b_y = b_y[b_y.index >= 2022]

        if bant:  # koyu başlık şeridi (diğer slaytlar gibi)
            slayt_baslik(no, ad)
        l, r = st.columns([1, 1.15], gap="large")
        # 1. slayt: büyük rakam yılbaşından bugüne büyüme; sektör slaytı: son ayın yıllık değişimi
        vurgu_ytd = siralama and b_ytd and len(b_y) > 0
        buyuk_v = b_y.iloc[-1] if vurgu_ytd else u_v
        buyuk_etiket = (f"Sanayi üretim endeksi, Ocak–{AYLAR_[b_ay - 1]} {b_y.index[-1]} ortalaması, geçen yılın aynı "
                        f"dönemine göre değişim" if vurgu_ytd else "Sanayi üretim endeksi, yıllık değişim")
        with l:
            boy = "" if len(ad) < 22 else ' style="font-size:1.5rem"'
            ust_ = "" if bant else (f'<div class="eyebrow" lang="tr"><span class="sno">{no}</span>Aylık sanayi göstergeleri</div>'
                                    f'<div class="hero"{boy}>{ad}</div>')
            st.markdown(ust_ + f'<p style="margin:{".4rem" if bant else "1.4rem"} 0 .2rem 0;font-weight:600;font-size:.92rem">'
                        f'{buyuk_etiket}</p>'
                        + big_pct(buyuk_v, "neg" if buyuk_v < 0 else "pos"), unsafe_allow_html=True)
            c1 = (f"{ay(u_p)} itibarıyla sanayi üretimi geçen yılın aynı ayına göre "
                  f"<b>{deg_fiil(u_v)}</b>.")
            if not np.isnan(u_once):
                c1 += (f" Bir yıl önce aynı ayda yıllık değişim {pct(u_once)} olarak gerçekleşmiştir.")
            if vurgu_ytd:   # yılbaşından bugüne cümlesi önce, aylık değişim sonra (vurgusuz)
                c1 = (f"Ocak–{AYLAR_[b_ay - 1]} {b_y.index[-1]} döneminde sanayi üretimi geçen yılın aynı dönemine göre "
                      f"<b>{deg_fiil(buyuk_v)}</b>. " + c1)
            st.markdown(f'<div class="sub" style="margin-top:.8rem;font-size:.9rem;color:{INK}">{c1}</div>',
                        unsafe_allow_html=True)
            ytd_txt = ""
            if b_ytd and len(b_y) and not vurgu_ytd:
                v_ = b_y.iloc[-1]
                ytd_txt = (f'Ocak–{AYLAR_[b_ay - 1]} {b_y.index[-1]} döneminde üretim, geçen yılın aynı dönemine göre '
                           f'<b style="font-weight:700;font-size:1.25rem;color:{TEAL if v_ >= 0 else RED}">'
                           f'{deg_fiil(v_)}</b>.')
                st.markdown(f'<div style="margin-top:1rem;font-size:.95rem">{ytd_txt}</div>', unsafe_allow_html=True)
        with r:
            ek = f" · {b_y.index[-1]}: Ocak–{AYLAR_[b_ay - 1]}, geçen yılın aynı dönemine göre" if b_ytd else ""
            ref = None
            lej = ""
            if kod != "C":  # sektör slaytı: imalat sanayii ile karşılaştırma
                ref, _, _ = yillik_buyume(sue)
                lej = (f'<br><span style="color:{TEAL}">■</span> {ad} &nbsp; '
                       f'<span style="color:{REF_RENK}">■</span> İmalat sanayii')
            st.markdown(f'<div class="sub" style="text-align:right">● Yıllık ortalama, önceki yıla göre{ek}{lej}</div>',
                        unsafe_allow_html=True)
            f_1 = yillik_bar(b_y, b_ytd, b_ay, ref=ref, ad=ad, h=250 if siralama else 330)
            st.plotly_chart(f_1, width="stretch", config=CFG, key=f"sunum_s{no}_bar_{kod}{KS}")
        if PS is not None:
            buyuk_ = (f'<span style="color:{RED if buyuk_v < 0 else NAVY}">{"−" if buyuk_v < 0 else ""}'
                      f'<span style="font-size:.6em">%</span>{num(abs(buyuk_v))}</span>')
            PS.satir([[("buyuk", buyuk_etiket, buyuk_,
                        c1 + (f"<br><br>{ytd_txt.replace('font-size:1.25rem', 'font-size:1.15em')}" if ytd_txt else ""))],
                      [("metin", "<b>Sanayi üretim endeksi</b>", 11),
                       ("sub", "● Yıllık ortalama, önceki yıla göre" + ek + lej), ("fig", f_1)]], [1, 1.15])

        hd = {f"{ad} (2021=100)": seviye}
        if kod != "C":
            hd["İmalat sanayii (2021=100)"] = sue
        hd = pd.DataFrame(hd)
        hd = hd[hd.index.year >= b_y.index.min() - 1] if len(b_y) else hd
        ham("Sanayi üretim endeksi, aylık seviye", hd,
            "Yıllık değişim (sağdaki çubuklar): her yılın 12 aylık ortalama endeksi / bir önceki yılın 12 aylık ortalaması − 1.\n"
            "Son yıl tamamlanmamışsa: o yılın Ocak–son ay ortalaması / geçen yılın aynı aylarının ortalaması − 1.\n"
            "Son ayın yıllık değişimi: son ayın endeksi / geçen yılın aynı ayının endeksi − 1.",
            ham_sutunlar(list(hd.columns), ("degisim", 12), ("yillik",)),
            "TÜİK, sanayi üretim endeksi (takvim etkisinden arındırılmış, 2021=100), TCMB EVDS üzerinden")

        mev = {k: atlas_seri(k, kod) for k in ATLAS}
        mev = {k: v for k, v in mev.items() if v is not None}
        sektor_ = {k: ATLAS[k]["sektor"] for k in ATLAS}   # kartların altındaki sıralamaların verisi
        kart_ad, kart_donem = {}, {}
        if ytd_kart and "uretim" in mev:
            mev["uretim"] = ytd_seri(seviye)
            sektor_["uretim"] = _sektor(S, ytd_seri)
            p_yt = son_gecerli(mev["uretim"])[0]
            kart_ad["uretim"] = "Üretim, yılbaşından bugüne"
            kart_donem["uretim"] = f"Ocak–{AYLAR_[p_yt.month - 1]} {p_yt.year}" if p_yt.month > 1 else ay(p_yt)
        st.markdown(f'<div style="font-weight:700;font-size:1rem;color:{INK};margin:.6rem 0 .5rem 0;'
                    f'border-bottom:1.5px solid {LINE};padding-bottom:.3rem">Sektöre ilişkin göstergeler</div>',
                    unsafe_allow_html=True)
        if PS is not None:
            PS.altbaslik("Sektöre ilişkin göstergeler")
        kpi_ps, izgara_ps = [], []

        def sira3(k):
            """Gösterge k'da imalat kartının dönemindeki sektör değerleri: (en yüksek 3, en düşük 3, dönem)."""
            sk = sektor_[k]
            if sk is None or sk.empty:
                return pd.Series(dtype=float), pd.Series(dtype=float), None
            p_ = son_gecerli(mev[k])[0]
            sat = sk.loc[p_] if p_ in sk.index else sk.dropna(how="all").iloc[-1]
            sat = sat.dropna()
            return sat.nlargest(3), sat.nsmallest(3).sort_values(), p_

        def sira_bic(k, v):
            return pct(v) if ATLAS[k]["seviye"] else pct(v, sign=True)

        def sira_kutu(k):
            ust3, alt3, _ = sira3(k)
            h_ = ""
            for bas_, ser_ in (("En yüksek 3", ust3), ("En düşük 3", alt3)):
                h_ += f'<div class="eyebrow" lang="tr" style="margin:.45rem 0 .1rem 0;font-size:.62rem">{bas_}</div>'
                for k_, v_ in ser_.items():
                    rk = INK if ATLAS[k]["seviye"] or k == "ufe" else (TEAL if v_ >= 0 else RED)
                    h_ += (f'<div style="display:flex;justify-content:space-between;gap:.4rem;border-top:1px solid {LINE};'
                           f'padding:.12rem 0;font-size:.74rem"><span style="white-space:nowrap;overflow:hidden;'
                           f'text-overflow:ellipsis">{kisa_sektor(k_)}</span><b style="color:{rk}">{sira_bic(k, v_)}</b></div>')
            return h_

        anahtarlar = list(mev.keys())
        if siralama:
            sira_gr = [anahtarlar[:4], anahtarlar[4:]]
        else:
            sira_gr = [anahtarlar]
        for grp_ in sira_gr:
            cols = st.columns(4 if siralama else len(grp_), gap="small")
            for c, k in zip(cols, grp_):
                ser = mev[k]
                ek, ek_txt = "", ""
                if k == "calisan" and kod != "C":  # imalat sanayii çalışanları içindeki pay
                    p_c = son_gecerli(ser)[0]
                    a_, t_ = atlas_tutar(k, kod, p_c), atlas_tutar(k, "C", p_c)
                    if a_ and t_ and not np.isnan(a_) and not np.isnan(t_):
                        pay_s = num(100 * a_ / t_, 1)
                        ek_txt = f"İmalatın %{pay_s}'{iyelik_metin(pay_s)}"
                        ek = f'<br><span style="color:{INK}">{ek_txt}</span>'
                c.markdown(kpi_kart(k, ser, kod, k == "uretim", ek, kart_ad.get(k), kart_donem.get(k)),
                           unsafe_allow_html=True)
                kp_ = kpi_pptx(k, ser, kod, k == "uretim", ek_txt, kart_ad.get(k), kart_donem.get(k))
                kpi_ps.append(kp_)
                if siralama:
                    c.markdown(sira_kutu(k), unsafe_allow_html=True)
                    ust3, alt3, _ = sira3(k)
                    renk_ = lambda v_: INK if ATLAS[k]["seviye"] or k == "ufe" else (TEAL if v_ >= 0 else RED)
                    izgara_ps.append((kp_, [(kisa_sektor(a), sira_bic(k, v), renk_(v)) for a, v in ust3.items()],
                                      [(kisa_sektor(a), sira_bic(k, v), renk_(v)) for a, v in alt3.items()]))
        if PS is not None:
            if siralama:
                PS.kpi_izgara(izgara_ps, sutun=4)
            else:
                PS.kartlar(kpi_ps, stil="kpi")
            # kartların ham serileri (aylık): endeksler ve tutarlar; yıllık değişim ve 12 aylık toplam formülle
            def _ts(ad_, k_):
                d_ = TS.get(ad_)
                return d_[k_] if d_ is not None and k_ in d_ else None
            kh = {"uretim": ("Sanayi üretim endeksi (2021=100)", seviye),
                  "ciro": ("Ciro endeksi (2021=100)", _ts("ciro", kod)),
                  "kapasite": ("Kapasite kullanım oranı (%)", kko if kod == "C" else _ts("kko", kod)),
                  "ihracat": ("İhracat (bin $)", _ts("ihracat", kod)),
                  "ithalat": ("İthalat (bin $)", _ts("ithalat", kod)),
                  "calisan": ("Ücretli çalışan (kişi)", _ts("ucretli_calisan", kod)),
                  "ufe": ("Yİ-ÜFE (2003=100)", M["yiufe_imalat"] if kod == "C" else _ts("yiufe", kod))}
            kh = {k_: v_ for k_, v_ in kh.items() if k_ in mev and v_[1] is not None}
            kdf = pd.DataFrame({ad_: ser_ for ad_, ser_ in kh.values()})
            son_y = int(kdf.dropna(how="all").index[-1].year)
            kdf = kdf[kdf.index.year >= son_y - 3]
            tr_ = []
            for k_, (ad_, _) in kh.items():
                if k_ in ("ihracat", "ithalat"):
                    tr_ += [(f"{ad_}: 12 aylık toplam", "toplam", ad_, 12),
                            (f"{ad_}: 12 aylık toplamın yıllık değişimi (%)", "degisim", f"{ad_}: 12 aylık toplam", 12)]
                elif k_ != "kapasite":
                    tr_.append((f"{ad_}: yıllık değişim (%)", "degisim", ad_, 12))
            ham("Gösterge kartları, aylık ham seriler", kdf,
                "Kartlardaki değerler: endeksler ve çalışan sayısında son ayın geçen yılın aynı ayına göre değişimi; dış "
                "ticarette son 12 ayın toplamının bir önceki 12 ayın toplamına göre değişimi; kapasite kullanım oranında "
                "son ayın düzeyi (%)." + (f" Üretim kartı: {kart_donem['uretim']} ortalama endeksinin geçen yılın "
                                          f"aynı aylarının ortalamasına göre değişimi (yılbaşından bugüne)."
                                          if "uretim" in kart_donem else ""), tr_,
                "TÜİK (sanayi üretim, ciro, ücretli çalışan, dış ticaret, Yİ-ÜFE) · TCMB EVDS (kapasite kullanım oranı)")
            if siralama:
                sir = {}
                for k_ in anahtarlar:
                    sk = sektor_[k_]
                    if sk is None or sk.empty:
                        continue
                    p_ = son_gecerli(mev[k_])[0]
                    sat = sk.loc[p_] if p_ in sk.index else sk.dropna(how="all").iloc[-1]
                    sir[f"{kart_ad.get(k_, ATLAS[k_]['kart'])} · {kart_donem.get(k_, ay(p_))}"] = sat
                sdf = pd.DataFrame(sir)
                sdf.index = [kisa_sektor(i_) for i_ in sdf.index]
                sdf.index.name = "Sektör"
                ham("Kartların altındaki sıralamalar: sektörlerin değerleri", sdf,
                    "Her sektörün değeri, kartla aynı dönem ve aynı yöntemle hesaplanmıştır (yukarıdaki açıklama). "
                    "En yüksek 3 ve en düşük 3, bu sütunlardaki sıralamadır.")
        src("TÜİK, sanayi üretim endeksi (takvim etkisinden arındırılmış, 2021=100), ciro, ücretli çalışan, "
            "dış ticaret, Yİ-ÜFE · TCMB EVDS, kapasite kullanım oranı · yıllık değişim: yıllık ortalama endekse göre"
            + (" · kartların altındaki sıralamalar: 2'li NACE sektörlerinin kartla aynı dönemdeki değerleri"
               if siralama else ""))


KISA_HARIC = ["C11", "C12", "C15", "C19", "C32", "C33"]   # kısa toplu sunumda yer almayan sektörler
ALT_NACE4 = ["C16", "C31"]   # alt sektörler slaytında 4'lü NACE gösterilen sektörler (ağaç, mobilya); diğerleri 3'lü


def sunum_sayfasi(toplu: bool = False, kisa: bool = False) -> None:
    """Sunum sayfası. toplu=False: 1–11. imalat slaytları + seçili sektörün slaytları (12–21) + ek slaytlar.
    toplu=True (Sunum toplu sekmesi): 1–11. imalat slaytları aynen; ardından tüm sektörlerin slaytları NACE
    sırasıyla (gıda, içecek, tütün, tekstil …) alt alta; ek slaytlar ve her sektörün üretim slaytı en sonda.
    kisa=True (toplu kısa sürüm): KISA_HARIC sektörleri yok, risk slaytı tek, ek slaytlar yok; 1. slaytın üretim
    kartı yılbaşından bugüne değişimi gösterir."""
    global PS, KS, SIRA
    toplu = toplu or kisa
    KS = ("__kisa" if kisa else "__toplu") if toplu else ""
    SIRA = None
    KS0 = KS
    _ust_s = sunum_basla("sunum")
    # Streamlit Cloud uygulama dosyası değişince app.py'yi yeniden çalıştırır ama içe aktarılmış yardımcı modülleri
    # bellekteki eski haliyle tutabilir; sunum modülleri her çalıştırmada güncel dosyadan yeniden yüklenir.
    import importlib as _il
    import bolgeler as _m1, pptx_sunum as _m2, riskler as _m3, ulkeler as _m4, data as _m5
    for _m in (_m1, _m2, _m3, _m4, _m5):
        _il.reload(_m)
    from pptx_sunum import Sunum as _Sunum
    PS = _Sunum()   # bu sekmedeki slaytlar çizilirken düzenlenebilir PPTX için kaydedilir
    s_kod = "C" if toplu else st.session_state.get("atlas_sektor", "C")   # toplu: 1. slayt her zaman imalat
    if s_kod != "C" and (s_kod not in S or S[s_kod].dropna().empty):
        s_kod = "C"
    ss_ad = "İmalat sanayii" if s_kod == "C" else ADLAR[s_kod][1]

    # Sektör seçimi: 12–21. slaytlar ve 25. ek slayt bu sektörün verisini gösterir. Seçim kutusu sunuma girmez
    # (PPTX ilk slaytın '.eyebrow' satırından başlar; bkz. sunum_js.py).
    sek_ops = sorted([k for k in S.columns if k in ADLAR and S[k].notna().any()], key=lambda k: int(k[1:]))
    if toplu:
        sn_kod, sn_ad = ("kisa", "Tüm sektörler (kısa)") if kisa else ("toplu", "Tüm sektörler")
        if kisa:
            sek_ops = [k_ for k_ in sek_ops if k_ not in KISA_HARIC]
    else:
        sc_, _ = st.columns([1.3, 3])
        sn_kod = sc_.selectbox("Sektör", sek_ops,
                               index=sek_ops.index("C13") if "C13" in sek_ops else 0, key="sunum_sektor" + KS,
                               format_func=lambda k: f"{k} · {ADLAR[k][1]}")
        sn_ad = ADLAR[sn_kod][1]
    # indirme düğmesinin yeri: slaytlar seçili sektör için yeniden hazırlanırken önceki sektörün düğmesi
    # tıklanamasın diye önce devre dışı bir düğme gösterilir, sonunda indirme düğmesiyle değiştirilir.
    with _ust_s:
        _, _dg_sut = st.columns([3, 1.3])
        _dg_yer = _dg_sut.empty()
    _dg_yer.button(f"⏳ {sn_ad} sunumu hazırlanıyor…", disabled=True, width="stretch", key=f"sunum_hazir_{sn_kod}{KS}")

    # ---------------------------------------------------------- slayt 1: sanayi üretimi, yıllık (imalat)
    uretim_slayti(1, s_kod, ss_ad, bant=True, siralama=True, ytd_kart=kisa)
    slayt_ayrac()

    # ---------------------------------------------------------- slayt 2: alt sektörlerin üretim payları (imalat)
    PAY = uretim_payi()
    with st.container(key="slayt_2" + KS):
        slayt_baslik(2, "İmalat sanayii alt sektörleri: üretim payları")
        yy2, ya2 = int(sue.dropna().index[-1].year), int(sue.dropna().index[-1].month)
        dn2 = f"Ocak–{AYLAR_[ya2 - 1]} {yy2}"
        sek2 = [k for k in S.columns if k in ADLAR]
        # büyüme: yıllık ortalama endekse göre; 10 yıllık ortalama = 10 yıllık bileşik yıllık büyüme
        son_tam = yy2 - 1
        b25, b26, b10 = {}, {}, {}
        for k in ["C"] + sek2:
            sv = sue if k == "C" else S[k]
            yo = yil_ort(sv)
            b25[k] = (yo.get(son_tam, np.nan) / yo.get(son_tam - 1, np.nan) - 1) * 100
            b26[k] = ytd_buyume(sv, yy2, ya2)
            b10[k] = ((yo.get(son_tam, np.nan) / yo.get(son_tam - 10, np.nan)) ** (1 / 10) - 1) * 100
        B2 = pd.DataFrame({"b25": b25, "b26": b26, "b10": b10})
        pay_yil = int(PAY.index.max()) if not PAY.empty else None
        if pay_yil:
            p_son = PAY.loc[pay_yil].dropna()
            p_ort = PAY.loc[pay_yil - 9:pay_yil].mean()
            p_son = p_son[[k for k in p_son.index if k in ADLAR]].sort_values(ascending=False)
            fark = (p_son - p_ort.reindex(p_son.index)).dropna()
        b_sek = B2.drop(index="C")
        n_art = int((b_sek["b26"] > 0).sum())
        ust_ort = int((b_sek["b26"] > b_sek["b10"]).sum())
        c2, c3 = "", ""
        if pay_yil:
            c2 += (f"{pay_yil} yılında imalat sanayii üretim değeri içinde en yüksek pay %{num(p_son.iloc[0])} ile "
                   f"{kisa_sektor(p_son.index[0])} sektörüne aittir; ilk beş sektörün toplam payı "
                   f"%{num(p_son.head(5).sum())} düzeyindedir. Son on yıl ortalamasına göre payı en çok artan sektör "
                   f"{kisa_sektor(fark.idxmax())} ({num(fark.max(), 1)} puan), en çok azalan sektör "
                   f"{kisa_sektor(fark.idxmin())} ({num(abs(fark.min()), 1)} puan) olmuştur. ")
        c3 += (f"{dn2} döneminde {len(b_sek)} sektörün {n_art} tanesinde üretim geçen yılın aynı dönemine göre artmış; "
               f"{ust_ort} sektörde büyüme son on yılın yıllık ortalamasının üzerinde gerçekleşmiştir. "
               f"{son_tam} yılında üretim {pct(B2.loc['C', 'b25'], sign=True)}, {dn2} döneminde "
               f"{pct(B2.loc['C', 'b26'], sign=True)} değişen imalat sanayiinde son on yılın yıllık ortalama büyümesi "
               f"{pct(B2.loc['C', 'b10'], sign=True)} düzeyindedir.")
        if c2:
            secd_yaz(c2)
        if pay_yil:
            ad_p = [kisa_sektor(k) for k in p_son.index]
            f2a = go.Figure()
            f2a.add_bar(x=ad_p, y=p_son.values, name=f"{pay_yil} payı (%)", marker_color=NAVY,
                        text=[num(v, 1) for v in p_son.values], textposition="outside", cliponaxis=False,
                        textfont=dict(size=9, color=INK), hovertemplate="%{x}: %{y:.1f}%<extra></extra>")
            f2a.add_scatter(x=ad_p, y=p_ort.reindex(p_son.index).values, mode="markers",
                            name=f"{pay_yil - 9}–{pay_yil} ortalaması (%)",
                            marker=dict(color=RED, size=8, symbol="diamond"),
                            hovertemplate="%{x}: %{y:.1f}% (10 yıl ort.)<extra></extra>")
            f2a.update_layout(height=400, margin=dict(l=4, r=8, t=30, b=8), bargap=.3, showlegend=True,
                              legend=dict(orientation="h", y=1.08, x=0, font=dict(size=10, color=INK)),
                              paper_bgcolor="rgba(0,0,0,0)", plot_bgcolor="rgba(0,0,0,0)",
                              font=dict(family=FONT, size=10, color=MUTED))
            f2a.update_xaxes(tickangle=-90, tickfont=dict(size=10, color=INK), showgrid=False, linecolor=LINE)
            f2a.update_yaxes(visible=False, range=[0, p_son.max() * 1.18])
            st.markdown(f'<div class="eyebrow" lang="tr" style="margin:.2rem 0">Üretim değerinden alınan pay, {pay_yil} '
                        f'(%)</div>', unsafe_allow_html=True)
            st.plotly_chart(f2a, width="stretch", config=CFG, key="sunum_s2_pay" + KS)
            if PS is not None:
                PS.satir([[("eyebrow", f"Üretim değerinden alınan pay, {pay_yil} (%)"), ("fig", f2a)]])
        if pay_yil:
            d2 = uretim_degeri().T
            yil2 = [y for y in d2.columns if pay_yil - 9 <= int(y) <= pay_yil]
            d2 = d2[yil2].copy()
            d2.columns = [str(int(y)) for y in yil2]
            d2 = d2.loc[[k for k in d2.index if k != "C"] + ["C"]]   # imalat toplamı en altta
            d2.index = ["İmalat sanayii (toplam)" if k == "C" else kisa_sektor(k) for k in d2.index]
            d2.index.name = "Sektör"
            ham("Üretim değeri (TL), sektörlere ve yıllara göre", d2,
                "Pay (%): sektörün üretim değeri / o yılki imalat sanayii toplam üretim değeri (son satır) × 100. "
                "Boş hücreler TÜİK'in gizli tuttuğu değerlerdir.\n"
                f"10 yıllık ortalama pay: {pay_yil - 9}–{pay_yil} yıllarının paylarının basit ortalaması.",
                [(f"{y} payı (%)", "formul", f"={{{y}}}/{{{y}@son}}*100") for y in d2.columns]
                + [(f"{pay_yil - 9}–{pay_yil} ortalama pay (%)", "satir_ort", [f"{y} payı (%)" for y in d2.columns]),
                   (f"{pay_yil} payı − ortalama (puan)", "fark", f"{pay_yil} payı (%)",
                    f"{pay_yil - 9}–{pay_yil} ortalama pay (%)")],
                "TÜİK, Yıllık Sanayi ve Hizmet İstatistikleri (ekonomik faaliyetlere göre temel göstergeler, üretim "
                "değeri; NACE Rev.2, son yıl NACE Rev.2.1 öncül)")
        src(f"TÜİK, Yıllık Sanayi ve Hizmet İstatistikleri (ekonomik faaliyetlere göre temel göstergeler, üretim değeri, "
            f"{pay_yil}; 10 yıllık ortalama {pay_yil - 9}–{pay_yil})")
    slayt_ayrac()

    # ---------------------------------------------------------- slayt 3: alt sektörlerin üretim büyümesi (imalat)
    with st.container(key="slayt_3" + KS):
        slayt_baslik(3, "İmalat sanayii alt sektörleri: üretim büyümesi")
        secd_yaz(c3)
        sira2 = ["C"] + list(b_sek["b26"].sort_values(ascending=False).index)
        ad_b = [kisa_sektor(k) for k in sira2]
        f2b = go.Figure()
        for kol_, ad_, pos, neg, yz in (("b25", f"{son_tam} (%)", NAVY, RED, "#FFFFFF"),
                                        ("b26", f"{dn2} (%)", OCHRE, "#E6B9B8", INK)):
            v_ = B2.loc[sira2, kol_].values
            f2b.add_bar(x=ad_b, y=v_, name=ad_, marker_color=[pos if x >= 0 else neg for x in v_],
                        text=[num(x, 1) for x in v_], textposition="inside", insidetextanchor="start",
                        textangle=-90, textfont=dict(size=8, color=yz), constraintext="none",
                        hovertemplate="%{x}: %{y:.1f}%<extra>" + ad_ + "</extra>")
        f2b.add_scatter(x=ad_b, y=B2.loc[sira2, "b10"].values, mode="markers",
                        name=f"{son_tam - 9}–{son_tam} yıllık ortalama (%)",
                        marker=dict(color="#2E8B57", size=7, symbol="diamond"),
                        hovertemplate="%{x}: %{y:.1f}% (10 yıllık ort.)<extra></extra>")
        f2b.update_layout(height=400, margin=dict(l=4, r=8, t=30, b=8), barmode="group", bargap=.25,
                          bargroupgap=.05, showlegend=True,
                          legend=dict(orientation="h", y=1.08, x=0, font=dict(size=10, color=INK)),
                          paper_bgcolor="rgba(0,0,0,0)", plot_bgcolor="rgba(0,0,0,0)",
                          font=dict(family=FONT, size=10, color=MUTED))
        f2b.update_xaxes(tickangle=-90, tickfont=dict(size=9, color=INK), showgrid=False, linecolor=LINE)
        f2b.update_yaxes(showgrid=True, gridcolor="#E7E6E6", ticksuffix="%", zeroline=True, zerolinecolor="#A6A6A6")
        st.markdown(f'<div class="eyebrow" lang="tr" style="margin:.2rem 0">Sanayi üretim endeksi büyümesi '
                    f'(yıllık ortalamaya göre, %)</div>', unsafe_allow_html=True)
        st.plotly_chart(f2b, width="stretch", config=CFG, key="sunum_s2_buyume" + KS)
        if PS is not None:
            PS.satir([[("eyebrow", "Sanayi üretim endeksi büyümesi (yıllık ortalamaya göre, %)"), ("fig", f2b)]])
        ya_tab = {}
        for k in ["C"] + sek2:
            sv = (sue if k == "C" else S[k]).dropna()
            yo = yil_ort(sv)
            ya_tab[kisa_sektor(k)] = {str(son_tam - 10): yo.get(son_tam - 10, np.nan),
                                      str(son_tam - 1): yo.get(son_tam - 1, np.nan), str(son_tam): yo.get(son_tam, np.nan),
                                      f"Ocak–{AYLAR_[ya2 - 1]} {yy2} ortalaması":
                                          sv[(sv.index.year == yy2) & (sv.index.month <= ya2)].mean(),
                                      f"Ocak–{AYLAR_[ya2 - 1]} {yy2 - 1} ortalaması":
                                          sv[(sv.index.year == yy2 - 1) & (sv.index.month <= ya2)].mean()}
        ya_tab = pd.DataFrame(ya_tab).T
        ya_tab.index.name = "Sektör"
        ham("Sanayi üretim endeksi, yıllık ortalamalar (2021=100)", ya_tab,
            "Yıllık ortalama: yılın 12 aylık endeks değerlerinin ortalaması (aylık değerler aşağıdaki tabloda).\n"
            f"{son_tam} büyümesi: {son_tam} ortalaması / {son_tam - 1} ortalaması − 1; {dn2} büyümesi: dönem ortalaması / "
            f"geçen yılın aynı dönemi − 1; 10 yıllık ortalama: ({son_tam} / {son_tam - 10})^(1/10) − 1 (bileşik).",
            [(f"{son_tam} büyümesi (%)", "degisim_s", str(son_tam), str(son_tam - 1)),
             (f"{dn2} büyümesi (%)", "degisim_s", f"Ocak–{AYLAR_[ya2 - 1]} {yy2} ortalaması",
              f"Ocak–{AYLAR_[ya2 - 1]} {yy2 - 1} ortalaması"),
             (f"{son_tam - 10}–{son_tam} yıllık bileşik büyüme (%)", "bilesik", str(son_tam), str(son_tam - 10), 10)],
            "TÜİK, sanayi üretim endeksi (takvim etkisinden arındırılmış, 2021=100), TCMB EVDS üzerinden")
        ay2 = pd.DataFrame({kisa_sektor(k): (sue if k == "C" else S[k]) for k in ["C"] + sek2})
        ham("Sanayi üretim endeksi, aylık değerler (2021=100)", ay2[ay2.index.year >= son_tam - 10])
        src(f"TÜİK, sanayi üretim endeksi (takvim etkisinden arındırılmış, 2021=100), TCMB EVDS üzerinden · {son_tam} "
            f"büyümesi yıllık ortalama endekse göre; {dn2} büyümesi dönem ortalamasının geçen yılın aynı dönemine göre "
            f"değişimi; 10 yıllık ortalama {son_tam - 10}–{son_tam} bileşik yıllık büyüme")
    slayt_ayrac()

    # ---------------------------------------------------------- slayt 4: kapasite kullanım oranı (imalat ve sektörler)
    kko_i = M["kko"].dropna()
    if len(kko_i):
        with st.container(key="slayt_4" + KS):
            slayt_baslik(4, "Kapasite kullanım oranı")
            p3 = kko_i.index[-1]
            k10 = kko_i.iloc[-120:]
            ort10 = float(k10.mean())
            ort12 = kko_i.rolling(12).mean()
            kks = TS["kko"].drop(columns="C", errors="ignore") if "kko" in TS else pd.DataFrame()
            kks = kks[[c for c in kks.columns if c in ADLAR]].dropna(how="all") if not kks.empty else kks
            c3 = (f"İmalat sanayiinde kapasite kullanım oranı {ay(p3)} itibarıyla %{num(kko_i.iloc[-1])} olarak "
                  f"gerçekleşmiştir. Son 12 ayın ortalaması %{num(ort12.iloc[-1])}, son 10 yılın ortalaması ise "
                  f"%{num(ort10)} düzeyindedir; son ay oranı 10 yıllık ortalamanın "
                  f"{num(abs(kko_i.iloc[-1] - ort10), 1)} puan {'altındadır' if kko_i.iloc[-1] < ort10 else 'üzerindedir'}.")
            if not kks.empty:
                pk = kks.index[-1]
                ks_son, ks_ort = kks.loc[pk].dropna(), kks.iloc[-12:].mean()
                ust_ = int((ks_son > ks_ort.reindex(ks_son.index)).sum())
                c3 += (f" {ay(pk)} itibarıyla en yüksek oran %{num(ks_son.max())} ile {kisa_sektor(ks_son.idxmax())}, "
                       f"en düşük oran %{num(ks_son.min())} ile {kisa_sektor(ks_son.idxmin())} sektöründe "
                       f"gerçekleşmiş; {len(ks_son)} sektörün {ust_} tanesinde son ay oranı son 12 ayın ortalamasının "
                       f"üzerinde yer almıştır.")
            secd_yaz(c3)
            x3 = [ay_kisa(p) for p in k10.index]
            f3a = go.Figure()
            def son_et(v_):   # yalnızca son veriye etiket
                v_ = list(v_)
                return [""] * (len(v_) - 1) + [f"%{num(v_[-1])}"]
            o12_ = ort12.reindex(k10.index).values
            f3a.add_scatter(x=x3, y=k10.values, mode="lines+text", name="Kapasite kullanım oranı (%)",
                            line=dict(color=NAVY, width=2), text=son_et(k10.values), textposition="middle right",
                            textfont=dict(size=10, color=NAVY), hovertemplate="%{x}: %{y:.1f}%<extra></extra>")
            f3a.add_scatter(x=x3, y=o12_, mode="lines+text", name="12 aylık ortalama (%)",
                            line=dict(color=OCHRE, width=2, dash="dash"), text=son_et(o12_), textposition="bottom right",
                            textfont=dict(size=10, color="#4472C4"), hovertemplate="%{x}: %{y:.1f}%<extra></extra>")
            f3a.add_scatter(x=x3, y=[ort10] * len(x3), mode="lines+text", name="10 yıllık ortalama (%)",
                            line=dict(color=RED, width=1.5), text=son_et([ort10] * len(x3)), textposition="top right",
                            textfont=dict(size=10, color=RED), hoverinfo="skip")
            f3a.update_layout(height=400, margin=dict(l=4, r=50, t=30, b=8), showlegend=True,
                              legend=dict(orientation="h", y=1.08, x=0, font=dict(size=10, color=INK)),
                              paper_bgcolor="rgba(0,0,0,0)", plot_bgcolor="rgba(0,0,0,0)",
                              font=dict(family=FONT, size=10, color=MUTED), hovermode="x unified")
            f3a.update_xaxes(showgrid=False, linecolor=LINE, nticks=20, tickangle=-90)
            f3a.update_yaxes(gridcolor="#E7E6E6", ticksuffix="%")
            g1_, g2_ = st.columns([1.5, 1], gap="large")
            with g1_:
                st.markdown(f'<div class="eyebrow" lang="tr" style="margin:.2rem 0">İmalat sanayii kapasite kullanım oranı '
                            f'(%) · {ay(p3)}</div>', unsafe_allow_html=True)
                st.plotly_chart(f3a, width="stretch", config=CFG, key="sunum_s3_kko" + KS)
            kol3_ = [[("eyebrow", f"İmalat sanayii kapasite kullanım oranı (%) · {ay(p3)}"), ("fig", f3a)]]
            if not kks.empty:
                srt3 = ks_son.sort_values()
                f3b = go.Figure()
                f3b.add_bar(x=srt3.values, y=[kisa_sektor(k) for k in srt3.index], orientation="h",
                            name=f"{ay(pk)} (%)", marker_color=TEAL, text=[f"%{num(v)}" for v in srt3.values],
                            textposition="outside", cliponaxis=False, textfont=dict(size=10, color=INK),
                            hovertemplate="%{y}: %{x:.1f}%<extra></extra>")
                f3b.add_scatter(x=ks_ort.reindex(srt3.index).values, y=[kisa_sektor(k) for k in srt3.index],
                                mode="markers", name="Son 12 ay ortalaması (%)",
                                marker=dict(color=RED, size=7, symbol="diamond"),
                                hovertemplate="%{y}: %{x:.1f}% (12 ay ort.)<extra></extra>")
                lo3, hi3 = float(min(srt3.min(), ks_ort.min())) - 8, float(max(srt3.max(), ks_ort.max()))
                f3b.update_layout(height=22 * len(srt3) + 50, margin=dict(l=2, r=8, t=30, b=4), bargap=.3,
                                  showlegend=True, legend=dict(orientation="h", y=1.04, x=0, font=dict(size=10, color=INK)),
                                  paper_bgcolor="rgba(0,0,0,0)", plot_bgcolor="rgba(0,0,0,0)",
                                  font=dict(family=FONT, size=10.5, color=INK))
                f3b.update_xaxes(visible=False, range=[lo3, hi3 + (hi3 - lo3) * .18])
                f3b.update_yaxes(showgrid=False, ticks="", automargin=True)
                with g2_:
                    st.markdown(f'<div class="eyebrow" lang="tr" style="margin:.2rem 0">Sektörlere göre kapasite kullanım oranı '
                                f'(%) · {ay(pk)}</div>', unsafe_allow_html=True)
                    st.plotly_chart(f3b, width="stretch", config=CFG, key="sunum_s3_kko_sek" + KS)
                kol3_.append([("eyebrow", f"Sektörlere göre kapasite kullanım oranı (%) · {ay(pk)}"), ("fig", f3b)])
            if PS is not None:
                PS.satir(kol3_, [1.5, 1])
            ham("İmalat sanayii kapasite kullanım oranı, aylık (%)", kko_i.iloc[-131:].rename("Kapasite kullanım oranı (%)"),
                "12 aylık ortalama: son 12 ayın basit ortalaması. 10 yıllık ortalama: son 120 ayın ortalaması "
                "(grafikteki yatay çizgi).",
                [("12 aylık ortalama (%)", "ort", "Kapasite kullanım oranı (%)", 12),
                 ("10 yıllık ortalama (%)", "son_ort", "Kapasite kullanım oranı (%)", 120)],
                "TCMB EVDS, imalat sanayi kapasite kullanım oranı (TP.KKO2.IS.TOP)")
            if not kks.empty:
                kt = kks.iloc[-12:].T
                kt.index = [kisa_sektor(k) for k in kt.index]
                kt.index.name = "Sektör"
                kt.columns = [ay(p) for p in kt.columns]
                ham("Sektörlere göre kapasite kullanım oranı, son 12 ay (%)", kt,
                    "Çubuk: son ayın oranı; nokta: son 12 ayın basit ortalaması.",
                    [("Son 12 ay ortalaması (%)", "satir_ort", list(kt.columns))],
                    "TCMB EVDS, sektörlere göre kapasite kullanım oranı")
            src("TCMB, imalat sanayi kapasite kullanım oranı ve sektörlere göre kapasite "
                f"kullanım oranı, EVDS · 10 yıllık ortalama: son 120 ay ({ay(k10.index[0])}–{ay(p3)})")
        slayt_ayrac()

    # ---------------------------------------------------------- slayt 5: imalat sanayii dış ticareti, 2019– (2×2 düzen)
    if "ihracat" in TS and "ithalat" in TS:
        with st.container(key="slayt_5" + KS):
            exC, imC = TS["ihracat"]["C"].dropna(), TS["ithalat"]["C"].dropna()
            p4 = min(exC.index[-1], imC.index[-1])
            y4, m4 = p4.year, p4.month
            ytd4 = m4 < 12

            def yil_toplam(s_: pd.Series, ay_son: int = 12) -> pd.Series:
                """2018 … son yıl: tam yıllar ve son yılda Ocak–ay_son toplamı (bin $)."""
                out = {}
                for yl in range(2018, y4 + 1):
                    a = s_[(s_.index.year == yl) & (s_.index.month <= (ay_son if yl == y4 else 12))]
                    if len(a) == (ay_son if yl == y4 else 12):
                        out[yl] = a.sum()
                return pd.Series(out)

            ex_t, im_t = yil_toplam(exC, m4), yil_toplam(imC, m4)
            # değişim: tam yıllarda önceki yıla, son yılda geçen yılın aynı dönemine göre
            ex_once = exC[(exC.index.year == y4 - 1) & (exC.index.month <= m4)].sum()
            im_once = imC[(imC.index.year == y4 - 1) & (imC.index.month <= m4)].sum()
            ex_d = (ex_t / ex_t.shift(1) - 1) * 100
            im_d = (im_t / im_t.shift(1) - 1) * 100
            if ytd4:
                ex_d[y4] = (ex_t[y4] / ex_once - 1) * 100
                im_d[y4] = (im_t[y4] / im_once - 1) * 100
            yl4 = [y for y in ex_t.index if y >= 2019]
            dn4 = f"Oca–{AYLAR_KISA_[m4 - 1]}"
            kat4 = [str(y) if not (ytd4 and y == y4) else f"{y}<br>{dn4}" for y in yl4]

            def cubuk2(degerler: list[tuple], yuzde: bool, h=300) -> go.Figure:
                f_ = go.Figure()
                for ad_, v_, pos, neg in degerler:
                    v_ = list(v_)
                    f_.add_bar(x=kat4, y=v_, name=ad_, marker_color=[pos if x >= 0 else neg for x in v_],
                               text=[(pct(x, sign=True) if yuzde else num(x, 1)) for x in v_], textposition="outside",
                               cliponaxis=False, textfont=dict(size=9, color=INK),
                               hovertemplate="%{x}: %{y:.1f}<extra>" + ad_ + "</extra>")
                tum_ = [x for _, v_, _, _ in degerler for x in v_]
                lo_, hi_ = min(min(tum_), 0), max(max(tum_), 0)
                f_.update_layout(height=h, barmode="group", bargap=.25, bargroupgap=.05, showlegend=True,
                                 legend=dict(orientation="h", y=1.1, x=0, font=dict(size=10, color=INK)),
                                 margin=dict(l=4, r=8, t=30, b=8), paper_bgcolor="rgba(0,0,0,0)",
                                 plot_bgcolor="rgba(0,0,0,0)", font=dict(family=FONT, size=10, color=MUTED))
                f_.update_xaxes(type="category", showgrid=False, linecolor=LINE, tickfont=dict(color=INK, size=10))
                f_.update_yaxes(visible=False, range=[lo_ - (hi_ - lo_) * .15 if lo_ < 0 else 0, hi_ + (hi_ - lo_) * .15])
                return f_

            f4a = cubuk2([("İhracat (%)", ex_d[yl4].values, NAVY, RED),
                          ("İthalat (%)", im_d[yl4].values, OCHRE, "#E6B9B8")], True)
            f4b = cubuk2([("İhracat (milyar $)", (ex_t[yl4] / 1e6).values, NAVY, RED),
                          ("İthalat (milyar $)", (im_t[yl4] / 1e6).values, OCHRE, "#E6B9B8")], False)

            # karşılama oranı: imalat sanayii (TÜİK) + IMF'den yükselen piyasalar (toplam mal ticareti)
            IMF = imf_dis_ticaret(_SURUM)
            from_imf = {}
            m_ort = m4
            if not IMF.empty:
                IMF = IMF.assign(p=pd.PeriodIndex(IMF["donem"], freq="M"))
                son_ay = IMF.dropna(subset=["ihracat", "ithalat"]).groupby("ulke")["p"].max()
                son_ay = son_ay[son_ay.dt.year == y4]
                if len(son_ay):
                    m_ort = min(m4, int(son_ay.dt.month.min()))
            kat4c = [str(y) if not (ytd4 and y == y4) else f"{y}<br>Oca–{AYLAR_KISA_[m_ort - 1]}" for y in yl4]

            def kars(ex_s: pd.Series, im_s: pd.Series) -> list:
                out = []
                for yl in yl4:
                    am = m_ort if (ytd4 and yl == y4) else 12
                    e_ = ex_s[(ex_s.index.year == yl) & (ex_s.index.month <= am)]
                    i_ = im_s[(im_s.index.year == yl) & (im_s.index.month <= am)]
                    out.append(e_.sum() / i_.sum() * 100 if len(e_) == am and len(i_) == am and i_.sum() else np.nan)
                return out

            k_imalat = kars(exC, imC)
            f4c = go.Figure()
            f4c.add_scatter(x=kat4c, y=k_imalat, mode="lines+markers+text", name="Türkiye, imalat sanayii",
                            line=dict(color=NAVY, width=3), marker=dict(size=6),
                            text=[pct(v, 0) if pd.notna(v) else "" for v in k_imalat], textposition="top center",
                            textfont=dict(size=9, color=NAVY), hovertemplate="%{x}: %{y:.0f}%<extra>İmalat</extra>")
            IMF_RENK = {"TUR": "#7F7F7F", "MEX": "#2E8B57", "POL": "#C0504D", "IND": "#E69F00", "BRA": "#56B4E9",
                        "IDN": "#8064A2", "ZAF": "#4BACC6"}
            IMF_AD = {"TUR": "Türkiye, toplam mal", "MEX": "Meksika", "POL": "Polonya", "IND": "Hindistan",
                      "BRA": "Brezilya", "IDN": "Endonezya", "ZAF": "Güney Afrika"}
            k_imf = {}
            if not IMF.empty:
                for kod_, g_ in IMF.groupby("ulke"):
                    g_ = g_.set_index("p")
                    k_imf[kod_] = kars(g_["ihracat"].dropna(), g_["ithalat"].dropna())
                    f4c.add_scatter(x=kat4c, y=k_imf[kod_], mode="lines", name=IMF_AD.get(kod_, kod_),
                                    line=dict(color=IMF_RENK.get(kod_, MUTED), width=1.6,
                                              dash="dash" if kod_ == "TUR" else None),
                                    hovertemplate="%{x}: %{y:.0f}%<extra>" + IMF_AD.get(kod_, kod_) + "</extra>")
            f4c.update_layout(height=300, showlegend=True, margin=dict(l=4, r=8, t=40, b=8),
                              legend=dict(orientation="h", y=1.18, x=0, font=dict(size=9, color=INK)),
                              paper_bgcolor="rgba(0,0,0,0)", plot_bgcolor="rgba(0,0,0,0)",
                              font=dict(family=FONT, size=10, color=MUTED))
            f4c.update_xaxes(type="category", showgrid=False, linecolor=LINE, tickfont=dict(color=INK, size=10))
            f4c.update_yaxes(gridcolor="#E7E6E6", ticksuffix="%")

            slayt_baslik(5, "İmalat sanayii dış ticareti")
            # değerlendirme (4. kutu)
            son_tam4 = y4 - 1
            kap_son = ex_t[y4] / im_t[y4] * 100
            yorum = [
                f"İmalat sanayii ihracatı {son_tam4} yılında {num(ex_t[son_tam4] / 1e6, 1)} milyar $ olarak "
                f"gerçekleşmiş ve önceki yıla göre {deg_fiil(ex_d[son_tam4])}; ithalat {num(im_t[son_tam4] / 1e6, 1)} "
                f"milyar $ ile {deg_fiil(im_d[son_tam4])}.",
                f"{y4} yılının Ocak–{AYLAR_[m4 - 1]} döneminde ihracat geçen yılın aynı dönemine göre "
                f"{deg_fiil(ex_d[y4])}, ithalat ise {deg_fiil(im_d[y4])}. Bu dönemde ihracatın ithalatı karşılama oranı "
                f"%{num(kap_son, 0)} düzeyindedir." if ytd4 else "",
                f"2019–{son_tam4} döneminde ihracat {num(ex_t[2019] / 1e6, 1)} milyar $ düzeyinden "
                f"{num(ex_t[son_tam4] / 1e6, 1)} milyar $ düzeyine yükselmiş; karşılama oranı en yüksek "
                f"%{num(np.nanmax(k_imalat[:-1] if ytd4 else k_imalat), 0)} ile "
                f"{yl4[int(np.nanargmax(k_imalat[:-1] if ytd4 else k_imalat))]} yılında gerçekleşmiştir.",
            ]
            if k_imf:
                son_i = -1
                kars_son = {IMF_AD.get(k, k): v[son_i] for k, v in k_imf.items() if pd.notna(v[son_i]) and k != "TUR"}
                if kars_son:
                    ust_ = [a for a, v in kars_son.items() if v > (k_imalat[son_i] or 0)]
                    yorum.append(
                        f"Karşılaştırılan yükselen piyasalarda {kat4c[son_i].replace('<br>', ' ')} itibarıyla toplam mal "
                        f"ticaretinde karşılama oranı %{num(min(kars_son.values()), 0)} ile "
                        f"%{num(max(kars_son.values()), 0)} arasında değişmektedir"
                        + (f"; {', '.join(ust_)} Türkiye imalat sanayiinin karşılama oranının üzerindedir." if ust_ else
                           "; karşılaştırılan ülkelerin tamamı Türkiye imalat sanayiinin karşılama oranının altındadır.")
                        + f" Türkiye'nin toplam mal ticaretinde oran %{num(k_imf.get('TUR', [np.nan])[son_i], 0)} "
                          f"düzeyindedir.")
            yorum_html = " ".join(y for y in yorum if y)
            st.markdown(f'<div class="sub" style="margin:.1rem 0 .4rem 0">2019–{y4} · {y4}: Ocak–{AYLAR_[m4 - 1]}, '
                        f'değişimler geçen yılın aynı dönemine göre</div>', unsafe_allow_html=True)
            r1a, r1b = st.columns(2, gap="large")
            r1a.markdown('<div class="eyebrow" lang="tr" style="margin:.2rem 0">İhracat ve ithalat, yıllık değişim (%)</div>',
                         unsafe_allow_html=True)
            r1a.plotly_chart(f4a, width="stretch", config=CFG, key="sunum_s4_deg" + KS)
            r1b.markdown('<div class="eyebrow" lang="tr" style="margin:.2rem 0">İhracat ve ithalat (milyar $)</div>',
                         unsafe_allow_html=True)
            r1b.plotly_chart(f4b, width="stretch", config=CFG, key="sunum_s4_tutar" + KS)
            r2a, r2b = st.columns(2, gap="large")
            r2a.markdown('<div class="eyebrow" lang="tr" style="margin:.2rem 0">İhracatın ithalatı karşılama oranı (%) · '
                         'yükselen piyasalarla karşılaştırma</div>', unsafe_allow_html=True)
            r2a.plotly_chart(f4c, width="stretch", config=CFG, key="sunum_s4_kars" + KS)
            r2b.markdown(f'<div class="eyebrow" lang="tr" style="margin:.2rem 0">Değerlendirme</div>'
                         f'<div class="secd" style="font-size:.95rem">{yorum_html}</div>', unsafe_allow_html=True)
            if PS is not None:
                PS.satir([[("eyebrow", "İhracat ve ithalat, yıllık değişim (%)"), ("fig", f4a)],
                          [("eyebrow", "İhracat ve ithalat (milyar $)"), ("fig", f4b)]])
                PS.satir([[("eyebrow", "İhracatın ithalatı karşılama oranı (%) · yükselen piyasalarla karşılaştırma"),
                           ("fig", f4c)],
                          [("eyebrow", "Değerlendirme"), ("metin", yorum_html, 10)]])
            dt4 = pd.DataFrame({"İhracat (bin $)": exC, "İthalat (bin $)": imC})
            ham("İmalat sanayii ihracatı ve ithalatı, aylık (bin $)", dt4[dt4.index.year >= 2018],
                "Yıllık tutar: 12 ayın toplamı (grafikte milyar $ = bin $ / 1.000.000); yıllık değişim: önceki yıla göre.\n"
                f"{y4}: Ocak–{AYLAR_[m4 - 1]} toplamı, geçen yılın aynı dönemine göre.",
                [("İhracat: yıllık hesap", "yillik", "İhracat (bin $)", m4, "toplam"),
                 ("İthalat: yıllık hesap", "yillik", "İthalat (bin $)", m4, "toplam")],
                "TÜİK, ISIC Rev.4'e göre dış ticaret, TCMB EVDS üzerinden")
            kd4 = {}
            def _yt(s_, yl, am):
                a_ = s_[(s_.index.year == yl) & (s_.index.month <= am)]
                return a_.sum() if len(a_) == am else np.nan
            for i_, yl in enumerate(yl4):
                am = m_ort if (ytd4 and yl == y4) else 12
                r_ = {"Türkiye imalat ihracatı": _yt(exC, yl, am), "Türkiye imalat ithalatı": _yt(imC, yl, am)}
                if not IMF.empty:
                    for kod_, g_ in IMF.groupby("ulke"):
                        g_ = g_.set_index("p")
                        r_[f"{IMF_AD.get(kod_, kod_)} ihracatı"] = _yt(g_["ihracat"].dropna(), yl, am)
                        r_[f"{IMF_AD.get(kod_, kod_)} ithalatı"] = _yt(g_["ithalat"].dropna(), yl, am)
                kd4[kat4c[i_].replace("<br>", " ")] = r_
            kd4 = pd.DataFrame(kd4).T
            kd4.index.name = "Dönem"
            ulk4 = [c[:-len(" ihracatı")] for c in kd4.columns if c.endswith(" ihracatı")]
            ham("Karşılama oranı: yıllık ihracat ve ithalat tutarları", kd4,
                "Karşılama oranı (%) = ihracat / ithalat × 100. Türkiye imalat: bin $ (TÜİK); diğerleri: $, toplam "
                f"mal ticareti (IMF, ihracat FOB, ithalat CIF). Son yıl ülkeler arası karşılaştırma için Ocak–"
                f"{AYLAR_[m_ort - 1]}.",
                [(f"{u}: karşılama oranı (%)", "oran", f"{u} ihracatı", f"{u} ithalatı") for u in ulk4],
                "TÜİK; IMF, International Trade in Goods (ITG)")
            src(f"TÜİK, ISIC Rev.4'e göre imalat sanayii dış ticareti (TCMB EVDS üzerinden) · karşılaştırma: IMF, "
                f"International Trade in Goods (mal ihracatı FOB, ithalatı CIF; toplam mal ticareti) · {y4}: değişim ve "
                f"tutarlar Ocak–{AYLAR_[m4 - 1]}, karşılama oranları ülkeler arası karşılaştırma için Ocak–"
                f"{AYLAR_[m_ort - 1]}")
        slayt_ayrac()

    # ---------------------------------------------------------- slayt 6: bölgelere göre ihracat (TİM)
    TY = tim_ulke_yillik(_SURUM)
    TIM5 = tim_ulke(_SURUM)
    if not TY.empty and not TIM5.empty:
        with st.container(key="slayt_6" + KS):
            from bolgeler import BOLGE
            from ulkeler import ISO3

            def bolge_bul(u: str) -> str:
                return BOLGE.get(ISO3.get(u), "Serbest bölgeler ve diğer")
            TY = TY.assign(bolge=[bolge_bul(u) for u in TY["ulke"]])
            y5 = int(TY["yil"].max())
            ytd5 = (TY[TY["yil"] == y5]["kapsam"] == "ytd").any()
            m5 = int(TY[(TY["yil"] == y5)]["ay"].iloc[0])
            tam = TY[(TY["kapsam"] == "yil") & (TY["yil"] >= 2019)]
            yt = TY[(TY["kapsam"] == "ytd") & (TY["yil"] == y5)]
            tablo5 = pd.concat([tam, yt]).pivot_table(index="yil", columns="bolge", values="deger", aggfunc="sum") / 1e6
            sira5 = tablo5.iloc[-1].sort_values(ascending=False).index.tolist()
            sira5 = [b for b in sira5 if b != "Serbest bölgeler ve diğer"] + ["Serbest bölgeler ve diğer"]
            tablo5 = tablo5[sira5]
            BOLGE_RENK = {"Avrupa Birliği": NAVY, "Diğer Avrupa": "#4472C4", "Orta Doğu": "#8EA9DB",
                          "Afrika": "#C0504D", "Asya ve Okyanusya": "#E69F00", "Kuzey Amerika": "#2E8B57",
                          "Kafkasya ve Orta Asya": "#8064A2", "Orta ve Güney Amerika": "#4BACC6",
                          "Serbest bölgeler ve diğer": "#A6A6A6"}
            kat5 = [str(y) if not (ytd5 and y == y5) else f"{y}<br>Oca–{AYLAR_KISA_[m5 - 1]}" for y in tablo5.index]
            f5a = go.Figure()
            for b_ in sira5:
                v_ = tablo5[b_].values
                top_ = tablo5.sum(axis=1).values
                f5a.add_bar(x=kat5, y=v_, name=b_, marker_color=BOLGE_RENK.get(b_, MUTED),
                            text=[num(x, 0) if x / t >= .08 else "" for x, t in zip(v_, top_)], textposition="inside",
                            insidetextanchor="middle", textfont=dict(size=9, color="#FFFFFF"),
                            hovertemplate="%{x}: %{y:.1f} mlr $<extra>" + b_ + "</extra>")
            f5a.add_scatter(x=kat5, y=tablo5.sum(axis=1).values, mode="text",
                            text=[num(v, 1) for v in tablo5.sum(axis=1).values], textposition="top center",
                            textfont=dict(size=10, color=INK), showlegend=False, hoverinfo="skip", cliponaxis=False)
            f5a.update_layout(height=380, barmode="stack", bargap=.3, showlegend=True,
                              legend=dict(orientation="h", y=1.15, x=0, font=dict(size=9, color=INK)),
                              margin=dict(l=4, r=8, t=50, b=8), paper_bgcolor="rgba(0,0,0,0)",
                              plot_bgcolor="rgba(0,0,0,0)", font=dict(family=FONT, size=10, color=MUTED))
            f5a.update_xaxes(type="category", showgrid=False, linecolor=LINE, tickfont=dict(color=INK, size=10))
            f5a.update_yaxes(visible=False, range=[0, tablo5.sum(axis=1).max() * 1.12])

            # son 12 ay: bölgelerin payı
            p5 = pd.Period(TIM5["donem"].iloc[0], "M")
            s12 = TIM5.assign(bolge=[bolge_bul(u) for u in TIM5.index]).groupby("bolge")["son12"].sum() / 1e6
            s12 = s12.reindex(sira5).dropna()
            pay12 = s12 / s12.sum() * 100
            f5b = go.Figure(go.Pie(labels=s12.index, values=s12.values, sort=False, direction="clockwise",
                                   marker=dict(colors=[BOLGE_RENK.get(b, MUTED) for b in s12.index],
                                               line=dict(color="#FFFFFF", width=1)),
                                   text=[("%" + f"{v:.1f}".replace(".", ",")) if v >= 3 else "" for v in s12 / s12.sum() * 100],
                                   textinfo="text", textfont=dict(size=10), hole=.0,
                                   hovertemplate="%{label}: %{value:.1f} mlr $ (%{percent})<extra></extra>"))
            f5b.update_layout(height=380, showlegend=True, legend=dict(font=dict(size=9, color=INK)),
                              margin=dict(l=4, r=4, t=10, b=8), paper_bgcolor="rgba(0,0,0,0)",
                              font=dict(family=FONT, size=10, color=INK))

            slayt_baslik(6, "Bölgelere göre ihracat")
            buy5 = (tablo5.sum(axis=1) / tablo5.sum(axis=1).shift(1) - 1) * 100
            ab_son = pay12.get("Avrupa Birliği", np.nan)
            ilk_iki = pay12.drop(index="Serbest bölgeler ve diğer", errors="ignore").nlargest(2)
            tam_y = [y for y in tablo5.index if y < y5 or not ytd5]
            ilk_y, son_y = tam_y[0], tam_y[-1]
            pay_ilk = tablo5.loc[ilk_y] / tablo5.loc[ilk_y].sum() * 100
            pay_sony = tablo5.loc[son_y] / tablo5.loc[son_y].sum() * 100
            dg = (pay_sony - pay_ilk).drop(index="Serbest bölgeler ve diğer", errors="ignore")
            y5_txt = (f"{y5} yılının Ocak–{AYLAR_[m5 - 1]} döneminde ihracat "
                      f"{num(tablo5.loc[y5].sum(), 1)} milyar $ olarak gerçekleşmiştir. ") if ytd5 else ""
            yorum5 = (f"Türkiye'nin ihracatı {ilk_y} yılında {num(tablo5.loc[ilk_y].sum(), 1)} milyar $ iken {son_y} "
                      f"yılında {num(tablo5.loc[son_y].sum(), 1)} milyar $ düzeyine ulaşmıştır. {y5_txt}"
                      f"Son 12 ayda ({ay(p5)} itibarıyla) ihracatın %{num(ab_son)} kadarı Avrupa Birliği ülkelerine "
                      f"yapılmış olup en büyük iki pazar bölgesi {ilk_iki.index[0]} (%{num(ilk_iki.iloc[0])}) ve "
                      f"{ilk_iki.index[1]} (%{num(ilk_iki.iloc[1])}) olmuştur. {ilk_y}–{son_y} döneminde payı en çok "
                      f"artan bölge {dg.idxmax()} ({num(dg.max(), 1)} puan), en çok azalan bölge {dg.idxmin()} "
                      f"({num(abs(dg.min()), 1)} puan) olmuştur.")
            c5a, c5b = st.columns([1.5, 1], gap="large")
            c5a.markdown(f'<div class="eyebrow" lang="tr" style="margin:.2rem 0">Bölgelere göre ihracat (milyar $) · 2019–{y5}'
                         f'</div>', unsafe_allow_html=True)
            c5a.plotly_chart(f5a, width="stretch", config=CFG, key="sunum_s5_bolge" + KS)
            c5b.markdown(f'<div class="eyebrow" lang="tr" style="margin:.2rem 0">Son 12 ay, bölgelerin payı (%) · {ay(p5)}</div>',
                         unsafe_allow_html=True)
            c5b.plotly_chart(f5b, width="stretch", config=CFG, key="sunum_s5_pasta" + KS)
            if PS is not None:
                PS.satir([[("eyebrow", f"Bölgelere göre ihracat (milyar $) · 2019–{y5}"), ("fig", f5a)],
                          [("eyebrow", f"Son 12 ay, bölgelerin payı (%) · {ay(p5)}"), ("fig", f5b)]], [1.5, 1])
            secd_yaz(yorum5)
            u5 = pd.concat([tam, yt]).pivot_table(index=["ulke", "bolge"], columns="yil", values="deger", aggfunc="sum")
            u5.columns = [str(c) if not (ytd5 and c == y5) else f"{c} Oca–{AYLAR_KISA_[m5 - 1]}" for c in u5.columns]
            u5 = u5.reset_index().set_index("ulke").rename(columns={"bolge": "Bölge"})
            u5.index.name = "Ülke"
            ham("Ülkelere göre ihracat (bin $) ve ülkenin bölgesi", u5.sort_values(u5.columns[-1], ascending=False),
                "Bölge tutarı: aynı bölgedeki ülkelerin toplamı (Excel'de ETOPLA/SUMIF ile Bölge sütununa göre); "
                "grafikte milyar $ = bin $ / 1.000.000.", kaynak="TİM, ülkelere göre konsolide ihracat")
            b5 = (tablo5 * 1e6).T
            b5.columns = [str(c) if not (ytd5 and c == y5) else f"{c} Oca–{AYLAR_KISA_[m5 - 1]}" for c in b5.columns]
            b5.index.name = "Bölge"
            ham("Bölgelere göre ihracat (bin $)", b5, "Yıllık toplam ve payı: bölge tutarı / tüm bölgelerin toplamı × 100.",
                [(f"{c} payı (%)", "pay", c) for c in b5.columns])
            t12 = TIM5.assign(bolge=[bolge_bul(u) for u in TIM5.index])[["bolge", "son12"]].rename(
                columns={"bolge": "Bölge", "son12": f"Son 12 ay ({ay(p5)}, bin $)"})
            t12.index.name = "Ülke"
            ham("Son 12 ay, ülkelere göre ihracat (bin $)", t12.sort_values(t12.columns[-1], ascending=False),
                "Pasta grafiği: bölgelerdeki ülkelerin son 12 ay toplamı / tüm ülkelerin toplamı × 100.",
                [("Ülkenin payı (%)", "pay", f"Son 12 ay ({ay(p5)}, bin $)")])
            src("TİM, ülkelere göre konsolide ihracat (ihracatçı birliklerine kayıtlı ihracat; Aralık dosyalarından yıllık, "
                f"son dosyadan yılbaşından bugüne ve son 12 ay) · bölgeler: AB-27, Natural Earth kıta/alt bölge sınıflaması "
                f"(bolgeler.py) · {y5}: Ocak–{AYLAR_[m5 - 1]}")
        slayt_ayrac()

    # ---------------------------------------------------------- slayt 7: ülkelere göre ihracat (TİM)
    TIM = tim_ulke(_SURUM)
    if not TIM.empty:
        with st.container(key="slayt_7" + KS):
            t_p = pd.Period(TIM["donem"].iloc[0], "M")
            ulk = TIM[~TIM["serbest_bolge"]].nlargest(20, "son12").copy()
            ulk["deg"] = (ulk["son12"] / ulk["onceki12"] - 1) * 100
            ulk["ad"] = [ulke_adi(u) for u in ulk.index]
            top_s = TIM["son12"].sum()
            pay20 = ulk["son12"].sum() / top_s * 100

            def ulke_bar(x: pd.Series, etiket: list[str], renk: list[str], h: int) -> go.Figure:
                fb = go.Figure(go.Bar(x=x.values, y=ulk["ad"], orientation="h", marker_color=renk,
                                      text=etiket, textposition="outside", cliponaxis=False,
                                      textfont=dict(size=10.5, color=INK),
                                      hovertemplate="%{y}: %{text}<extra></extra>"))
                lo, hi = min(x.min(), 0), max(x.max(), 0)
                pad = (hi - lo) * .75  # tutar + değişim etiketi için yer
                fb.update_layout(height=h, margin=dict(l=2, r=10, t=4, b=4), bargap=.3,
                                 paper_bgcolor="rgba(0,0,0,0)", plot_bgcolor="rgba(0,0,0,0)",
                                 font=dict(family=FONT, size=11, color=INK), hoverlabel=dict(bgcolor="#FFFFFF"))
                fb.update_xaxes(visible=False, range=[lo - (pad if lo < 0 else 0), hi + pad])
                fb.update_yaxes(autorange="reversed", showgrid=False, ticks="", automargin=True)
                return fb

            slayt_baslik(7, "Ülkelere göre ihracat")
            _u1, _u2, _u3 = (ulk.iloc[i] for i in range(3))
            secd_yaz(f'Son 12 ayda ({ay(t_p)} itibarıyla) en çok ihracat yapılan 20 ülkenin '
                     f'toplam ihracat içindeki payı %{num(pay20, 0)} düzeyindedir. {_u1["ad"]} '
                     f'{num(_u1["son12"] / 1e6, 1)} milyar $ ile ilk sırada yer almakta, bu ülkeyi '
                     f'{_u2["ad"]} ({num(_u2["son12"] / 1e6, 1)} milyar $) ve {_u3["ad"]} '
                     f'({num(_u3["son12"] / 1e6, 1)} milyar $) izlemektedir.')
            h4 = 24 * len(ulk) + 16
            k1, k2 = st.columns([1.75, 1], gap="medium")
            k1.markdown(f'<div class="eyebrow" lang="tr" style="margin:.2rem 0">İhracat, son 12 ay · {ay(t_p)}</div>',
                        unsafe_allow_html=True)
            k1.markdown('<div style="height:1.6rem"></div>', unsafe_allow_html=True)
            k1.plotly_chart(ihracat_haritasi(TIM, 410), width="stretch", config=CFG, key="sunum_s4_harita" + KS)
            k2.markdown('<div class="eyebrow" lang="tr" style="margin:.2rem 0">İlk 20 ülke · son 12 ay</div>',
                        unsafe_allow_html=True)
            th6 = (f'<th style="text-align:{{a}};font-size:.68rem;color:{MUTED};font-weight:700;border:none;'
                   f'padding:.15rem .25rem;border-bottom:1.5px solid {LINE};line-height:1.2;vertical-align:bottom">{{t}}</th>')
            td6 = f'padding:.12rem .25rem;border:none;border-bottom:1px solid {LINE};font-size:.76rem;white-space:nowrap'
            tb6 = ("<table style='width:100%;border-collapse:collapse;border:none;margin:0'><tr>"
                   + th6.format(a="left", t="Ülke") + th6.format(a="right", t="Tutar<br>(milyar $)")
                   + th6.format(a="right", t="Yıllık<br>değişim") + th6.format(a="right", t="Pay") + "</tr>")
            satir6 = []
            for i_, (u_, r_) in enumerate(ulk.iterrows(), start=1):
                rk_ = TEAL if r_["deg"] >= 0 else RED
                tb6 += (f"<tr><td style='{td6}'><b style='color:{MUTED}'>{i_}.</b> {r_['ad']}</td>"
                        f"<td style='{td6};text-align:right;font-weight:600'>{num(r_['son12'] / 1e6, 1)}</td>"
                        f"<td style='{td6};text-align:right;color:{rk_}'>{pct(r_['deg'], sign=True)}</td>"
                        f"<td style='{td6};text-align:right'>{pct(r_['son12'] / top_s * 100)}</td></tr>")
                satir6.append([f"<b>{i_}.</b> {r_['ad']}", f"<b>{num(r_['son12'] / 1e6, 1)}</b>",
                               f'<span style="color:{rk_}">{pct(r_["deg"], sign=True)}</span>',
                               pct(r_["son12"] / top_s * 100)])
            k2.markdown(tb6 + "</table>", unsafe_allow_html=True)
            if PS is not None:
                from ulkeler import ISO3
                d4 = TIM[~TIM["serbest_bolge"]]
                PS.satir([[("eyebrow", f"İhracat, son 12 ay · {ay(t_p)}"),
                           ("harita", "dunya", {ISO3[u]: v for u, v in d4["son12"].items() if u in ISO3 and v > 0},
                            None, 0, True, {"TUR": DARK})],
                          [("eyebrow", "İlk 20 ülke · son 12 ay"),
                           ("tablo", ["Ülke", "Tutar (milyar $)", "Yıllık değişim", "Pay"], satir6,
                            ["l", "r", "r", "r"], [2.2, 1.1, 1.1, .9], 8)]], [1.75, 1])
            h6 = TIM[["son12", "onceki12", "serbest_bolge"]].copy()
            h6.index = [ulke_adi(u) for u in h6.index]
            h6.index.name = "Ülke"
            h6["serbest_bolge"] = h6["serbest_bolge"].map({True: "evet", False: ""})
            h6 = h6.rename(columns={"son12": f"Son 12 ay ({ay(t_p)}, bin $)", "onceki12": "Önceki 12 ay (bin $)",
                                    "serbest_bolge": "Serbest bölge"}).sort_values(f"Son 12 ay ({ay(t_p)}, bin $)",
                                                                                   ascending=False)
            ham("Ülkelere göre ihracat, son 12 ay ve önceki 12 ay (bin $)", h6,
                "Yıllık değişim: son 12 ay toplamı / önceki 12 ay toplamı − 1. Pay: ülkenin son 12 ay toplamı / tüm "
                "ülkelerin (serbest bölgeler dahil) toplamı × 100. Tablodaki ilk 20 ülke serbest bölgeler hariç "
                "sıralanmıştır; grafikte milyar $ = bin $ / 1.000.000.",
                [("Yıllık değişim (%)", "degisim_s", f"Son 12 ay ({ay(t_p)}, bin $)", "Önceki 12 ay (bin $)"),
                 ("Pay (%)", "pay", f"Son 12 ay ({ay(t_p)}, bin $)")], "TİM, ülkelere göre konsolide ihracat")
            src("TİM, ülkelere göre konsolide ihracat (ihracatçı birliklerine kayıtlı ihracat; TÜİK genel ihracat "
                "toplamından düşüktür) · serbest bölgeler hariç · son 12 ay toplamı; yıllık değişim bir önceki 12 aya "
                "göre; pay: son 12 ay toplam ihracat (serbest bölgeler dahil) içinde")
        slayt_ayrac()

    # ---------------------------------------------------------- slayt 8: sektörlere ve pazarlara göre ihracat tablosu (TİM)
    SU = tim_sektor_ulke(_SURUM)
    if not SU.empty:
        with st.container(key="slayt_8" + KS):
            from bolgeler import BOLGE
            from ulkeler import ISO3
            y7s = int(SU["yil_son_yili"].iloc[0])
            p7 = pd.Period(SU["donem"].iloc[0], "M")
            ytd7 = "ytd" in SU.columns and p7.month < 12

            def pazar(u: str) -> list:
                iso = ISO3.get(u)
                b_ = BOLGE.get(iso, "")
                out = []
                if iso == "USA":
                    out.append("ABD")
                if b_ == "Avrupa Birliği":
                    out.append("AB")
                if (b_ == "Diğer Avrupa" and iso not in ("RUS", "UKR", "BLR", "MDA")) or u.startswith("KUZEY KIBRIS"):
                    out.append("Avrupa (AB dışı)")
                if b_ == "Orta Doğu" or iso == "IRN":
                    out.append("Orta Doğu")
                return out
            pz_ = {u: pazar(u) for u in SU["ulke"].unique()}
            uzun = SU.assign(pazar=SU["ulke"].map(pz_)).explode("pazar").dropna(subset=["pazar"])
            PAZARLAR = [("ABD", "ABD'ye ihracat"), ("AB", "AB'ye ihracat"),
                        ("Avrupa (AB dışı)", "Avrupa'ya ihracat (AB ülkeleri dışı)"), ("Orta Doğu", "Orta Doğu'ya ihracat")]
            SEKTOR7 = [("Çelik", "Çelik"), ("Demir ve Demir Dışı Metaller", "Demir ve Demir Dışı Metaller"),
                       ("Elektrik ve Elektronik", "Elektrik Elektronik"),
                       ("Hazırgiyim ve Konfeksiyon", "Hazır Giyim ve Konfeksiyon"),
                       ("İklimlendirme Sanayii", "İklimlendirme Sanayi"), ("Kimyevi Maddeler ve Mamulleri", "Kimyevi Maddeler"),
                       ("Madencilik Ürünleri", "Madencilik Ürünleri"), ("Makine ve Aksamları", "Makine ve Aksamları"),
                       ("Otomotiv Endüstrisi", "Otomotiv Endüstrisi"), ("Tekstil ve Hammaddeleri", "Tekstil ve Ham Maddeleri")]
            agg = uzun.groupby(["pazar", "sektor"])[["yil_once", "yil_son"] + (["ytd"] if ytd7 else [])].sum() / 1e3
            pz_top = uzun.groupby("pazar")["ytd" if ytd7 else "yil_son"].sum() / 1e3
            dn7 = f"{p7.year} Ocak–{AYLAR_[p7.month - 1]}" if ytd7 else str(y7s)
            # hücreler: (metin, yazı rengi, dolgu)
            tablo7, ort7 = [], {}
            for pz, _ in PAZARLAR:
                d_ = [(agg.loc[(pz, s_), "yil_son"] / agg.loc[(pz, s_), "yil_once"] - 1) * 100
                      for s_, _ in SEKTOR7 if (pz, s_) in agg.index and agg.loc[(pz, s_), "yil_once"] > 0]
                ort7[pz] = float(np.mean(d_)) if d_ else np.nan
            YESIL = "#D8EFD9"
            for s_, ad_s in SEKTOR7:
                sat = [(ad_s, INK, None)]
                for pz, _ in PAZARLAR:
                    if (pz, s_) not in agg.index:
                        sat += [("–", MUTED, None)] * 4
                        continue
                    r_ = agg.loc[(pz, s_)]
                    deg = (r_["yil_son"] / r_["yil_once"] - 1) * 100 if r_["yil_once"] > 0 else np.nan
                    pay = r_["ytd" if ytd7 else "yil_son"] / pz_top[pz] * 100
                    sat += [(num(r_["yil_once"], 0), INK, None), (num(r_["yil_son"], 0), INK, None),
                            (pct(deg, 0 if abs(deg) >= 1 else 1) if pd.notna(deg) else "–",
                             RED if pd.notna(deg) and deg < 0 else INK,
                             YESIL if pd.notna(deg) and deg > ort7[pz] else None),
                            (pct(pay, 0), RED if pay < 0 else INK, None)]
                tablo7.append(sat)
            ust7 = [("Milyon $", 1)] + [(ad, 4) for _, ad in PAZARLAR]
            alt7 = ["Sektör"] + [x for _ in PAZARLAR for x in (str(y7s - 1), str(y7s), "Yıllık değişim",
                                                                 f"{dn7} pay")]
            slayt_baslik(8, "Sektörlere ve pazarlara göre ihracat")
            en_ab = max(SEKTOR7, key=lambda s: agg.loc[("AB", s[0]), "yil_son"] if ("AB", s[0]) in agg.index else 0)
            c7 = (f"{y7s} yılında AB'ye ihracatta en büyük sektör {en_ab[1]} "
                  f"({num(agg.loc[('AB', en_ab[0]), 'yil_son'] / 1e3, 1)} milyar $) olmuştur. Tabloda yıllık değişimi "
                  f"seçili sektörlerin ortalamasının üzerinde olanlar yeşil, düşüşler kırmızı ile gösterilmiştir. Pay, "
                  f"{dn7} döneminde ilgili pazara yapılan toplam ihracat içindeki sektör payıdır.")
            secd_yaz(c7)
            th7 = (f"background:{NAVY};color:#fff;font-weight:700;font-size:.74rem;padding:.3rem .25rem;"
                   f"text-align:center;border:1px solid #fff")
            ts7 = (f"background:#E7E6E6;color:{INK};font-weight:700;font-size:.68rem;padding:.25rem .2rem;"
                   f"text-align:center;border:1px solid #fff;line-height:1.15")
            h7 = "<table style='width:100%;border-collapse:collapse;margin:0'><tr>"
            h7 += "".join(f"<th colspan='{sp}' style='{th7}'>{t}</th>" for t, sp in ust7) + "</tr><tr>"
            h7 += "".join(f"<th style='{ts7}'>{t}</th>" for t in alt7) + "</tr>"
            for sat in tablo7:
                h7 += "<tr>"
                for j_, (t, rk, dl) in enumerate(sat):
                    st_ = (f"padding:.22rem .25rem;border-bottom:1px solid {LINE};font-size:.78rem;color:{rk};"
                           f"text-align:{'left' if j_ == 0 else 'right'};white-space:nowrap"
                           + (f";background:{dl}" if dl else (";background:#F2F2F2" if j_ == 0 else "")))
                    h7 += f"<td style='{st_}'>{t}</td>"
                h7 += "</tr>"
            st.markdown(h7 + "</table>", unsafe_allow_html=True)
            not7 = ("<b>Not:</b> TÜİK dış ticaret istatistikleri iki ay gecikmeli açıklanırken Türkiye İhracatçılar Meclisi "
                    "(TİM) ihracat istatistikleri ay bitiminde açıklanmaktadır. Sunumun genelinde TÜİK dış ticaret "
                    "istatistikleri kullanılırken ülke gruplarına ve sektörlere göre ihracat rakamlarında TİM "
                    "istatistikleri kullanılmıştır.")
            st.markdown(f'<div class="sub" style="margin-top:.4rem">{not7}</div>', unsafe_allow_html=True)
            if PS is not None:
                PS.grup_tablo(ust7, alt7, tablo7)
                PS.not_(not7)
                kol7 = ["yil_once", "yil_son"] + (["ytd"] if ytd7 else [])
                ad7 = {"yil_once": f"{y7s - 1} (bin $)", "yil_son": f"{y7s} (bin $)", "ytd": f"{dn7} (bin $)"}
                a7 = agg.loc[[(pz, s_) for pz, _ in PAZARLAR for s_, _ in SEKTOR7 if (pz, s_) in agg.index]] * 1e3
                a7 = a7.rename(columns=ad7)
                a7[f"Pazara toplam ihracat, {dn7} (bin $)"] = [pz_top[pz] * 1e3 for pz, _ in a7.index]
                a7.index = [f"{pz} · {dict(SEKTOR7)[s_]}" for pz, s_ in a7.index]
                a7.index.name = "Pazar · sektör"
                pay_k = ad7["ytd" if ytd7 else "yil_son"]
                ham("Pazarlara ve sektörlere göre ihracat (bin $)", a7,
                    "Pazar tutarı: pazardaki ülkelerin toplamı (aşağıdaki ülke tablosu). Yıllık değişim: "
                    f"{y7s} / {y7s - 1} − 1. Pay: sektörün {dn7} ihracatı / pazara toplam ihracat × 100. Yeşil: yıllık "
                    "değişimi pazardaki 10 sektörün değişimlerinin basit ortalamasının üzerinde. Tabloda milyon $ = "
                    "bin $ / 1.000.",
                    [("Yıllık değişim (%)", "degisim_s", ad7["yil_son"], ad7["yil_once"]),
                     ("Pay (%)", "oran", pay_k, f"Pazara toplam ihracat, {dn7} (bin $)")],
                    "TİM, ülkelere göre sektörel ihracat")
                u7 = uzun[["ulke", "pazar", "sektor"] + kol7].copy()
                u7 = u7.rename(columns={"ulke": "Ülke", "pazar": "Pazar", "sektor": "Sektör", **ad7}).set_index("Ülke")
                ham("Ülke, pazar ve sektöre göre ihracat (bin $)", u7.sort_values(["Pazar", "Sektör"]),
                    "Bir ülke birden fazla pazara girebilir (ör. AB ülkeleri). Pazar toplamları bu satırların "
                    "Pazar ve Sektör sütunlarına göre toplamıdır.")
            src(f"TİM, ülkelere göre sektörel ihracat (milyon $; {y7s - 1} ve {y7s}: yıllık, pay: {dn7}) · pazarlar: AB-27; "
                "Avrupa (AB dışı): AB dışı Avrupa ülkeleri ve KKTC (Rusya, Ukrayna, Belarus, Moldova hariç); Orta Doğu: "
                "Batı Asya (Kafkasya hariç) ve İran · yeşil: yıllık değişimi tablodaki sektörlerin ortalamasının üzerinde")
        slayt_ayrac()

    # ---------------------------------------------------------- slayt 9: dış ticaret, sektörlere göre (ihracat ve ithalat)
    if "ihracat" in TS and "ithalat" in TS:
        with st.container(key="slayt_9" + KS):
            def dt12(df: pd.DataFrame) -> tuple:
                """Son 12 ay: sektörlerin yıllık değişimi, imalat içindeki payı, imalat toplamı, dönem,
                sektör tutarları (bin $)."""
                t12 = df.rolling(12).sum().dropna(how="all")
                sek12 = t12.drop(columns="C", errors="ignore")
                sek12 = sek12[[c for c in sek12.columns if c in ADLAR]]
                return (yoy(sek12).iloc[-1], sek12.iloc[-1] / t12["C"].iloc[-1] * 100, t12["C"], t12.index[-1],
                        sek12.iloc[-1])

            ex_g, ex_pay, ex_top, ex_p, ex_t = dt12(TS["ihracat"])
            im_g, im_pay, im_top, im_p, im_t = dt12(TS["ithalat"])
            ex_yg, im_yg = yoy(ex_top).iloc[-1], yoy(im_top).iloc[-1]

            def kucuk_bar(v: pd.Series, renk_pos: str, renk_neg: str, pay: bool = False,
                          tutar: pd.Series | None = None) -> go.Figure:
                fb = hbar(v, renk_pos, renk_neg, None, "Pay" if pay else "12 ay yıllık")
                srt_ = v.dropna().sort_values()
                if pay:
                    fb.update_traces(text=[pct(x) for x in srt_.values])
                elif tutar is not None:  # değişim + son 12 ay tutarı (milyar $)
                    fb.update_traces(text=[f"{pct(x, sign=True)} · {num(tutar.get(k, np.nan) / 1e6, 1)}"
                                           for k, x in srt_.items()])
                kisa3 = {"Metalik olmayan mineral": "Mineral ürünler", "Diğer ulaşım araçları": "Diğer ulaşım",
                         "Makine ve ekipman": "Makine", "Elektronik ve optik": "Elektronik",
                         "Elektrikli teçhizat": "Elektrikli teçh.", "Kauçuk ve plastik": "Kauçuk, plastik",
                         "Motorlu taşıtlar": "Motorlu taşıt", "Kurulum ve onarım": "Kurulum, onarım"}
                fb.update_traces(textfont=dict(size=10, color=INK),
                                 y=[kisa3.get(ADLAR.get(k, (k, k))[1], ADLAR.get(k, (k, k))[1]) if pay else
                                    ADLAR.get(k, (k, k))[1].replace("Metalik olmayan mineral", "Mineral ürünler")
                                    for k in v.dropna().sort_values().index])
                lo, hi = min(v.min(), 0), max(v.max(), 0)
                k_ = 1.6 if tutar is not None else 1.0  # uzun etiket için daha fazla boşluk
                pad = (hi - lo) * .3 * k_
                if tutar is not None:  # dar sütun: negatif değerlerin etiketi de sıfırın sağına yazılır
                    yl = list(fb.data[0].y)
                    tx = list(fb.data[0].text)
                    for i, x in enumerate(srt_.values):
                        if x < 0:
                            fb.add_annotation(x=0, y=yl[i], text=tx[i], xanchor="left", xshift=4, showarrow=False,
                                              font=dict(size=10, color=INK))
                            tx[i] = ""
                    fb.update_traces(text=tx)
                    sol = (hi - lo) * .05
                else:
                    sol = (hi - lo) * .7
                fb.update_xaxes(range=[lo - (sol if lo < 0 else 0), hi + pad])
                fb.update_yaxes(automargin=True)
                fb.update_layout(height=22 * len(v.dropna()) + 16, bargap=.3,
                                 margin=dict(l=2, r=78 if tutar is not None else 30, t=4, b=4),
                                 font=dict(size=10 if pay else 10.5))
                if pay:
                    fb.update_xaxes(range=[0, hi * 1.5])
                return fb

            slayt_baslik(9, "Dış ticaret")
            secd_yaz(f'Son 12 ayda ({ay(ex_p)} itibarıyla) imalat sanayii ihracatı '
                     f'<b>{num(ex_top.iloc[-1] / 1e6, 1)} milyar $</b> olarak gerçekleşmiş ve önceki 12 aya göre '
                     f'{deg_fiil(ex_yg)}. Aynı dönemde ithalat <b>{num(im_top.iloc[-1] / 1e6, 1)} milyar $</b> '
                     f'olarak gerçekleşmiş ve {deg_fiil(im_yg)}. İhracatın ithalatı karşılama oranı '
                     f'{pct(ex_top.iloc[-1] / im_top.iloc[-1] * 100, 0)} düzeyindedir.')
            k_ex, k_im = st.columns(2, gap="large")
            kol3 = []
            for kol, ad_dt, g_, pay_, p_, renk, t_ in ((k_ex, "İhracat", ex_g, ex_pay, ex_p, NAVY, ex_t),
                                                       (k_im, "İthalat", im_g, im_pay, im_p, BLUE, im_t)):
                with kol:
                    st.markdown(f'<div style="font-weight:700;color:{NAVY};font-size:1.05rem;'
                                f'border-bottom:2px solid {NAVY};padding-bottom:.2rem;margin-bottom:.4rem">'
                                f'{ad_dt} ($), son 12 ay · {ay(p_)}</div>', unsafe_allow_html=True)
                    a_, b_ = st.columns([1.5, 1.1], gap="small")
                    a_.markdown(f'<div class="eyebrow" lang="tr" style="margin:.2rem 0">Son 12 ay değişim ve tutar (%, milyar $)</div>',
                                unsafe_allow_html=True)
                    fg_ = kucuk_bar(g_, TEAL, RED, tutar=t_)
                    a_.plotly_chart(fg_, width="stretch", config=CFG, key=f"sunum_s3_{ad_dt}_g{KS}")
                    b_.markdown(f'<div class="eyebrow" lang="tr" style="margin:.2rem 0">İmalat {trk(ad_dt)}ındaki pay</div>',
                                unsafe_allow_html=True)
                    fp_ = kucuk_bar(pay_, renk, renk, pay=True)
                    b_.plotly_chart(fp_, width="stretch", config=CFG, key=f"sunum_s3_{ad_dt}_p{KS}")
                    kol3.append([("baslik2", f"{ad_dt} ($), son 12 ay · {ay(p_)}"),
                                 ("ic", [[("eyebrow", "Son 12 ay değişim ve tutar (%, milyar $)"), ("fig", fg_)],
                                         [("eyebrow", f"İmalat {trk(ad_dt)}ındaki pay"), ("fig", fp_)]], [1.5, 1.1],
                                  [9.8, None])])   # değişim grafiği 9,8 cm genişlikte
            if PS is not None:
                PS.satir(kol3)
            for ad_dt, df_ in (("İhracat", TS["ihracat"]), ("İthalat", TS["ithalat"])):
                d8 = df_[["C"] + [c for c in df_.columns if c in ADLAR]].dropna(how="all").iloc[-24:].T
                d8.index = ["İmalat sanayii" if k == "C" else ADLAR[k][1] for k in d8.index]
                d8.index.name = "Sektör"
                ayl = [ay(p) for p in d8.columns]
                d8.columns = ayl
                d8["İmalat sanayii, son 12 ay (bin $)"] = d8.loc["İmalat sanayii", ayl[-12:]].sum()
                ham(f"{ad_dt}, sektörlere göre son 24 ay (bin $)", d8,
                    "Son 12 ay: son 12 ayın toplamı; önceki 12 ay: ondan önceki 12 ayın toplamı. Değişim: son 12 ay / "
                    "önceki 12 ay − 1. Pay: sektörün son 12 ayı / imalat sanayiinin son 12 ayı × 100 (grafikte milyar $ "
                    "= bin $ / 1.000.000).",
                    [("Son 12 ay (bin $)", "satir_top", ayl[-12:]), ("Önceki 12 ay (bin $)", "satir_top", ayl[:12]),
                     ("Değişim (%)", "degisim_s", "Son 12 ay (bin $)", "Önceki 12 ay (bin $)"),
                     ("İmalat içindeki pay (%)", "oran", "Son 12 ay (bin $)", "İmalat sanayii, son 12 ay (bin $)")],
                    "TÜİK, ISIC Rev.4'e göre dış ticaret, TCMB EVDS üzerinden")
            src("TÜİK, genel ticaret sistemine göre dış ticaret, ISIC Rev.4 · TCMB EVDS üzerinden · "
                "son 12 ay toplamı, bir önceki 12 aya göre")
        slayt_ayrac()

    # ---------------------------------------------------------- slayt 10: bölgelere göre ithalat (IMF IMTS)
    ITU = imf_tur_ithalat(_SURUM)
    if not ITU.empty:
        with st.container(key="slayt_10" + KS):
            from bolgeler import BOLGE
            ITU = ITU.assign(p=pd.PeriodIndex(ITU["donem"], freq="M"))
            ITU["bolge"] = [("Belirtilmemiş" if u == "BELIRTILMEMIS" else BOLGE.get(u, "Diğer")) for u in ITU["ulke"]]
            p9 = ITU["p"].max()
            y9, m9 = p9.year, p9.month
            ytd9 = m9 < 12
            ITU["yil"] = ITU["p"].dt.year
            tam9 = ITU[(ITU["yil"] >= 2019) & (ITU["yil"] < y9 if ytd9 else ITU["yil"] <= y9)]
            yt9 = ITU[(ITU["yil"] == y9) & (ITU["p"].dt.month <= m9)] if ytd9 else ITU.iloc[0:0]
            t9 = pd.concat([tam9, yt9]).pivot_table(index="yil", columns="bolge", values="deger", aggfunc="sum") / 1e9
            sira9 = [b for b in t9.iloc[-1].sort_values(ascending=False).index if b not in ("Belirtilmemiş", "Diğer")]
            sira9 += [b for b in ("Diğer", "Belirtilmemiş") if b in t9.columns]
            t9 = t9[sira9]
            RENK9 = {"Avrupa Birliği": NAVY, "Diğer Avrupa": "#4472C4", "Orta Doğu": "#8EA9DB", "Afrika": "#C0504D",
                     "Asya ve Okyanusya": "#E69F00", "Kuzey Amerika": "#2E8B57", "Kafkasya ve Orta Asya": "#8064A2",
                     "Orta ve Güney Amerika": "#4BACC6", "Diğer": "#D9D9D9", "Belirtilmemiş": "#A6A6A6"}
            kat9 = [str(y) if not (ytd9 and y == y9) else f"{y}<br>Oca–{AYLAR_KISA_[m9 - 1]}" for y in t9.index]
            top9 = t9.sum(axis=1)
            f9a = go.Figure()
            for b_ in sira9:
                v_ = t9[b_].values
                f9a.add_bar(x=kat9, y=v_, name=b_, marker_color=RENK9.get(b_, MUTED),
                            text=[num(x, 0) if x / t >= .08 else "" for x, t in zip(v_, top9.values)], textposition="inside",
                            insidetextanchor="middle", textfont=dict(size=9, color="#FFFFFF"),
                            hovertemplate="%{x}: %{y:.1f} mlr $<extra>" + b_ + "</extra>")
            f9a.add_scatter(x=kat9, y=top9.values, mode="text", text=[num(v, 1) for v in top9.values],
                            textposition="top center", textfont=dict(size=10, color=INK), showlegend=False,
                            hoverinfo="skip", cliponaxis=False)
            f9a.update_layout(height=380, barmode="stack", bargap=.3, showlegend=True,
                              legend=dict(orientation="h", y=1.15, x=0, font=dict(size=9, color=INK)),
                              margin=dict(l=4, r=8, t=50, b=8), paper_bgcolor="rgba(0,0,0,0)",
                              plot_bgcolor="rgba(0,0,0,0)", font=dict(family=FONT, size=10, color=MUTED))
            f9a.update_xaxes(type="category", showgrid=False, linecolor=LINE, tickfont=dict(color=INK, size=10))
            f9a.update_yaxes(visible=False, range=[0, top9.max() * 1.12])
            s12_9 = ITU[ITU["p"] > p9 - 12].groupby("bolge")["deger"].sum() / 1e9
            s12_9 = s12_9.reindex(sira9).dropna()
            pay9 = s12_9 / s12_9.sum() * 100
            f9b = go.Figure(go.Pie(labels=s12_9.index, values=s12_9.values, sort=False, direction="clockwise",
                                   marker=dict(colors=[RENK9.get(b, MUTED) for b in s12_9.index],
                                               line=dict(color="#FFFFFF", width=1)),
                                   text=[("%" + f"{v:.1f}".replace(".", ",")) if v >= 3 else "" for v in pay9],
                                   textinfo="text", textfont=dict(size=10), hole=0,
                                   hovertemplate="%{label}: %{value:.1f} mlr $ (%{percent})<extra></extra>"))
            f9b.update_layout(height=380, showlegend=True, legend=dict(font=dict(size=9, color=INK)),
                              margin=dict(l=4, r=4, t=10, b=8), paper_bgcolor="rgba(0,0,0,0)",
                              font=dict(family=FONT, size=10, color=INK))
            slayt_baslik(10, "Bölgelere göre ithalat")
            tam_y9 = [y for y in t9.index if y < y9 or not ytd9]
            i0, i1 = tam_y9[0], tam_y9[-1]
            pi0, pi1 = t9.loc[i0] / t9.loc[i0].sum() * 100, t9.loc[i1] / t9.loc[i1].sum() * 100
            dg9 = (pi1 - pi0).drop(index=["Belirtilmemiş", "Diğer"], errors="ignore")
            ilk2 = pay9.drop(index=["Belirtilmemiş", "Diğer"], errors="ignore").nlargest(2)
            yorum9 = (f"Türkiye'nin mal ithalatı {i0} yılında {num(top9[i0], 1)} milyar $ iken {i1} yılında "
                      f"{num(top9[i1], 1)} milyar $ olarak gerçekleşmiştir. "
                      + (f"{y9} yılının Ocak–{AYLAR_[m9 - 1]} döneminde ithalat {num(top9[y9], 1)} milyar $ "
                         f"düzeyindedir. " if ytd9 else "")
                      + f"Son 12 ayda ({ay(p9)} itibarıyla) ithalatta en büyük iki tedarik bölgesi {ilk2.index[0]} "
                      f"(%{num(ilk2.iloc[0])}) ve {ilk2.index[1]} (%{num(ilk2.iloc[1])}) olmuştur. {i0}–{i1} döneminde "
                      f"payı en çok artan bölge {dg9.idxmax()} ({num(dg9.max(), 1)} puan), en çok azalan bölge "
                      f"{dg9.idxmin()} ({num(abs(dg9.min()), 1)} puan) olmuştur."
                      + (f" İthalatın %{num(pay9.get('Belirtilmemiş', 0))} kadarının ortak ülkesi açıklanmamaktadır."
                         if pay9.get("Belirtilmemiş", 0) >= 1 else ""))
            c9a, c9b = st.columns([1.5, 1], gap="large")
            c9a.markdown(f'<div class="eyebrow" lang="tr" style="margin:.2rem 0">Bölgelere göre ithalat (milyar $) · 2019–{y9}'
                         f'</div>', unsafe_allow_html=True)
            c9a.plotly_chart(f9a, width="stretch", config=CFG, key="sunum_s9_bolge" + KS)
            c9b.markdown(f'<div class="eyebrow" lang="tr" style="margin:.2rem 0">Son 12 ay, bölgelerin payı (%) · {ay(p9)}</div>',
                         unsafe_allow_html=True)
            c9b.plotly_chart(f9b, width="stretch", config=CFG, key="sunum_s9_pasta" + KS)
            if PS is not None:
                PS.satir([[("eyebrow", f"Bölgelere göre ithalat (milyar $) · 2019–{y9}"), ("fig", f9a)],
                          [("eyebrow", f"Son 12 ay, bölgelerin payı (%) · {ay(p9)}"), ("fig", f9b)]], [1.5, 1])
            secd_yaz(yorum9)
            u9 = pd.concat([tam9, yt9]).pivot_table(index=["ulke", "bolge"], columns="yil", values="deger", aggfunc="sum")
            u9.columns = [str(c) if not (ytd9 and c == y9) else f"{c} Oca–{AYLAR_KISA_[m9 - 1]}" for c in u9.columns]
            s9 = ITU[ITU["p"] > p9 - 12].groupby("ulke")["deger"].sum()
            u9 = u9.reset_index().set_index("ulke").rename(columns={"bolge": "Bölge"})
            u9[f"Son 12 ay ({ay(p9)})"] = s9.reindex(u9.index)
            u9.index.name = "Ülke (ISO3)"
            ham("Türkiye'nin ülkelere göre mal ithalatı ($) ve ülkenin bölgesi", u9.sort_values(u9.columns[-1], ascending=False),
                "Bölge tutarı: aynı bölgedeki ülkelerin toplamı (grafikte milyar $ = $ / 1.000.000.000). Belirtilmemiş: "
                "IMF dünya toplamı − ülke toplamı. Pasta: bölgenin son 12 ay toplamı / tüm ithalat × 100.",
                [("Son 12 ay payı (%)", "pay", f"Son 12 ay ({ay(p9)})")],
                "IMF, International Trade in Goods by partner country (IMTS)")
            src("IMF, International Trade in Goods by partner country (IMTS): Türkiye'nin ortak ülkelere göre mal ithalatı "
                "(CIF, $; toplam mal ticareti) · belirtilmemiş: IMF dünya toplamı ile ülke toplamı arasındaki fark (ortak ülkesi "
                f"açıklanmayan ithalat) · bölgeler: AB-27, Natural Earth kıta/alt bölge sınıflaması (bolgeler.py) · "
                f"{y9}: Ocak–{AYLAR_[m9 - 1]}")
        slayt_ayrac()

    # ---------------------------------------------------------- slayt 11: IMF büyüme tahminleri (WEO)
    WEO = imf_weo(_SURUM)
    if not WEO.empty:
        with st.container(key="slayt_11" + KS):
            GRUP_AD = [("WEOWORLD", "Dünya", True), ("ADVEC", "Gelişmiş Ekonomiler", True), ("EURO", "Euro Bölgesi", False),
                       ("OAE", "Diğer Gelişmiş Ekonomiler", False), ("EU", "Avrupa Birliği", False),
                       ("OEMDC", "Gelişmekte Olan Ekonomiler", True), ("DA", "Gelişmekte Olan Asya Ülkeleri", False),
                       ("EDE", "Gelişmekte Olan Avrupa Ülkeleri", False), ("AS5", "ASEAN-5", False),
                       ("WE", "Latin Amerika ve Karayipler", False), ("MECA", "Orta Doğu ve Orta Asya", False),
                       ("SSA", "Sahra Altı Afrika", False), ("TUR", "Türkiye", True)]
            yillar10 = list(range(2020, 2031))
            from datetime import date as _date
            tah_bas = _date.today().year     # bu yıl ve sonrası tahmin
            W10 = WEO.pivot_table(index="grup", columns="yil", values="buyume")
            TAH = "#DCE3F2"
            ust10 = [("Büyüme tahminleri (%)", 1)] + [(str(y), 1) for y in yillar10]
            sat10 = []
            for g_, ad_, kalin in GRUP_AD:
                if g_ not in W10.index:
                    continue
                sat = [(ad_, INK, None, kalin)]
                for y in yillar10:
                    v = W10.loc[g_].get(y, np.nan)
                    sat.append((num(v, 1) if pd.notna(v) else "–", RED if pd.notna(v) and v < 0 else INK,
                                TAH if y >= tah_bas else None, False))
                sat10.append(sat)
            slayt_baslik(11, "Dünya ekonomisi: IMF büyüme tahminleri")
            gw = W10.loc["WEOWORLD"]
            c10 = (f"IMF'nin son World Economic Outlook tahminlerine göre dünya ekonomisinin {tah_bas} yılında "
                   f"%{num(gw.get(tah_bas))}, {tah_bas + 1} yılında %{num(gw.get(tah_bas + 1))} büyümesi beklenmektedir. "
                   f"Gelişmiş ekonomiler için {tah_bas} tahmini %{num(W10.loc['ADVEC'].get(tah_bas))}, gelişmekte olan "
                   f"ekonomiler için %{num(W10.loc['OEMDC'].get(tah_bas))} düzeyindedir.")
            if "TUR" in W10.index:
                c10 += (f" Türkiye ekonomisinin {tah_bas} yılında %{num(W10.loc['TUR'].get(tah_bas))}, {tah_bas + 1} yılında "
                        f"%{num(W10.loc['TUR'].get(tah_bas + 1))} büyümesi öngörülmektedir.")
            secd_yaz(c10)
            th10 = (f"background:{NAVY};color:#fff;font-weight:700;font-size:.8rem;padding:.35rem .3rem;"
                    f"text-align:center;border:1px solid #fff")
            h10 = "<table style='width:100%;border-collapse:collapse;margin:0'><tr>"
            h10 += "".join(f"<th style='{th10}'>{t}</th>" for t, _ in ust10) + "</tr>"
            for sat in sat10:
                h10 += "<tr>"
                for j_, (t, rk, dl, kl) in enumerate(sat):
                    st_ = (f"padding:.3rem .3rem;border-bottom:1px solid #B4C6E7;font-size:.82rem;color:{rk};"
                           f"text-align:center;white-space:nowrap" + (";font-weight:700" if kl else "")
                           + (f";background:{dl}" if dl else (";background:#E7E6E6" if j_ == 0 else "")))
                    h10 += f"<td style='{st_}'>{t}</td>"
                h10 += "</tr>"
            st.markdown(h10 + "</table>", unsafe_allow_html=True)
            not10 = (f"<b>Not:</b> Mavi zeminli sütunlar ({tah_bas} ve sonrası) IMF tahminidir. IMF tahminleri nisan ve "
                     f"eylül/ekim aylarında yayımlanmak üzere yılda iki kez güncellenmektedir.")
            st.markdown(f'<div class="sub" style="margin-top:.4rem">{not10}</div>', unsafe_allow_html=True)
            if PS is not None:
                PS.grup_tablo(ust10, None, sat10)
                PS.not_(not10)
            w10 = W10.loc[[g_ for g_, _, _ in GRUP_AD if g_ in W10.index], [y for y in yillar10 if y in W10.columns]]
            w10.index = [dict((g_, a_) for g_, a_, _ in GRUP_AD)[g_] + f" ({g_})" for g_ in w10.index]
            w10.columns = [str(c) for c in w10.columns]
            w10.index.name = "Ülke / grup (IMF kodu)"
            ham("Reel GSYH büyümesi (%), IMF verisi", w10,
                f"Veri IMF'den olduğu gibi alınmıştır; işlem yapılmamıştır. {tah_bas} ve sonrası IMF tahminidir.",
                kaynak="IMF, World Economic Outlook (DataMapper API, NGDP_RPCH)")
            src("IMF, World Economic Outlook veri tabanı (DataMapper, reel GSYH büyümesi, NGDP_RPCH; son yayım)")
        slayt_ayrac()

    def sektor_bolumu(sn_kod: str, sn_ad: str) -> None:
        """Seçili sektörün slaytları (12–21)."""
        # ---------------------------------------------------------- slayt 12: sanayi ürün istatistikleri ve yurt içi pazar
        if U6 is not None and (U6.bilgi["nace"] == sn_kod).any():
            with st.container(key="slayt_12" + KS):
                y10 = PAZAR_YILI
                oz = urun_ozet(sn_kod, y10)
                yu10 = oz["uy"] or y10          # üretim değerinin yayımlandığı son yıl (gizlilikte daha eski olabilir)
                slayt_baslik(12, f"{sn_ad} sanayii ürün istatistikleri, {y10}")
                usd10 = USD_YIL.get(yu10, np.nan)
                ub10 = (f"Üretim değeri, toplam (₺)" + (f" · {yu10}" if yu10 != y10 else ""))
                ud10 = tl_buyuk(oz["uretim"]) if pd.notna(oz["uretim"]) else "—"
                dl10 = (f'≈ <b style="color:{NAVY}">{num(oz["uretim"] / usd10 / 1e9, 1)} mlr $</b> · {yu10} ortalama '
                        f'kuru {num(usd10, 2)} ₺') if pd.notna(usd10) and pd.notna(oz["uretim"]) else ""
                c10 = ""
                if not np.isnan(oz["u_nom"]):
                    c10 = f"Sektörün üretim değeri {yu10} yılında bir önceki yıla göre {deg_fiil(oz['u_nom'])}. "
                    if not np.isnan(oz["u_ufe"]):
                        c10 += ("Bu artış, üretici fiyatlarındaki " if oz["u_nom"] > 0 else "Üretici fiyatlarındaki ")
                        c10 += (f"%{num(oz['u_ufe'])} artışın {'üzerinde' if oz['u_nom'] > oz['u_ufe'] else 'altında'} "
                                f"kaldığından üretim değeri reel olarak "
                                f"{'artmıştır' if oz['u_nom'] > oz['u_ufe'] else 'gerilemiştir'}. ") if oz["u_nom"] > 0 else \
                               (f"%{num(oz['u_ufe'])} artış dikkate alındığında üretim değeri reel olarak gerilemiştir. ")
                if not np.isnan(oz["hacim"]):
                    c10 += (f"Sanayi ürün istatistiklerinde miktarı izlenebilen ürünlerde {y10} yılında üretim hacmi "
                            f"{deg_fiil(oz['hacim'])}.")
                sol10, sag10 = st.columns([1, 1.6], gap="large")
                with sol10:
                    st.markdown(f'<p style="margin:.2rem 0 .1rem 0;font-weight:600;font-size:.88rem">{ub10}</p>'
                                f'<div class="big neu" style="font-size:2.3rem">{ud10}</div>'
                                + (f'<div class="sub" style="margin-top:.2rem;font-size:.9rem">{dl10}</div>' if dl10 else ""),
                                unsafe_allow_html=True)
                with sag10:
                    if c10:
                        st.markdown(f'<div class="secd" style="margin-top:.6rem">{c10}</div>', unsafe_allow_html=True)
                if PS is not None:
                    PS.satir([[("buyuk", ub10, ud10, dl10)],
                              [("bosluk", .05), ("metin", c10, 10.5)]], [1, 1.6], h=1.0)
                st.markdown('<div style="height:.6rem"></div>', unsafe_allow_html=True)
                stats([("Satış verisi olan ürün", num(oz["n"], 0),
                        f"{y10} · 6 haneli CPA" + (f"; {oz['n_gizli']} ürün gizli" if oz["n_gizli"] else "")),
                       ("İlk 10 ürünün payı", pct(oz["ilk10"]), "satış değeri içinde"),
                       ("Üretim değeri, yıllık", pct(oz["u_nom"], sign=True) if not np.isnan(oz["u_nom"]) else "—",
                        f"nominal ₺ · {yu10}"),
                       ("Miktar (hacim)*", pct(oz["hacim"], sign=True) if not np.isnan(oz["hacim"]) else "—",
                        f"Satış değerinin %{num(oz['kapsam'], 0)}'{iyelik(oz['kapsam'])} hesaplamaya dahil edilebilmiştir."
                        if not np.isnan(oz["kapsam"]) else ""),
                       ("Birim fiyat değişimi (₺)", pct(oz["fiyat"], sign=True) if not np.isnan(oz["fiyat"]) else "—",
                        f"Yİ-ÜFE yıllık ort. {pct(oz['ufe'])}")])

                SP10 = sektor_pazar_yillik(sn_kod, yu10)
                if not SP10.empty and yu10 in SP10.index:
                    r10 = SP10.loc[yu10]
                    o10 = str(int(yu10) - 1)
                    uf10 = ufe_yillik(sn_kod)
                    reel10 = ((r10["pazar_tl"] / SP10.loc[o10, "pazar_tl"]) / (uf10.get(yu10, np.nan) / uf10.get(o10, np.nan))
                              - 1) * 100 if o10 in SP10.index else np.nan
                    b10 = SP10.index[0]
                    nyu10 = int(yu10) - int(b10)
                    cagr10 = ((r10["pazar"] / SP10.loc[b10, "pazar"]) ** (1 / nyu10) - 1) * 100 if nyu10 > 0 else np.nan
                    net10 = (f"Sektör net ihracatçı konumundadır; ihracatı ithalatının {num(r10['ihracat'] / r10['ithalat'], 1)} "
                             f"katı düzeyindedir" if r10["ihracat"] > r10["ithalat"] else
                             f"Sektör net ithalatçı konumundadır; ithalatı ihracatının "
                             f"{num(r10['ithalat'] / max(r10['ihracat'], 1e-9), 1)} katı düzeyindedir")
                    p10 = (f"{yu10} yılında yurt içi pazar büyüklüğü {num(r10['pazar'], 1)} milyar $ "
                           f"({num(r10['pazar_tl'], 1)} milyar ₺) olarak hesaplanmıştır. Pazar bir önceki yıla göre reel olarak "
                           f"%{num(abs(reel10))} {'büyümüştür' if reel10 > 0 else 'daralmıştır'}; {b10}–{yu10} döneminde ise "
                           f"dolar bazında yılda ortalama %{num(abs(cagr10))} {'büyümüştür' if cagr10 > 0 else 'daralmıştır'}. "
                           f"İthalatın pazardaki payı {b10} yılında {pct(SP10.loc[b10, 'ith_pay'])} iken {yu10} yılında "
                           f"{pct(r10['ith_pay'])} olarak gerçekleşmiştir. {net10} ve üretimin %{num(r10['ihr_pay'], 0)} "
                           f"kadarı yurt dışına satılmaktadır.")
                    st.markdown('<div style="height:.4rem"></div>', unsafe_allow_html=True)
                    stats([("Pazar büyüklüğü", f'{num(r10["pazar_tl"], 1)}<span class="p" style="font-size:.5em"> mlr ₺</span>',
                            f"{yu10} · {num(r10['pazar'], 1)} mlr $"),
                           ("Reel değişim", f'<span class="{cls(reel10)}">{pct(reel10, sign=True)}</span>', "bir önceki yıla göre"),
                           ("Yıllık ortalama büyüme ($)", f'<span class="{cls(cagr10)}">{pct(cagr10, sign=True)}</span>',
                            f"{b10}–{yu10}"),
                           ("İthalatın pazardaki payı", pct(r10['ith_pay']), f"{b10}: {pct(SP10.loc[b10, 'ith_pay'])}"),
                           ("İhracatın üretimdeki payı", pct(r10["ihr_pay"]), yu10)])
                    st.markdown(f'<div style="font-weight:700;font-size:1rem;color:{INK};margin:.9rem 0 .5rem 0;'
                                f'border-bottom:1.5px solid {LINE};padding-bottom:.3rem">Yurt içi pazara ilişkin göstergeler, '
                                f'{yu10}</div>', unsafe_allow_html=True)
                    st.markdown(f'<div class="secd">{p10}</div>', unsafe_allow_html=True)
                    if PS is not None:
                        PS.altbaslik(f"Yurt içi pazara ilişkin göstergeler, {yu10}")
                    f10 = go.Figure()
                    f10.add_bar(x=SP10.index, y=SP10["yerli"], name="Yerli üretimden iç piyasaya (milyar $)", marker_color=NAVY,
                                text=[num(v, 1) for v in SP10["yerli"]], textposition="inside", insidetextanchor="middle",
                                textfont=dict(size=10, color="#FFFFFF"),
                                hovertemplate="%{x}: %{y:.1f} mlr $<extra>Yerli üretimden iç piyasaya</extra>")
                    f10.add_bar(x=SP10.index, y=SP10["ithalat"], name="İthalat (milyar $)", marker_color=OCHRE,
                                text=[num(v, 1) for v in SP10["ithalat"]], textposition="inside", insidetextanchor="middle",
                                textfont=dict(size=10, color=INK),
                                hovertemplate="%{x}: %{y:.1f} mlr $<extra>İthalat</extra>")
                    f10.add_scatter(x=SP10.index, y=SP10["ith_pay"], name="Yurt içi pazarda ithalatın payı (%)",
                                    yaxis="y2", mode="lines+markers+text", line=dict(color=RED, width=2), marker=dict(size=6),
                                    text=[pct(v, 0) for v in SP10["ith_pay"]], textposition="top center",
                                    textfont=dict(size=10, color=RED),
                                    hovertemplate="%{x}: %{y:.1f}%<extra>Yurt içi pazarda ithalatın payı</extra>")
                    f10.add_scatter(x=SP10.index, y=SP10["pazar"], mode="text", text=[num(v, 1) for v in SP10["pazar"]],
                                    textposition="top center", textfont=dict(size=10.5, color=INK), showlegend=False,
                                    hoverinfo="skip", cliponaxis=False)
                    f10.update_layout(height=340, barmode="stack", bargap=.35, margin=dict(l=36, r=8, t=36, b=8),
                                      paper_bgcolor="rgba(0,0,0,0)", plot_bgcolor="rgba(0,0,0,0)",
                                      font=dict(family=FONT, size=11, color=MUTED),
                                      legend=dict(orientation="h", y=1.02, yanchor="bottom", x=0, font=dict(color=INK, size=11)),
                                      # eksen veriye göre: en uzun sütun yüksekliğin %72'si, üst bant çizgi için
                                      yaxis=dict(range=[0, SP10["pazar"].max() / .72], showgrid=False, zeroline=False,
                                                 ticks="", tickfont=dict(size=10, color=MUTED), linecolor=LINE,
                                                 showline=True, title=None, separatethousands=True),
                                      # ithalat payı çizgisi grafiğin üst bandında kalsın
                                      yaxis2=dict(overlaying="y", side="right", visible=False,
                                                  range=[SP10["ith_pay"].max() + .04 * max(np.ptp(SP10["ith_pay"]), 2) / .12
                                                         - max(np.ptp(SP10["ith_pay"]), 2) / .12,
                                                         SP10["ith_pay"].max() + .04 * max(np.ptp(SP10["ith_pay"]), 2) / .12]))
                    f10.update_xaxes(type="category", showgrid=False, linecolor=LINE)
                    st.plotly_chart(f10, width="stretch", config=CFG, key=f"sunum_s10_{sn_kod}{KS}")
                    if PS is not None:   # solda 6,5 × 6,1 cm metin, sağda 25 × 6,6 cm grafik; çizgiye yapışık
                        PS.satir([[("metin", p10, 10, 6.1 / 2.54, .5 / 2.54)], [("fig", f10)]], h=6.6 / 2.54,
                                 genislik_cm=[6.5, 25], yapis=True)
                if PS is not None:
                    PS.not_("* Hacim değişimi = Σ (P<sub>t−1</sub> × Q<sub>t</sub>) / Σ (P<sub>t−1</sub> × Q<sub>t−1</sub>) − 1; "
                            "Q: ürün miktarı, P<sub>t−1</sub>×Q<sub>t−1</sub>: önceki yıl satış değeri. Gizli olmayan ve iki yılda "
                            "da miktarı ve satış değeri bulunan ürünler dahil edilmiştir (Laspeyres hacim endeksi, önceki yıl "
                            "fiyatlarıyla). Birim fiyat değişimi = (1 + satış değeri değişimi) / (1 + hacim değişimi) − 1.")
                st.markdown(f'<div class="sub" style="margin-top:.3rem">* Hacim değişimi = Σ (P<sub>t−1</sub> × Q<sub>t</sub>) / '
                            f'Σ (P<sub>t−1</sub> × Q<sub>t−1</sub>) − 1; Q: ürün miktarı, P<sub>t−1</sub>×Q<sub>t−1</sub>: '
                            f'önceki yıl satış değeri. Gizli olmayan ve iki yılda da miktarı ve satış değeri bulunan ürünler '
                            f'dahil edilmiştir (Laspeyres hacim endeksi, önceki yıl fiyatlarıyla). Birim fiyat değişimi = '
                            f'(1 + satış değeri değişimi) / (1 + hacim değişimi) − 1.</div>', unsafe_allow_html=True)
                y0_ = str(int(y10) - 1)
                B11 = U6.bilgi[U6.bilgi["nace"] == sn_kod]
                g11 = U6.gizli.reindex(B11.index)
                u11 = pd.DataFrame({"Ürün": B11["ad"], "Birim": B11["birim"],
                                    "Gizli": (g11.get(y10, False) | g11.get(y0_, False)).map({True: "evet", False: ""}),
                                    f"Satış değeri {y0_} (₺)": U6.deger.reindex(B11.index).get(y0_),
                                    f"Satış değeri {y10} (₺)": U6.deger.reindex(B11.index).get(y10),
                                    f"Miktar {y0_}": U6.miktar.reindex(B11.index).get(y0_),
                                    f"Miktar {y10}": U6.miktar.reindex(B11.index).get(y10)})
                u11.index.name = "CPA kodu (6 haneli)"
                V0_, V1_, Q0_, Q1_ = (f"Satış değeri {y0_} (₺)", f"Satış değeri {y10} (₺)", f"Miktar {y0_}", f"Miktar {y10}")
                ham(f"Ürünlere göre satış değeri ve miktarı, {y0_}–{y10}", u11.sort_values(V1_, ascending=False),
                    "6 haneli (CPA) ürün kodları; gizli (c) değerler boştur.\n"
                    "Hacim hesabına dahil: gizli olmayan ve iki yılda da miktarı ve satış değeri sıfırdan büyük ürünler.\n"
                    "Hacim değişimi = Σ(önceki yıl değeri × cari miktar / önceki yıl miktarı) / Σ(önceki yıl değeri) − 1 "
                    "(dahil ürünler; Laspeyres). Birim fiyat değişimi = (1 + satış değeri değişimi) / (1 + hacim değişimi) − 1.",
                    [("Hacim hesabına dahil (1/0)", "formul",
                      f'=IF(AND({{{Q1_}}}>0,{{{Q0_}}}>0,{{{V0_}}}>0,{{{V1_}}}>0),1,0)'),
                     ("Önceki yıl fiyatlarıyla cari değer (₺)", "formul",
                      f'=IF({{Hacim hesabına dahil (1/0)}}=1,{{{V0_}}}*{{{Q1_}}}/{{{Q0_}}},"")')],
                    "TÜİK, sanayi ürün istatistikleri (6 haneli CPA düzeyi)",
                    [(f"Toplam satış değeri {y10} (₺)", f"=SUM({{{V1_}}})"),
                     ("Satış değeri değişimi (%)", f"=(SUM({{{V1_}}})/SUM({{{V0_}}})-1)*100"),
                     ("Hacim değişimi (%)", f"=(SUM({{Önceki yıl fiyatlarıyla cari değer (₺)}})/SUMIFS({{{V0_}}},"
                                            f"{{Hacim hesabına dahil (1/0)}},1)-1)*100"),
                     ("Hacim hesabının kapsamı (%)", f"=SUMIFS({{{V1_}}},{{Hacim hesabına dahil (1/0)}},1)/SUM({{{V1_}}})*100"),
                     ("Birim fiyat değişimi (%)", f"=((SUM({{{V1_}}})/SUM({{{V0_}}}))/(SUM({{Önceki yıl fiyatlarıyla cari "
                                                  f"değer (₺)}})/SUMIFS({{{V0_}}},{{Hacim hesabına dahil (1/0)}},1))-1)*100"),
                     ("İlk 10 ürünün payı (%)", f'=SUMIF({{{V1_}}},">="&LARGE({{{V1_}}},MIN(10,COUNT({{{V1_}}}))))/SUM({{{V1_}}})*100'),
                     ("Satış verisi olan ürün sayısı", f'=COUNTIF({{{V1_}}},">0")')])
                if not SP10.empty:
                    sat11 = sbs_uretim(sn_kod)
                    yl11 = list(SP10.index)
                    def _yt11(s_):
                        s_ = s_.dropna()
                        g_ = s_.groupby(s_.index.year)
                        return g_.sum()[g_.size() == 12].rename(lambda y_: str(y_))
                    p11 = pd.DataFrame({"Üretim değeri (₺)": sat11.reindex(yl11),
                                        "Ortalama dolar kuru (₺/$)": USD_YIL.reindex(yl11),
                                        "İhracat (bin $)": _yt11(TS["ihracat"][sn_kod]).reindex(yl11),
                                        "İthalat (bin $)": _yt11(TS["ithalat"][sn_kod]).reindex(yl11),
                                        "Yİ-ÜFE, yıllık ortalama": ufe_yillik(sn_kod).reindex(yl11)})
                    p11.index.name = "Yıl"
                    ham("Yurt içi pazar büyüklüğü: girdiler", p11,
                        "Üretim değeri: TÜİK Yıllık Sanayi ve Hizmet İstatistikleri. Üretim ($) = üretim değeri (₺) / ortalama kur; "
                        "yerli üretimden iç piyasaya = üretim ($) − ihracat "
                        "(en az 0); pazar = yerli üretimden iç piyasaya + ithalat. Reel değişim: ₺ pazarın değişimi, Yİ-ÜFE "
                        "değişimiyle arındırılmış. Yıllık ortalama büyüme ($): (son yıl / ilk yıl)^(1/yıl sayısı) − 1.",
                        [("Üretim (milyar $)", "formul", "={Üretim değeri (₺)}/{Ortalama dolar kuru (₺/$)}/1E9"),
                         ("Yerli üretimden iç piyasaya (milyar $)", "formul", "=MAX({Üretim (milyar $)}-{İhracat (bin $)}/1E6,0)"),
                         ("Pazar (milyar $)", "formul", "={Yerli üretimden iç piyasaya (milyar $)}+{İthalat (bin $)}/1E6"),
                         ("Pazar (milyar ₺)", "formul", "={Pazar (milyar $)}*{Ortalama dolar kuru (₺/$)}"),
                         ("İthalatın pazardaki payı (%)", "formul", "={İthalat (bin $)}/1E6/{Pazar (milyar $)}*100"),
                         ("İhracatın üretimdeki payı (%)", "formul", "={İhracat (bin $)}/1E6/{Üretim (milyar $)}*100"),
                         ("Pazarın reel değişimi (%)", "formul",
                          "=(({Pazar (milyar ₺)}/{Pazar (milyar ₺)@-1})/({Yİ-ÜFE, yıllık ortalama}/{Yİ-ÜFE, yıllık "
                          "ortalama@-1})-1)*100")],
                        "TÜİK Yıllık Sanayi ve Hizmet İstatistikleri; TÜİK dış ticaret (TCMB EVDS); TCMB dolar kuru; TÜİK Yİ-ÜFE",
                        [("Yıllık ortalama büyüme, pazar ($, %)",
                          "=((INDEX({Pazar (milyar $)},ROWS({Pazar (milyar $)}))/INDEX({Pazar (milyar $)},1))"
                          "^(1/(ROWS({Pazar (milyar $)})-1))-1)*100")])
                src("TÜİK Yıllık Sanayi ve Hizmet İstatistikleri (üretim değeri, pazar), TÜİK sanayi ürün istatistikleri "
                    "(6 haneli CPA), TÜİK ISIC Rev.4 dış ticaret (TCMB EVDS), TCMB kur, Yİ-ÜFE")
            slayt_ayrac()

        # ---------------------------------------------------------- slayt 13: seçili sektörün üretim ve dış ticaret büyümesi
        with st.container(key="slayt_13" + KS):
            sv12 = S[sn_kod].dropna()
            p12 = sv12.index[-1]
            y12, m12 = p12.year, p12.month
            yo12 = yil_ort(sv12)
            yillar12 = [y for y in range(2022, y12) if y in yo12.index and y - 1 in yo12.index]
            b12 = {y: (yo12[y] / yo12[y - 1] - 1) * 100 for y in yillar12}
            ytd12 = ytd_buyume(sv12, y12, m12)
            ay12 = (sv12[p12] / sv12.get(p12 - 12, np.nan) - 1) * 100
            etk_ytd = f"{y12} Ocak–{AYLAR_[m12 - 1]}"
            etk_ay = f"{y12} {AYLAR_[m12 - 1]}"
            x12 = [str(y) for y in yillar12] + [etk_ytd.replace(" Ocak", "<br>Ocak"), etk_ay.replace(" ", "<br>", 1)]
            f12a = go.Figure()
            f12a.add_scatter(x=x12, y=[b12[y] for y in yillar12] + [None, None], mode="lines+markers+text",
                             name="Yıllık ortalama, önceki yıla göre (%)", line=dict(color=TEAL, width=2.5, shape="spline"),
                             marker=dict(size=8), text=[pct(b12[y]) for y in yillar12] + ["", ""],
                             textposition="top center", textfont=dict(size=11, color=INK),
                             hovertemplate="%{x}: %{y:.1f}%<extra></extra>")
            f12a.add_scatter(x=x12, y=[None] * len(yillar12) + [ytd12, ay12], mode="markers+text",
                             name="2026: dönem ve son ay, geçen yılın aynı dönemine göre (%)",
                             marker=dict(size=9, color=TEAL), text=[""] * len(yillar12) + [pct(ytd12), pct(ay12)],
                             textposition="top center", textfont=dict(size=11, color=INK),
                             hovertemplate="%{x}: %{y:.1f}%<extra></extra>")
            tum12 = [v for v in list(b12.values()) + [ytd12, ay12] if pd.notna(v)]
            f12a.update_layout(height=340, showlegend=False, margin=dict(l=8, r=8, t=24, b=8),
                               paper_bgcolor="rgba(0,0,0,0)", plot_bgcolor="rgba(0,0,0,0)",
                               font=dict(family=FONT, size=11, color=INK))
            f12a.update_xaxes(type="category", showgrid=False, showline=False, tickfont=dict(color=INK, size=11))
            f12a.update_yaxes(visible=False, zeroline=True, zerolinecolor="#BFBFBF",
                              range=[min(tum12 + [0]) - 3, max(tum12 + [0]) + 3])

            # dış ticaret: yıllık, yılbaşından bugüne ve son ay değişimi (ihracat, ithalat)
            f12b, c12_dt = None, ""
            if "ihracat" in TS and "ithalat" in TS and sn_kod in TS["ihracat"] and sn_kod in TS["ithalat"]:
                ex12, im12 = TS["ihracat"][sn_kod].dropna(), TS["ithalat"][sn_kod].dropna()
                q12 = min(ex12.index[-1], im12.index[-1])
                ex12, im12 = ex12[ex12.index <= q12], im12[im12.index <= q12]

                def dt_deg(s_):
                    yt_ = s_.groupby(s_.index.year).agg(["sum", "count"])
                    out = {}
                    for y in range(2022, q12.year):
                        if y in yt_.index and y - 1 in yt_.index and yt_.loc[y, "count"] == 12 and yt_.loc[y - 1, "count"] == 12:
                            out[str(y)] = (yt_.loc[y, "sum"] / yt_.loc[y - 1, "sum"] - 1) * 100
                    cur = s_[(s_.index.year == q12.year) & (s_.index.month <= q12.month)].sum()
                    prv = s_[(s_.index.year == q12.year - 1) & (s_.index.month <= q12.month)].sum()
                    out["ytd"] = (cur / prv - 1) * 100 if prv else np.nan
                    out["ay"] = (s_[q12] / s_.get(q12 - 12, np.nan) - 1) * 100
                    return out
                de, di = dt_deg(ex12), dt_deg(im12)
                kat12 = [k for k in de if k not in ("ytd", "ay")]
                et12 = kat12 + [f"{q12.year} Ocak–{AYLAR_[q12.month - 1]}", f"{q12.year} {AYLAR_[q12.month - 1]}"]
                anahtar = kat12 + ["ytd", "ay"]
                f12b = go.Figure()
                for ad_, d_, pos, neg in (("İhracat (%)", de, NAVY, RED), ("İthalat (%)", di, "#8EA0C8", "#E6B9B8")):
                    v_ = [d_[k] for k in anahtar]
                    f12b.add_bar(y=et12, x=v_, orientation="h", name=ad_, marker_color=[pos if v >= 0 else neg for v in v_],
                                 text=[pct(v) for v in v_], textposition="outside", cliponaxis=False, showlegend=False,
                                 textfont=dict(size=10, color=INK), hovertemplate="%{y}: %{x:.1f}%<extra>" + ad_ + "</extra>")
                    f12b.add_bar(y=[None], x=[None], orientation="h", name=ad_, marker_color=pos, showlegend=True,
                                 hoverinfo="skip")   # lejant: serinin pozitif rengi
                tum_ = [v for d_ in (de, di) for v in d_.values() if pd.notna(v)]
                lo_, hi_ = min(tum_ + [0]), max(tum_ + [0])
                f12b.update_layout(height=340, barmode="group", bargap=.3, bargroupgap=.05, showlegend=True,
                                   legend=dict(orientation="h", y=-0.08, x=.3, font=dict(size=10, color=INK)),
                                   margin=dict(l=4, r=8, t=10, b=30), paper_bgcolor="rgba(0,0,0,0)",
                                   plot_bgcolor="rgba(0,0,0,0)", font=dict(family=FONT, size=11, color=INK))
                f12b.update_xaxes(visible=False, range=[lo_ - (hi_ - lo_) * .3, hi_ + (hi_ - lo_) * .25])
                f12b.update_yaxes(showgrid=False, ticks="", automargin=True, type="category")
                c12_dt = (f" Dış ticarette {q12.year} yılının Ocak–{AYLAR_[q12.month - 1]} döneminde sektörün ihracatı geçen "
                          f"yılın aynı dönemine göre {deg_fiil(de['ytd'])}, ithalatı ise {deg_fiil(di['ytd'])}. "
                          f"{AYLAR_[q12.month - 1]} ayında ihracat yıllık bazda {deg_fiil(de['ay'])}, ithalat "
                          f"{deg_fiil(di['ay'])}.")
                if kat12:
                    c12_dt += (f" {kat12[-1]} yılında ihracat {deg_fiil(de[kat12[-1]])}, ithalat "
                               f"{deg_fiil(di[kat12[-1]])}.")

            slayt_baslik(13, f"{sn_ad}: üretim ve dış ticaret")
            dusus = [y for y in yillar12 if b12[y] < 0]
            c12 = (f"{sn_ad} sektöründe sanayi üretimi "
                   + (f"{yillar12[0]}–{yillar12[-1]} döneminin tamamında yıllık ortalama bazda gerilemiş; "
                      if len(dusus) == len(yillar12) and yillar12 else
                      f"{yillar12[0]}–{yillar12[-1]} döneminde {len(dusus)} yıl gerilemiş; " if yillar12 else "")
                   + (f"{yillar12[-1]} yılında {deg_fiil(b12[yillar12[-1]])}. " if yillar12 else "")
                   + f"{etk_ytd} döneminde üretim geçen yılın aynı dönemine göre {deg_fiil(ytd12)}; {AYLAR_[m12 - 1]} ayında "
                   f"yıllık değişim {pct(ay12)} olarak gerçekleşmiştir." + c12_dt)
            g12a, g12b = st.columns(2, gap="large")
            g12a.markdown('<div class="eyebrow" lang="tr" style="margin:.2rem 0">Sanayi üretim endeksi, yıllık değişim (%)</div>',
                          unsafe_allow_html=True)
            g12a.plotly_chart(f12a, width="stretch", config=CFG, key=f"sunum_s12_uretim_{sn_kod}{KS}")
            if f12b is not None:
                g12b.markdown('<div class="eyebrow" lang="tr" style="margin:.2rem 0">İhracat ve ithalat, yıllık değişim (%)</div>',
                              unsafe_allow_html=True)
                g12b.plotly_chart(f12b, width="stretch", config=CFG, key=f"sunum_s12_dt_{sn_kod}{KS}")
            if PS is not None:
                kol12 = [[("eyebrow", "Sanayi üretim endeksi, yıllık değişim (%)"), ("fig", f12a)]]
                if f12b is not None:
                    kol12.append([("eyebrow", "İhracat ve ithalat, yıllık değişim (%)"), ("fig", f12b)])
                PS.satir(kol12)
            secd_yaz(c12)
            ham(f"{sn_ad}: sanayi üretim endeksi, aylık (2021=100)",
                sv12[sv12.index.year >= 2020].rename("Sanayi üretim endeksi").to_frame(),
                "Yıllık değişim: yıllık ortalama endeksin bir önceki yılın ortalamasına oranı − 1. Dönem değişimi: yılın "
                "Ocak–son ay ortalamasının geçen yılın aynı aylarının ortalamasına oranı − 1. Son ay: geçen yılın aynı ayına "
                "göre değişim.",
                [("Geçen yılın aynı ayına göre değişim (%)", "degisim", "Sanayi üretim endeksi", 12),
                 ("Yıllık hesap", "yillik", "Sanayi üretim endeksi", m12)],
                "TÜİK, sanayi üretim endeksi (takvim etkisinden arındırılmış)")
            if f12b is not None:
                dt12 = pd.DataFrame({"İhracat (bin $)": ex12, "İthalat (bin $)": im12})
                ham(f"{sn_ad}: ihracat ve ithalat, aylık (bin $)", dt12[dt12.index.year >= 2020],
                    "Yıllık değişim: 12 aylık toplamların oranı − 1 (yalnızca 12 ayı tam yıllar). Dönem değişimi: Ocak–son "
                    "ay toplamının geçen yılın aynı dönemine oranı − 1. Son ay: geçen yılın aynı ayına göre değişim.",
                    [("İhracat: geçen yılın aynı ayına göre (%)", "degisim", "İhracat (bin $)", 12),
                     ("İthalat: geçen yılın aynı ayına göre (%)", "degisim", "İthalat (bin $)", 12),
                     ("İhracat: yıllık hesap", "yillik", "İhracat (bin $)", q12.month, "toplam"),
                     ("İthalat: yıllık hesap", "yillik", "İthalat (bin $)", q12.month, "toplam")],
                    "TÜİK, ISIC Rev.4'e göre dış ticaret (TCMB EVDS)")
            src("TÜİK, sanayi üretim endeksi (takvim etkisinden arındırılmış, 2021=100; yıllık: yıllık ortalama endeks; "
                f"{y12}: Ocak–{AYLAR_[m12 - 1]} ortalaması ve {AYLAR_[m12 - 1]} ayı, geçen yılın aynı dönemine göre) · TÜİK, "
                "ISIC Rev.4'e göre dış ticaret (TCMB EVDS üzerinden; yıllık toplam, yılbaşından bugüne ve son ay, geçen yılın "
                "aynı dönemine göre)")
        slayt_ayrac()

        # ---------------------------------------------------------- slayt 14: seçili sektörün alt sektörleri
        with st.container(key="slayt_14" + KS):
            slayt_baslik(14, "Alt sektörler")
            N4s, NADI4s = load_nace34(_SURUM)
            # alt sektör düzeyi: 3'lü NACE (kod uzunluğu 4); ALT_NACE4 sektörlerinde 4'lü (kod uzunluğu 5)
            uz7 = 5 if sn_kod in ALT_NACE4 else 4
            dz7 = "4'lü" if uz7 == 5 else "3'lü"
            alt7 = [c for c in N4s.columns if len(c) == uz7 and c.startswith(sn_kod)] if not N4s.empty else []
            if not alt7:
                secd_yaz(f"{sn_ad} için alt sektör (NACE {dz7}) üretim verisi yayımlanmıyor.")
            else:
                def kad(c: str) -> str:
                    return kisa_nace4(c, NADI4s)

                a7 = N4s[alt7]
                p7 = a7.dropna(how="all").index[-1]
                y7, m7 = p7.year, p7.month
                ytd_ad7 = f"Ocak–{AYLAR_[m7 - 1]} {y7}" if m7 > 1 else f"Ocak {y7}"

                def ytd7(s_: pd.Series) -> float:
                    s_ = s_.dropna()
                    cur = s_[(s_.index.year == y7) & (s_.index.month <= m7)]
                    prev = s_[(s_.index.year == y7 - 1) & (s_.index.month <= m7)]
                    if len(cur) < m7 or len(prev) < m7 or prev.mean() == 0:
                        return np.nan
                    return (cur.mean() / prev.mean() - 1) * 100

                ytd_v = a7.apply(ytd7).dropna()
                son_v = a7.apply(yoy).loc[p7].dropna()
                pay7 = pd.Series(dtype=float)
                if U6 is not None:
                    sy7 = [c for c in U6.deger.columns if U6.deger[c].notna().any()][-1]
                    bi7 = U6.bilgi[U6.bilgi["nace"] == sn_kod]
                    sat7 = U6.deger.loc[bi7.index, sy7].groupby(bi7["nace4"].astype(str).str[:uz7]).sum()
                    pay7 = sat7 / sat7.sum() * 100 if sat7.sum() > 0 else pay7
                uf7, yd7, p_uf7 = pd.Series(dtype=float), pd.Series(dtype=float), None
                if TS.get("yiufe34") is not None:
                    uk = TS["yiufe34"][[c for c in TS["yiufe34"].columns if c in alt7]].apply(yoy).dropna(how="all")
                    if not uk.empty:
                        p_uf7 = uk.index[-1]
                        uf7 = uk.loc[p_uf7].dropna()
                if TS.get("ydufe34") is not None:
                    dk = TS["ydufe34"][[c for c in TS["ydufe34"].columns if c in alt7]].apply(yoy).dropna(how="all")
                    if not dk.empty:
                        yd7 = dk.loc[dk.index[-1]].dropna()

                n_art7 = int((ytd_v > 0).sum())
                ac7 = (f"{ytd_ad7} döneminde {len(ytd_v)} alt sektörün {n_art7} tanesinde üretim geçen yılın aynı "
                       f"dönemine göre artış göstermiştir.")
                if ytd_v.max() > 0:
                    ac7 += f" En yüksek artış {pct(ytd_v.max())} ile {kad(ytd_v.idxmax())} alt sektöründe"
                    ac7 += (f", en sert düşüş ise {pct(abs(ytd_v.min()))} ile {kad(ytd_v.idxmin())} alt sektöründe "
                            f"gerçekleşmiştir.") if ytd_v.min() < 0 else " gerçekleşmiştir."
                else:
                    ac7 += f" En sert düşüş {pct(abs(ytd_v.min()))} ile {kad(ytd_v.idxmin())} alt sektöründe gerçekleşmiştir."
                pv7 = pay7.reindex(ytd_v.index).dropna()
                if len(pv7):
                    eb7 = pv7.idxmax()
                    ac7 += (f" Satışlar içinde %{num(pv7.max(), 0)} pay ile en büyük alt sektör {kad(eb7)} olup bu alt "
                            f"sektörde üretim yılbaşından bu yana {deg_fiil(ytd_v[eb7])}.")
                if len(uf7):
                    ac7 += (f" Üretici fiyatlarında yıllık en yüksek artış {pct(uf7.max())} ile {kad(uf7.idxmax())}, "
                            f"en düşük artış {pct(uf7.min())} ile {kad(uf7.idxmin())} alt sektöründe gerçekleşmiştir.")
                    alt3_ = int((uf7 < uk.iloc[-36:].mean().reindex(uf7.index)).sum())
                    ac7 += (f" {len(uf7)} alt sektörün {alt3_} tanesinde yıllık fiyat artışı son üç yılın ortalamasının "
                            f"altında seyretmektedir.")
                secd_yaz(ac7)
                kol7 = []

                # üretim: 2022'den bu yana yıllık (yıllık ortalama endekse göre) ve son yılın yılbaşından bugüne büyümesi
                yil7 = [y for y in range(2022, y7)]
                byil7 = {y: {} for y in yil7}
                for c in alt7:
                    yo_ = yil_ort(a7[c])
                    for y in yil7:
                        if y in yo_.index and y - 1 in yo_.index and yo_[y - 1]:
                            byil7[y][c] = (yo_[y] / yo_[y - 1] - 1) * 100
                sira7 = list(ytd_v.sort_values(ascending=False).index)
                ad7 = [kad(c) for c in sira7]
                # her alt sektör kendi renk ailesinde; yıllar o rengin açıktan koyuya tonları (son dönem en koyu)
                AILE7 = ["#2F5597", "#C55A11", "#548235", "#7030A0", "#BF9000", "#C00000", "#1F7A8C", "#7F6000", "#595959",
                         "#AD1457", "#00695C", "#5D4037"]
                renk7 = {c: AILE7[i % len(AILE7)] for i, c in enumerate(sorted(alt7))}
                donem7 = [str(y) for y in yil7] + [ytd_ad7]
                ton7 = np.linspace(.3, 1.0, len(donem7))
                kisa7 = [f"{str(y)[2:]}" for y in yil7] + [f"{str(y7)[2:]}*"]
                seri7 = [(str(y), [byil7[y].get(c, np.nan) for c in sira7]) for y in yil7]
                seri7.append((ytd_ad7, [ytd_v.get(c, np.nan) for c in sira7]))
                # iki katmanlı x ekseni: alt sektör (dış) × yıl (iç, dikey yazılı); tek seri, her sütun kendi renginde
                yil_et7 = [str(y) for y in yil7] + [f"{y7}*"]
                dis7, ic7, v7, rk7, yz7 = [], [], [], [], []
                for i_, c in enumerate(sira7):
                    for k, (ad_, v_) in enumerate(seri7):
                        dis7.append(ad7[i_])
                        ic7.append(yil_et7[k])
                        v7.append(v_[i_])
                        rk7.append(mix("#FFFFFF", renk7[c], float(ton7[k])))
                        yz7.append(INK if ton7[k] < .6 else "#FFFFFF")
                # negatif değerlerin etiketi kırmızı, sütunun dışında (altında)
                neg7 = [pd.notna(x) and x < 0 for x in v7]
                f7a = go.Figure(go.Bar(x=[dis7, ic7], y=v7, marker_color=rk7, showlegend=False, name="Üretim, yıllık değişim (%)",
                                       text=[num(x, 1) if pd.notna(x) else "" for x in v7],
                                       textposition=["outside" if n_ else "inside" for n_ in neg7],
                                       insidetextanchor="start", textangle=-90, constraintext="none", cliponaxis=False,
                                       textfont=dict(size=8, color=[RED if n_ else c_ for n_, c_ in zip(neg7, yz7)]),
                                       hovertemplate="%{x}: %{y:.1f}%<extra></extra>"))
                f7a.update_layout(height=400, bargap=.12, showlegend=False,
                                  legend=dict(orientation="h", y=1.1, x=0, font=dict(size=10, color=INK)),
                                  margin=dict(l=4, r=8, t=30, b=80), paper_bgcolor="rgba(0,0,0,0)",
                                  plot_bgcolor="rgba(0,0,0,0)", font=dict(family=FONT, size=10, color=MUTED))
                f7a.update_xaxes(type="multicategory", showgrid=False, linecolor=LINE, tickfont=dict(color=INK, size=9),
                                 tickangle=-90, showdividers=True, dividercolor=LINE)
                f7a.update_yaxes(gridcolor="#E7E6E6", ticksuffix="%", zeroline=True, zerolinecolor="#A6A6A6")
                sira_ac7 = f"Her alt sektörde yıllar eksende; renk tonu açıktan koyuya (*: {ytd_ad7})"
                st.markdown(f'<div class="eyebrow" lang="tr" style="margin:.2rem 0">Üretim, yıllık değişim (%) · '
                            f'{yil7[0]}–{yil7[-1]} ve {ytd_ad7}</div><div class="sub" style="font-size:.72rem">{sira_ac7}'
                            f'</div>', unsafe_allow_html=True)
                st.plotly_chart(f7a, width="stretch", config=CFG, key=f"sunum_s13_uretim_{sn_kod}{KS}")
                kol7 = [("eyebrow", f"Üretim, yıllık değişim (%) · {yil7[0]}–{yil7[-1]} ve {ytd_ad7}"), ("sub", sira_ac7),
                        ("fig", f7a)]

                # üretici fiyatları: son ayın yıllık değişimi (sütun) ve son 3 yılın ortalaması (yatay çizgi)
                if len(uf7):
                    uk3 = uk.iloc[-36:].mean()
                    sira7f = list(uf7.sort_values(ascending=False).index)
                    f7b = go.Figure()
                    f7b.add_bar(x=[kad(c) for c in sira7f], y=uf7[sira7f].values, name=f"{ay(p_uf7)} (%)",
                                marker_color=OCHRE,
                                text=[pct(v) for v in uf7[sira7f].values], textposition="outside", cliponaxis=False,
                                textfont=dict(size=10, color=[RED if v < 0 else INK for v in uf7[sira7f].values]),
                                hovertemplate="%{x}: %{y:.1f}%<extra></extra>")
                    f7b.add_scatter(x=[kad(c) for c in sira7f], y=uk3.reindex(sira7f).values, mode="markers",
                                    name="Son 3 yılın ortalaması (%)",
                                    marker=dict(symbol="line-ew-open", size=34, color=NAVY, line=dict(width=3, color=NAVY)),
                                    hovertemplate="%{x}: %{y:.1f}% (son 3 yıl ort.)<extra></extra>")
                    hi7 = float(max(uf7.max(), uk3.reindex(sira7f).max()))
                    f7b.update_layout(height=300, bargap=.4, showlegend=True,
                                      legend=dict(orientation="h", y=1.12, x=0, font=dict(size=10, color=INK)),
                                      margin=dict(l=4, r=8, t=30, b=8), paper_bgcolor="rgba(0,0,0,0)",
                                      plot_bgcolor="rgba(0,0,0,0)", font=dict(family=FONT, size=10, color=MUTED))
                    f7b.update_xaxes(type="category", showgrid=False, linecolor=LINE, tickfont=dict(color=INK, size=10))
                    f7b.update_yaxes(visible=False, range=[min(0, float(uf7.min())) * 1.2, hi7 * 1.18])
                    st.markdown(f'<div class="eyebrow" lang="tr" style="margin:.6rem 0 .2rem 0">Üretici fiyatları, yıllık değişim (%) · '
                                f'{ay(p_uf7)}</div>', unsafe_allow_html=True)
                    st.plotly_chart(f7b, width="stretch", config=CFG, key=f"sunum_s13_fiyat_{sn_kod}{KS}")
                    kol7 += [("eyebrow", f"Üretici fiyatları, yıllık değişim (%) · {ay(p_uf7)}"), ("fig", f7b)]
                else:
                    st.caption("Bu alt sektörler için üretici fiyat endeksi yayımlanmıyor.")
                not7 = f"Üretimde en güncel veri {ay(p7)}"
                if p_uf7 is not None:
                    not7 += f", üretici fiyatlarında {ay(p_uf7)}"
                not7h = (f'<b>Not:</b> {not7} dönemine aittir. Üretimde yıllık değişim yıllık ortalama endekse göre, {y7} '
                         f'değeri {ytd_ad7} ortalamasının geçen yılın aynı dönemine göre değişimidir. Üretici fiyatlarında '
                         f'yatay çizgi, son 36 ayın yıllık değişimlerinin ortalamasıdır.')
                st.markdown(f'<div class="sub" style="margin-top:.2rem">{not7h}</div>', unsafe_allow_html=True)
                if PS is not None:
                    PS.satir([kol7])
                    PS.not_(not7h)
                ad_map7 = {c: f"{c} {kad(c)}" for c in alt7}
                a7h = a7[a7.index.year >= 2020].rename(columns=ad_map7)
                ham(f"{sn_ad}: alt sektörlerin sanayi üretim endeksi, aylık (2021=100)", a7h,
                    "Yıllık değişim: yıllık ortalama endeksin bir önceki yıla oranı − 1. "
                    f"{y7} değeri: Ocak–{AYLAR_[m7 - 1]} ortalamasının geçen yılın aynı aylarının ortalamasına oranı − 1.",
                    ham_sutunlar(list(a7h.columns), ("yillik", m7)),
                    f"TÜİK, sanayi üretim endeksi (NACE {dz7})")
                if len(pay7):
                    ham(f"{sn_ad}: alt sektörlerin satış değeri, {sy7} (₺)",
                        sat7.rename(lambda c: ad_map7.get(c, c)).rename("Satış değeri (₺)").to_frame().rename_axis("Alt sektör"),
                        "Pay = alt sektörün satış değeri / alt sektörlerin toplam satış değeri × 100.",
                        [("Satış içindeki pay (%)", "pay", "Satış değeri (₺)")],
                        "TÜİK, sanayi ürün istatistikleri (6 haneli CPA düzeyi)")
                if len(uf7):
                    fu7 = TS["yiufe34"][list(uf7.index)]
                    fu7 = fu7[fu7.index.year >= 2019].rename(columns=ad_map7)
                    tur7 = []
                    for c in fu7.columns:
                        tur7 += [(f"{c}: yıllık değişim (%)", "degisim", c, 12),
                                 (f"{c}: son 36 ayın yıllık değişim ortalaması (%)", "son_ort",
                                  f"{c}: yıllık değişim (%)", 36)]
                    ham(f"{sn_ad}: alt sektörlerin yurt içi üretici fiyat endeksi, aylık", fu7,
                        "Yıllık değişim: endeksin geçen yılın aynı ayına oranı − 1. Yatay çizgi: son 36 ayın yıllık "
                        "değişimlerinin ortalaması.", tur7, f"TÜİK, Yİ-ÜFE (NACE {dz7})")
                src(f"TÜİK, sanayi üretim endeksi (NACE {dz7}, 2021=100) ve Yİ-ÜFE (NACE {dz7}); metindeki satış payları: "
                    f"TÜİK sanayi ürün istatistikleri, 6 haneli CPA ({sy7 if U6 is not None else ''})")
            slayt_ayrac()

        # ---------------------------------------------------------- slayt 15: seçili sektörün dış ticareti
        if "ihracat" in TS and "ithalat" in TS and sn_kod in TS["ihracat"] and sn_kod in TS["ithalat"]:
            with st.container(key="slayt_15" + KS):
                ex8, im8 = TS["ihracat"][sn_kod].dropna(), TS["ithalat"][sn_kod].dropna()
                p8 = min(ex8.index[-1], im8.index[-1])
                ex8, im8 = ex8[ex8.index <= p8], im8[im8.index <= p8]
                e12, i12 = ex8.rolling(12).sum(), im8.rolling(12).sum()
                e12y = (e12.iloc[-1] / e12.get(p8 - 12, np.nan) - 1) * 100
                i12y = (i12.iloc[-1] / i12.get(p8 - 12, np.nan) - 1) * 100
                kap8 = e12.iloc[-1] / i12.iloc[-1] * 100
                den8 = e12.iloc[-1] - i12.iloc[-1]
                slayt_baslik(15, f"Dış ticaret · {sn_ad}")
                secd_yaz(f'Son 12 ayda ({ay(p8)} itibarıyla) {sn_ad} sektörünün ihracatı '
                         f'<b>{num(e12.iloc[-1] / 1e6, 1)} milyar $</b> olarak gerçekleşmiş ve önceki 12 aya göre '
                         f'{deg_fiil(e12y)}. Aynı dönemde ithalat <b>{num(i12.iloc[-1] / 1e6, 1)} milyar $</b> olarak '
                         f'gerçekleşmiş ve {deg_fiil(i12y)}. Dış ticaret dengesi {num(den8 / 1e6, 1)} milyar $ '
                         f'{"fazla" if den8 >= 0 else "açık"} vermiş olup ihracatın ithalatı karşılama oranı '
                         f'{pct(kap8, 0)} düzeyindedir.')
                stats([("İhracat, son 12 ay", f"{num(e12.iloc[-1] / 1e6, 1)} mlr $", "önceki 12 aya göre " + deg_isim(e12y)),
                       ("İthalat, son 12 ay", f"{num(i12.iloc[-1] / 1e6, 1)} mlr $", "önceki 12 aya göre " + deg_isim(i12y)),
                       ("Dış ticaret dengesi", f"{num(den8 / 1e6, 1)} mlr $", "son 12 ay"),
                       ("Karşılama oranı", pct(kap8, 0), "ihracat / ithalat")])

                y8, m8 = p8.year, p8.month

                def yillik_tutar(s_: pd.Series) -> tuple[pd.Series, pd.Series]:
                    """Yıllık toplam (son yıl Ocak–son ay) ve önceki yıla (son yılda aynı döneme) göre değişim."""
                    tam = s_.groupby(s_.index.year).agg(["sum", "count"])
                    tut, deg = {}, {}
                    for yl in range(2022, y8 + 1):
                        if yl < y8:
                            if yl in tam.index and tam.loc[yl, "count"] == 12:
                                tut[yl] = tam.loc[yl, "sum"]
                                onc = tam.loc[yl - 1, "sum"] if yl - 1 in tam.index and tam.loc[yl - 1, "count"] == 12 else np.nan
                                deg[yl] = (tut[yl] / onc - 1) * 100
                        else:
                            cur = s_[(s_.index.year == yl) & (s_.index.month <= m8)].sum()
                            prv = s_[(s_.index.year == yl - 1) & (s_.index.month <= m8)].sum()
                            tut[yl] = cur
                            deg[yl] = (cur / prv - 1) * 100 if prv else np.nan
                    return pd.Series(tut), pd.Series(deg)

                et, ed = yillik_tutar(ex8)
                it, idg = yillik_tutar(im8)
                ytd8 = m8 < 12
                x8 = [str(yl) for yl in et.index]
                if ytd8:
                    x8[-1] = f"{y8}<br><span style='font-size:10px'>Oca–{AYLAR_KISA_[m8 - 1]}</span>"

                def etk(t_, d_):
                    return [f"{num(a / 1e6, 1)} mlr $<br>{pct(b, sign=True) if pd.notna(b) else ''}"
                            for a, b in zip(t_.values, d_.reindex(t_.index).values)]

                EX_R, IM_R = NAVY, "#C0504D"
                f8 = go.Figure()
                for ad8, t_, d_, rk, ack in (("İhracat", et, ed, EX_R, "#8FA6CF"), ("İthalat", it, idg, IM_R, "#E3A9A7")):
                    renk8 = [rk] * len(t_)
                    if ytd8:
                        renk8[-1] = ack
                    f8.add_bar(x=x8, y=(t_ / 1e6).values, name=ad8, marker_color=renk8, text=etk(t_, d_),
                               textposition="outside", cliponaxis=False, textfont=dict(size=11, color=INK, family=FONT),
                               hovertemplate=ad8 + " · %{x}: %{y:.1f} mlr $<extra></extra>")
                hi8 = max(et.max(), it.max()) / 1e6
                f8.update_layout(height=380, barmode="group", bargap=.28, bargroupgap=.06, showlegend=False,
                                 margin=dict(l=4, r=8, t=30, b=8), paper_bgcolor="rgba(0,0,0,0)",
                                 plot_bgcolor="rgba(0,0,0,0)", font=dict(family=FONT, size=11, color=MUTED),
                                 hoverlabel=dict(bgcolor="#FFFFFF", bordercolor=LINE, font_color=INK))
                f8.update_xaxes(showgrid=False, linecolor=LINE, ticks="", type="category", tickfont=dict(color=INK, size=11))
                f8.update_yaxes(visible=False, range=[0, hi8 * 1.22])
                ek8 = f" · {y8}: Ocak–{AYLAR_[m8 - 1]}, değişim geçen yılın aynı dönemine göre" if ytd8 else ""
                lej8 = (f'Yıllık toplam (milyar $) ve önceki yıla göre değişim{ek8} &nbsp;·&nbsp; '
                        f'<span style="color:{EX_R}">■</span> İhracat &nbsp; <span style="color:{IM_R}">■</span> İthalat')
                st.markdown(f'<div class="sub" style="margin-top:.6rem">{lej8}</div>', unsafe_allow_html=True)
                st.plotly_chart(f8, width="stretch", config=CFG, key=f"sunum_s8_{sn_kod}{KS}")
                if PS is not None:
                    PS.satir([[("sub", lej8), ("fig", f8)]])
                dt8 = pd.DataFrame({"İhracat (bin $)": ex8, "İthalat (bin $)": im8})
                ham(f"{sn_ad}: ihracat ve ithalat, aylık (bin $)", dt8[dt8.index.year >= 2020],
                    "Son 12 ay: son 12 ayın toplamı; değişim: önceki 12 aylık toplama göre. Denge = ihracat − ithalat; "
                    "karşılama oranı = ihracat / ithalat × 100. Yıllık toplamlar ve son yılın Ocak–son ay dönemi sağdaki "
                    "yıllık tabloda hesaplanmıştır.",
                    [("İhracat, son 12 ay (bin $)", "toplam", "İhracat (bin $)", 12),
                     ("İthalat, son 12 ay (bin $)", "toplam", "İthalat (bin $)", 12),
                     ("İhracat, son 12 ay: önceki 12 aya göre (%)", "degisim", "İhracat, son 12 ay (bin $)", 12),
                     ("İthalat, son 12 ay: önceki 12 aya göre (%)", "degisim", "İthalat, son 12 ay (bin $)", 12),
                     ("Dış ticaret dengesi, son 12 ay (bin $)", "fark", "İhracat, son 12 ay (bin $)",
                      "İthalat, son 12 ay (bin $)"),
                     ("Karşılama oranı, son 12 ay (%)", "oran", "İhracat, son 12 ay (bin $)", "İthalat, son 12 ay (bin $)"),
                     ("İhracat: yıllık hesap", "yillik", "İhracat (bin $)", m8, "toplam"),
                     ("İthalat: yıllık hesap", "yillik", "İthalat (bin $)", m8, "toplam")],
                    "TÜİK, ISIC Rev.4'e göre dış ticaret (TCMB EVDS)")
                src(f"TÜİK, ISIC Rev.4'e göre dış ticaret istatistikleri (TCMB EVDS üzerinden) · en güncel veri {ay(p8)} "
                    "dönemine aittir")
            slayt_ayrac()

        # ---------------------------------------------------------- slayt 16: seçili sektörün kredileri
        kr9 = int(KR["yil"].max()) if not KR.empty else None
        if kr9 and pd.notna(kredi_deger(sn_kod, kr9)):
            with st.container(key="slayt_16" + KS):
                n9 = kredi_deger(sn_kod, kr9)
                b9 = kredi_buyume(sn_kod, kr9)
                tf9 = M["tufe"].dropna()
                tdec9 = (tf9[pd.Period(f"{kr9}-12", "M")] / tf9[pd.Period(f"{kr9 - 1}-12", "M")] - 1) * 100
                reel9 = ((1 + b9 / 100) / (1 + tdec9 / 100) - 1) * 100
                o9 = kredi_oran(sn_kod, kr9)

                # BDDK: son yılın yılbaşından bugüne değişimi, imalat içindeki pay ve sıra (aylık)
                BD = bddk_kredi(_SURUM)
                grp9, p9, ytd_b9, ytd_o9, pay9, sira9, tpay9, tsira9, n_grp = (None,) * 9
                if not BD.empty:
                    BD = BD.assign(kods=BD["nace"].str.split())
                    eslesen = BD[BD["kods"].apply(lambda k: sn_kod in k)]
                    if not eslesen.empty:
                        grp9 = eslesen["grup"].iloc[0]
                        p9 = pd.Period(BD["donem"].max(), "M")
                        g_ = BD[BD["grup"] == grp9].set_index("donem")
                        dec = f"{p9.year - 1}-12"
                        if dec in g_.index and p9.year - 1 == kr9 and p9.month < 12:
                            son_, ilk_ = g_.loc[str(p9)], g_.loc[dec]
                            ytd_b9 = (son_["nakdi"] / ilk_["nakdi"] - 1) * 100
                            r_son = son_["takipteki"] / (son_["nakdi"] + son_["takipteki"])
                            r_ilk = ilk_["takipteki"] / (ilk_["nakdi"] + ilk_["takipteki"])
                            ytd_o9 = o9 * r_son / r_ilk  # TCMB yıl sonu oranına BDDK'daki değişim zincirlenir
                        alt_ = BD[(BD["donem"] == str(p9)) & (BD["grup"] != "İmalat sanayii")].set_index("grup")
                        top_ = BD[(BD["donem"] == str(p9)) & (BD["grup"] == "İmalat sanayii")].iloc[0]
                        n_grp = len(alt_)
                        pay9 = alt_.loc[grp9, "nakdi"] / top_["nakdi"] * 100
                        sira9 = int(alt_["nakdi"].rank(ascending=False)[grp9])
                        tpay9 = alt_.loc[grp9, "takipteki"] / top_["takipteki"] * 100
                        tsira9 = int(alt_["takipteki"].rank(ascending=False)[grp9])

                slayt_baslik(16, f"Kredi · {sn_ad}")
                ac9 = (f"{sn_ad} sektörünün nakdi kredisi {kr9} yılında {deg_fiil(b9).replace('mıştır', 'mış')} ve "
                       f"{num(n9 / 1e6, 1)} milyar TL düzeyine ulaşmıştır. Aralık ayı TÜFE artışı {pct(tdec9)} olduğundan "
                       f"kredilerdeki reel değişim {pct(reel9, sign=True)} olarak gerçekleşmiştir. {kr9} yıl sonunda tahsili "
                       f"gecikmiş alacak oranı {pct(o9)} düzeyindedir.")
                if ytd_b9 is not None:
                    ac9 += (f" {p9.year} yılının Ocak–{AYLAR_[p9.month - 1]} döneminde "
                            f"{'sektör kredileri' if grp9 == sn_ad else grp9 + ' grubunun kredileri'} "
                            f"{deg_fiil(ytd_b9)}.")
                if pay9 is not None:
                    ozne9 = "sektör" if grp9 == sn_ad else f"sektörün yer aldığı {grp9} grubu (BDDK sınıflaması)"
                    ac9 += (f" {ay(p9)} itibarıyla {ozne9}, imalat sanayii kredilerinin %{num(pay9)} kadarını kullanmakta "
                            f"ve {n_grp} sektör grubu içinde {sira9}. sırada yer almaktadır. Takipteki krediler içindeki "
                            f"payı ise %{num(tpay9)} olup bu sıralamada {tsira9}. sıradadır.")
                secd_yaz(ac9)

                kart9 = [(f"Nakdi kredi, {kr9}", f'{num(n9 / 1e6, 1)}<span class="p" style="font-size:.5em"> mlr ₺</span>',
                          "yıl sonu"),
                         (f"Yıllık büyüme, {kr9}", f'<span class="{cls(b9)}">{pct(b9, sign=True)}</span>',
                          f"reel {pct(reel9, sign=True)} · Aralık TÜFE {pct(tdec9)}"),
                         (f"Tahsili gecikmiş alacak oranı, {kr9}", pct(o9), "sorunlu / toplam")]
                if pay9 is not None:
                    kapsam = "" if grp9 == sn_ad else f" · BDDK grubu: {grp9}"
                    kart9 += [("İmalat kredileri içindeki pay", f'{pct(pay9)} <span style="font-size:.55em;color:{MUTED}">'
                               f'{sira9}. sıra</span>', f"{ay(p9)} · {n_grp} grup içinde{kapsam}"),
                              ("Takipteki krediler içindeki pay", f'{pct(tpay9)} <span style="font-size:.55em;color:{MUTED}">'
                               f'{tsira9}. sıra</span>', f"{ay(p9)} · {n_grp} grup içinde{kapsam}")]
                stats(kart9)

                yil9 = [y for y in sorted(KR["yil"].unique()) if 2020 <= y <= kr9]
                yb9 = [y for y in yil9 if y != 2023 and pd.notna(kredi_buyume(sn_kod, y))]

                def kredi_bar9(yillar: list[int], vals: list[float], ytd_v: float | None) -> go.Figure:
                    x = [str(y) for y in yillar]
                    v = list(vals)
                    rk = [NAVY] * len(v)
                    if ytd_v is not None:
                        x.append(f"{p9.year}<br><span style='font-size:10px'>Oca–{AYLAR_KISA_[p9.month - 1]}</span>")
                        v.append(ytd_v)
                        rk.append("#8FA6CF")
                    fg = go.Figure(go.Bar(x=x, y=v, marker_color=rk, text=[pct(a) if pd.notna(a) else "" for a in v],
                                          textposition="outside", cliponaxis=False,
                                          textfont=dict(size=12, color=INK, family=FONT),
                                          hovertemplate="%{x}: %{y:.1f}%<extra></extra>"))
                    hi_ = np.nanmax(v)
                    fg.update_layout(height=330, bargap=.35, margin=dict(l=4, r=8, t=18, b=8), showlegend=False,
                                     paper_bgcolor="rgba(0,0,0,0)", plot_bgcolor="rgba(0,0,0,0)",
                                     font=dict(family=FONT, size=11, color=MUTED), hoverlabel=dict(bgcolor="#FFFFFF"))
                    fg.update_xaxes(type="category", showgrid=False, linecolor=LINE, ticks="",
                                    tickfont=dict(color=INK, size=11))
                    fg.update_yaxes(visible=False, range=[min(0, np.nanmin(v)) * 1.2, hi_ * 1.15])
                    return fg

                ytd_ad9 = f" · {p9.year}: Ocak–{AYLAR_[p9.month - 1]}" if ytd_b9 is not None else ""
                k9l, k9r = st.columns(2, gap="large")
                with k9l:
                    st.markdown(f'<p style="font-weight:600;margin:1.4rem 0 0 0">Kredi büyümesi, yıllık %</p>'
                                f'<div class="sub">yıl sonu, önceki yıl sonuna göre{ytd_ad9 + ", geçen yıl sonuna göre" if ytd_ad9 else ""}</div>',
                                unsafe_allow_html=True)
                    f9a = kredi_bar9(yb9, [kredi_buyume(sn_kod, y) for y in yb9], ytd_b9)
                    st.plotly_chart(f9a, width="stretch", config=CFG, key=f"sunum_s9_b_{sn_kod}{KS}")
                with k9r:
                    st.markdown(f'<p style="font-weight:600;margin:1.4rem 0 0 0">Tahsili gecikmiş alacak oranı, %</p>'
                                f'<div class="sub">yıl sonu{ytd_ad9 + " sonu" if ytd_ad9 else ""}</div>',
                                unsafe_allow_html=True)
                    f9b = kredi_bar9(yil9, [kredi_oran(sn_kod, y) for y in yil9], ytd_o9)
                    st.plotly_chart(f9b, width="stretch", config=CFG, key=f"sunum_s9_o_{sn_kod}{KS}")
                not9 = (f"<b>Not:</b> {kr9} ve önceki yıllar TCMB sektör bilançolarından (yıl sonu), "
                        f"{p9.year} verisi BDDK aylık sektörel kredi dağılımından alınmıştır; en güncel veri {ay(p9)} "
                        f"dönemine aittir. {p9.year} tahsili gecikmiş alacak oranı, {kr9} yıl sonu oranına BDDK takipteki "
                        f"kredi oranındaki değişim uygulanarak hesaplanmıştır."
                        + (f" BDDK sınıflamasında {sn_ad}, “{grp9}” grubu içinde yer almaktadır; {p9.year} değişimi ve pay "
                           f"kartları bu grubu kapsamaktadır." if grp9 and grp9 != sn_ad else "")
                        + " 2023 yılında TCMB serisi değiştiğinden 2023 büyümesi gösterilmemektedir.") if p9 is not None else \
                       "<b>Not:</b> 2023 yılında TCMB serisi değiştiğinden 2023 büyümesi gösterilmemektedir."
                st.markdown(f'<div class="sub" style="margin-top:.2rem">{not9}</div>', unsafe_allow_html=True)
                if PS is not None:
                    PS.satir([[("bosluk", .18), ("metin", "<b>Kredi büyümesi, yıllık %</b>", 11),
                               ("sub", "yıl sonu, önceki yıl sonuna göre" + (ytd_ad9 + ", geçen yıl sonuna göre" if ytd_ad9 else "")),
                               ("fig", f9a)],
                              [("bosluk", .18), ("metin", "<b>Tahsili gecikmiş alacak oranı, %</b>", 11),
                               ("sub", "yıl sonu" + (ytd_ad9 + " sonu" if ytd_ad9 else "")), ("fig", f9b)]])
                    PS.not_(not9)
                kr15 = KR[(KR["sektor"] == sn_kod) & (KR["yil"] >= 2019)]
                for seri_, ad_ in (("eski", "eski seri"), ("yeni", "yeni seri")):
                    k_ = kr15[kr15["seri"] == seri_].set_index("yil")[["nakdi", "sorunlu"]].sort_index()
                    if k_.empty:
                        continue
                    k_.columns = ["Nakdi kredi (bin ₺)", "Tahsili gecikmiş alacak (bin ₺)"]
                    k_.index = k_.index.astype(str)
                    k_.index.name = "Yıl (yıl sonu)"
                    ham(f"{sn_ad}: yıl sonu kredi ve tahsili gecikmiş alacaklar, TCMB sektör bilançoları ({ad_})", k_,
                        "Büyüme = yıl sonu nakdi kredinin önceki yıl sonuna oranı − 1 (aynı seri içinde; 2023 seri "
                        "değişikliği nedeniyle 2023 büyümesi hesaplanmaz). Tahsili gecikmiş alacak oranı = sorunlu / "
                        "(nakdi + sorunlu) × 100. Grafikte 2023 ve sonrası için yeni seri kullanılmıştır.",
                        [("Yıllık büyüme (%)", "degisim", "Nakdi kredi (bin ₺)", 1),
                         ("Tahsili gecikmiş alacak oranı (%)", "formul",
                          "={Tahsili gecikmiş alacak (bin ₺)}/({Nakdi kredi (bin ₺)}+{Tahsili gecikmiş alacak (bin ₺)})*100")],
                        "TCMB, sektör bilançoları")
                tf15 = tf9[(tf9.index.month == 12) & (tf9.index.year >= kr9 - 1) & (tf9.index.year <= kr9)]
                ham(f"Aralık ayı TÜFE ve {kr9} reel kredi büyümesi", tf15.rename("TÜFE (Aralık)").to_frame(),
                    f"Aralık TÜFE artışı = {kr9} Aralık / {kr9 - 1} Aralık − 1. Reel büyüme = (1 + nominal büyüme) / "
                    "(1 + TÜFE artışı) − 1.",
                    [("Aralık TÜFE, yıllık değişim (%)", "degisim", "TÜFE (Aralık)", 1),
                     ("Nominal kredi büyümesi (%, TCMB tablosundan)", "formul", f"={b9:.6f}"),
                     ("Reel kredi büyümesi (%)", "formul",
                      "=((1+{Nominal kredi büyümesi (%, TCMB tablosundan)}/100)/(1+{Aralık TÜFE, yıllık değişim (%)}/100)-1)*100")],
                    "TÜİK, TÜFE")
                if not BD.empty and grp9:
                    bd15 = BD[BD["donem"] >= f"{p9.year - 1}-12"]
                    gr15 = bd15[bd15["grup"] == grp9].set_index("donem")[["nakdi", "takipteki"]]
                    im15 = bd15[bd15["grup"] == "İmalat sanayii"].set_index("donem")[["nakdi", "takipteki"]]
                    b15 = pd.DataFrame({f"{grp9}: nakdi kredi": gr15["nakdi"], f"{grp9}: takipteki": gr15["takipteki"],
                                        "İmalat sanayii: nakdi kredi": im15["nakdi"],
                                        "İmalat sanayii: takipteki": im15["takipteki"]}).sort_index()
                    b15.index.name = "Dönem"
                    G1, G2 = f"{grp9}: nakdi kredi", f"{grp9}: takipteki"
                    ham(f"BDDK aylık sektörel kredi dağılımı: {grp9} ve imalat sanayii", b15,
                        f"Yılbaşından bu yana değişim = son ay nakdi kredi / önceki yıl Aralık − 1. Pay = grubun kredisi / "
                        f"imalat sanayii kredisi × 100. {p9.year} tahsili gecikmiş alacak oranı = {kr9} TCMB oranı × (son ay "
                        f"takipteki oranı / Aralık takipteki oranı). Sıra, son ayın tüm BDDK grupları içinde hesaplanmıştır.",
                        [("Takipteki oranı (%)", "formul", f"={{{G2}}}/({{{G1}}}+{{{G2}}})*100"),
                         ("Nakdi kredide imalat içindeki pay (%)", "oran", G1, "İmalat sanayii: nakdi kredi"),
                         ("Takipteki kredide imalat içindeki pay (%)", "oran", G2, "İmalat sanayii: takipteki")],
                        "BDDK, aylık bülten (sektörel kredi dağılımı)",
                        [("Yılbaşından bu yana nakdi kredi değişimi (%)",
                          f"=(INDEX({{{G1}}},ROWS({{{G1}}}))/INDEX({{{G1}}},1)-1)*100"),
                         ("Son ay takipteki oranı / Aralık takipteki oranı",
                          f"=(INDEX({{{G2}}},ROWS({{{G2}}}))/(INDEX({{{G1}}},ROWS({{{G1}}}))+INDEX({{{G2}}},ROWS({{{G2}}}))))"
                          f"/(INDEX({{{G2}}},1)/(INDEX({{{G1}}},1)+INDEX({{{G2}}},1)))")])
                src("TCMB, sektör bilançoları (yıl sonu nakdi kredi; tahsili gecikmiş: tasfiye olunacak krediler) · "
                    "BDDK, aylık bülten, sektörel kredi dağılımı (bankacılık sektörü, bddkdata kütüphanesi ile)")
            slayt_ayrac()

        # ---------------------------------------------------------- slayt 17: İSO 1000 firmaları (İSO 500 + İkinci 500)
        F11 = load_iso500(_SURUM)
        if not F11.empty:
            y11 = int(F11["yil"].max())
            Fs = F11[F11["nace"] == sn_kod].copy()
            Fs["sira1000"] = Fs["sira"] + np.where(Fs["liste"] == 2, 500, 0)
            cur11, prev11 = Fs[Fs["yil"] == y11], Fs[Fs["yil"] == y11 - 1]
            if not cur11.empty:
                with st.container(key="slayt_17" + KS):
                    top11 = cur11["uretimden_satislar"].sum()
                    ort11 = cur11.merge(prev11[["firma_id", "uretimden_satislar"]], on="firma_id", suffixes=("", "_once"))
                    buy11 = (ort11["uretimden_satislar"].sum() / ort11["uretimden_satislar_once"].sum() - 1) * 100 \
                        if len(ort11) else np.nan
                    uf11 = ufe_yillik(sn_kod)
                    fiy11 = (uf11.get(str(y11), np.nan) / uf11.get(str(y11 - 1), np.nan) - 1) * 100
                    reel11 = ((1 + buy11 / 100) / (1 + fiy11 / 100) - 1) * 100
                    pay11 = cur11.sort_values("uretimden_satislar", ascending=False)
                    p5_11 = pay11["uretimden_satislar"].head(5).sum() / top11 * 100
                    p10_11 = pay11["uretimden_satislar"].head(10).sum() / top11 * 100
                    hhi11 = ((pay11["uretimden_satislar"] / top11 * 100) ** 2).sum()
                    fv11 = cur11.dropna(subset=["favok", "net_satislar"])
                    fv11 = fv11[fv11["net_satislar"] > 0]
                    ih11 = cur11.dropna(subset=["ihracat_bin_usd", "net_satislar"])
                    usd11 = USD[str(y11)].mean()
                    iho11 = (ih11["ihracat_bin_usd"].sum() * 1000 * usd11) / ih11["net_satislar"].sum() * 100 if len(ih11) else np.nan
                    cal11 = cur11["calisan"].dropna()

                    slayt_baslik(17, f"{sn_ad} sektöründe İSO 1000 firmaları, {y11}")
                    l11, r11 = st.columns([1, 1.6], gap="large")
                    l11.markdown(f'<p style="margin:.2rem 0 .1rem 0;font-weight:600;font-size:.88rem">Üretimden satışlar, toplam (₺)</p>'
                                 f'<div class="big neu" style="font-size:2.3rem">{tl_buyuk(top11)}</div>',
                                 unsafe_allow_html=True)
                    c11 = (f"{y11} yılında İSO 1000 listesinde {sn_ad} sektöründen {len(cur11)} firma yer almaktadır. ")
                    if not np.isnan(buy11):
                        c11 += (f"Bir önceki yıl da listede bulunan {len(ort11)} firmanın üretimden satışları "
                                f"{deg_fiil(buy11)}. Sektörün Yİ-ÜFE yıllık ortalama artışı ({pct(fiy11)}) dikkate alındığında "
                                f"reel değişim {pct(reel11, sign=True)} olarak gerçekleşmiştir.")
                    r11.markdown(f'<div class="secd" style="margin-top:.6rem">{c11}</div>', unsafe_allow_html=True)
                    if PS is not None:
                        PS.satir([[("buyuk", "Üretimden satışlar, toplam (₺)", tl_buyuk(top11), "")],
                                  [("bosluk", .1), ("metin", c11, 11)]], [1, 1.6], h=1.0)
                    st.markdown('<div style="height:.4rem"></div>', unsafe_allow_html=True)
                    stats([("Firma sayısı", num(len(cur11), 0), f"İSO 1000 · {y11}"),
                           ("İlk 5 firmanın payı", pct(p5_11), f"HHI {num(hhi11, 0)}"),
                           ("FAVÖK marjı", pct(fv11["favok"].sum() / fv11["net_satislar"].sum() * 100) if len(fv11) else "—",
                            f"{len(fv11)} firmanın verisi"),
                           ("İhracat / net satış", pct(iho11) if len(ih11) else "—", f"{len(ih11)} firmanın verisi"),
                           ("Çalışan", num(cal11.sum(), 0), f"{len(cal11)} firmanın verisi")])

                    st.markdown(f'<div style="font-weight:700;font-size:1rem;color:{INK};margin:.9rem 0 .5rem 0;'
                                f'border-bottom:1.5px solid {LINE};padding-bottom:.3rem">Pazar yapısı</div>',
                                unsafe_allow_html=True)
                    ilk11 = pay11.iloc[0]
                    if PS is not None:
                        PS.altbaslik("Pazar yapısı")
                    secd_yaz(f'İSO 1000 içinde en büyük firma {ilk11["unvan"]} olup listedeki sektör firmalarının '
                             f'satışları içindeki payı {pct(ilk11["uretimden_satislar"] / top11 * 100)} düzeyindedir. İlk 10 '
                             f'firmanın toplam payı {pct(p10_11)} olarak gerçekleşmiştir.')
                    ml11, mr11 = st.columns([1.1, 1], gap="large")
                    with ml11:
                        st.markdown('<div class="sub" style="margin-bottom:.2rem">İlk 10 firma · satışlar içindeki pay</div>',
                                    unsafe_allow_html=True)
                        # sütunlar: No, İSO 1000 sırası, firma adı, il, pay
                        th11 = (f'<th style="text-align:{{a}};font-size:.7rem;color:{MUTED};font-weight:700;border:none;'
                                f'padding:.2rem .3rem;border-bottom:1.5px solid {LINE}">{{t}}</th>')
                        td11 = f'padding:.3rem .3rem;border:none;border-bottom:1px solid {LINE};font-size:.82rem'
                        tb11 = ("<table style='width:100%;border-collapse:collapse;border:none;margin:0'><tr>"
                                + th11.format(a="right", t="No") + th11.format(a="right", t="İSO 1000<br>sırası")
                                + th11.format(a="left", t="Firma adı") + th11.format(a="left", t="İl")
                                + th11.format(a="right", t="Pay") + "</tr>")
                        for i_, (_, r) in enumerate(pay11.head(10).iterrows(), start=1):
                            tb11 += (f"<tr><td style='{td11};text-align:right;color:{MUTED};font-weight:600'>{i_}</td>"
                                     f"<td style='{td11};text-align:right'>{int(r['sira1000'])}</td>"
                                     f"<td style='{td11}'>{r['unvan']}</td><td style='{td11}'>{r['il']}</td>"
                                     f"<td style='{td11};text-align:right;font-weight:700;color:{NAVY}'>"
                                     f"{pct(r['uretimden_satislar'] / top11 * 100)}</td></tr>")
                        st.markdown(tb11 + "</table>", unsafe_allow_html=True)
                    with mr11:
                        kum11 = pay11["uretimden_satislar"].cumsum().values / top11 * 100
                        fc11 = base_fig(400)
                        fc11.add_scatter(x=np.arange(1, len(kum11) + 1), y=kum11, mode="lines",
                                         line=dict(color=NAVY, width=2), fill="tozeroy", fillcolor="rgba(32,55,100,.08)",
                                         hovertemplate="İlk %{x} firma: %{y:.1f}%<extra></extra>")
                        for n_ in (5, 10, 50, 100):
                            if n_ <= len(kum11) and (n_ < len(kum11) or n_ == 10):
                                fc11.add_annotation(x=n_, y=kum11[n_ - 1], text=f"İlk {n_} · {pct(kum11[n_ - 1])}",
                                                    showarrow=True, arrowhead=0, ax=40, ay=20, font=dict(size=10, color=INK))
                        fc11.update_xaxes(dtick=None, tickformat=",d", title=dict(text="firma sayısı", font=dict(size=10)))
                        fc11.update_yaxes(tickprefix="%", range=[0, 102])
                        st.markdown('<div class="sub">İlk n firmanın satışlardaki toplam payı</div>', unsafe_allow_html=True)
                        st.plotly_chart(fc11, width="stretch", config=CFG, key=f"sunum_s11_{sn_kod}{KS}")
                    if PS is not None:
                        satir11 = [[f"<b>{i_}</b>", str(int(r['sira1000'])), r['unvan'], r['il'],
                                    f"<b>{pct(r['uretimden_satislar'] / top11 * 100)}</b>"]
                                   for i_, (_, r) in enumerate(pay11.head(10).iterrows(), start=1)]
                        PS.satir([[("sub", "İlk 10 firma · satışlar içindeki pay"),
                                   ("tablo", ["No", "İSO 1000 sırası", "Firma adı", "İl", "Pay"], satir11,
                                    ["r", "r", "l", "l", "r"], [.35, .8, 3.0, 1.1, .6])],
                                  [("sub", "İlk n firmanın satışlardaki toplam payı (x: firma sayısı)"), ("fig", fc11)]],
                                 [1.15, 1])
                    f16 = cur11.merge(prev11[["firma_id", "uretimden_satislar"]].rename(
                        columns={"uretimden_satislar": "once"}), on="firma_id", how="left")
                    f16 = f16.sort_values("uretimden_satislar", ascending=False)
                    S16, O16, N16, FV16, IH16 = (f"Üretimden satışlar {y11} (₺)", f"Üretimden satışlar {y11 - 1} (₺)",
                                                 f"Net satışlar {y11} (₺)", f"FAVÖK {y11} (₺)", f"İhracat {y11} (bin $)")
                    t16 = pd.DataFrame({"Firma": f16["unvan"].values, "İl": f16["il"].values,
                                        "İSO 1000 sırası": f16["sira1000"].values, S16: f16["uretimden_satislar"].values,
                                        O16: f16["once"].values, N16: f16["net_satislar"].values, FV16: f16["favok"].values,
                                        IH16: f16["ihracat_bin_usd"].values, "Çalışan": f16["calisan"].values},
                                       index=pd.RangeIndex(1, len(f16) + 1, name="No"))
                    ham(f"{sn_ad}: İSO 1000 listesindeki firmalar, {y11}", t16,
                        f"Büyüme: iki yılda da listede olan firmaların {y11} satış toplamı / {y11 - 1} satış toplamı − 1. "
                        f"Reel değişim = (1 + büyüme) / (1 + Yİ-ÜFE yıllık ortalama artışı, %{num(fiy11)}) − 1. HHI = "
                        f"payların karelerinin toplamı. FAVÖK marjı ve ihracat oranı yalnızca verisi olan firmalarla; "
                        f"ihracat {y11} ortalama dolar kuru ({num(usd11, 4)} ₺) ile ₺'ye çevrilmiştir.",
                        [("Satış payı (%)", "pay", S16),
                         ("Payın karesi", "formul", "={Satış payı (%)}^2")],
                        "İSO, İSO 500 ve İkinci 500",
                        [("Toplam üretimden satışlar (₺)", f"=SUM({{{S16}}})"),
                         ("Firma sayısı", f"=COUNTA({{Firma}})"),
                         ("Ortak firmaların satış büyümesi (%)",
                          f'=(SUMPRODUCT(({{{O16}}}<>"")*{{{S16}}})/SUM({{{O16}}})-1)*100'),
                         ("Reel değişim (%)", f'=((SUMPRODUCT(({{{O16}}}<>"")*{{{S16}}})/SUM({{{O16}}}))/(1+{fiy11:.6f}/100)-1)*100'),
                         ("İlk 5 firmanın payı (%)", f'=SUMIF({{{S16}}},">="&LARGE({{{S16}}},MIN(5,COUNT({{{S16}}}))))/SUM({{{S16}}})*100'),
                         ("İlk 10 firmanın payı (%)", f'=SUMIF({{{S16}}},">="&LARGE({{{S16}}},MIN(10,COUNT({{{S16}}}))))/SUM({{{S16}}})*100'),
                         ("HHI", "=SUM({Payın karesi})"),
                         ("FAVÖK marjı (%)", f'=SUMPRODUCT(({{{FV16}}}<>"")*({{{N16}}}>0),{{{FV16}}})/'
                                             f'SUMPRODUCT(({{{FV16}}}<>"")*({{{N16}}}>0),{{{N16}}})*100'),
                         ("İhracat / net satış (%)", f'=SUMPRODUCT(({{{IH16}}}<>"")*({{{N16}}}<>""),{{{IH16}}})*1000*{usd11:.6f}/'
                                                     f'SUMPRODUCT(({{{IH16}}}<>"")*({{{N16}}}<>""),{{{N16}}})*100'),
                         ("Çalışan toplamı", "=SUM({Çalışan})")])
                    src(f"İSO, Türkiye'nin 500 Büyük Sanayi Kuruluşu ve İkinci 500 Büyük Sanayi Kuruluşu {y11} (İSO 1000: iki "
                        f"listenin birleşimi; sıra: üretimden satışlara göre, İkinci 500 firmaları 501–1000) · TÜİK Yİ-ÜFE · "
                        f"TCMB kur")
                slayt_ayrac()

                # ------------------------------------------------------ slayt 18: İSO 1000 firmalarının illere göre dağılımı
                il12 = cur11.groupby("il").agg(satis=("uretimden_satislar", "sum"), firma=("unvan", "count"))
                fv_12 = cur11.dropna(subset=["favok", "net_satislar"])
                fv_12 = fv_12[fv_12["net_satislar"] > 0]
                il12["favok"] = fv_12.groupby("il")["favok"].sum() / fv_12.groupby("il")["net_satislar"].sum() * 100
                il12 = il12.drop(index="Belirtilmemiş", errors="ignore").sort_values("satis", ascending=False)
                if not il12.empty:
                    with st.container(key="slayt_18" + KS):
                        il12["fbu"] = il12["satis"] / il12["firma"]
                        ipay12 = il12["satis"] / top11 * 100
                        slayt_baslik(18, f"{sn_ad} sektöründe İSO 1000 firmalarının illere göre dağılımı, {y11}")
                        en_f = il12["firma"].idxmax()
                        fbu_ok = il12[il12["firma"] >= 2]
                        c12 = (f"Sektörün İSO 1000 listesindeki firmaları {len(il12)} ilde yer almaktadır. Üretimden satışlarda "
                               f"en büyük pay {pct(ipay12.iloc[0])} ile {il12.index[0]} ilindedir; ilk üç ilin toplam payı "
                               f"{pct(ipay12.head(3).sum())} düzeyindedir. Firma sayısı bakımından {en_f} "
                               f"{int(il12.loc[en_f, 'firma'])} firma ile ilk sırada yer almaktadır.")
                        if len(fbu_ok):
                            c12 += (f" En az iki firmanın bulunduğu iller arasında firma başına üretim en yüksek "
                                    f"{fbu_ok['fbu'].idxmax()} ilindedir ({tl_buyuk(fbu_ok['fbu'].max())}).")
                        en_fv12 = il12["favok"].dropna()
                        if len(en_fv12) > 1:
                            c12 += f" FAVÖK marjı en yüksek il {pct(en_fv12.max())} ile {en_fv12.idxmax()} olmuştur."
                        secd_yaz(c12)

                        h1, h2, h3 = st.columns([1, 1.25, 1], gap="small")
                        with h1:
                            st.markdown('<div class="eyebrow" lang="tr" style="margin:.2rem 0">Üretimden satışlar</div>',
                                        unsafe_allow_html=True)
                            st.markdown('<div style="height:2.2rem"></div>', unsafe_allow_html=True)
                            fm1 = il_haritasi(il12["satis"], tl_buyuk, h=250,
                                              hover_ek={k: f"{int(v)} firma" for k, v in il12["firma"].items()})
                            if fm1 is not None:
                                st.plotly_chart(fm1, width="stretch", config=CFG, key=f"sunum_s12_h1_{sn_kod}{KS}")
                        with h2:
                            st.markdown('<div class="eyebrow" lang="tr" style="margin:.2rem 0">İlk 10 il</div>', unsafe_allow_html=True)
                            th = (f'<th style="text-align:{{a}};font-size:.68rem;color:{MUTED};font-weight:700;border:none;'
                                  f'padding:.2rem .25rem;border-bottom:1.5px solid {LINE};line-height:1.2;vertical-align:bottom">{{t}}</th>')
                            tb = ("<table class='iltab' style='width:100%;border-collapse:collapse;border:none;margin:0'><tr>"
                                  + th.format(a="right", t="No") + th.format(a="left", t="İl")
                                  + th.format(a="right", t="Üretimden<br>satışlar") + th.format(a="right", t="Pay")
                                  + th.format(a="right", t="Firma<br>sayısı")
                                  + th.format(a="right", t="Firma başına<br>üretim") + "</tr>")
                            td = (f'padding:.28rem .25rem;border:none;border-bottom:1px solid {LINE};font-size:.78rem;'
                                  f'white-space:nowrap')
                            for i_, (k, r) in enumerate(il12.head(10).iterrows(), start=1):
                                tb += (f"<tr><td style='{td};text-align:right;color:{MUTED};font-weight:600'>{i_}</td>"
                                       f"<td style='{td}'>{k}</td>"
                                       f"<td style='{td};text-align:right;font-weight:600'>{tl_buyuk(r['satis'])}</td>"
                                       f"<td style='{td};text-align:right;color:{MUTED}'>{pct(ipay12[k])}</td>"
                                       f"<td style='{td};text-align:right'>{int(r['firma'])}</td>"
                                       f"<td style='{td};text-align:right;font-weight:600;color:{NAVY}'>{tl_buyuk(r['fbu'])}</td></tr>")
                            st.markdown(tb + "</table>", unsafe_allow_html=True)
                        with h3:
                            st.markdown('<div class="eyebrow" lang="tr" style="margin:.2rem 0">Firma sayısı</div>',
                                        unsafe_allow_html=True)
                            st.markdown('<div style="height:2.2rem"></div>', unsafe_allow_html=True)
                            fm2 = il_haritasi(il12["firma"].astype(float), lambda v: f"{int(v)} firma", h=250,
                                              hover_ek={k: tl_buyuk(v) for k, v in il12["satis"].items()})
                            if fm2 is not None:
                                st.plotly_chart(fm2, width="stretch", config=CFG, key=f"sunum_s12_h2_{sn_kod}{KS}")
                        if PS is not None:
                            satir12 = [[f"<b>{i_}</b>", k, f"<b>{tl_buyuk(r['satis'])}</b>", pct(ipay12[k]),
                                        str(int(r["firma"])), f'<b><span style="color:{NAVY}">{tl_buyuk(r["fbu"])}</span></b>']
                                       for i_, (k, r) in enumerate(il12.head(10).iterrows(), start=1)]
                            PS.satir([[("eyebrow", "Üretimden satışlar"),
                                       ("harita", "tr", il12["satis"].to_dict(), tl_buyuk, 8)],
                                      [("eyebrow", "İlk 10 il"),
                                       ("tablo", ["No", "İl", "Üretimden satışlar", "Pay", "Firma sayısı", "Firma başına üretim"],
                                        satir12, ["r", "l", "r", "r", "r", "r"], [.4, 1.5, 1.3, .8, .8, 1.3])],
                                      [("eyebrow", "Firma sayısı"),
                                       ("harita", "tr", il12["firma"].astype(float).to_dict(), lambda v: f"{int(v)} firma", 8)]],
                                     [1, 1.25, 1])
                        # tek firmanın bulunduğu illerde haritadaki değer o firmaya aittir: firma adı dipnotta
                        tek12 = il12[il12["firma"] == 1].index
                        if len(tek12):
                            ad12 = cur11[cur11["il"].isin(tek12)].set_index("il")["unvan"]
                            not12 = ("* İSO 1000 listesinde tek bir firma bulunan il ve firmalar şunlardır: "
                                     + "; ".join(f"{il_} – {ad12.get(il_, '')}" for il_ in sorted(tek12, key=trk)) + ".")
                            st.markdown(f'<div class="sub" style="margin-top:.2rem">{not12}</div>', unsafe_allow_html=True)
                            if PS is not None:
                                PS.not_(not12)
                        stats([("İlk 3 ilin payı", pct(ipay12.head(3).sum()), "üretimden satışlar"),
                               ("İlk 10 ilin payı", pct(ipay12.head(10).sum()), "üretimden satışlar"),
                               ("Firması olan il", num(len(il12), 0), "81 ilin içinde"),
                               ("Firma başına üretim", tl_buyuk(top11 / len(cur11)), f"sektör ortalaması · {len(cur11)} firma")])
                        fv17 = fv_12.groupby("il")[["favok", "net_satislar"]].sum()
                        t17 = pd.DataFrame({"Üretimden satışlar (₺)": il12["satis"], "Firma sayısı": il12["firma"],
                                            "FAVÖK, verisi olan firmalar (₺)": fv17["favok"].reindex(il12.index),
                                            "Net satışlar, FAVÖK verisi olan firmalar (₺)":
                                                fv17["net_satislar"].reindex(il12.index)})
                        t17.index.name = "İl"
                        ham(f"{sn_ad}: İSO 1000 firmalarının illere göre toplamları, {y11}", t17,
                            "İl toplamları, bir önceki slayttaki firma tablosunun il sütununa göre toplanmasıyla elde edilmiştir "
                            "(ili belirtilmemiş firmalar hariç). Pay = ilin satışları / sektörün tüm İSO 1000 satışları × 100; "
                            "firma başına üretim = satışlar / firma sayısı; FAVÖK marjı = FAVÖK / net satışlar × 100.",
                            [("Pay (%)", "formul", f"={{Üretimden satışlar (₺)}}/{top11:.0f}*100"),
                             ("Firma başına üretim (₺)", "formul", "={Üretimden satışlar (₺)}/{Firma sayısı}"),
                             ("FAVÖK marjı (%)", "formul", "={FAVÖK, verisi olan firmalar (₺)}/{Net satışlar, FAVÖK verisi "
                                                           "olan firmalar (₺)}*100")],
                            "İSO, İSO 500 ve İkinci 500",
                            [("İlk 3 ilin payı (%)", '=SUMIF({Pay (%)},">="&LARGE({Pay (%)},MIN(3,COUNT({Pay (%)}))))'),
                             ("İlk 10 ilin payı (%)", '=SUMIF({Pay (%)},">="&LARGE({Pay (%)},MIN(10,COUNT({Pay (%)}))))'),
                             ("Firması olan il sayısı", "=COUNTA({Firma sayısı})")])
                        src("İSO, İSO 500 ve İkinci 500 (İSO 1000) · il: firmanın bağlı olduğu sanayi/ticaret odasının ili "
                            "(genel merkez ili değil) · firma başına üretim: ildeki firmaların üretimden satışları / firma "
                            "sayısı · il sınırları: Turkey-Maps-GeoJSON (Apache-2.0) · gri: listede firma yok")
                    slayt_ayrac()

        # ---------------------------------------------------------- slayt 19: seçili kaynaklardan haberler ve raporlar
        from data import KAYNAK_EN, KAYNAK_TR, secili_kaynak_haberleri
        gun13 = 31   # son 31 gün (haberler ve kurumsal yayınlar)
        hb13 = secili_kaynak_haberleri(sn_kod, gun13, kurumsal_gun=gun13)

        def kaynak_karisik(liste: list[dict], n: int) -> list[dict]:
            """Kaynaklar arasında sırayla seçim (her kaynakta Google'ın ilgi sırası); sonra tarihe göre."""
            gruplar: dict[str, list[dict]] = {}
            for h in liste:
                gruplar.setdefault(h["kaynak"], []).append(h)
            sec, i = [], 0
            while len(sec) < n and any(i < len(g) for g in gruplar.values()):
                for g in gruplar.values():
                    if i < len(g) and len(sec) < n:
                        sec.append(g[i])
                i += 1
            return sorted(sec, key=lambda x: x["tarih"] or pd.Timestamp(0, tz="UTC"), reverse=True)

        with st.container(key="slayt_19" + KS):
            slayt_baslik(19, f"{sn_ad} · haberler ve raporlar")
            tr13 = [h for h in hb13 if h["dil"] == "tr"]
            en13 = [h for h in hb13 if h["dil"] == "en"]
            n_en = min(len(en13), 16)
            sec_en = kaynak_karisik(en13, n_en)
            sec_tr = kaynak_karisik(tr13, 40 - len(sec_en))
            if len(sec_tr) + len(sec_en) < 40:  # Türkçe az ise uluslararası tamamlar
                sec_en = kaynak_karisik(en13, 40 - len(sec_tr))
            tum13 = [("Türkiye kaynakları", h) for h in sec_tr] + [("Uluslararası kaynaklar", h) for h in sec_en]
            if not tum13:
                secd_yaz('Seçili kaynaklarda bu sektöre ilişkin haber bulunamadı ya da haber kaynağına şu an erişilemedi.')
            else:
                n_rap = sum(h["rapor"] for _, h in tum13)
                secd_yaz(f'Son {gun13} günde seçili ekonomi yayınlarında ve kurumların sayfalarında '
                         f'başlığında sektörün geçtiği {len(tum13)} haber ve rapor derlenmiştir; bunların {n_rap} tanesi '
                         f'rapor, araştırma ya da kurumsal yayın niteliğindedir. Başlıklar ilgili sayfaya bağlantı '
                         f'içermektedir.')
                import html as _h13

                def haber_satir(i: int, grup: str, h: dict, grup_bas: bool) -> str:
                    t = h["tarih"].tz_convert("Europe/Istanbul") if hasattr(h["tarih"], "tz_convert") else h["tarih"]
                    tstr = f"{t.day} {AYLAR_KISA_[t.month - 1]} {t.year}" if t else ""
                    etiket = (f'<span style="background:{PALE};color:{NAVY};font-weight:700;font-size:.6rem;'
                              f'padding:0 .3rem;border-radius:3px;margin-left:.3rem">RAPOR</span>' if h["rapor"] else "")
                    bas = (f'<div class="eyebrow" lang="tr" style="margin:.1rem 0 .1rem 0;font-size:.62rem">{grup}</div>'
                           if grup_bas else "")
                    return (bas + f'<div style="border-top:1px solid {LINE};padding:.3rem 0;display:flex;gap:.35rem">'
                            f'<span style="font-weight:700;color:{RED};font-size:.68rem;min-width:1.3rem">{i:02d}</span><div>'
                            f'<div class="sub" style="font-size:.62rem;line-height:1.2">{_h13.escape(h["kaynak"])} · {tstr}'
                            f'{etiket}</div>'
                            f'<a href="{_h13.escape(h["link"] or "#")}" target="_blank" style="font-weight:600;'
                            f'font-size:.74rem;line-height:1.25;color:{INK};text-decoration:none;display:-webkit-box;'
                            f'-webkit-line-clamp:2;-webkit-box-orient:vertical;overflow:hidden">'
                            f'{_h13.escape(h["baslik"])}</a></div></div>')

                kols = st.columns(4, gap="small")
                for c_i, kol in enumerate(kols):
                    parca = tum13[c_i * 10:(c_i + 1) * 10]
                    html_ = ""
                    for j, (grup, h) in enumerate(parca):
                        i_ = c_i * 10 + j
                        grup_bas = i_ == 0 or tum13[i_ - 1][0] != grup or j == 0
                        html_ += haber_satir(i_ + 1, grup, h, grup_bas)
                    kol.markdown(html_, unsafe_allow_html=True)
                if PS is not None:
                    kol13 = []
                    for c_i in range(4):
                        lst = []
                        for j, (grup, h) in enumerate(tum13[c_i * 10:(c_i + 1) * 10]):
                            i_ = c_i * 10 + j
                            grup_bas = i_ == 0 or tum13[i_ - 1][0] != grup or j == 0
                            t = h["tarih"].tz_convert("Europe/Istanbul") if hasattr(h["tarih"], "tz_convert") else h["tarih"]
                            tstr = f"{t.day} {AYLAR_KISA_[t.month - 1]} {t.year}" if t else ""
                            lst.append((i_ + 1, grup if grup_bas else None, f"{h['kaynak']} · {tstr}", h["rapor"],
                                        h["baslik"], h["link"]))
                        kol13.append(lst)
                    PS.satir([[("haber_tablosu", kol13)]])
            src("Google Haberler RSS, yalnızca şu kaynaklar: " + ", ".join(list(KAYNAK_TR.values()) + list(KAYNAK_EN.values()))
                + f" · başlıkta sektör terimi geçenler · haberler ve kurumsal yayınlar (TCMB, OECD, IMF, BM) son {gun13} gün · "
                  "kaynak başına dengeli seçim, en yeni üstte")
        slayt_ayrac()

        # ---------------------------------------------------------- slayt 20 ve 21: içi boş 16 kutu
        def bos_kutu_slayti(no: int) -> None:
            with st.container(key=f"slayt_{no}{KS}"):
                slayt_baslik(no, f"Sektöre ilişkin riskler · {sn_ad}")
                if PS is not None:
                    PS.bos_kutular(16, 4)
                st.markdown('<div style="display:grid;grid-template-columns:repeat(4,1fr);gap:.5rem">'
                            + "".join(f'<div style="background:{CARD};border-radius:8px;height:120px"></div>'
                                      for _ in range(16)) + '</div>', unsafe_allow_html=True)
            slayt_ayrac()

        bos_kutu_slayti(20)
        if not kisa:   # kısa sunumda tek risk slaytı
            bos_kutu_slayti(21)

    if not toplu:
        sektor_bolumu(sn_kod, sn_ad)
    else:
        # tüm sektörler sırayla; her sektörün slaytları 12–21. slaytların aynısıdır, numaralar sıradan devam eder
        SIRA = 11
        for k_ in sek_ops:
            KS = f"{KS0}_{k_}"
            st.markdown(f'<div class="ek-baslik">{ADLAR[k_][1]}</div>', unsafe_allow_html=True)
            sektor_bolumu(k_, ADLAR[k_][1])
        KS = KS0

    if not kisa:   # kısa sunumda ek slaytlar yok
        # ---------------------------------------------------------- ek slaytlar
        st.markdown('<div class="ek-baslik">Ek slaytlar</div>', unsafe_allow_html=True)
        if PS is not None:
            PS.ara_baslik("Ek slaytlar")
        slayt_ayrac()

        # ---------------------------------------------------------- slayt 22: sektör haritası, yılbaşından bugüne
        with st.container(key="slayt_22" + KS):
            ytd_yil, ytd_ay = int(sue.dropna().index[-1].year), int(sue.dropna().index[-1].month)
            ytd_ad = f"Ocak–{AYLAR_[ytd_ay - 1]} {ytd_yil}" if ytd_ay > 1 else f"Ocak {ytd_yil}"

            def ytd_degisim(seviye: pd.Series) -> float:
                """Yılbaşından imalatın son ayına kadar ortalama, geçen yılın aynı aylarına göre (%)."""
                s_ = seviye.dropna()
                cur = s_[(s_.index.year == ytd_yil) & (s_.index.month <= ytd_ay)]
                prev = s_[(s_.index.year == ytd_yil - 1) & (s_.index.month <= ytd_ay)]
                if len(cur) < ytd_ay or len(prev) < ytd_ay:
                    return np.nan
                return (cur.mean() / prev.mean() - 1) * 100

            pz_yil = PAZAR_YILI
            slayt_baslik(22, "Sektör haritası")
            aa, bb = st.columns([3, 1])
            sek_kodlar = sorted([k for k in S.columns if k in ADLAR], key=lambda k: int(k[1:]))
            karolar2 = [("C", "C · toplam", "İmalat sanayii", ytd_degisim(sue))] + [
                (k, k, ADLAR[k][1], ytd_degisim(S[k])) for k in sek_kodlar]
            karolar2 = [x for x in karolar2 if not np.isnan(x[3])]
            _sk = [x for x in karolar2 if x[0] != "C"]
            _art = sum(1 for x in _sk if x[3] > 0)
            _en = max(_sk, key=lambda x: x[3]); _dz = min(_sk, key=lambda x: x[3])
            secd_yaz(f'{ytd_ad} döneminde imalat sanayii üretimi geçen yılın aynı dönemine göre '
                     f'{deg_fiil(karolar2[0][3])}. {len(_sk)} sektörün {_art} tanesinde üretim artış göstermiştir. '
                     f'En yüksek artış {pct(_en[3])} ile {_en[2]}, en sert düşüş {pct(abs(_dz[3]))} ile {_dz[2]} '
                     f'sektöründe gerçekleşmiştir. Kartların sağında {pz_yil} yılı yurt içi pazar büyüklüğü yer '
                     f'almaktadır.', aa)
            karo_ps = []
            bb.markdown('<div class="legend">düşüş <div class="bar"></div> artış</div>', unsafe_allow_html=True)
            for i_ in range(0, len(karolar2), 4):
                satir = st.columns(4, gap="small")
                for c, (code, etiket, ad_, val) in zip(satir, karolar2[i_:i_ + 4]):
                    pz = yurtici_pazar(code, pz_yil)
                    pz_txt = (mlr_usd_kisa(pz) if not np.isnan(pz) else
                              '<span style="font-size:.78rem;font-weight:400">veri gizliliği nedeniyle yok</span>')
                    karo_ps.append(dict(ust=f"Yurt içi pazar {pz_yil}", ad=ad_, deger=pct(val, sign=True),
                                        sag=duz_metin(pz_txt), dolgu=div_color(val, 15),
                                        cerceve=NAVY if code == "C" else None))
                    c.markdown(f'<div class="tile{" tot" if code == "C" else ""}" style="background:{div_color(val, 15)}">'
                               f'<div style="text-align:right"><span class="c">Yurt içi pazar {pz_yil}</span></div>'
                               f'<div class="t" style="white-space:nowrap;overflow:hidden;text-overflow:ellipsis">{ad_}</div>'
                               f'<div style="display:flex;justify-content:space-between;align-items:baseline">'
                               f'<span class="v">{pct(val, sign=True)}</span>'
                               f'<span style="font-size:1.1rem;font-weight:700">{pz_txt}</span></div></div>',
                               unsafe_allow_html=True)
            if PS is not None:
                PS.karolar(karo_ps)
            k21 = [x[0] for x in karolar2]
            s21 = pd.DataFrame({("C İmalat sanayii" if k == "C" else f"{k} {ADLAR[k][1]}"): (sue if k == "C" else S[k])
                                for k in k21})
            s21 = s21[s21.index.year >= ytd_yil - 1]
            ham("Sanayi üretim endeksi, sektörler, aylık (2021=100)", s21,
                f"Kartlardaki değişim: {ytd_ad} ortalamasının geçen yılın aynı aylarının ortalamasına oranı − 1 (sağdaki yıllık "
                "tablolarda 'Ocak–son ay ortalaması değişimi').",
                ham_sutunlar(list(s21.columns), ("yillik", ytd_ay)), "TÜİK, sanayi üretim endeksi (TCMB EVDS)")
            if "ihracat" in TS and "ithalat" in TS and pz_yil:
                sat21 = pd.Series({k: sbs_uretim(k).get(pz_yil, np.nan) for k in k21})

                def _yt21(k_, akis):
                    if k_ not in TS[akis]:
                        return 0.0 if k_ == "C33" else np.nan
                    s_ = TS[akis][k_].dropna()
                    s_ = s_[s_.index.year == int(pz_yil)]
                    return s_.sum() if len(s_) == 12 else np.nan
                p21 = pd.DataFrame({"Üretim değeri (₺)": [sat21.get(k, np.nan) for k in k21],
                                    "İhracat (bin $)": [_yt21(k, "ihracat") for k in k21],
                                    "İthalat (bin $)": [_yt21(k, "ithalat") for k in k21]},
                                   index=pd.Index(list(s21.columns), name="Sektör"))
                p21["Ortalama dolar kuru (₺/$)"] = USD_YIL.get(pz_yil, np.nan)
                ham(f"Yurt içi pazar büyüklüğü, sektörler, {pz_yil}", p21,
                    "Pazar ($) = en az 0 olmak üzere (üretim değeri / ortalama kur − ihracat) + ithalat. Üretim değeri TÜİK "
                    "Yıllık Sanayi ve Hizmet İstatistikleri'nden; TÜİK'in gizli tuttuğu ya da henüz yayımlamadığı sektörlerde "
                    "boştur. Kurulum ve onarımda dış ticaret yoktur.",
                    [("Üretim (milyar $)", "formul",
                      '=IF({Üretim değeri (₺)}="","",{Üretim değeri (₺)}/{Ortalama dolar kuru (₺/$)}/1E9)'),
                     ("Yurt içi pazar (milyar $)", "formul",
                      '=IF({Üretim (milyar $)}="","veri gizliliği nedeniyle yok",'
                      'MAX({Üretim (milyar $)}-{İhracat (bin $)}/1E6,0)+{İthalat (bin $)}/1E6)')],
                    "TÜİK Yıllık Sanayi ve Hizmet İstatistikleri; TÜİK dış ticaret (TCMB EVDS); TCMB dolar kuru")
            src(f"TÜİK, sanayi üretim endeksi (takvim etkisinden arındırılmış, 2021=100) · TCMB EVDS üzerinden · "
                f"yurt içi pazar = üretim değeri (TÜİK Yıllık Sanayi ve Hizmet İstatistikleri, {pz_yil} ortalama kurla $) − "
                f"ihracat + ithalat (TÜİK, ISIC Rev.4 dış ticaret) · kurulum ve onarımda dış ticaret olmadığından pazar = üretim")
        slayt_ayrac()

        # ---------------------------------------------------------- slayt 23: ücretli çalışan, ciro ve KKO, sektörlere göre
        if "ucretli_calisan" in TS and "ciro" in TS:
            with st.container(key="slayt_23" + KS):
                def sek_son(df: pd.DataFrame) -> pd.DataFrame:
                    d = df.drop(columns="C", errors="ignore")
                    return d[[c for c in d.columns if c in ADLAR]]

                # ücretli çalışan: son ay düzeyi ve geçen yılın aynı ayına göre değişim
                uc = sek_son(TS["ucretli_calisan"]).dropna(how="all")
                p_uc = uc.index[-1]
                uc_v, uc_g = uc.loc[p_uc], (uc.loc[p_uc] / uc.loc[p_uc - 12] - 1) * 100
                uc_c = TS["ucretli_calisan"]["C"].dropna()
                # ciro: son 12 ay toplamı, önceki 12 aya göre
                ci = sek_son(TS["ciro"]).dropna(how="all")
                p_ci = ci.index[-1]
                ci12 = ci.rolling(12).sum()
                ci_g = (ci12.loc[p_ci] / ci12.loc[p_ci - 12] - 1) * 100
                ci_c12 = TS["ciro"]["C"].dropna().rolling(12).sum()
                # KKO: son ay ve son 12 ay ortalaması
                kk = sek_son(TS["kko"]).dropna(how="all") if "kko" in TS else pd.DataFrame()

                def sunum_hbar(v: pd.Series, metin: dict, renk_pos: str, renk_neg: str,
                               eksen0: float | None = 0.0) -> go.Figure:
                    v = v.dropna().sort_values()
                    fb = go.Figure(go.Bar(
                        x=v.values, y=[ADLAR.get(k, (k, k))[1].replace("Metalik olmayan mineral", "Mineral ürünler")
                                       for k in v.index],
                        orientation="h", marker_color=[renk_pos if x >= (eksen0 or 0) else renk_neg for x in v.values],
                        text=[metin[k] for k in v.index], textposition="outside", cliponaxis=False,
                        textfont=dict(size=10, color=INK), hovertemplate="%{y}: %{text}<extra></extra>"))
                    lo, hi = (min(v.min(), 0), max(v.max(), 0)) if eksen0 is not None else (v.min() - 5, v.max())
                    pad = (hi - lo) * (.8 if lo < 0 else .6)
                    fb.update_layout(height=22 * len(v) + 16, margin=dict(l=2, r=4, t=4, b=4), bargap=.3,
                                     paper_bgcolor="rgba(0,0,0,0)", plot_bgcolor="rgba(0,0,0,0)",
                                     font=dict(family=FONT, size=10.5, color=INK), hoverlabel=dict(bgcolor="#FFFFFF"))
                    fb.update_xaxes(visible=False, range=[lo - ((hi - lo) * 1.1 if lo < 0 and eksen0 is not None else 0),
                                                          hi + pad])
                    fb.update_yaxes(showgrid=False, ticks="", automargin=True)
                    return fb

                ust_ = (f'İmalat sanayiinde {ay(p_uc)} itibarıyla <b>{num(uc_c.iloc[-1] / 1e6, 2)} milyon</b> ücretli '
                        f'çalışan bulunmaktadır; çalışan sayısı geçen yılın aynı ayına göre '
                        f'{deg_fiil((uc_c.iloc[-1] / uc_c.get(p_uc - 12, np.nan) - 1) * 100)}. Nominal ciro son 12 ayda '
                        f'önceki 12 aya göre '
                        f'{deg_fiil((ci_c12.iloc[-1] / ci_c12.get(ci_c12.index[-1] - 12, np.nan) - 1) * 100)}.')
                if not kk.empty:
                    ust_ += (f' Kapasite kullanım oranı {ay(kko.dropna().index[-1])} itibarıyla '
                             f'%{num(kko.dropna().iloc[-1])} olarak gerçekleşmiştir.')
                slayt_baslik(23, "İstihdam, ciro ve kapasite kullanımı")
                secd_yaz(ust_)
                kol5 = []
                g1, g2, g3 = st.columns(3, gap="medium")
                with g1:
                    st.markdown(f'<div class="eyebrow" lang="tr" style="margin:.2rem 0">Ücretli çalışan (bin kişi) · {ay(p_uc)}</div>'
                                f'<div class="sub" style="font-size:.72rem">kişi sayısı · geçen yılın aynı ayına göre</div>',
                                unsafe_allow_html=True)
                    f5a = sunum_hbar(uc_g, {k: f"{num(uc_v[k] / 1e3, 0)} · {pct(uc_g[k], sign=True)}"
                                            for k in uc_g.index}, BLUE, RED)
                    st.plotly_chart(f5a, width="stretch", config=CFG, key="sunum_s5_uc" + KS)
                    kol5.append([("eyebrow", f"Ücretli çalışan (bin kişi) · {ay(p_uc)}"),
                                 ("sub", "kişi sayısı · geçen yılın aynı ayına göre"), ("fig", f5a)])
                with g2:
                    st.markdown(f'<div class="eyebrow" lang="tr" style="margin:.2rem 0">Ciro (nominal) · {ay(p_ci)}</div>'
                                f'<div class="sub" style="font-size:.72rem">son 12 ay, önceki 12 aya göre</div>',
                                unsafe_allow_html=True)
                    f5b = sunum_hbar(ci_g, {k: pct(ci_g[k], sign=True) for k in ci_g.index}, NAVY, RED)
                    st.plotly_chart(f5b, width="stretch", config=CFG, key="sunum_s5_ciro" + KS)
                    kol5.append([("eyebrow", f"Ciro (nominal) · {ay(p_ci)}"),
                                 ("sub", "son 12 ay, önceki 12 aya göre"), ("fig", f5b)])
                with g3:
                    if not kk.empty:
                        p_kk = kk.index[-1]
                        kk_son, kk_ort = kk.loc[p_kk], kk.iloc[-12:].mean()
                        st.markdown(f'<div class="eyebrow" lang="tr" style="margin:.2rem 0">Kapasite kullanım oranı · {ay(p_kk)}</div>'
                                    f'<div class="sub" style="font-size:.72rem">son ay · son 12 ay ortalaması</div>',
                                    unsafe_allow_html=True)
                        f5c = sunum_hbar(kk_son, {k: f"%{num(kk_son[k])} · %{num(kk_ort[k])}"
                                                  for k in kk_son.index}, TEAL, TEAL, eksen0=None)
                        st.plotly_chart(f5c, width="stretch", config=CFG, key="sunum_s5_kko" + KS)
                        kol5.append([("eyebrow", f"Kapasite kullanım oranı · {ay(p_kk)}"),
                                     ("sub", "son ay · son 12 ay ortalaması"), ("fig", f5c)])
                if PS is not None:   # ücretli çalışan grafiğinde iki yanda da etiket var: biraz daha geniş
                    PS.satir(kol5, [1.35, 1, 1][:len(kol5)])
                def _adla(df_):
                    return df_.rename(columns={c: f"{c} {ADLAR[c][1]}" for c in df_.columns if c in ADLAR})
                uc22 = _adla(uc[uc.index >= p_uc - 24])
                ham("Ücretli çalışan sayısı, sektörler, aylık (kişi)", uc22,
                    "Değişim: son ayın geçen yılın aynı ayına oranı − 1.",
                    ham_sutunlar(list(uc22.columns), ("degisim", 12)), "TÜİK, ücretli çalışan (takvim etkisinden arındırılmış)")
                ci22 = _adla(ci[ci.index >= p_ci - 35])
                tur22 = []
                for c in ci22.columns:
                    tur22 += [(f"{c}: son 12 ay toplamı", "toplam", c, 12),
                              (f"{c}: son 12 ay, önceki 12 aya göre (%)", "degisim", f"{c}: son 12 ay toplamı", 12)]
                ham("Ciro endeksi, sektörler, aylık (2021=100)", ci22,
                    "Son 12 ay: endeksin son 12 aylık toplamı; değişim: önceki 12 aylık toplama oranı − 1.", tur22,
                    "TÜİK, ciro endeksi")
                if not kk.empty:
                    kk22 = _adla(kk[kk.index >= kk.index[-1] - 23])
                    ham("Kapasite kullanım oranı, sektörler, aylık (%)", kk22,
                        "Son 12 ay ortalaması: son 12 aylık değerin aritmetik ortalaması.",
                        [(f"{c}: son 12 ay ortalaması", "son_ort", c, 12) for c in kk22.columns],
                        "TCMB EVDS, kapasite kullanım oranı")
                src("TÜİK SDMX, ücretli çalışan (takvim etkisinden arındırılmış) ve ciro endeksi (2021=100) · "
                    "TCMB EVDS, sektörlere göre kapasite kullanım oranı")
            slayt_ayrac()

        # ---------------------------------------------------------- slayt 24: kilit sektörler (girdi-çıktı bağlantıları)
        with st.container(key="slayt_24" + KS):
            from pathlib import Path as _P23
            io23 = pd.read_csv(_P23(__file__).parent / "data" / "girdi_cikti_2023_baglanti.csv")
            io23 = io23[io23["no"].between(5, 23)].copy()          # imalat sanayii (C10–C33), 19 sektör
            io23["g"] = io23["geri"] / io23["geri"].mean()      # normalize geri bağlantı endeksi (ortalama = 1)
            io23["i"] = io23["ileri"] / io23["ileri"].mean()    # normalize ileri bağlantı endeksi
            GRUP23 = [("Kilit sektörler", RED, lambda r: r.g > 1 and r.i > 1),
                      ("Geri bağlantısı güçlü", NAVY, lambda r: r.g > 1 >= r.i),
                      ("İleri bağlantısı güçlü", OCHRE, lambda r: r.i > 1 >= r.g),
                      ("Bağlantısı zayıf", "#A6A6A6", lambda r: r.g <= 1 and r.i <= 1)]
            io23["grup"] = [next(ad for ad, _, f in GRUP23 if f(r)) for r in io23.itertuples()]
            kilit23 = io23[io23["grup"] == "Kilit sektörler"].sort_values("g", ascending=False)
            slayt_baslik(24, "Kilit sektörler: imalat sanayiinde ileri ve geri bağlantılar, 2023")
            adlar23 = kilit23["kisa"].tolist()
            geri23 = io23[io23["grup"] == "Geri bağlantısı güçlü"].sort_values("g", ascending=False)["kisa"].str.lower().tolist()
            ileri23 = io23[io23["grup"] == "İleri bağlantısı güçlü"].sort_values("i", ascending=False)["kisa"].str.lower().tolist()
            ve_ = lambda l: (", ".join(l[:-1]) + " ve " + l[-1]) if len(l) > 1 else "".join(l)
            secd_yaz(f'2023 yurtiçi üretim girdi-çıktı tablosundan hesaplanan bağlantı katsayılarına göre imalat sanayiinde '
                     f'hem geri hem ileri bağlantı endeksi sektör ortalamasının üzerinde olan {len(kilit23)} kilit sektör '
                     f'bulunmaktadır: {ve_([f"<b>{a.lower()}</b>" for a in adlar23])}. Bu sektörlerdeki talep artışı hem girdi '
                     f'aldığı hem de girdi sağladığı sektörlerde üretimi ortalamadan daha güçlü biçimde uyarmaktadır. '
                     + (f'{({"i": "İ", "ı": "I"}.get(ve_(geri23)[:1], ve_(geri23)[:1].upper()) + ve_(geri23)[1:])} geri bağlantısı güçlü sektörler arasında yer alırken ' if geri23 else '')
                     + (f'{ve_(ileri23)} ileri bağlantısı güçlü sektörlerdir.' if ileri23 else ''))
            f23 = go.Figure()
            # aynı noktaya düşen sektörler tek etikette; sıkışık noktaların etiketi sola / alta
            KONUM23 = {"Gıda": "middle right", "Tekstil": "bottom right", "Metal dışı mineral": "middle left",
                       "Elektrikli teçhizat": "bottom center", "Makine": "middle left", "Kauçuk ve plastik": "middle left",
                       "Fabrikasyon metal": "middle left", "Basım": "middle left", "Mobilya": "middle left",
                       "Kimya": "middle left", "Kağıt": "bottom right"}
            for ad, renk, _ in GRUP23:
                d_ = io23[io23["grup"] == ad].copy()
                d_["k"] = d_[["g", "i"]].round(3).astype(str).agg("|".join, axis=1)
                d_ = d_.groupby("k", sort=False).agg(g=("g", "first"), i=("i", "first"), geri=("geri", "first"),
                                                      ileri=("ileri", "first"), ilk=("kisa", "first"),
                                                      kisa=("kisa", lambda v: ", ".join(
                                                          [v.iloc[0]] + [e[0].lower() + e[1:] for e in v.iloc[1:]])))
                f23.add_trace(go.Scatter(x=d_["g"], y=d_["i"], mode="markers+text", name=ad, text=d_["kisa"],
                                         textposition=[KONUM23.get(k, "middle right") for k in d_["ilk"]],
                                         textfont=dict(size=9.5, color=INK),
                                         marker=dict(size=10, color=renk, line=dict(color="#FFFFFF", width=1)),
                                         customdata=d_[["geri", "ileri"]],
                                         hovertemplate="%{text}<br>geri: %{x:.2f} (katsayı %{customdata[0]})<br>"
                                                       "ileri: %{y:.2f} (katsayı %{customdata[1]})<extra></extra>"))
            xr23 = [min(.6, io23["g"].min() - .05), max(1.2, io23["g"].max() + .08)]
            yr23 = [min(.6, io23["i"].min() - .05), max(1.6, io23["i"].max() + .08)]
            for x0, y0, x1, y1 in ((1, yr23[0], 1, yr23[1]), (xr23[0], 1, xr23[1], 1)):
                f23.add_shape(type="line", x0=x0, y0=y0, x1=x1, y1=y1,
                              line=dict(color=MUTED, width=1, dash="dash"))
            f23.update_layout(height=430, margin=dict(l=4, r=4, t=4, b=4), font=dict(family=FONT, size=10.5, color=INK),
                              legend=dict(orientation="h", y=-.14, x=0), plot_bgcolor="#FFFFFF",
                              meta=dict(xy=True, x_ad="Geri bağlantı endeksi (ortalama = 1)",
                                        y_ad="İleri bağlantı endeksi (ortalama = 1)",
                                        cizgiler=[(1, yr23[0], 1, yr23[1]), (xr23[0], 1, xr23[1], 1)]),
                              hoverlabel=dict(bgcolor="#FFFFFF"))
            f23.update_xaxes(range=xr23, title="Geri bağlantı endeksi (ortalama = 1)", showgrid=False, zeroline=False,
                             tickformat=".1f", linecolor="#BFBFBF")
            f23.update_yaxes(range=yr23, title="İleri bağlantı endeksi (ortalama = 1)", showgrid=False, zeroline=False,
                             tickformat=".1f", linecolor="#BFBFBF")
            tb23 = io23.sort_values(["grup", "g"], key=lambda c: c.map({a: i for i, (a, _, _) in enumerate(GRUP23)})
                                    if c.name == "grup" else -c)
            satir23 = [[f'<b><span style="color:{dict((a, r_) for a, r_, _ in GRUP23)[r.grup]}">●</span></b> {r.kisa}',
                        num(r.geri, 2), num(r.g, 2), num(r.ileri, 2), num(r.i, 2)] for r in tb23.itertuples()]
            a23, b23 = st.columns([1.55, 1], gap="medium")
            with a23:
                st.plotly_chart(f23, width="stretch", config=CFG, key="sunum_s23_io" + KS)
            with b23:
                st.markdown('<div class="eyebrow" lang="tr" style="margin:.2rem 0">Bağlantı katsayıları ve endeksler</div>',
                            unsafe_allow_html=True)
                st.markdown(
                    '<table style="width:100%;border-collapse:collapse;font-size:.68rem;border:none">'
                    + '<tr>' + "".join(f'<th style="text-align:{"left" if j == 0 else "right"};border:none;border-bottom:'
                                       f'1px solid {LINE};color:{MUTED};padding:.1rem .2rem">{h}</th>'
                                       for j, h in enumerate(["Sektör", "Geri", "Endeks", "İleri", "Endeks"])) + '</tr>'
                    + "".join('<tr>' + "".join(
                        f'<td style="text-align:{"left" if j == 0 else "right"};padding:.05rem .2rem;border:none;'
                        f'border-bottom:1px solid #EFEFEF">{c}</td>'
                        for j, c in enumerate(rw)) + '</tr>' for rw in satir23) + '</table>', unsafe_allow_html=True)
            if PS is not None:
                PS.satir([[("fig", f23)],
                          [("eyebrow", "Bağlantı katsayıları ve endeksler"),
                           ("tablo", ["Sektör", "Geri", "Endeks", "İleri", "Endeks"], satir23,
                            ["l", "r", "r", "r", "r"], [2.2, .7, .8, .7, .8], 7, True)]],
                         [1.55, 1])
            h23 = io23.set_index("kod")[["sektor", "geri", "ileri"]].rename(
                columns={"sektor": "Sektör", "geri": "Geri bağlantı katsayısı", "ileri": "İleri bağlantı katsayısı"})
            h23.index.name = "Ürün kodu (CPA)"
            ham("Girdi-çıktı bağlantı katsayıları, imalat sanayii, 2023", h23,
                "Katsayılar: A = Z / x (ara kullanım / toplam üretim), L = (I − A)⁻¹; geri bağlantı = L'nin sütun toplamı, ileri "
                "bağlantı = L'nin satır toplamı (64 ürünlük yurtiçi üretim tablosundan; hesap: scripts/girdi_cikti.py).\n"
                "Endeks = katsayı / 19 imalat sektörünün ortalaması. Kilit sektör: her iki endeks de 1'in üzerinde.",
                [("Geri bağlantı endeksi", "ort_bol", "Geri bağlantı katsayısı"),
                 ("İleri bağlantı endeksi", "ort_bol", "İleri bağlantı katsayısı"),
                 ("Grup", "formul", '=IF(AND({Geri bağlantı endeksi}>1,{İleri bağlantı endeksi}>1),"Kilit sektör",'
                                    'IF({Geri bağlantı endeksi}>1,"Geri bağlantısı güçlü",IF({İleri bağlantı endeksi}>1,'
                                    '"İleri bağlantısı güçlü","Bağlantısı zayıf")))')],
                "TÜİK, Yurtiçi Üretim Girdi-Çıktı Tablosu 2023",
                [("Geri bağlantı katsayısı ortalaması", "=AVERAGE({Geri bağlantı katsayısı})"),
                 ("İleri bağlantı katsayısı ortalaması", "=AVERAGE({İleri bağlantı katsayısı})"),
                 ("Kilit sektör sayısı", '=COUNTIF({Grup},"Kilit sektör")')])
            src("TÜİK, Yurtiçi Üretim Girdi-Çıktı Tablosu 2023 (temel fiyatlarla, 64 ürün) · Leontief ters matrisi "
                "L = (I − A)⁻¹: geri bağlantı = sütun toplamı, ileri bağlantı = satır toplamı (Rasmussen) · endeks: katsayı / "
                "19 imalat sektörünün ortalaması · kilit sektör: her iki endeks de 1'in üzerinde")
        slayt_ayrac()

        # ---------------------------------------------------------- slayt 25: seçili sektör (slayt 1'in sektör sürümü)
        if not toplu:
            uretim_slayti(25, sn_kod, sn_ad, bant=True)
            slayt_ayrac()
        else:
            for k_ in sek_ops:   # her sektörün üretim slaytı (slayt 1'in sektör sürümü), sektör sırasıyla
                KS = f"{KS0}_{k_}"
                uretim_slayti(25, k_, ADLAR[k_][1], bant=True)
                slayt_ayrac()
            KS = KS0

    # düzenlenebilir PPTX: dosya, düğmeye basılınca kayıttan üretilir (python-pptx; görüntü yakalama yok)
    _ps, PS = PS, None
    _dosya = re.sub(r"[^A-Za-z0-9]+", "_", trk(f"sunum {sn_ad}").translate(str.maketrans("çğıöşü", "cgiosu"))).strip("_")
    _dg_yer.download_button(f"⬇ {sn_ad} sunumunu indir (PPTX + Excel)", data=lambda: _ps.olustur_paket(_dosya),
                            file_name=f"{_dosya}.zip", mime="application/zip", key=f"sunum_pptx_indir_{sn_kod}{KS}",
                            width="stretch",
                            help="ZIP: düzenlenebilir sunum ve her slaytın verisinin ayrı sayfada olduğu Excel dosyası. "
                                 "Sunumdaki grafikler bu Excel dosyasına bağlıdır; iki dosyayı aynı klasöre çıkarın.")
    KS, SIRA = "", None


with tab_sunum:
    sunum_sayfasi()

with tab_toplu:
    # Tüm sektörlerin slaytları uzun sürdüğünden (sekme açık olmasa da her etkileşimde yeniden çizilir) sayfa
    # yalnızca istenince hazırlanır ve kapatılabilir.
    _acik = st.session_state.get("toplu_acik")   # None / True (tam) / "kisa"
    if _acik:
        _, _kp = st.columns([3, 1.3])
        _kp.button("✕ " + ("Kısa" if _acik == "kisa" else "Toplu") + " sunumu kapat", width="stretch",
                   key="toplu_kapat", on_click=lambda: st.session_state.update(toplu_acik=None))
        sunum_sayfasi(toplu=True, kisa=_acik == "kisa")
    else:
        st.markdown('<div class="secd">Bu sekmede Sunum sekmesindeki sayfa tüm sektörler için hazırlanır: ilk 11 '
                    'imalat sanayii slaytının ardından her sektörün slaytları NACE sırasıyla (gıda, içecek, tütün, '
                    'tekstil …) alt alta gelir; ek slaytlar en sondadır. Sunum ve bağlı Excel dosyası tek ZIP olarak '
                    'indirilir. Tüm sektörlerin hazırlanması birkaç dakika sürebilir.</div>', unsafe_allow_html=True)
        st.markdown('<div class="secd"><b>Kısa sunum:</b> ek slaytlar yok; risk slaytı her sektörde tek sayfa; 1. '
                    'slaytın üretim kartı yılbaşından bugüne değişimi gösterir; içecek, tütün, deri, kok ve petrol, '
                    'diğer imalat ile kurulum ve onarım sektörleri yer almaz.</div>', unsafe_allow_html=True)
        _b1, _b2, _ = st.columns([1, 1, 2])
        _b1.button("Toplu sunumu hazırla", type="primary", key="toplu_ac", width="stretch",
                   on_click=lambda: st.session_state.update(toplu_acik=True))
        _b2.button("Kısa sunumu hazırla", type="primary", key="toplu_kisa_ac", width="stretch",
                   on_click=lambda: st.session_state.update(toplu_acik="kisa"))
