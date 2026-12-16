"""Sunum sekmesini düzenlenebilir PPTX'e çevirir (python-pptx; tarayıcıda görüntü yakalama yok).

Sunum sekmesindeki her slayt, ekrana çizilirken aynı içeriği bir `Sunum` kaydına da yazar (metin, kart, Plotly
grafiği, tablo, harita değerleri). İndirme düğmesine basılınca kayıt PowerPoint nesnelerine çevrilir:
- metinler metin kutusu, kartlar ve şeritler şekil,
- Plotly çubuk/çizgi/alan grafikleri PowerPoint'in kendi (düzenlenebilir, veri sayfalı) grafikleri,
- tablolar PowerPoint tablosu, haritalar il/ülke sınırlarından çizilen düzenlenebilir şekiller.

Slayt boyutu 16:9 (13,333 × 7,5 inç). Her slayt dikey akışla yerleşir: sabit yükseklikli bloklar (başlık şeridi,
paragraf, kartlar, not, kaynak) önce yerleşir, kalan yükseklik grafik/tablo satırlarına paylaştırılır.
"""
from __future__ import annotations

import html as _html
import io
import json
import math
import re
from pathlib import Path

import numpy as np

from pptx import Presentation
from pptx.chart.data import CategoryChartData, XyChartData
from pptx.dml.color import RGBColor
from pptx.enum.chart import (XL_CHART_TYPE, XL_LABEL_POSITION, XL_LEGEND_POSITION, XL_MARKER_STYLE,
                            XL_TICK_LABEL_POSITION, XL_TICK_MARK)
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.util import Emu, Inches, Pt

DATA = Path(__file__).parent / "data"
SW, SH = 13.333, 7.5            # slayt (inç)
ML, MR, MT, MB = .4, .4, .28, .22
W = SW - ML - MR
FONT = "Calibri"
PX_PT = .9                      # Plotly piksel yazı boyutu -> punto

R = dict(INK="#262626", NAVY="#203764", RED="#C0504D", TEAL="#305496", OCHRE="#8EA9DB", MUTED="#595959",
         LINE="#D9D9D9", CARD="#F2F2F2", BLUE="#305496", DARK="#222A35", PALE="#D9E1F2", WHITE="#FFFFFF")


# ---------------------------------------------------------------------------------------------- yardımcılar
def rgb(c: str | None, yedek: str = "#262626") -> RGBColor:
    c = (c or yedek).strip()
    if c.startswith("rgba") or c.startswith("rgb"):
        n = [float(x) for x in re.findall(r"[\d.]+", c)[:3]]
        return RGBColor(*[int(v) for v in n])
    c = c.lstrip("#")
    if len(c) == 3:
        c = "".join(ch * 2 for ch in c)
    try:
        return RGBColor.from_string(c.upper()[:6])
    except Exception:
        return RGBColor.from_string(yedek.lstrip("#"))


def karis(c1: str, c2: str, t: float) -> str:
    a = [int(c1.lstrip("#")[i:i + 2], 16) for i in (0, 2, 4)]
    b = [int(c2.lstrip("#")[i:i + 2], 16) for i in (0, 2, 4)]
    t = min(max(t, 0), 1)
    return "#" + "".join(f"{round(x + (y - x) * t):02X}" for x, y in zip(a, b))


def buyuk(s: str) -> str:
    """Türkçe büyük harf: i -> İ, ı -> I (str.upper 'i' harfini 'I' yapar)."""
    return str(s).replace("i", "İ").replace("ı", "I").upper()


def kirmizimsi(c) -> bool:
    """Kırmızı tonlarında bir renk mi (#RRGGBB, saydamlık eki olabilir)."""
    if not isinstance(c, str) or not c.startswith("#") or len(c) < 7:
        return False
    try:
        r, g, b = int(c[1:3], 16), int(c[3:5], 16), int(c[5:7], 16)
    except ValueError:
        return False
    return r - max(g, b) >= 40


def negatif_renkler(degerler, renkler) -> tuple[list[int], str | None]:
    """Negatif değerlerin ayrı, kırmızı tonlu bir renkle boyandığı çubuk serisi: (negatif noktalar, negatif rengi).
    Böyle bir boyama yoksa ([], None)."""
    if not isinstance(renkler, (list, tuple)) or degerler is None or len(renkler) != len(degerler):
        return [], None

    def sayi(v):
        try:
            v = float(v)
        except (TypeError, ValueError):
            return None
        return v if math.isfinite(v) else None
    neg = [i for i, v in enumerate(degerler) if sayi(v) is not None and sayi(v) < 0]
    if not neg:
        return [], None
    nr = {str(renkler[i])[:7].upper() for i in neg}
    if len(nr) != 1 or not kirmizimsi(next(iter(nr))):
        return [], None
    pr = {str(renkler[i])[:7].upper() for i, v in enumerate(degerler) if i not in neg and sayi(v) is not None}
    if nr & pr:
        return [], None
    return neg, next(iter(nr))


def _yorum_mu(s: str) -> bool:
    """Düz yazı yorum mu (dolgulu kutuya konur), yoksa tamamı kalın bir başlık mı."""
    return not re.fullmatch(r"\s*<b>[^<]*</b>\s*", str(s))


def duz(s) -> str:
    """HTML etiketlerini atar, <br> -> satır sonu."""
    s = str(s or "")
    s = re.sub(r"<br\s*/?>", "\n", s)
    s = re.sub(r"<[^>]+>", "", s)
    return _html.unescape(s).replace("\xa0", " ")


def html_parcalar(s: str, renk: str, kalin: bool = False) -> list[tuple[str, dict]]:
    """Basit HTML -> [(metin, {kalin, renk, oran, alt, ust})]. b/strong, span (class pos/neg/p, style color/font-size),
    sub/sup ve br desteklenir; diğer etiketler atılır."""
    out, yigin = [], [dict(kalin=kalin, renk=renk, oran=1.0, alt=False, ust=False)]
    for parca in re.split(r"(<[^>]+>)", str(s or "")):
        if not parca:
            continue
        if parca.startswith("<"):
            t = parca.lower()
            if re.match(r"<br", t):
                out.append(("\n", dict(yigin[-1])))
                continue
            if t.startswith("</"):
                if len(yigin) > 1 and re.match(r"</(b|strong|span|sub|sup)\b", t):
                    yigin.pop()
                continue
            m = re.match(r"<(b|strong|span|sub|sup)\b(.*)", parca, re.S | re.I)
            if not m:
                continue
            st_ = dict(yigin[-1])
            ad, ozn = m.group(1).lower(), m.group(2)
            if ad in ("b", "strong"):
                st_["kalin"] = True
            if ad == "sub":
                st_["alt"] = True
            if ad == "sup":
                st_["ust"] = True
            k = re.search(r'class="([^"]*)"', ozn)
            if k:
                ks = k.group(1).split()
                if "pos" in ks:
                    st_["renk"] = R["TEAL"]
                if "neg" in ks:
                    st_["renk"] = R["RED"]
                if "p" in ks:
                    st_["oran"] *= .6
            stl = re.search(r'style="([^"]*)"', ozn)
            if stl:
                cc = re.search(r"(?<![-\w])color:\s*(#[0-9A-Fa-f]{3,6})", stl.group(1))
                if cc:
                    st_["renk"] = cc.group(1)
                fs = re.search(r"font-size:\s*([\d.]+)em", stl.group(1))
                if fs:
                    st_["oran"] *= float(fs.group(1))
                fsr = re.search(r"font-size:\s*([\d.]+)rem", stl.group(1))
                if fsr:
                    st_["oran"] *= float(fsr.group(1)) / 1.0
                if re.search(r"font-weight:\s*(6|7|8|9)00", stl.group(1)):
                    st_["kalin"] = True
            yigin.append(st_)
        else:
            out.append((_html.unescape(parca).replace("\xa0", " "), dict(yigin[-1])))
    return out


def metin_kutusu(sl, x, y, w, h, s, boy=11.0, renk=None, kalin=False, hiza="l", dikey="t", satir=1.15,
                 italik=False, html=True, dolgu=None):
    tb = sl.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = tb.text_frame
    tf.word_wrap = True
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
    if dolgu:                    # yorum kutusu: dolgulu zemin, iç boşluklu
        tb.fill.solid()
        tb.fill.fore_color.rgb = rgb(dolgu)
        tf.margin_left = tf.margin_right = Inches(YORUM_IC_X)
        tf.margin_top = tf.margin_bottom = Inches(YORUM_IC_Y)
    tf.vertical_anchor = {"t": MSO_ANCHOR.TOP, "m": MSO_ANCHOR.MIDDLE, "b": MSO_ANCHOR.BOTTOM}[dikey]
    paragrafa_yaz(tf.paragraphs[0], tf, s, boy, renk or R["INK"], kalin, hiza, satir, italik, html)
    return tb


def paragrafa_yaz(p, tf, s, boy, renk, kalin=False, hiza="l", satir=1.15, italik=False, html=True, link=None):
    parcalar = html_parcalar(s, renk, kalin) if html else [(str(s), dict(kalin=kalin, renk=renk, oran=1.0,
                                                                          alt=False, ust=False))]
    p.alignment = {"l": PP_ALIGN.LEFT, "c": PP_ALIGN.CENTER, "r": PP_ALIGN.RIGHT}[hiza]
    p.line_spacing = satir
    for metin, st_ in parcalar:
        satirlar = metin.split("\n")
        for i, sat in enumerate(satirlar):
            if i > 0:
                p = tf.add_paragraph()
                p.alignment = {"l": PP_ALIGN.LEFT, "c": PP_ALIGN.CENTER, "r": PP_ALIGN.RIGHT}[hiza]
                p.line_spacing = satir
            if not sat:
                continue
            r_ = p.add_run()
            r_.text = sat
            f = r_.font
            f.name, f.size, f.bold, f.italic = FONT, Pt(boy * st_["oran"]), st_["kalin"], italik
            f.color.rgb = rgb(st_["renk"])
            if st_.get("alt") or st_.get("ust"):
                r_._r.get_or_add_rPr().set("baseline", "-25000" if st_.get("alt") else "30000")
            if link:
                r_.hyperlink.address = link
    return p


def kutu(sl, x, y, w, h, dolgu, cizgi=None, yuvarlak=.06, sekil=MSO_SHAPE.ROUNDED_RECTANGLE):
    s = sl.shapes.add_shape(sekil, Inches(x), Inches(y), Inches(w), Inches(h))
    if sekil == MSO_SHAPE.ROUNDED_RECTANGLE:
        s.adjustments[0] = yuvarlak
    if dolgu:
        s.fill.solid()
        s.fill.fore_color.rgb = rgb(dolgu)
    else:
        s.fill.background()
    if cizgi:
        s.line.color.rgb = rgb(cizgi)
        s.line.width = Pt(.75)
    else:
        s.line.fill.background()
    s.shadow.inherit = False
    s.text_frame.text = ""
    return s


def cizgi(sl, x1, y1, x2, y2, renk, kalinlik=.75):
    c = sl.shapes.add_connector(1, Inches(x1), Inches(y1), Inches(x2), Inches(y2))
    c.line.color.rgb = rgb(renk)
    c.line.width = Pt(kalinlik)
    return c


def yukseklik_tahmini(s: str, genislik: float, boy: float, satir=1.18) -> float:
    """Metnin kutu yüksekliği tahmini (inç): Calibri ortalama karakter genişliği ~0,5 em."""
    metin = duz(s)
    kar_gen = boy / 72 * .5
    n_kar = max(int(genislik / kar_gen), 10)
    n_satir = sum(max(1, math.ceil(len(p) / n_kar)) for p in metin.split("\n"))
    return n_satir * boy / 72 * satir + .02


GRAFIK_BASLIK = 11     # grafik başlıkları (punto)
YORUM_DOLGU = "#F7F8F5"            # yorum (düz yazı) metinlerinin zemin rengi
YORUM_IC_X, YORUM_IC_Y = .1, .06     # yorum kutusunun iç boşlukları (inç)
EKSEN_YAZI = 9         # grafik eksen yazıları (punto)
TABLO_YAZI_MIN = 9     # tablolarda en küçük yazı (punto)


def _eksen_yazi(sl, boy: float) -> None:
    """Grafiklerdeki tüm eksen (kategori, değer, tarih) yazılarını aynı puntoya getirir."""
    sz = str(int(boy * 100))
    for sh in sl.shapes:
        if not (getattr(sh, "has_chart", False) and sh.has_chart):
            continue
        cs = sh.chart._chartSpace
        for tag in ("c:catAx", "c:valAx", "c:dateAx"):
            for ax in cs.iter(qn(tag)):
                txPr = ax.find(qn("c:txPr"))
                if txPr is None:
                    txPr = ax.makeelement(qn("c:txPr"), {})
                    txPr.append(txPr.makeelement(qn("a:bodyPr"), {}))
                    txPr.append(txPr.makeelement(qn("a:lstStyle"), {}))
                    p_ = txPr.makeelement(qn("a:p"), {})
                    pPr = p_.makeelement(qn("a:pPr"), {})
                    pPr.append(pPr.makeelement(qn("a:defRPr"), {}))
                    p_.append(pPr)
                    p_.append(p_.makeelement(qn("a:endParaRPr"), {"lang": "tr-TR"}))
                    txPr.append(p_)
                    # şemadaki yeri: crossAx'tan önce (numFmt, tickMark, tickLblPos, spPr'den sonra)
                    ca = ax.find(qn("c:crossAx"))
                    if ca is not None:
                        ca.addprevious(txPr)
                    else:
                        ax.append(txPr)
                drs = list(txPr.iter(qn("a:defRPr")))
                if not drs:
                    for pPr in txPr.iter(qn("a:pPr")):
                        drs.append(pPr.makeelement(qn("a:defRPr"), {}))
                        pPr.insert(0, drs[-1])
                for dr in drs:
                    dr.set("sz", sz)


def _tablo_yazi(sl, en_az: float) -> None:
    """Tablolarda en küçük punto: daha küçük yazılar en_az'a çıkarılır."""
    sz_min = int(en_az * 100)
    for sh in sl.shapes:
        if not (getattr(sh, "has_table", False) and sh.has_table):
            continue
        for el in sh.table._tbl.iter():
            if el.tag in (qn("a:rPr"), qn("a:defRPr"), qn("a:endParaRPr")):
                sz = el.get("sz")
                if sz is not None and int(sz) < sz_min:
                    el.set("sz", str(sz_min))


def _eksen_temizle(sl) -> None:
    """Grafik eksenlerinde sonlu olmayan (NaN/sonsuz) alt-üst sınırları siler. Verisi boş bir seri eksen sınırını
    NaN yapabilir; PowerPoint 'val="nan"' gördüğünde dosyayı bozuk sayıp onarmak ister. Sınır silinince eksen
    otomatik ölçeklenir."""
    for sh in sl.shapes:
        if not (getattr(sh, "has_chart", False) and sh.has_chart):
            continue
        for etiket in ("c:min", "c:max"):
            for el in list(sh.chart._chartSpace.iter(qn(etiket))):
                try:
                    sonlu = math.isfinite(float(el.get("val")))
                except (TypeError, ValueError):
                    sonlu = False
                if not sonlu:
                    el.getparent().remove(el)


# ---------------------------------------------------------------------------------------------- kayıt
class Sunum:
    """Sunum sekmesinin kaydı: slaytlar ve blokları. olustur() PPTX baytlarını döndürür."""

    def __init__(self):
        self.slaytlar: list[dict] = []

    # --- kayıt arayüzü
    def slayt(self, no: int, baslik: str):
        self.slaytlar.append(dict(no=no, baslik=baslik, bloklar=[]))
        return self

    def _ekle(self, **b):
        if self.slaytlar:
            self.slaytlar[-1]["bloklar"].append(b)
        return self

    def paragraf(self, html: str, boy: float = 11.0):
        return self._ekle(tur="paragraf", html=html, boy=boy)

    def altbaslik(self, metin: str):
        return self._ekle(tur="altbaslik", metin=metin)

    def kartlar(self, ogeler: list[tuple], stil: str = "stat"):
        """stat: (etiket, değer_html, not_html). kpi: (etiket, değer_html, not_html, seri_listesi, renk, seçili)."""
        return self._ekle(tur="kartlar", ogeler=ogeler, stil=stil)

    def satir(self, kolonlar: list[list[tuple]], oran: list[float] | None = None, agirlik: float = 1.0,
              h: float | None = None, genislik_cm: list[float] | None = None, yapis: bool = False):
        """Esnek satır: kolon öğeleri ("eyebrow", t) ("sub", t) ("baslik2", t) ("metin", html, boy) ("buyuk", etiket,
        değer_html, alt_html) ("fig", plotly_fig) ("tablo", başlıklar, satırlar, hizalar, genişlik_oranları)
        ("harita", tür, değerler, biçim, etiket_n) ("haberler", liste) ("bosluk", inç)."""
        return self._ekle(tur="satir", kolonlar=kolonlar, oran=oran or [1] * len(kolonlar), agirlik=agirlik, h=h,
                          genislik_cm=genislik_cm, yapis=yapis)

    def kpi_izgara(self, ogeler: list[tuple], sutun: int = 4):
        """KPI kartları ızgarası; her kartın altında en yüksek 3 / en düşük 3 sektör tablosu.
        ogeler: [(kpi_tuple, [(ad, değer, renk)]*3, [(ad, değer, renk)]*3)]"""
        return self._ekle(tur="kpi_izgara", ogeler=ogeler, sutun=sutun)

    def grup_tablo(self, ust: list[tuple], alt: list[str], satirlar: list[list[tuple]]):
        """İki başlık satırlı tablo: ust [(metin, sütun_sayısı)], alt [metin], satırlar [[(metin, yazı_rengi, dolgu)]]."""
        return self._ekle(tur="grup_tablo", ust=ust, alt=alt, satirlar=satirlar)

    def karolar(self, ogeler: list[dict], sutun: int = 4):
        return self._ekle(tur="karolar", ogeler=ogeler, sutun=sutun)

    def riskler(self, ogeler: list[tuple], sutun: int = 4):
        return self._ekle(tur="riskler", ogeler=ogeler, sutun=sutun)

    def bos_kutular(self, n: int = 16, sutun: int = 4):
        """İçi boş, düzenlenmeye hazır kutular ızgarası."""
        return self._ekle(tur="bos_kutular", n=n, sutun=sutun)

    def ara_baslik(self, metin: str):
        """Bölüm ayırıcı slayt (ör. "Ek slaytlar")."""
        self.slaytlar.append(dict(no=None, baslik=metin, bloklar=[], ara=True))
        return self

    def ham(self, baslik: str, df, islem: str = "", turet: list | None = None, kaynak: str = "",
            ozet: list | None = None):
        """Slayta çizilmez; Excel veri kitabında bu slaytın sayfasına yazılır: verinin özgün hali (df; indeks ilk
        sütun) ve üzerinde yapılan işlemler. islem: işlemlerin açıklaması. turet: Excel formülüyle eklenecek sütunlar:
          ("Yıllık değişim (%)", "degisim", "Kaynak sütun", gecikme)   =(X[r]/X[r-gecikme]-1)*100
          ("12 aylık ortalama", "ort", "Kaynak sütun", n)              =AVERAGE(X[r-n+1]:X[r])
          ("12 aylık toplam", "toplam", "Kaynak sütun", n)             =SUM(X[r-n+1]:X[r])
          ("Pay (%)", "pay", "Kaynak sütun")                           =X[r]/SUM(X)*100
          ("Oran (%)", "oran", "Pay sütunu", "Payda sütunu")           =X[r]/Y[r]*100
          ("Endeks", "ort_bol", "Kaynak sütun")                        =X[r]/AVERAGE(X)
          ("Fark", "fark", "Kaynak sütun", "Diğer sütun")              =X[r]-Y[r]
          ("Değişim (%)", "degisim_s", "Sütun", "Önceki sütun")         =(X[r]/Y[r]-1)*100
          ("Bileşik büyüme (%)", "bilesik", "Son", "İlk", n)           =((X[r]/Y[r])^(1/n)-1)*100
          ("Ortalama", "satir_ort", ["Sütun 1", "Sütun 2", …])          =AVERAGE(X1[r], X2[r], …)
          ("Toplam", "satir_top", ["Sütun 1", "Sütun 2", …])            =SUM(X1[r]:Xn[r])
          ("10 yıllık ortalama", "son_ort", "Kaynak sütun", n)         =AVERAGE(sütunun son n değeri)
          ("Serbest", "formul", "={Sütun A}/{Sütun B@-1}*100")         sütun adlarıyla formül ({Ad@-1}: üst satır,
                                                                       {Ad@son}: tablonun son satırı)
        ozet: tablonun altına özet satırları [("Etiket", "=SUM({Sütun})/…")]; {Sütun} tüm sütun aralığıdır.
          ("Yıllık", "yillik", "Kaynak sütun", son_ay)  aylık seriden yıllık ortalama, yıllık değişim ve yılbaşından
                                                        son_ay'a kadar dönem değişimi tablosu (AVERAGEIFS);
                                                        5. öğe "toplam" ise ortalama yerine toplam (SUMIFS)"""
        return self._ekle(tur="ham", baslik=baslik, df=df, islem=islem, turet=turet or [], kaynak=kaynak,
                          ozet=ozet or [])

    def not_(self, html: str):
        return self._ekle(tur="not", html=html)

    def kaynak(self, metin: str):
        return self._ekle(tur="kaynak", metin=metin)

    # --- üretim
    def olustur(self, veri_dosyasi: str | None = None):
        """PPTX baytları. veri_dosyasi verilirse grafikler gömülü Excel yerine bu ada sahip (sunumla aynı klasördeki)
        Excel dosyasına bağlanır ve (pptx_baytları, xlsx_baytları) döner: her slaytın verisi ayrı bir sayfadadır."""
        prs = Presentation()
        prs.slide_width, prs.slide_height = Inches(SW), Inches(SH)
        bos = prs.slide_layouts[6]
        bag = VeriKitabi(veri_dosyasi) if veri_dosyasi else None
        for s in self.slaytlar:
            sl = prs.slides.add_slide(bos)
            if s.get("ara"):
                kutu(sl, ML, SH / 2 - .55, W, 1.1, R["DARK"], yuvarlak=.12)
                metin_kutusu(sl, ML + .5, SH / 2 - .55, W - 1, 1.1, s["baslik"], 32, "#FFFFFF", True, dikey="m",
                             html=False)
                continue
            Slayt(sl, s).ciz()
            _eksen_temizle(sl)
            _eksen_yazi(sl, EKSEN_YAZI)
            _tablo_yazi(sl, TABLO_YAZI_MIN)
            if bag is not None:
                bag.slayt(sl, s)
        b = io.BytesIO()
        prs.save(b)
        if bag is None:
            return b.getvalue()
        return b.getvalue(), bag.kaydet()

    def olustur_paket(self, ad: str) -> bytes:
        """Sunum ve bağlı veri kitabı tek ZIP içinde (ikisi aynı klasöre çıkarılınca bağlantı çalışır)."""
        import zipfile
        xlsx_ad = f"{ad}_veri.xlsx"
        pptx_b, xlsx_b = self.olustur(xlsx_ad)
        z = io.BytesIO()
        with zipfile.ZipFile(z, "w", zipfile.ZIP_DEFLATED) as zf:
            zf.writestr(f"{ad}.pptx", pptx_b)
            zf.writestr(xlsx_ad, xlsx_b)
            zf.writestr("BENIOKU.txt", BENIOKU.format(pptx=f"{ad}.pptx", xlsx=xlsx_ad))
        return z.getvalue()


BENIOKU = """Sunum ve veri dosyası
=====================

{pptx}: düzenlenebilir sunum.
{xlsx}: sunumdaki grafiklerin ve tabloların verileri; her slayt ayrı bir sayfada ("Slayt 1", "Slayt 2" ...).

Sunumdaki grafikler bu Excel dosyasına bağlıdır:
1. İki dosyayı aynı klasöre çıkarın (ZIP'in içinden açmayın).
2. Excel dosyasında bir grafiğin verisini değiştirip kaydedin.
3. Sunumu açın; PowerPoint bağlantıları güncellemeyi sorduğunda "Bağlantıları Güncelleştir"i seçin.
   Sunum açıkken güncellemek için grafiğe sağ tıklayıp "Verileri Yenile"yi (Grafik Tasarımı > Verileri Yenile) seçin.

Not: Bağlantı grafikler içindir; tablolar ve metinler Excel'deki değişiklikle kendiliğinden değişmez.
Dosyaların adını değiştirirseniz veya farklı klasörlere taşırsanız bağlantıyı PowerPoint'te
Dosya > Bilgi > Dosya bağlantılarını düzenle bölümünden yeniden kurabilirsiniz.
"""


class VeriKitabi:
    """Slaytlardaki grafiklerin gömülü Excel verisini tek bir kitapta (slayt başına bir sayfa) toplar ve grafikleri
    bu kitaba bağlar: gömülü veri ilişkisi kaldırılır, yerine dış (bağlı) dosya ilişkisi ve kaydırılmış hücre
    başvuruları yazılır. PowerPoint önbellekteki değerleri gösterir; bağlantı güncellenince kitaptan okur."""

    RT_OLE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/oleObject"
    RT_PAKET = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/package"

    def __init__(self, dosya: str):
        from openpyxl import Workbook
        self.dosya = dosya
        self.kitap = Workbook()
        self.kitap.remove(self.kitap.active)

    def slayt(self, sl, kayit: dict):
        from openpyxl import load_workbook
        from openpyxl.styles import Font
        sayfa_ad = f"Slayt {kayit['no']}"
        ws = None
        satir = 1
        g_no = t_no = 0
        for sh in sl.shapes:
            if getattr(sh, "has_chart", False) and sh.has_chart:
                ch = sh.chart
                xp = ch.part.chart_workbook.xlsx_part
                if xp is None:
                    continue
                kaynak = load_workbook(io.BytesIO(xp.blob)).worksheets[0]
                if ws is None:
                    ws = self._sayfa(sayfa_ad, kayit)
                    satir = 3
                g_no += 1
                veri_adi = next((kaynak.cell(r, 2).value for r in range(1, kaynak.max_row + 1)
                                 if kaynak.cell(r, 1).value == "Veri"), "") or ""
                ws.cell(satir, 1, f"Grafik {g_no}" + (f": {veri_adi}" if veri_adi else "")).font = Font(bold=True)
                ofs = satir   # kaynak satır r → hedef satır r + ofs
                for row in kaynak.iter_rows():
                    for c in row:
                        if c.value is None:
                            continue
                        h = ws.cell(c.row + ofs, c.column, c.value)
                        h.number_format = c.number_format
                self._bagla(ch, sayfa_ad, ofs)
                satir = kaynak.max_row + ofs + 2
            elif getattr(sh, "has_table", False) and sh.has_table:
                if ws is None:
                    ws = self._sayfa(sayfa_ad, kayit)
                    satir = 3
                t_no += 1
                ws.cell(satir, 1, f"Tablo {t_no}").font = Font(bold=True)
                tb = sh.table
                for i, rw in enumerate(tb.rows):
                    for j, c in enumerate(rw.cells):
                        if c.is_spanned:
                            continue
                        v = c.text_frame.text.strip()
                        h = ws.cell(satir + 1 + i, 1 + j, _sayiya(v))
                        if i == 0:
                            h.font = Font(bold=True)
                satir += len(tb.rows) + 2
        hamlar = [b for b in kayit["bloklar"] if b["tur"] == "ham"]
        if hamlar:
            if ws is None:
                ws = self._sayfa(sayfa_ad, kayit)
                satir = 3
            satir += 1
            ws.cell(satir, 1, "Verinin özgün hali ve yapılan işlemler").font = Font(bold=True, size=12)
            ws.cell(2, 1, f"Grafik verilerinin altında, {satir}. satırdan itibaren: verinin özgün hali ve yapılan "
                          f"işlemler (türetilmiş sütunlar Excel formülüdür)").font = Font(italic=True, color="595959")
            satir += 2
            for b in hamlar:
                satir = ham_yaz(ws, satir, b) + 2
        if ws is not None:
            ws.column_dimensions["A"].width = 34
            for col in "BCDEFGHIJKL":
                ws.column_dimensions[col].width = 14

    def _sayfa(self, ad, kayit):
        from openpyxl.styles import Font
        ws = self.kitap.create_sheet(ad[:31])
        ws.cell(1, 1, f"{kayit['no']}. slayt: {kayit['baslik']}").font = Font(bold=True, size=12)
        return ws

    def _bagla(self, ch, sayfa_ad, ofs):
        cs = ch._chartSpace
        part = ch.part
        # c:f başvuruları: Sheet1!$A$2:$B$9 → 'Slayt 3'!$A$12:$B$19
        def kaydir(m):
            kol1, sat1, kol2, sat2 = m.group(1), int(m.group(2)), m.group(3), m.group(4)
            r = f"'{sayfa_ad}'!${kol1}${sat1 + ofs}"
            if kol2:
                r += f":${kol2}${int(sat2) + ofs}"
            return r
        for f in cs.iter(qn("c:f")):
            if f.text:
                f.text = re.sub(r"(?:'[^']*'|[A-Za-z0-9_]+)!\$?([A-Z]+)\$?(\d+)(?::\$?([A-Z]+)\$?(\d+))?", kaydir, f.text)
        # gömülü kitap ilişkisi → dış dosya bağlantısı
        ed = cs.find(qn("c:externalData"))
        if ed is None:
            return
        eski = ed.get(qn("r:id"))
        if eski in part.rels.keys():
            part.rels.pop(eski)
        yeni = part.rels.get_or_add_ext_rel(self.RT_OLE, self.dosya)
        ed.set(qn("r:id"), yeni)
        au = ed.find(qn("c:autoUpdate"))
        if au is None:
            au = ed.makeelement(qn("c:autoUpdate"), {})
            ed.append(au)
        au.set("val", "1")

    def kaydet(self) -> bytes:
        if not self.kitap.sheetnames:
            self.kitap.create_sheet("Veri")
        b = io.BytesIO()
        self.kitap.save(b)
        return b.getvalue()


def ham_yaz(ws, satir: int, b: dict) -> int:
    """Ham veri bloğunu yazar (başlık, işlem açıklaması, veri, formüllü türetilmiş sütunlar); son satırı döndürür."""
    import datetime as _dt
    import pandas as _pd
    from openpyxl.styles import Alignment, Font
    from openpyxl.utils import get_column_letter as harf
    df = b["df"]
    if isinstance(df, _pd.Series):
        df = df.to_frame(df.name or "Değer")
    df = df.copy()
    if isinstance(df.index, _pd.PeriodIndex):
        df.index = df.index.to_timestamp()
    ws.cell(satir, 1, b["baslik"]).font = Font(bold=True)
    if b.get("kaynak"):
        satir += 1
        ws.cell(satir, 1, "Kaynak: " + b["kaynak"]).font = Font(italic=True, color="595959")
    for ln in [x for x in (b.get("islem") or "").split("\n") if x.strip()]:
        satir += 1
        h = ws.cell(satir, 1, ln)
        h.font = Font(italic=True, color="203764")
        h.alignment = Alignment(wrap_text=False)
    satir += 1
    bas = satir
    idx_tarih = isinstance(df.index, _pd.DatetimeIndex)
    ws.cell(bas, 1, "Dönem" if idx_tarih else (df.index.name or "Kalem")).font = Font(bold=True)
    kol = {}
    for j, c in enumerate(df.columns, start=2):
        ws.cell(bas, j, str(c)).font = Font(bold=True)
        kol[str(c)] = harf(j)
    ilk, son = bas + 1, bas + len(df)
    for i, (ix, rw) in enumerate(df.iterrows()):
        r = ilk + i
        if idx_tarih:
            h = ws.cell(r, 1, _dt.date(ix.year, ix.month, ix.day))
            h.number_format = "mmm yyyy"
        else:
            ws.cell(r, 1, ix if isinstance(ix, (int, float, str)) else str(ix))
        for j, v in enumerate(rw.values, start=2):
            try:
                if v is None or (isinstance(v, float) and np.isnan(v)):
                    continue
            except TypeError:
                pass
            if isinstance(v, (np.integer, np.floating)):
                v = v.item()
            ws.cell(r, j, v if isinstance(v, (int, float, str)) else str(v))
    j = len(df.columns) + 2
    yillik = []
    for t in b.get("turet") or []:
        ad, tur = t[0], t[1]
        if tur == "formul":   # ("Ad", "formul", "={Sütun A}/{Sütun B}*100"); {Sütun@-1}: bir üst satır
            ws.cell(bas, j, ad).font = Font(bold=True, color="203764")
            for r in range(ilk, son + 1):
                def _y(m, r=r):
                    ad_ = m.group(1)
                    if ad_ in kol and m.group(2) == "son":       # {Sütun@son}: tablonun son satırı (sabit)
                        return f"${kol[ad_]}${son}"
                    ofs = int(m.group(2) or 0)
                    if ad_ not in kol or not (ilk <= r + ofs <= son):
                        raise KeyError(ad_)
                    return f"{kol[ad_]}{r + ofs}"
                try:
                    f = re.sub(r"\{([^{}@]+)(?:@([+-]\d+|son))?\}", _y, t[2])
                except KeyError:
                    continue
                ws.cell(r, j, f'=IFERROR({f[1:]},"")' if f.startswith("=") else f).number_format = "0.00"
            kol[ad] = harf(j)
            j += 1
            continue
        if tur in ("satir_ort", "satir_top"):
            X = "x" if any(str(c) in kol for c in t[2]) else None
        else:
            X = kol.get(str(t[2])) if len(t) > 2 else None
        if X is None:
            continue
        if tur == "yillik":
            yillik.append((ad, X, t[3] if len(t) > 3 else None, len(t) > 4 and t[4] == "toplam"))
            continue
        Lh = harf(j)
        ws.cell(bas, j, ad).font = Font(bold=True, color="203764")
        for r in range(ilk, son + 1):
            f = None
            if tur == "degisim":
                n = int(t[3]) if len(t) > 3 else 1
                if r - n >= ilk:
                    f = f'=IFERROR(({X}{r}/{X}{r - n}-1)*100,"")'
            elif tur == "ort":
                n = int(t[3])
                if r - n + 1 >= ilk:
                    f = f'=IFERROR(AVERAGE({X}{r - n + 1}:{X}{r}),"")'
            elif tur == "toplam":
                n = int(t[3])
                if r - n + 1 >= ilk:
                    f = f'=IFERROR(SUM({X}{r - n + 1}:{X}{r}),"")'
            elif tur == "pay":
                f = f'=IFERROR({X}{r}/SUM({X}${ilk}:{X}${son})*100,"")'
            elif tur == "oran":
                Y = kol.get(str(t[3]))
                f = f'=IFERROR({X}{r}/{Y}{r}*100,"")' if Y else None
            elif tur == "ort_bol":
                f = f'=IFERROR({X}{r}/AVERAGE({X}${ilk}:{X}${son}),"")'
            elif tur == "fark":
                Y = kol.get(str(t[3]))
                f = f'=IFERROR({X}{r}-{Y}{r},"")' if Y else None
            elif tur == "degisim_s":
                Y = kol.get(str(t[3]))
                f = f'=IFERROR(({X}{r}/{Y}{r}-1)*100,"")' if Y else None
            elif tur == "bilesik":
                Y = kol.get(str(t[3]))
                f = f'=IFERROR((({X}{r}/{Y}{r})^(1/{t[4]})-1)*100,"")' if Y else None
            elif tur == "son_ort":     # sütunun son n değerinin ortalaması (her satırda aynı)
                n = int(t[3])
                f = f'=IFERROR(AVERAGE({X}${max(ilk, son - n + 1)}:{X}${son}),"")'
            elif tur in ("satir_ort", "satir_top"):
                hs = [kol[str(c)] for c in t[2] if str(c) in kol]
                fn_ = "AVERAGE" if tur == "satir_ort" else "SUM"
                if hs:   # bitişik sütunlar: aralık; değilse tek tek
                    f = (f'=IFERROR({fn_}({hs[0]}{r}:{hs[-1]}{r}),"")' if len(hs) > 2 else
                         f'=IFERROR({fn_}({",".join(h + str(r) for h in hs)}),"")')
            if f:
                ws.cell(r, j, f).number_format = "0.0" if tur != "ort_bol" else "0.00"
        kol[ad] = Lh
        j += 1
    oz_son = son
    for etk, sab in b.get("ozet") or []:
        oz_son += 1
        try:
            f = re.sub(r"\{([^{}]+)\}", lambda m: f"{kol[m.group(1)]}{ilk}:{kol[m.group(1)]}{son}", sab)
        except KeyError:
            continue
        ws.cell(oz_son, 1, etk).font = Font(bold=True, color="203764")
        ws.cell(oz_son, 2, f'=IFERROR({f[1:]},"")' if f.startswith("=") else f).number_format = "0.00"
    if yillik and idx_tarih:
        # yardımcı sütunlar: yıl ve ay; sağında yıllık tablo
        Yc, Ac = harf(j), harf(j + 1)
        ws.cell(bas, j, "Yıl").font = Font(bold=True, color="595959")
        ws.cell(bas, j + 1, "Ay").font = Font(bold=True, color="595959")
        for r in range(ilk, son + 1):
            ws.cell(r, j, f"=YEAR(A{r})")
            ws.cell(r, j + 1, f"=MONTH(A{r})")
        j += 3
        yillar = sorted(set(df.index.year))
        for ad, X, son_ay, top_ in yillik:
            FN = "SUMIFS" if top_ else "AVERAGEIFS"
            sz = "toplamı" if top_ else "ortalaması"
            ws.cell(bas - 1, j, ad).font = Font(bold=True, color="203764")
            for k_, h_ in enumerate(["Yıl", "Ay sayısı", "Yıllık toplam" if top_ else "Yıllık ortalama",
                                     "Yıllık değişim (%)", f"Ocak–son ay {sz}", "Ocak–son ay değişimi (%)"]):
                ws.cell(bas, j + k_, h_).font = Font(bold=True)
            rng = f"{X}${ilk}:{X}${son}"
            yr = f"${Yc}${ilk}:${Yc}${son}"
            ar = f"${Ac}${ilk}:${Ac}${son}"
            G = [harf(j + k_) for k_ in range(6)]
            ay_hucre = None
            for i, y in enumerate(yillar):
                r = ilk + i
                ws.cell(r, j, y)
                ws.cell(r, j + 1, f'=COUNTIFS({yr},{G[0]}{r},{rng},"<>")')
                ws.cell(r, j + 2, f'=IF({G[1]}{r}=12,{FN}({rng},{yr},{G[0]}{r}),"")').number_format = "0.00"
                if i:
                    ws.cell(r, j + 3, f'=IFERROR(({G[2]}{r}/{G[2]}{r - 1}-1)*100,"")').number_format = "0.0"
                    m = son_ay
                    ay_ref = str(m) if m else f"{G[1]}{ilk + len(yillar) - 1}"
                    ws.cell(r, j + 4, f'=IFERROR({FN}({rng},{yr},{G[0]}{r},{ar},"<="&{ay_ref}),"")'
                            ).number_format = "0.00"
                    ws.cell(r, j + 5, f'=IFERROR(({FN}({rng},{yr},{G[0]}{r},{ar},"<="&{ay_ref})/{FN}('
                                      f'{rng},{yr},{G[0]}{r - 1},{ar},"<="&{ay_ref})-1)*100,"")').number_format = "0.0"
            j += 7
    for c in range(2, j + 1):
        if ws.column_dimensions[harf(c)].width in (None, 13.0):
            ws.column_dimensions[harf(c)].width = 14
    return oz_son


def _sayiya(v: str):
    """Tablo hücresindeki Türkçe biçimli sayıyı (1.234,5 · %12,3 · -4,1) sayıya çevirir; olmazsa metni döndürür."""
    t = v.replace("%", "").replace("\u2212", "-").strip()
    if re.fullmatch(r"[+-]?\d{1,3}(\.\d{3})*(,\d+)?|[+-]?\d+(,\d+)?", t):
        try:
            return float(t.replace(".", "").replace(",", "."))
        except ValueError:
            return v
    return v


SABIT = {"altbaslik": .34, "kaynak": None, "not": None}
KPI_H, IZGARA_SATIR = .96, .96 + .05 + .3 + 3 * .21  # kart yüksekliği; kart + sıralama tablosu (9 punto)
# KPI kartlarının altındaki dar sıralama tablolarında 9 punto sığsın diye kısa sektör adları
IZGARA_KISA = {"Elektronik ve optik": "Elektronik", "Diğer ulaşım araçları": "Diğer ulaşım",
               "Makine ve ekipman": "Makine", "Kauçuk ve plastik": "Kauçuk-plastik",
               "Elektrikli teçhizat": "Elektrikli teç.", "Kurulum ve onarım": "Kurulum-onarım",
               "Motorlu taşıtlar": "Motorlu taşıt", "Mineral ürünler": "Mineral ürün",
               "Metalik olmayan mineral": "Mineral ürün", "Metal ürünleri": "Metal ürün",
               "Ağaç ürünleri": "Ağaç ürün", "Diğer imalat": "Diğer imalat"}


class Slayt:
    def __init__(self, sl, kayit: dict):
        self.sl, self.k = sl, kayit
        self.y = MT

    # yükseklik tahminleri
    def _sabit_h(self, b) -> float | None:
        t = b["tur"]
        if t == "paragraf":
            return yukseklik_tahmini(b["html"], W - 2 * YORUM_IC_X, b["boy"], 1.2) + .04 + 2 * YORUM_IC_Y
        if t == "altbaslik":
            return .34
        if t == "kartlar":
            return 1.28 if b["stil"] == "kpi" else .72
        if t == "not":
            return yukseklik_tahmini(b["html"], W, 8.5) + .02
        if t == "kpi_izgara":
            satir_n = math.ceil(len(b["ogeler"]) / b["sutun"])
            return satir_n * IZGARA_SATIR + (satir_n - 1) * .1
        if t == "kaynak":
            return yukseklik_tahmini(b["metin"], W, 7.5) + .02
        if t == "satir" and b.get("h"):
            return b["h"]
        return None

    def ciz(self):
        sl = self.sl
        # başlık şeridi: her slaytta aynı yer ve kalınlık
        kutu(sl, ML, MT, W, .46, R["DARK"], yuvarlak=.18)
        daire = sl.shapes.add_shape(MSO_SHAPE.OVAL, Inches(ML + .1), Inches(MT + .07), Inches(.32), Inches(.32))
        daire.fill.background()
        daire.line.color.rgb = rgb("#FFFFFF")
        daire.line.width = Pt(1.25)
        daire.shadow.inherit = False
        tf = daire.text_frame
        tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
        paragrafa_yaz(tf.paragraphs[0], tf, str(self.k["no"]), 10, "#FFFFFF", True, "c")
        tf.vertical_anchor = MSO_ANCHOR.MIDDLE
        metin_kutusu(sl, ML + .55, MT, W - .7, .46, self.k["baslik"], 15, "#FFFFFF", True, dikey="m", html=False)
        self.y = MT + .46 + .14

        bloklar = self.k["bloklar"]
        kaynaklar = [b for b in bloklar if b["tur"] == "kaynak"]
        self.kaynak = " · ".join(b["metin"] for b in kaynaklar)
        akis = [b for b in bloklar if b["tur"] not in ("kaynak", "ham")]   # ham: yalnızca Excel
        kaynak_h = sum(self._sabit_h(b) for b in kaynaklar)
        alt = SH - MB - kaynak_h - (.06 if kaynaklar else 0)
        bosluk = .1
        sabit = sum(self._sabit_h(b) or 0 for b in akis) + bosluk * max(len(akis) - 1, 0)
        esnek = [b for b in akis if self._sabit_h(b) is None]
        kalan = max(alt - self.y - sabit, .6 * len(esnek))
        top_ag = sum(b.get("agirlik", 1.0) for b in esnek) or 1
        for b in akis:
            h = self._sabit_h(b)
            if h is None:
                h = kalan * b.get("agirlik", 1.0) / top_ag
            if b.get("yapis"):           # bir önceki alt başlığın çizgisinden başla
                self.y -= bosluk + .04
            getattr(self, "_" + b["tur"])(b, self.y, h)
            self.y += h + bosluk
        ky = SH - MB - kaynak_h
        for b in kaynaklar:
            hh = self._sabit_h(b)
            metin_kutusu(sl, ML, ky, W, hh, "Kaynak: " + b["metin"], 7.5, R["MUTED"], italik=True, html=False)
            ky += hh

    # --- bloklar
    def _paragraf(self, b, y, h):
        metin_kutusu(self.sl, ML, y, W, h, b["html"], b["boy"], satir=1.12, dolgu=YORUM_DOLGU)

    def _altbaslik(self, b, y, h):
        metin_kutusu(self.sl, ML, y + .02, W, .26, b["metin"], 11.5, R["INK"], True, html=False)
        cizgi(self.sl, ML, y + .3, ML + W, y + .3, R["LINE"], 1)

    def _not(self, b, y, h):
        metin_kutusu(self.sl, ML, y, W, h, b["html"], 8.5, R["MUTED"])

    def _kartlar(self, b, y, h):
        og = b["ogeler"]
        n = len(og)
        ara = .12 if b["stil"] == "kpi" else .2
        kw = (W - ara * (n - 1)) / n
        for i, o in enumerate(og):
            x = ML + i * (kw + ara)
            if b["stil"] == "kpi":
                self._kpi_kart(o, x, y, kw, h)
            else:
                etiket, deger, not_ = o[:3]
                metin_kutusu(self.sl, x, y, kw, .22, etiket, 9, R["MUTED"], True)
                metin_kutusu(self.sl, x, y + .22, kw, .34, deger, 18, R["NAVY"], True)
                metin_kutusu(self.sl, x, y + .56, kw, h - .56, not_, 8, R["MUTED"])

    def _kpi_izgara(self, b, y, h):
        og, n = b["ogeler"], b["sutun"]
        ara_x, ara_y = .15, .1
        kw = (W - ara_x * (n - 1)) / n
        for i, (kpi, ust3, alt3) in enumerate(og):
            x = ML + (i % n) * (kw + ara_x)
            yy = y + (i // n) * (IZGARA_SATIR + ara_y)
            self._kpi_kart(kpi, x, yy, kw, KPI_H)
            ty = yy + KPI_H + .06
            tw = (kw - .1) / 2
            for j, (bas, liste) in enumerate((("En yüksek 3", ust3), ("En düşük 3", alt3))):
                satirlar = [[IZGARA_KISA.get(ad, ad), f'<b><span style="color:{rk}">{v}</span></b>']
                            for ad, v, rk in liste]
                tablo_ekle(self.sl, x + j * (tw + .1), ty, tw, IZGARA_SATIR - KPI_H - .05, [bas, ""], satirlar,
                           ["l", "r"], [2.05, 1], boy=TABLO_YAZI_MIN, sikistir=True)

    def _kpi_kart(self, o, x, y, kw, h):
        """KPI kartı: solda etiket/değer/not, sağda dikeyde ortalı kıvılcım grafiği."""
        etiket, deger, not_, seri, renk, secili = o
        kutu(self.sl, x, y, kw, h, R["PALE"] if secili else R["CARD"], yuvarlak=.08)
        if secili:
            kutu(self.sl, x, y, kw, .04, R["NAVY"], sekil=MSO_SHAPE.RECTANGLE)
        sp_w, sp_h = 2.8 / 2.54, 2.3 / 2.54          # kıvılcım grafiği: 2,8 × 2,3 cm
        tw = kw - sp_w - .12                          # soldaki metin sütunu
        metin_kutusu(self.sl, x + .08, y + .07, tw, .3, etiket, 7.5, R["MUTED"], True, satir=1.0)
        metin_kutusu(self.sl, x + .08, y + .38, tw, .3, deger, 14, renk, True)
        metin_kutusu(self.sl, x + .08, y + .7, tw, h - .74, not_, 6.5, R["MUTED"], satir=1.0)
        if seri is not None and len(seri) > 1:
            lo_, hi_ = float(min(seri)), float(max(seri))
            pay_ = (hi_ - lo_) * .08 or 1
            ch_ = cizgi_grafigi(self.sl, x + kw - sp_w, y + (h - sp_h) / 2, sp_w, sp_h, seri, renk,
                                rng=[lo_ - pay_, hi_ + pay_], ad=f"{duz(etiket)} (son 48 ay)")
            kitap_notu(ch_, f"{duz(etiket)}, son 48 ay", getattr(self, "kaynak", ""))

    def _grup_tablo(self, b, y, h):
        ust, alt, sat = b["ust"], b["alt"], b["satirlar"]
        n_bas = 2 if alt else 1                       # başlık satırı sayısı
        n_k = len(alt) if alt else sum(sp for _, sp in ust)
        n_s = len(sat) + n_bas
        h_tab = min(h, .42 * n_bas + .32 * len(sat))
        gf = self.sl.shapes.add_table(n_s, n_k, Inches(ML), Inches(y), Inches(W), Inches(h_tab))
        tbl = gf.table
        tblPr = tbl._tbl.tblPr
        tblPr.set("firstRow", "1")
        tblPr.set("bandRow", "0")
        sid = tblPr.find(qn("a:tableStyleId"))
        if sid is None:
            sid = tblPr.makeelement(qn("a:tableStyleId"), {})
            tblPr.append(sid)
        sid.text = "{2D5ABB26-0587-4C30-8999-92F81FD0307C}"
        gen = ([2.3] + [1.0 if (j - 1) % 4 < 2 else 1.05 for j in range(1, n_k)]) if alt else \
            ([2.9] + [1.0] * (n_k - 1))
        top = sum(gen)
        for j, g in enumerate(gen):
            tbl.columns[j].width = Inches(W * g / top)
        for i in range(n_bas):
            tbl.rows[i].height = Inches(.42)
        for i in range(n_bas, n_s):
            tbl.rows[i].height = Inches((h_tab - .42 * n_bas) / len(sat))

        def hucre(c, metin, boy, renk, kalin, dolgu, hiza, html=True):
            c.margin_left = c.margin_right = Inches(.04)
            c.margin_top = c.margin_bottom = Inches(.01)
            c.vertical_anchor = MSO_ANCHOR.MIDDLE
            if dolgu:
                c.fill.solid()
                c.fill.fore_color.rgb = rgb(dolgu)
            else:
                c.fill.background()
            tf = c.text_frame
            tf.word_wrap = True
            paragrafa_yaz(tf.paragraphs[0], tf, metin, boy, renk, kalin, hiza, 1.0, html=html)
            _hucre_kenar(c, "FFFFFF" if dolgu in (R["NAVY"], "#E7E6E6") else "D9D9D9", 9525)
        j = 0
        for metin, span in ust:
            c = tbl.cell(0, j)
            if span > 1:
                c.merge(tbl.cell(0, j + span - 1))
            hucre(c, metin, 9, "#FFFFFF", True, R["NAVY"], "c", html=False)
            j += span
        for j, metin in enumerate(alt or []):
            hucre(tbl.cell(1, j), metin, 7.5, R["INK"], True, "#E7E6E6", "c", html=False)
        for i, s_ in enumerate(sat, start=n_bas):
            for j, hc in enumerate(s_):
                metin, renk, dolgu = hc[:3]
                kalin = hc[3] if len(hc) > 3 else False
                if alt:
                    hucre(tbl.cell(i, j), metin, 8.5, renk or R["INK"], kalin, dolgu or ("#F2F2F2" if j == 0 else None),
                          "l" if j == 0 else "r", html=False)
                else:   # tek başlıklı tablo (ör. büyüme tahminleri): ortalı, ilk sütun gri
                    hucre(tbl.cell(i, j), metin, 9.5, renk or R["INK"], kalin, dolgu or ("#E7E6E6" if j == 0 else None),
                          "c", html=False)

    def _karolar(self, b, y, h):
        og, n = b["ogeler"], b["sutun"]
        satir_n = math.ceil(len(og) / n)
        ara = .08
        kw, kh = (W - ara * (n - 1)) / n, (h - ara * (satir_n - 1)) / satir_n
        for i, o in enumerate(og):
            x = ML + (i % n) * (kw + ara)
            yy = y + (i // n) * (kh + ara)
            s = kutu(self.sl, x, yy, kw, kh, o["dolgu"], cizgi=o.get("cerceve"), yuvarlak=.08)
            if o.get("cerceve"):
                s.line.width = Pt(1.5)
            metin_kutusu(self.sl, x + .1, yy + .05, kw - .2, .16, o["ust"], 6.5, R["INK"], True, hiza="r")
            metin_kutusu(self.sl, x + .1, yy + kh * .3, kw - .2, .22, o["ad"], 10, R["INK"])
            metin_kutusu(self.sl, x + .1, yy + kh - .4, kw * .5, .34, o["deger"], 15, R["INK"], True, dikey="b")
            metin_kutusu(self.sl, x + kw * .4, yy + kh - .4, kw * .6 - .1, .34, o["sag"], 11, R["INK"], True,
                         hiza="r", dikey="b")

    def _riskler(self, b, y, h):
        og, n = b["ogeler"], b["sutun"]
        satir_n = math.ceil(len(og) / n)
        ara = .1
        kw, kh = (W - ara * (n - 1)) / n, (h - ara * (satir_n - 1)) / satir_n
        for i, (bas, etk, mtn) in enumerate(og):
            x = ML + (i % n) * (kw + ara)
            yy = y + (i // n) * (kh + ara)
            firsat = etk == "Fırsat"
            kutu(self.sl, x, yy, kw, kh, "#F3F8F5" if firsat else R["CARD"], yuvarlak=.05)
            renk = "#2E6B4F" if firsat else R["NAVY"]
            et = kutu(self.sl, x + kw - .95, yy + .08, .85, .17, "#E3EFE9" if firsat else R["PALE"], yuvarlak=.2)
            tf = et.text_frame
            tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
            tf.vertical_anchor = MSO_ANCHOR.MIDDLE
            paragrafa_yaz(tf.paragraphs[0], tf, buyuk(etk), 6, renk, True, "c", html=False)
            metin_kutusu(self.sl, x + .1, yy + .07, kw - 1.1, .36,
                         f'<span style="color:{"#2E6B4F" if firsat else R["RED"]}">{i + 1:02d}</span> {bas}', 9,
                         R["INK"], True)
            metin_kutusu(self.sl, x + .1, yy + .45, kw - .2, kh - .5, mtn, 7.6, R["INK"], satir=1.1, html=False)

    def _bos_kutular(self, b, y, h):
        n, sut = b["n"], b["sutun"]
        satir_n = math.ceil(n / sut)
        ara = .1
        kw, kh = (W - ara * (sut - 1)) / sut, (h - ara * (satir_n - 1)) / satir_n
        for i in range(n):
            kutu(self.sl, ML + (i % sut) * (kw + ara), y + (i // sut) * (kh + ara), kw, kh, R["CARD"], yuvarlak=.05)

    def _satir(self, b, y, h):
        if b.get("genislik_cm"):        # sabit genişlikler: ilk kolon sola, son kolon sağa dayalı
            gen = [g / 2.54 for g in b["genislik_cm"]]
            ara = (W - sum(gen)) / max(len(gen) - 1, 1)
            x = ML
            for kol, g in zip(b["kolonlar"], gen):
                self._kolon(kol, x, y, g, h)
                x += g + ara
            return
        oran = b["oran"]
        ara = .25
        top = sum(oran)
        gen = [(W - ara * (len(oran) - 1)) * o / top for o in oran]
        x = ML
        for kol, g in zip(b["kolonlar"], gen):
            self._kolon(kol, x, y, g, h)
            x += g + ara

    def _kolon(self, kol, x, y, w, h):
        sabit_h = {"eyebrow": .24, "sub": .2, "baslik2": .34, "bosluk": None}

        def oh(o):
            t = o[0]
            if t == "eyebrow":                   # grafik başlığı: 11 punto, uzunsa iki satır
                return max(.3, yukseklik_tahmini(buyuk(duz(o[1])), w, GRAFIK_BASLIK, 1.1) + .06)
            if t in ("sub", "baslik2"):
                return sabit_h[t] if t != "sub" else yukseklik_tahmini(o[1], w, 8) + .02
            if t == "bosluk":
                return o[1]
            if t == "metin":
                if len(o) > 3 and o[3]:          # sabit yükseklik (inç)
                    return o[3]
                if not duz(o[1]).strip():
                    return .04
                if not _yorum_mu(o[1]):           # kalın tek satırlık başlık: kutusuz
                    return yukseklik_tahmini(o[1], w, o[2] if len(o) > 2 else 10.5, 1.2) + .04
                return yukseklik_tahmini(o[1], w - 2 * YORUM_IC_X, o[2] if len(o) > 2 else 10.5, 1.2) + .04 \
                    + 2 * YORUM_IC_Y
            if t == "buyuk":
                return .78 + (yukseklik_tahmini(o[3], w, 10.5, 1.2) if len(o) > 3 and o[3] else 0)
            return None
        sabit = sum(oh(o) or 0 for o in kol)
        esnek = [o for o in kol if oh(o) is None]
        eh = max(h - sabit, .5) / max(len(esnek), 1)
        yy = y
        veri_adi = self.k.get("baslik", "")
        for o in kol:
            hh = oh(o) or eh
            t = o[0]
            if t in ("eyebrow", "baslik2", "metin") and duz(o[1]).strip():
                veri_adi = duz(o[1]).strip()
            if t == "eyebrow":
                metin_kutusu(self.sl, x, yy, w, hh, buyuk(o[1]), GRAFIK_BASLIK, R["BLUE"], True, html=False,
                             satir=1.05)
            elif t == "sub":
                metin_kutusu(self.sl, x, yy, w, hh, o[1], 8, R["MUTED"])
            elif t == "baslik2":
                metin_kutusu(self.sl, x, yy, w, .26, o[1], 11, R["NAVY"], True, html=False)
                cizgi(self.sl, x, yy + .29, x + w, yy + .29, R["NAVY"], 1.5)
            elif t == "metin":   # ("metin", html, boy[, sabit_yükseklik_inç[, dikey_kaydırma_inç]])
                dy = o[4] if len(o) > 4 and o[4] else 0
                if duz(o[1]).strip():
                    metin_kutusu(self.sl, x, yy + dy, w, hh, o[1], o[2] if len(o) > 2 else 10.5, satir=1.12,
                                 dolgu=YORUM_DOLGU if _yorum_mu(o[1]) else None)
            elif t == "buyuk":
                metin_kutusu(self.sl, x, yy, w, .24, o[1], 10, R["INK"], True)
                metin_kutusu(self.sl, x, yy + .22, w, .52, o[2], 30, R["NAVY"], True)
                if len(o) > 3 and o[3]:
                    metin_kutusu(self.sl, x, yy + .78, w, hh - .78, o[3], 10.5, satir=1.15)
            elif t == "fig":
                grafik_ekle(self.sl, o[1], x, yy, w, hh, veri_adi=veri_adi, kaynak=getattr(self, "kaynak", ""))
            elif t == "tablo":
                tablo_ekle(self.sl, x, yy, w, hh, *o[1:])
            elif t == "harita":
                harita_ekle(self.sl, x, yy, w, hh, *o[1:])
            elif t == "haberler":
                haber_listesi(self.sl, x, yy, w, hh, o[1])
            elif t == "haber_tablosu":
                haber_tablosu(self.sl, x, yy, w, hh, o[1])
            elif t == "ic":   # iç satır: ("ic", [kolon, kolon…], oranlar[, genişlikler_cm (None: kalan)])
                ara = .15
                top = sum(o[2])
                xx = x
                sabit_gen = o[3] if len(o) > 3 and o[3] else None
                if sabit_gen:
                    kalan_w = w - ara * (len(o[1]) - 1) - sum(g / 2.54 for g in sabit_gen if g)
                    n_bos = sum(1 for g in sabit_gen if not g) or 1
                for k_i, (ik, io) in enumerate(zip(o[1], o[2])):
                    if sabit_gen:
                        ig = sabit_gen[k_i] / 2.54 if sabit_gen[k_i] else kalan_w / n_bos
                    else:
                        ig = (w - ara * (len(o[1]) - 1)) * io / top
                    self._kolon(ik, xx, yy, ig, hh)
                    xx += ig + ara
            yy += hh


# ---------------------------------------------------------------------------------------------- grafikler
def _renkler(marker_color, n) -> list:
    if marker_color is None:
        return [None] * n
    if isinstance(marker_color, str):
        return [marker_color] * n
    mc = list(marker_color)
    return (mc + [mc[-1]] * n)[:n] if mc else [None] * n


def _yazi_boyu(tr, yedek=10.5):
    try:
        return float(tr.textfont.size or yedek) * PX_PT
    except Exception:
        return yedek * PX_PT


def _ortak_eksen(ch, yazi=8.5, gizli_deger=True, ters=False, alt_etiket=True):
    ch.has_title = False
    ch.font.name = FONT
    ch.font.size = Pt(yazi)
    ch.font.color.rgb = rgb(R["INK"])
    try:
        va = ch.value_axis
        va.has_major_gridlines = False
        va.visible = not gizli_deger
        va.major_tick_mark = XL_TICK_MARK.NONE
        va.format.line.fill.background()
    except Exception:
        pass
    try:
        ca = ch.category_axis
        ca.major_tick_mark = XL_TICK_MARK.NONE
        ca.has_major_gridlines = False
        ca.format.line.color.rgb = rgb(R["LINE"])
        ca.tick_labels.font.size = Pt(yazi)
        ca.tick_labels.font.color.rgb = rgb(R["INK"])
        if alt_etiket:
            ca.tick_label_position = XL_TICK_LABEL_POSITION.LOW
        if ters:
            ca.reverse_order = True
    except Exception:
        pass


def _aralik(ch, rng):
    try:
        if rng and rng[0] is not None and rng[1] is not None and math.isfinite(float(rng[0])) \
                and math.isfinite(float(rng[1])):
            ch.value_axis.minimum_scale = float(rng[0])
            ch.value_axis.maximum_scale = float(rng[1])
    except Exception:
        pass


def _ters_cevirme(ser_el, i):
    """Serideki i. noktanın (c:dPt) negatif değerde rengini tersine çevirmesini kapatır."""
    for dpt in ser_el.findall(qn("c:dPt")):
        idx = dpt.find(qn("c:idx"))
        if idx is not None and idx.get("val") == str(i):
            if dpt.find(qn("c:invertIfNegative")) is None:
                el = dpt.makeelement(qn("c:invertIfNegative"), {"val": "0"})
                idx.addnext(el)
            return


def _temiz(v):
    return None if v is None or (isinstance(v, float) and math.isnan(v)) else float(v)


def _yatay_sol(kategoriler, w) -> float:
    """Yatay çubuk grafiğinde kategori adlarına ayrılan sol pay (grafik genişliğinin oranı)."""
    en_uzun_k = max(len(str(k)) for k in kategoriler)
    return min((en_uzun_k * EKSEN_YAZI * .5 / 72 + .12) / max(w, .5), .55)


def cubuk_grafigi(sl, x, y, w, h, kategoriler, seriler, yatay=False, yigin=False, bosluk=.3, ters=False,
                  rng=None, lejant=False, yazi=8.5, ekler=None, veri_adi="Değer", dikey_etiket=False, toplamlar=None):
    """seriler: [dict(ad, degerler, renkler, etiketler, etiket_boy)]. ekler: veri sayfasına eklenip sonra başka
    grafik türüne taşınacak seriler [dict(ad, degerler)] (ör. nokta serileri)."""
    ekler = ekler or []
    cd = CategoryChartData()
    if kategoriler and isinstance(kategoriler[0], tuple):   # iki katmanlı eksen: (dış, iç)
        dislar = list(dict.fromkeys(d for d, _ in kategoriler))
        for d in dislar:
            cat = cd.add_category(d)
            for d2, i2 in kategoriler:
                if d2 == d:
                    cat.add_sub_category(i2)
    else:
        cd.categories = kategoriler
    for s in seriler + ekler:
        cd.add_series(s.get("ad") or veri_adi or "Değer", [_temiz(v) for v in s["degerler"]])
    if toplamlar:
        cd.add_series("Toplam", [_temiz(v) for v in toplamlar["degerler"]])
    if yatay:
        tur = XL_CHART_TYPE.BAR_STACKED if yigin else XL_CHART_TYPE.BAR_CLUSTERED
    else:
        tur = XL_CHART_TYPE.COLUMN_STACKED if yigin else XL_CHART_TYPE.COLUMN_CLUSTERED
    gf = sl.shapes.add_chart(tur, Inches(x), Inches(y), Inches(w), Inches(h), cd)
    ch = gf.chart
    ch.has_legend = lejant
    if lejant:
        ch.legend.position = XL_LEGEND_POSITION.TOP
        ch.legend.include_in_layout = False
        ch.legend.font.size = Pt(yazi)
    pl = ch.plots[0]
    pl.gap_width = int(max(min(bosluk / max(1 - bosluk, .05) * 100, 400), 10))
    pl.overlap = 100 if yigin else (-5 if len(seriler) > 1 else 0)
    pl.vary_by_categories = False
    _ortak_eksen(ch, yazi, True, ters)
    tum = [float(v) for s in seriler + [e for e in ekler if not e.get("konum")] for v in s["degerler"]
           if v is not None and not (isinstance(v, float) and math.isnan(v))]
    if yigin and seriler:
        n_ = len(seriler[0]["degerler"])
        tum = [sum(float(s["degerler"][i] or 0) for s in seriler) for i in range(n_)] + [0.0]
    if tum and not yigin:
        lo, hi = min(min(tum), 0.0), max(max(tum), 0.0)
        aralik = (hi - lo) or 1.0
        en_uzun = max((len(e) for s in seriler for e in (s.get("etiketler") or []) if e), default=0)
        if yatay:
            # çizim alanı: kategori adlarının sağı (aşağıdaki elle yerleşimle aynı); etiket genişliği oranı kadar pay
            et_w = en_uzun * yazi / 72 * .6
            cizim_w = w * (1 - _yatay_sol(kategoriler, w) - .02) if kategoriler and not \
                isinstance(kategoriler[0], tuple) else w * .62
            f = min(et_w / max(cizim_w, .5), .55)
        else:
            f = .16 if en_uzun else .05
        pay = aralik * f / max(1 - f, .3)
        alt_ = lo - (pay if lo < 0 else 0)
        ust_ = hi + (pay if hi > 0 else 0)
        if yatay:   # iki yandaki etiket genişliklerine göre: çubuk + etiket çizim alanına sığsın
            def _gen(isaret):
                return max((len(e) for s in seriler for e, v in zip(s.get("etiketler") or [], s["degerler"])
                            if e and v is not None and not (isinstance(v, float) and math.isnan(v))
                            and (float(v) < 0) == isaret), default=0) * yazi / 72 * .62 / max(cizim_w, .5)
            a_n, a_p = _gen(True), _gen(False)
            kalan_ = max(1 - a_n - a_p, .2)
            R_ = aralik / kalan_
            alt_ = lo - (a_n * R_ if lo < 0 or a_n else 0)
            ust_ = hi + (a_p * R_ if hi > 0 or a_p else 0)
        else:       # dikey: sütun dışındaki etiketler (döndürülmüşse uzunlukları kadar) çizim alanına sığsın
            cizim_h = h * (.5 if kategoriler and isinstance(kategoriler[0], tuple) else .62)

            def _boy(isaret):
                en = 0.0
                for s in seriler:
                    dis = s.get("dis_noktalar", ())
                    for i, (e, v) in enumerate(zip(s.get("etiketler") or [], s["degerler"])):
                        if not e or v is None or (isinstance(v, float) and math.isnan(v)) or (float(v) < 0) != isaret:
                            continue
                        if s.get("dondur") and i not in dis:
                            continue                       # sütun içinde
                        b_ = s.get("etiket_boy", yazi)
                        en = max(en, len(e) * b_ * .55 / 72 + .06 if s.get("dondur") else b_ / 72 * 1.4)
                return en / max(cizim_h, .3)
            a_n, a_p = _boy(True), _boy(False)
            if a_n or a_p:
                R_ = aralik / max(1 - a_n - a_p, .25)
                alt_ = min(alt_, lo - a_n * R_) if lo < 0 else alt_
                ust_ = max(ust_, hi + a_p * R_) if hi > 0 else ust_
        rng = [alt_, ust_]
    _aralik(ch, rng)
    ch._eksen_araligi = rng
    if yatay:   # yatay çubuklarda bütün kategori adları tek satırda yazılsın (uygulama seyreltmesin)
        ca_ = ch.category_axis._element
        ch.category_axis.tick_labels.font.size = Pt(yazi)
        ca_.find(qn("c:txPr")).find(qn("a:bodyPr")).set("wrap", "none")
        # çizim alanı elle: solda en uzun kategori adı kadar yer (adlar tek satırda, hiçbiri atlanmaz)
        if kategoriler and not isinstance(kategoriler[0], tuple):
            sol = _yatay_sol(kategoriler, w)
            ust = .12 if lejant else .02
            pa = ch._chartSpace.chart.plotArea
            lay_ = pa.find(qn("c:layout"))
            if lay_ is None:
                lay_ = pa.makeelement(qn("c:layout"), {})
                pa.insert(0, lay_)
            for el in list(lay_):
                lay_.remove(el)
            ml = lay_.makeelement(qn("c:manualLayout"), {})
            for tag, val in (("c:layoutTarget", "inner"), ("c:xMode", "edge"), ("c:yMode", "edge"),
                             ("c:x", f"{sol:.4f}"), ("c:y", f"{ust:.4f}"), ("c:w", f"{1 - sol - .02:.4f}"),
                             ("c:h", f"{1 - ust - .02:.4f}")):
                e_ = ml.makeelement(qn(tag), {"val": val})
                ml.append(e_)
            lay_.append(ml)
        if ca_.find(qn("c:tickLblSkip")) is None:
            el_ = ca_.makeelement(qn("c:tickLblSkip"), {"val": "1"})
            nm_ = ca_.find(qn("c:noMultiLvlLbl"))
            if nm_ is not None:
                nm_.addprevious(el_)
            else:
                ca_.append(el_)
    if dikey_etiket:   # kategori etiketleri dikey (iki katmanlı eksende iç katman: yıllar)
        ca = ch.category_axis._element
        ch.category_axis.tick_labels.font.size = Pt(yazi)
        txPr = ca.find(qn("c:txPr"))
        txPr.find(qn("a:bodyPr")).set("rot", "-5400000")
        txPr.find(qn("a:bodyPr")).set("vert", "horz")
    # işaretli grafiklerde (ör. ortalama çizgisi) dış etiket işaretin altında kalmasın: sütun yeterince uzunsa
    # sütunun içinde, tabanda
    if not yigin and rng and rng[1] > rng[0]:
        uzun = w * .62 if yatay else h * .62
        for s in seriler:
            if not s.get("ic_uc") or s.get("dondur"):
                continue
            ic = set()
            for i, (v, et) in enumerate(zip(s["degerler"], s.get("etiketler") or [])):
                try:
                    if float(v) < 0:     # negatif: etiket sütunun dışında (kırmızı)
                        continue
                    boy_ = abs(float(v)) / (rng[1] - rng[0]) * uzun
                except (TypeError, ValueError):
                    continue
                gerek = (len(et) * s.get("etiket_boy", yazi) * .55 / 72 if yatay else s.get("etiket_boy", yazi) / 72) + .08
                if et and boy_ > gerek:
                    ic.add(i)
            s["ic_noktalar"] = ic
    # sütun içine (döndürülmüş) yazılan etiket sütuna sığmıyorsa sütunun dışına, koyu renkle
    if not yigin and not yatay and rng and rng[1] > rng[0]:
        cizim_h = h * .62                       # çizim alanı yüksekliği (kategori adları ve lejant hariç, yaklaşık)
        for s in seriler:
            if not s.get("dondur"):
                continue
            dis = set(s.get("dis_noktalar", ()))
            renkler_et = list(s.get("etiket_renkler") or [None] * len(s["degerler"]))
            for i, (v, et) in enumerate(zip(s["degerler"], s.get("etiketler") or [])):
                if not et or v is None or i in dis:
                    continue
                try:
                    boy_ = abs(float(v)) / (rng[1] - rng[0]) * cizim_h
                except (TypeError, ValueError):
                    continue
                if boy_ < len(et) * s.get("etiket_boy", yazi) * .55 / 72 + .06:
                    dis.add(i)
                    renkler_et[i] = renkler_et[i] or R["INK"]
            s["dis_noktalar"], s["etiket_renkler"] = dis, renkler_et
    for s, ser in zip(seriler, pl.series):
        ser.invert_if_negative = False
        rk = s.get("renkler") or [None] * len(s["degerler"])
        tek = len(set(rk)) == 1 and rk[0]
        pozitif = [r_ for r_, v in zip(rk, s["degerler"]) if r_ and v is not None and not
                   (isinstance(v, float) and math.isnan(v)) and float(v) >= 0]
        sik = (pozitif[0] if pozitif else max(set(r_ for r_ in rk if r_), key=rk.count)) if any(rk) else None
        if tek or sik:   # seri rengi (lejant da bunu gösterir); noktalar ayrıca boyanır
            ser.format.fill.solid()
            ser.format.fill.fore_color.rgb = rgb(tek or sik)
        for i, v in enumerate(s["degerler"]):
            pt = ser.points[i]
            if not tek and rk[i]:
                pt.format.fill.solid()
                pt.format.fill.fore_color.rgb = rgb(rk[i])
                _ters_cevirme(ser._element, i)
            et = (s.get("etiketler") or [None] * len(s["degerler"]))[i]
            ic_ = yigin or (s.get("dondur") and i not in s.get("dis_noktalar", ())) or \
                (s.get("ic_uc") and i in s.get("ic_noktalar", ()))
            if et and ic_ and not (s.get("etiket_renkler") or [None] * len(s["degerler"]))[i]:
                zemin = rk[i] or sik or R["NAVY"]
                yz_ = _parlaklik(s.get("etiket_renk", R["INK"]))
                if _parlaklik(zemin) > .62 and yz_ > .62:
                    s.setdefault("etiket_renkler", [None] * len(s["degerler"]))
                    s["etiket_renkler"][i] = R["INK"]     # açık renkli sütunda beyaz yazı okunmaz
                elif _parlaklik(zemin) < .5 and yz_ < .5:
                    s.setdefault("etiket_renkler", [None] * len(s["degerler"]))
                    s["etiket_renkler"][i] = "#FFFFFF"    # koyu sütunda koyu yazı okunmaz
            if et:
                et = et.replace(" ", "\u00a0")
                dl = pt.data_label
                tf = dl.text_frame
                tf.text = et
                tf._txBody.find(qn("a:bodyPr")).set("wrap", "none")
                for p in tf.paragraphs:
                    for r_ in p.runs:
                        r_.font.size = Pt(s.get("etiket_boy", yazi))
                        r_.font.color.rgb = rgb((s.get("etiket_renkler") or [None] * len(s["degerler"]))[i]
                                                or s.get("etiket_renk", R["INK"]))
                        r_.font.name = FONT
                if s.get("dondur"):         # tabanda, 90° sola döndürülmüş (dikey) etiket
                    tf._txBody.find(qn("a:bodyPr")).set("rot", "-5400000")
                    tf._txBody.find(qn("a:bodyPr")).set("vert", "horz")
                    dl.position = (XL_LABEL_POSITION.OUTSIDE_END if i in s.get("dis_noktalar", ())
                                   else XL_LABEL_POSITION.INSIDE_BASE)
                elif s.get("ic_uc") and i in s.get("ic_noktalar", ()):
                    dl.position = XL_LABEL_POSITION.INSIDE_BASE   # işaret (ortalama) sütunun ucuna yakın olabilir
                else:
                    dl.position = XL_LABEL_POSITION.CENTER if yigin else XL_LABEL_POSITION.OUTSIDE_END
    if toplamlar:
        plotArea = ch._chartSpace.chart.plotArea
        bar = plotArea.find(qn("c:barChart"))
        toplam_etiketleri(plotArea, bar.findall(qn("c:ser"))[-1], toplamlar["etiketler"], yazi + .5)
    return ch


def toplam_etiketleri(plotArea, ser_el, etiketler, yazi):
    """Yığılmış sütunların toplamları: veri sayfasındaki 'Toplam' serisi görünmez bir çizgiye çevrilir ve değerleri
    sütunların üstüne etiket olarak yazılır (birincil eksende)."""
    bar = ser_el.getparent()
    eksenler = [a.get("val") for a in bar.findall(qn("c:axId"))]
    bar.remove(ser_el)
    for tag in ("c:invertIfNegative", "c:shape", "c:dLbls", "c:spPr", "c:dPt"):
        for el in ser_el.findall(qn(tag)):
            ser_el.remove(el)
    E = lambda tag, **a: plotArea.makeelement(qn(tag), {k: str(v) for k, v in a.items()})  # noqa: E731
    spPr = E("c:spPr")
    ln = spPr.makeelement(qn("a:ln"), {})
    ln.append(ln.makeelement(qn("a:noFill"), {}))
    spPr.append(ln)
    tx = ser_el.find(qn("c:tx"))
    (tx if tx is not None else ser_el.find(qn("c:order"))).addnext(spPr)
    marker = E("c:marker")
    marker.append(E("c:symbol", val="none"))
    spPr.addnext(marker)
    dLbls = E("c:dLbls")
    for i, et in enumerate(etiketler):
        if not et:
            continue
        d = E("c:dLbl")
        d.append(E("c:idx", val=i))
        txx = E("c:tx")
        rich = E("c:rich")
        rich.append(rich.makeelement(qn("a:bodyPr"), {"wrap": "none"}))
        rich.append(rich.makeelement(qn("a:lstStyle"), {}))
        ap = rich.makeelement(qn("a:p"), {})
        ar = ap.makeelement(qn("a:r"), {})
        rpr = ar.makeelement(qn("a:rPr"), {"lang": "tr-TR", "sz": str(int(yazi * 100)), "b": "1"})
        rf = rpr.makeelement(qn("a:solidFill"), {})
        rf.append(rf.makeelement(qn("a:srgbClr"), {"val": R["INK"].lstrip("#")}))
        rpr.append(rf)
        ar.append(rpr)
        at = ar.makeelement(qn("a:t"), {})
        at.text = et
        ar.append(at)
        ap.append(ar)
        rich.append(ap)
        txx.append(rich)
        d.append(txx)
        d.append(E("c:dLblPos", val="t"))
        for tag in ("c:showLegendKey", "c:showVal", "c:showCatName", "c:showSerName", "c:showPercent",
                    "c:showBubbleSize"):
            d.append(E(tag, val=1 if tag == "c:showVal" else 0))
        dLbls.append(d)
    for tag in ("c:showLegendKey", "c:showVal", "c:showCatName", "c:showSerName", "c:showPercent",
                "c:showBubbleSize"):
        dLbls.append(E(tag, val=0))
    marker.addnext(dLbls)
    ser_el.append(E("c:smooth", val=0))
    line = E("c:lineChart")
    line.append(E("c:grouping", val="standard"))
    line.append(E("c:varyColors", val=0))
    line.append(ser_el)
    line.append(E("c:marker", val=1))
    for a in eksenler:
        line.append(E("c:axId", val=a))
    bar.addnext(line)     # çubukların hemen ardından (lejant sırası seri sırasıyla aynı kalsın)
    # lejantta görünmesin
    leg = plotArea.getparent().find(qn("c:legend"))
    if leg is not None:
        idx = ser_el.find(qn("c:idx")).get("val")
        le = leg.makeelement(qn("c:legendEntry"), {})
        le.append(leg.makeelement(qn("c:idx"), {"val": idx}))
        le.append(leg.makeelement(qn("c:delete"), {"val": "1"}))
        lp = leg.find(qn("c:legendPos"))
        if lp is not None:
            lp.addnext(le)
        else:
            leg.insert(0, le)


def cizgi_grafigi(sl, x, y, w, h, degerler, renk, kategoriler=None, etiketler=None, alan=False, rng=None,
                  eksen=False, yazi=8, isaret=False, ad="Değer"):
    v = [None if d is None or (isinstance(d, float) and math.isnan(d)) else float(d) for d in degerler]
    cd = CategoryChartData()
    cd.categories = kategoriler or [str(i + 1) for i in range(len(v))]
    cd.add_series(ad or "Değer", v)
    tur = XL_CHART_TYPE.AREA if alan else (XL_CHART_TYPE.LINE_MARKERS if isaret else XL_CHART_TYPE.LINE)
    gf = sl.shapes.add_chart(tur, Inches(x), Inches(y), Inches(w), Inches(h), cd)
    ch = gf.chart
    ch.has_legend = False
    _ortak_eksen(ch, yazi, not eksen, alt_etiket=False)
    if not eksen:
        try:
            ch.category_axis.visible = False
        except Exception:
            pass
    _aralik(ch, rng)
    ser = ch.plots[0].series[0]
    if alan:
        ser.format.fill.solid()
        ser.format.fill.fore_color.rgb = rgb("#E9EDF5")
        ser.format.line.color.rgb = rgb(renk)
        ser.format.line.width = Pt(1.75)
    else:
        ser.format.line.color.rgb = rgb(renk)
        ser.format.line.width = Pt(1.25 if not isaret else 1.75)
        ser.smooth = False
        if isaret:
            ser.marker.style = XL_MARKER_STYLE.CIRCLE
            ser.marker.size = 5
            ser.marker.format.fill.solid()
            ser.marker.format.fill.fore_color.rgb = rgb(renk)
            ser.marker.format.line.color.rgb = rgb(renk)
        else:
            ser.marker.style = XL_MARKER_STYLE.NONE
    if etiketler:
        for i, et in enumerate(etiketler):
            if et:
                dl = ser.points[i].data_label
                dl.text_frame.text = et
                dl.text_frame._txBody.find(qn("a:bodyPr")).set("wrap", "none")
                for p in dl.text_frame.paragraphs:
                    for r_ in p.runs:
                        r_.font.size = Pt(yazi)
                        r_.font.color.rgb = rgb(renk)
                dl.position = XL_LABEL_POSITION.ABOVE
    return ch


def _renk_el(E, renk):
    sf = E("a:solidFill")
    sf.append(sf.makeelement(qn("a:srgbClr"), {"val": renk.lstrip("#").upper()[:6]}))
    return sf


def _isaret_spPr(E, renk, sembol="diamond", boyut=7):
    """Çizgisiz, yalnızca işaretli seri biçimi: (spPr, marker). sembol: diamond, circle, dash (yatay çizgi) …"""
    spPr = E("c:spPr")
    ln = spPr.makeelement(qn("a:ln"), {})
    ln.append(ln.makeelement(qn("a:noFill"), {}))
    spPr.append(ln)
    marker = E("c:marker")
    marker.append(E("c:symbol", val=sembol))
    marker.append(E("c:size", val=boyut))
    m = E("c:spPr")
    m.append(_renk_el(lambda t: m.makeelement(qn(t), {}), renk))
    mln = m.makeelement(qn("a:ln"), {})
    mln.append(_renk_el(lambda t: mln.makeelement(qn(t), {}), renk))
    m.append(mln)
    marker.append(m)
    return spPr, marker


def noktalari_ekle_dikey(ch, n_nokta, renkler, semboller=None):
    """Çubuk grafiğindeki son n_nokta seriyi, aynı eksenleri kullanan yalnızca işaretli çizgi serisine taşır."""
    plotArea = ch._chartSpace.chart.plotArea
    bar = plotArea.find(qn("c:barChart"))
    E = lambda tag, **a: plotArea.makeelement(qn(tag), {k: str(v) for k, v in a.items()})
    sers = bar.findall(qn("c:ser"))[-n_nokta:]
    eksen = [el.get("val") for el in bar.findall(qn("c:axId"))]
    line = E("c:lineChart")
    line.append(E("c:grouping", val="standard"))
    line.append(E("c:varyColors", val=0))
    semboller = semboller or [("diamond", 7)] * len(sers)
    for ser_el, renk, (smb, byt) in zip(sers, renkler, semboller):
        bar.remove(ser_el)
        for tag in ("c:invertIfNegative", "c:shape", "c:dLbls", "c:dPt", "c:spPr", "c:pictureOptions"):
            for el in ser_el.findall(qn(tag)):
                ser_el.remove(el)
        spPr, marker = _isaret_spPr(E, renk, smb, byt)
        tx = ser_el.find(qn("c:tx"))
        (tx if tx is not None else ser_el.find(qn("c:order"))).addnext(spPr)
        spPr.addnext(marker)
        ser_el.append(E("c:smooth", val=0))
        line.append(ser_el)
    line.append(E("c:marker", val=1))
    for a in eksen:
        line.append(E("c:axId", val=a))
    bar.addnext(line)


def noktalari_ekle_yatay(ch, n_kat, renk, eksen_araligi):
    """Yatay çubuk grafiğinde: son iki seri (nokta değerleri, konumlar) XY dağılım serisine taşınır; nokta her
    kategorinin ortasına (konum = sıra + 0,5) gelir. Dağılım eksenleri gizlidir, değer ekseni çubuklarınkiyle aynıdır."""
    plotArea = ch._chartSpace.chart.plotArea
    bar = plotArea.find(qn("c:barChart"))
    E = lambda tag, **a: plotArea.makeelement(qn(tag), {k: str(v) for k, v in a.items()})
    s_deg, s_kon = bar.findall(qn("c:ser"))[-2:]
    bar.remove(s_deg)
    bar.remove(s_kon)
    ser = E("c:ser")
    for tag in ("c:idx", "c:order", "c:tx"):
        el = s_deg.find(qn(tag))
        if el is not None:
            ser.append(el)
    spPr, marker = _isaret_spPr(E, renk)
    ser.append(spPr)
    ser.append(marker)
    xv, yv = E("c:xVal"), E("c:yVal")
    xv.append(s_deg.find(qn("c:val")).find(qn("c:numRef")))
    yv.append(s_kon.find(qn("c:val")).find(qn("c:numRef")))
    ser.append(xv)
    ser.append(yv)
    ser.append(E("c:smooth", val=0))
    sc = E("c:scatterChart")
    sc.append(E("c:scatterStyle", val="lineMarker"))
    sc.append(E("c:varyColors", val=0))
    sc.append(ser)
    sc.append(E("c:axId", val=60010))
    sc.append(E("c:axId", val=60020))
    bar.addnext(sc)
    son = plotArea.findall(qn("c:valAx"))[-1]

    def eksen(ax_id, pos, cross, lo, hi, crosses):
        a = E("c:valAx")
        a.append(E("c:axId", val=ax_id))
        scl = E("c:scaling")
        scl.append(E("c:orientation", val="minMax"))
        scl.append(E("c:max", val=round(hi, 4)))
        scl.append(E("c:min", val=round(lo, 4)))
        a.append(scl)
        a.append(E("c:delete", val=1))
        a.append(E("c:axPos", val=pos))
        a.append(E("c:numFmt", formatCode="General", sourceLinked=0))
        a.append(E("c:majorTickMark", val="none"))
        a.append(E("c:minorTickMark", val="none"))
        a.append(E("c:tickLblPos", val="none"))
        a.append(E("c:crossAx", val=cross))
        a.append(E("c:crosses", val=crosses))
        a.append(E("c:crossBetween", val="midCat"))
        return a
    lo, hi = eksen_araligi
    ax_x = eksen(60010, "b", 60020, lo, hi, "autoZero")
    ax_y = eksen(60020, "r", 60010, 0, n_kat, "max")
    son.addnext(ax_x)
    ax_x.addnext(ax_y)


def coklu_cizgi_grafigi(sl, x, y, w, h, kategoriler, seriler, yazi=8, son_etiket=True, veri_adi="Değer",
                        eksen_gizli=False, rng=None, lejant=True, dikey_etiket=False):
    """Birden çok çizgi serisi (kesikli/düz, kalınlık) — ör. KKO, 12 aylık ortalama, 10 yıllık ortalama."""
    from pptx.enum.dml import MSO_LINE_DASH_STYLE
    cd = CategoryChartData()
    cd.categories = kategoriler
    for s in seriler:
        cd.add_series(s.get("ad") or veri_adi, [_temiz(v) for v in s["degerler"]])
    gf = sl.shapes.add_chart(XL_CHART_TYPE.LINE, Inches(x), Inches(y), Inches(w), Inches(h), cd)
    ch = gf.chart
    ch.has_legend = lejant
    if lejant:
        ch.legend.position = XL_LEGEND_POSITION.TOP
        ch.legend.include_in_layout = False
        ch.legend.font.size = Pt(yazi)
    _ortak_eksen(ch, yazi, eksen_gizli, alt_etiket=eksen_gizli)
    tum = [_temiz(v) for s in seriler for v in s["degerler"]]
    tum = [v for v in tum if v is not None]
    va = ch.value_axis
    if rng:
        va.minimum_scale, va.maximum_scale = float(rng[0]), float(rng[1])
    else:
        va.minimum_scale, va.maximum_scale = math.floor(min(tum) - 2), math.ceil(max(tum) + 2)
    va.has_major_gridlines = not eksen_gizli
    if not eksen_gizli:
        va.major_gridlines.format.line.color.rgb = rgb("#E7E6E6")
    va.tick_labels.font.size = Pt(yazi)
    va.tick_labels.number_format = '"%"0'
    va.tick_labels.number_format_is_linked = False
    ca = ch.category_axis._element
    if dikey_etiket:   # kategori (tarih) etiketleri dikey
        txPr = ca.find(qn("c:txPr"))
        if txPr is None:
            ch.category_axis.tick_labels.font.size = Pt(yazi)
            txPr = ca.find(qn("c:txPr"))
        txPr.find(qn("a:bodyPr")).set("rot", "-5400000")
        txPr.find(qn("a:bodyPr")).set("vert", "horz")
    adim = max(len(kategoriler) // (20 if dikey_etiket else 10), 1)
    for tag in ("c:tickLblSkip", "c:tickMarkSkip"):
        el = ca.makeelement(qn(tag), {"val": str(adim)})
        ca.append(el)
    for s, ser in zip(seriler, ch.plots[0].series):
        ser.smooth = bool(s.get("yumusak"))
        ser.marker.style = XL_MARKER_STYLE.NONE
        ser.format.line.color.rgb = rgb(s.get("renk", R["NAVY"]))
        ser.format.line.width = Pt(s.get("kalinlik", 1.75))
        if s.get("kesik"):
            ser.format.line.dash_style = MSO_LINE_DASH_STYLE.DASH
        if s.get("cizgisiz"):       # yalnızca nokta (ör. 2026 dönem ve son ay değerleri)
            ser.format.line.fill.background()
        if s.get("isaret"):
            ser.marker.style = XL_MARKER_STYLE.CIRCLE
            ser.marker.size = 5
            ser.marker.format.fill.solid()
            ser.marker.format.fill.fore_color.rgb = rgb(s.get("renk", R["NAVY"]))
            ser.marker.format.line.color.rgb = rgb(s.get("renk", R["NAVY"]))
        for i, et in enumerate(s.get("etiketler") or []):
            if et:
                dl = ser.points[i].data_label
                dl.text_frame.text = et
                dl.text_frame._txBody.find(qn("a:bodyPr")).set("wrap", "none")
                for p in dl.text_frame.paragraphs:
                    for r_ in p.runs:
                        r_.font.size = Pt(yazi)
                        r_.font.color.rgb = rgb(s.get("renk", R["NAVY"]))
                # serinin son değeri sağa; dip noktaları (komşularından düşük) alta, diğerleri üste: çizgiye binmesin
                vv = [_temiz(v) for v in s["degerler"]]
                komsu = [vv[j] for j in (i - 1, i + 1) if 0 <= j < len(vv) and vv[j] is not None]
                onc = vv[i - 1] if i > 0 else None
                son_ = vv[i + 1] if i + 1 < len(vv) else None
                if i == len(vv) - 1 or son_ is None and onc is not None:
                    dl.position = XL_LABEL_POSITION.RIGHT        # son nokta: sağda boşluk var
                elif vv[i] is None or not komsu:
                    dl.position = XL_LABEL_POSITION.ABOVE
                elif vv[i] < min(komsu):
                    dl.position = XL_LABEL_POSITION.BELOW        # dip
                elif vv[i] > max(komsu):
                    dl.position = XL_LABEL_POSITION.ABOVE        # tepe
                elif onc is None or son_ is None:
                    dl.position = XL_LABEL_POSITION.LEFT if onc is None else XL_LABEL_POSITION.RIGHT
                elif onc < vv[i] < son_:
                    dl.position = XL_LABEL_POSITION.LEFT         # yükselen: çizgi solda aşağıda, sağda yukarıda
                else:
                    dl.position = XL_LABEL_POSITION.RIGHT        # düşen: çizgi solda yukarıda, sağda aşağıda
    if son_etiket:
        ser = ch.plots[0].series[0]
        v0 = [_temiz(v) for v in seriler[0]["degerler"]]
        i = max(i for i, v in enumerate(v0) if v is not None)
        dl = ser.points[i].data_label
        dl.text_frame.text = "%" + f"{v0[i]:.1f}".replace(".", ",")
        dl.text_frame._txBody.find(qn("a:bodyPr")).set("wrap", "none")
        for p in dl.text_frame.paragraphs:
            for r_ in p.runs:
                r_.font.size = Pt(yazi + .5)
                r_.font.bold = True
                r_.font.color.rgb = rgb(seriler[0].get("renk", R["NAVY"]))
        dl.position = XL_LABEL_POSITION.RIGHT
    return ch


def pasta_grafigi(sl, x, y, w, h, kategoriler, degerler, renkler, ad="Değer", yazi=9):
    """Pasta grafiği: dilim renkleri, yüzde etiketleri, sağda lejant."""
    cd = CategoryChartData()
    cd.categories = kategoriler
    cd.add_series(ad, [_temiz(v) for v in degerler])
    gf = sl.shapes.add_chart(XL_CHART_TYPE.PIE, Inches(x), Inches(y), Inches(w), Inches(h), cd)
    ch = gf.chart
    ch.has_title = False
    ch.font.name, ch.font.size = FONT, Pt(yazi)
    ch.has_legend = True
    ch.legend.position = XL_LEGEND_POSITION.RIGHT
    ch.legend.include_in_layout = False
    ch.legend.font.size = Pt(yazi - .5)
    pl = ch.plots[0]
    pl.vary_by_categories = True
    pl.has_data_labels = True
    dl = pl.data_labels
    dl.show_percentage, dl.show_value, dl.show_category_name = False, False, False
    dl.font.size, dl.font.color.rgb = Pt(yazi), rgb("#FFFFFF")
    ser = pl.series[0]
    top = sum(_temiz(v) or 0 for v in degerler) or 1
    for i, r_ in enumerate(renkler):
        pt = ser.points[i]
        pt.format.fill.solid()
        pt.format.fill.fore_color.rgb = rgb(r_ or R["NAVY"])
        pt.format.line.color.rgb = rgb("#FFFFFF")
        pay = (_temiz(degerler[i]) or 0) / top * 100
        if pay >= 3:   # Türkçe biçim (%43,4); küçük dilimlerde etiket yok
            d_ = pt.data_label
            d_.text_frame.text = "%" + f"{pay:.1f}".replace(".", ",")
            d_.text_frame._txBody.find(qn("a:bodyPr")).set("wrap", "none")
            for p in d_.text_frame.paragraphs:
                for r2 in p.runs:
                    r2.font.size, r2.font.color.rgb, r2.font.bold = Pt(yazi), rgb("#FFFFFF"), True
            d_.position = XL_LABEL_POSITION.INSIDE_END
    return ch


def xy_grafigi(sl, x, y, w, h, seriler, x_ad, y_ad, x_rng, y_rng, cizgiler=(), yazi=8, y_log=False):
    from pptx.enum.dml import MSO_LINE_DASH_STYLE
    """Dağılım (XY) grafiği: seriler [dict(ad, xs, ys, etiketler, renk)], her noktanın etiketi (ör. sektör adı)
    noktanın yanına yazılır. cizgiler [(x0, y0, x1, y1)]: kesikli eşik çizgileri (ör. 1 düzeyi)."""
    cd = XyChartData()
    for s_ in seriler:
        sr = cd.add_series(s_["ad"])
        for a, b in zip(s_["xs"], s_["ys"]):
            sr.add_data_point(a, b)
    for i, (x0, y0, x1, y1) in enumerate(cizgiler):
        sr = cd.add_series(f"Eşik {i + 1}")
        sr.add_data_point(x0, y0)
        sr.add_data_point(x1, y1)
    gf = sl.shapes.add_chart(XL_CHART_TYPE.XY_SCATTER, Inches(x), Inches(y), Inches(w), Inches(h), cd)
    ch = gf.chart
    ch.has_title = False
    ch.font.name, ch.font.size = FONT, Pt(yazi)
    ch.has_legend = True
    ch.legend.position = XL_LEGEND_POSITION.BOTTOM
    ch.legend.include_in_layout = False
    ch.legend.font.size = Pt(yazi)
    pl = ch.plots[0]
    for i, s_ in enumerate(seriler):
        ser = pl.series[i]
        ser.format.line.fill.background()
        ser.marker.style = XL_MARKER_STYLE.CIRCLE
        ser.marker.size = 8
        ser.marker.format.fill.solid()
        ser.marker.format.fill.fore_color.rgb = rgb(s_["renk"])
        ser.marker.format.line.color.rgb = rgb("#FFFFFF")
        for j, et in enumerate(s_.get("etiketler") or []):
            d_ = ser.points[j].data_label
            d_.text_frame.text = et
            d_.text_frame._txBody.find(qn("a:bodyPr")).set("wrap", "none")
            for p_ in d_.text_frame.paragraphs:
                for r_ in p_.runs:
                    r_.font.size, r_.font.color.rgb = Pt(yazi - .5), rgb(R["INK"])
            kn = (s_.get("konumlar") or [""] * (j + 1))[j] or "middle right"
            d_.position = (XL_LABEL_POSITION.LEFT if kn.endswith("left") else XL_LABEL_POSITION.ABOVE
                           if kn.startswith("top") else XL_LABEL_POSITION.BELOW if kn.startswith("bottom")
                           else XL_LABEL_POSITION.RIGHT)
    for k in range(len(cizgiler)):
        ser = pl.series[len(seriler) + k]
        ser.marker.style = XL_MARKER_STYLE.NONE
        ser.format.line.color.rgb = rgb(R["MUTED"])
        ser.format.line.width = Pt(1)
        ser.format.line.dash_style = MSO_LINE_DASH_STYLE.DASH
        ser.smooth = False
        # eşik serileri lejantta görünmez
        leg = ch.legend._element
        le = leg.makeelement(qn("c:legendEntry"), {})
        idx = le.makeelement(qn("c:idx"), {"val": str(len(seriler) + k)})
        de = le.makeelement(qn("c:delete"), {"val": "1"})
        le.append(idx)
        le.append(de)
        leg.insert(1, le)
    for eks, ad, rng in ((ch.category_axis, x_ad, x_rng), (ch.value_axis, y_ad, y_rng)):
        eks.minimum_scale, eks.maximum_scale = rng
        eks.has_major_gridlines = False
        eks.tick_labels.font.size = Pt(yazi)
        eks.tick_labels.number_format, eks.tick_labels.number_format_is_linked = "0.0", False
        eks.format.line.color.rgb = rgb("#BFBFBF")
        eks.has_title = True
        eks.axis_title.text_frame.text = ad
        for p_ in eks.axis_title.text_frame.paragraphs:
            for r_ in p_.runs:
                r_.font.size, r_.font.bold, r_.font.color.rgb = Pt(yazi), False, rgb(R["INK"])
    if y_log:
        sc = ch.value_axis._element.find(qn("c:scaling"))
        lb = sc.makeelement(qn("c:logBase"), {"val": "2"})   # işaretler 0,5 · 1 · 2
        sc.insert(0, lb)
    return ch


def kitap_notu(ch, veri_adi: str, kaynak: str):
    """Grafiğin gömülü Excel sayfasına verinin adını ve kaynağını yazar (A1: başlık, verinin altında not)."""
    try:
        from openpyxl import load_workbook
        wb_ = ch.part.chart_workbook
        xp = wb_.xlsx_part
        if xp is None:
            return
        kitap = load_workbook(io.BytesIO(xp.blob))
        ws = kitap.worksheets[0]
        if not ws["A1"].value:
            ws["A1"] = "Kategori"
        n = ws.max_row
        ws.cell(row=n + 2, column=1, value="Veri")
        ws.cell(row=n + 2, column=2, value=veri_adi or "")
        ws.cell(row=n + 3, column=1, value="Kaynak")
        ws.cell(row=n + 3, column=2, value=kaynak or "")
        ws.column_dimensions["A"].width = 28
        b = io.BytesIO()
        kitap.save(b)
        wb_.update_from_xlsx_blob(b.getvalue())
    except Exception:
        pass


def karma_grafik(sl, x, y, w, h, kategoriler, seriler, cizgi_s, yazi=8.5, deger_ekseni=False, toplamlar=None):
    """Yığılmış sütun + çizgi (ikincil eksen) tek bir PowerPoint grafiği. Tüm seriler aynı veri sayfasındadır;
    çizgi serisi çubuk grafiğinden alınıp ikincil eksenli bir çizgi grafiğine taşınır."""
    # sıra: çubuklar, (toplam), çizgi; lejant girişleri her uygulamada seri sırasıyla eşleşsin
    tum = seriler + ([dict(ad="Toplam", degerler=toplamlar["degerler"])] if toplamlar else []) \
        + [dict(ad=cizgi_s["ad"], degerler=cizgi_s["degerler"])]
    cd = CategoryChartData()
    cd.categories = kategoriler
    for s in tum:
        cd.add_series(s["ad"] or " ", [_temiz(v) for v in s["degerler"]])
    gf = sl.shapes.add_chart(XL_CHART_TYPE.COLUMN_STACKED, Inches(x), Inches(y), Inches(w), Inches(h), cd)
    ch = gf.chart
    ch.has_legend = True
    ch.legend.position = XL_LEGEND_POSITION.TOP
    ch.legend.include_in_layout = False
    ch.legend.font.size = Pt(yazi)
    pl = ch.plots[0]
    pl.gap_width, pl.overlap = 55, 100
    _ortak_eksen(ch, yazi, not deger_ekseni)
    if deger_ekseni:     # sütunların değer ekseni solda, yazılı
        va = ch.value_axis
        va.tick_label_position = XL_TICK_LABEL_POSITION.NEXT_TO_AXIS
        va.tick_labels.font.size = Pt(EKSEN_YAZI)
        va.tick_labels.font.color.rgb = rgb(R["MUTED"])
        va.format.line.color.rgb = rgb(R["LINE"])
    # eksen veriye göre: en uzun sütun yüksekliğin %72'si (üstteki bant çizgi ve etiketleri için)
    yigin_top = [sum(float(s["degerler"][i] or 0) for s in seriler) for i in range(len(kategoriler))]
    ust_c = max([v for v in yigin_top if math.isfinite(v)] or [0])
    ch.value_axis.minimum_scale = 0
    if ust_c > 0:     # en uzun sütun yüksekliğin %72'si: üstündeki toplam etiketi çizgi bandına değmesin
        ch.value_axis.maximum_scale = ust_c / .72
    # dilime sığmayan (çok ince) dilim etiketleri yazılmaz
    cizim_h = h * .72
    for s in seriler:
        if s.get("etiketler") and ust_c > 0:
            s["etiketler"] = [e if e and v is not None and float(v) / (ust_c / .72) * cizim_h >= yazi / 72 * 1.2
                              else "" for e, v in zip(s["etiketler"], s["degerler"])]
    for s, ser in zip(seriler, pl.series):
        ser.invert_if_negative = False
        rk = (s.get("renkler") or [R["NAVY"]])[0] or R["NAVY"]
        ser.format.fill.solid()
        ser.format.fill.fore_color.rgb = rgb(rk)
        for i, et in enumerate(s.get("etiketler") or []):
            if et:
                dl = ser.points[i].data_label
                dl.text_frame.text = et
                dl.text_frame._txBody.find(qn("a:bodyPr")).set("wrap", "none")
                for p in dl.text_frame.paragraphs:
                    for r_ in p.runs:
                        r_.font.size = Pt(s.get("etiket_boy", yazi))
                        r_.font.color.rgb = rgb(s.get("etiket_renk", R["INK"]))
                dl.position = XL_LABEL_POSITION.CENTER
    # --- çizgi serisini ikincil eksenli lineChart'a taşı
    plotArea = ch._chartSpace.chart.plotArea
    bar = plotArea.find(qn("c:barChart"))
    if toplamlar:     # toplamlar sütunların üstünde (birincil eksen)
        toplam_etiketleri(plotArea, bar.findall(qn("c:ser"))[len(seriler)], toplamlar["etiketler"], yazi + .5)
    ser_el = bar.findall(qn("c:ser"))[-1]
    bar.remove(ser_el)
    for tag in ("c:invertIfNegative", "c:shape", "c:dLbls"):
        for el in ser_el.findall(qn(tag)):
            ser_el.remove(el)
    E = lambda tag, **a: plotArea.makeelement(qn(tag), {k: str(v) for k, v in a.items()})
    # çizgi biçimi
    renk = cizgi_s["renk"].lstrip("#").upper()
    spPr = ser_el.find(qn("c:spPr"))
    if spPr is not None:
        ser_el.remove(spPr)
    spPr = E("c:spPr")
    ln = spPr.makeelement(qn("a:ln"), {"w": "22225"})
    sf = ln.makeelement(qn("a:solidFill"), {})
    sf.append(sf.makeelement(qn("a:srgbClr"), {"val": renk}))
    ln.append(sf)
    spPr.append(ln)
    marker = E("c:marker")
    marker.append(E("c:symbol", val="circle"))
    marker.append(E("c:size", val=5))
    mSp = E("c:spPr")
    mf = mSp.makeelement(qn("a:solidFill"), {})
    mf.append(mf.makeelement(qn("a:srgbClr"), {"val": renk}))
    mSp.append(mf)
    mln = mSp.makeelement(qn("a:ln"), {})
    mlf = mln.makeelement(qn("a:solidFill"), {})
    mlf.append(mlf.makeelement(qn("a:srgbClr"), {"val": renk}))
    mln.append(mlf)
    mSp.append(mln)
    marker.append(mSp)
    tx = ser_el.find(qn("c:tx"))
    (tx if tx is not None else ser_el.find(qn("c:order"))).addnext(spPr)
    spPr.addnext(marker)
    # veri etiketleri (değerler üstte)
    if cizgi_s.get("etiketler"):
        dLbls = E("c:dLbls")
        for i, et in enumerate(cizgi_s["etiketler"]):
            if not et:
                continue
            d = E("c:dLbl")
            d.append(E("c:idx", val=i))
            txx = E("c:tx")
            rich = E("c:rich")
            rich.append(rich.makeelement(qn("a:bodyPr"), {"wrap": "none"}))
            rich.append(rich.makeelement(qn("a:lstStyle"), {}))
            ap = rich.makeelement(qn("a:p"), {})
            ar = ap.makeelement(qn("a:r"), {})
            rpr = ar.makeelement(qn("a:rPr"), {"lang": "tr-TR", "sz": str(int(yazi * 100)), "b": "0"})
            rf = rpr.makeelement(qn("a:solidFill"), {})
            rf.append(rf.makeelement(qn("a:srgbClr"), {"val": renk}))
            rpr.append(rf)
            ar.append(rpr)
            at = ar.makeelement(qn("a:t"), {})
            at.text = et
            ar.append(at)
            ap.append(ar)
            rich.append(ap)
            txx.append(rich)
            d.append(txx)
            d.append(E("c:dLblPos", val="t"))
            for tag in ("c:showLegendKey", "c:showVal", "c:showCatName", "c:showSerName", "c:showPercent",
                        "c:showBubbleSize"):
                d.append(E(tag, val=1 if tag == "c:showVal" else 0))
            dLbls.append(d)
        for tag in ("c:showLegendKey", "c:showVal", "c:showCatName", "c:showSerName", "c:showPercent",
                    "c:showBubbleSize"):
            dLbls.append(E(tag, val=0))
        marker.addnext(dLbls)
    ser_el.append(E("c:smooth", val=0))
    line = E("c:lineChart")
    line.append(E("c:grouping", val="standard"))
    line.append(E("c:varyColors", val=0))
    line.append(ser_el)
    line.append(E("c:marker", val=1))
    line.append(E("c:axId", val=50010))
    line.append(E("c:axId", val=50020))
    # çizgi grafiği diğer grafik gruplarının (çubuk, toplam) ardından, eksenlerden önce
    eksen_el = next((el for el in plotArea if el.tag in (qn("c:catAx"), qn("c:valAx"), qn("c:dateAx"))), None)
    if eksen_el is not None:
        eksen_el.addprevious(line)
    else:
        bar.addnext(line)
    # ikincil eksenler: görünmez kategori ekseni + sağda değer ekseni (yüzde)
    vals = cizgi_s["degerler"]
    aralik = (max(vals) - min(vals)) or 2
    # çubuk ekseni otomatik olduğundan çizgi grafiğin üst bandında (yüksekliğin ~%84–96'sı) tutulur; sağ eksen
    # bu bandı ölçeklemek içindir, yazıları gizlidir (değerler çizginin etiketlerinde)
    bant = aralik / .12
    ust_ = max(vals) + .04 * bant
    alt_ = ust_ - bant
    son_eksen = plotArea.findall(qn("c:valAx"))[-1]
    cat2 = E("c:catAx")
    for el in (E("c:axId", val=50010), ):
        cat2.append(el)
    sc = E("c:scaling")
    sc.append(E("c:orientation", val="minMax"))
    cat2.append(sc)
    cat2.append(E("c:delete", val=1))
    cat2.append(E("c:axPos", val="b"))
    cat2.append(E("c:majorTickMark", val="none"))
    cat2.append(E("c:minorTickMark", val="none"))
    cat2.append(E("c:tickLblPos", val="nextTo"))
    cat2.append(E("c:crossAx", val=50020))
    cat2.append(E("c:crosses", val="autoZero"))
    cat2.append(E("c:auto", val=1))
    cat2.append(E("c:lblAlgn", val="ctr"))
    cat2.append(E("c:lblOffset", val=100))
    cat2.append(E("c:noMultiLvlLbl", val=0))
    val2 = E("c:valAx")
    val2.append(E("c:axId", val=50020))
    sc2 = E("c:scaling")
    sc2.append(E("c:orientation", val="minMax"))
    sc2.append(E("c:max", val=round(ust_, 2)))
    sc2.append(E("c:min", val=round(alt_, 2)))
    val2.append(sc2)
    val2.append(E("c:delete", val=0))   # eksen silinmez (bazı uygulamalar silinen eksenin ölçeğini yok sayar)
    val2.append(E("c:axPos", val="r"))
    val2.append(E("c:numFmt", formatCode='"%"0', sourceLinked=0))
    val2.append(E("c:majorTickMark", val="none"))
    val2.append(E("c:minorTickMark", val="none"))
    val2.append(E("c:tickLblPos", val="none"))   # yazısız
    vsp = E("c:spPr")
    vln = vsp.makeelement(qn("a:ln"), {})
    vln.append(vln.makeelement(qn("a:noFill"), {}))
    vsp.append(vln)
    val2.append(vsp)
    vtx = E("c:txPr")
    vtx.append(vtx.makeelement(qn("a:bodyPr"), {}))
    vtx.append(vtx.makeelement(qn("a:lstStyle"), {}))
    vp = vtx.makeelement(qn("a:p"), {})
    vpp = vp.makeelement(qn("a:pPr"), {})
    vdr = vpp.makeelement(qn("a:defRPr"), {"sz": "800"})
    vdf = vdr.makeelement(qn("a:solidFill"), {})
    vdf.append(vdf.makeelement(qn("a:srgbClr"), {"val": renk}))
    vdr.append(vdf)
    vpp.append(vdr)
    vp.append(vpp)
    vp.append(vp.makeelement(qn("a:endParaRPr"), {"lang": "tr-TR"}))
    vtx.append(vp)
    val2.append(vtx)
    val2.append(E("c:crossAx", val=50010))
    val2.append(E("c:crosses", val="max"))
    val2.append(E("c:crossBetween", val="between"))
    son_eksen.addnext(cat2)
    cat2.addnext(val2)
    return ch


def grafik_ekle(sl, fig, x, y, w, h, veri_adi="", kaynak=""):
    """Plotly figürünü PowerPoint grafiğine çevirir; grafiğin Excel sayfasına verinin adı ve kaynağı yazılır."""
    ch = _grafik_ekle(sl, fig, x, y, w, h, veri_adi)
    if ch is not None:
        kitap_notu(ch, veri_adi, kaynak)


def _parlaklik(c) -> float:
    """Rengin algılanan parlaklığı (0 koyu – 1 açık)."""
    try:
        c = str(c).lstrip("#")[:6]
        r, g, b = (int(c[k:k + 2], 16) / 255 for k in (0, 2, 4))
    except (ValueError, TypeError):
        return 0.0
    return .299 * r + .587 * g + .114 * b


def _dondur(t) -> bool:
    """Sütun içinde, 90° döndürülmüş etiket mi (konum nokta nokta verilmiş olabilir: negatifler dışarıda)."""
    tp = t.textposition
    icte = tp == "inside" or (isinstance(tp, (list, tuple)) and "inside" in tp)
    return bool(icte and t.textangle in (-90, 270))


def _nokta_etiketleri(t, n) -> dict:
    """Grafikte nokta nokta verilmiş etiket renkleri ve konumları: kırmızı (negatif) etiket rengi ve sütun dışındaki
    (döndürülmüş grafikte) noktalar PPTX'e de aynen aktarılır."""
    ek = {}
    c = t.textfont.color if t.textfont else None
    if isinstance(c, (list, tuple)) and len(c) == n:
        kir = [R["RED"] if isinstance(x, str) and x.upper() == R["RED"].upper() else None for x in c]
        if any(kir):
            ek["etiket_renkler"] = kir
    tp = t.textposition
    if isinstance(tp, (list, tuple)) and len(tp) == n and "inside" in tp:
        ek["dis_noktalar"] = {i for i, p in enumerate(tp) if p == "outside"}
    return ek


def _etiket_rengi(t) -> str:
    """Seri etiketlerinin rengi; nokta nokta verilmişse kırmızı (negatif) dışındaki en sık renk."""
    c = t.textfont.color if t.textfont else None
    if isinstance(c, str) and c:
        return c
    if isinstance(c, (list, tuple)):
        dig = [x for x in c if isinstance(x, str) and x.upper() != R["RED"].upper()]
        if dig:
            return max(set(dig), key=dig.count)
    return R["INK"]


def _negatif_gruplar(seriler, yigin) -> list[tuple[str, str]]:
    """Negatifleri kırmızı tonla boyanmış seriler: [(seri adı, negatif rengi)]. Sütun dışındaki etiketleri kırmızı yapar."""
    gruplar = []
    for s in seriler:
        neg, nr = negatif_renkler(s["degerler"], s.get("renkler"))
        if not neg:
            continue
        gruplar.append((s.get("ad") or "", nr))
        if not yigin:    # negatif etiketler kırmızı; sütun içindeki (döndürülmüş) etiketlerde sütunun dışında
            s["etiket_renkler"] = [R["RED"] if i in neg else None for i in range(len(s["degerler"]))]
            if s.get("dondur"):
                s["dis_noktalar"] = set(neg)
    return gruplar


def _negatif_lejant(sl, x, y, w, gruplar, n_seri=1) -> float:
    """Grafiğin sağ üstüne negatif değer renklerinin lejantı; kullanılan yükseklik (inç). Birden çok seri varsa
    lejant seri adıyla yazılır (hangi serinin negatifi olduğu anlaşılsın)."""
    if not gruplar:
        return 0.0
    renkler = list(dict.fromkeys(nr for _, nr in gruplar))
    adli = len(renkler) > 1 or n_seri > 1
    parca = [f'<span style="color:{nr}">■</span> '
             + (f"{[g for g, r in gruplar if r == nr][0]}: negatif" if adli and [g for g, r in gruplar if r == nr][0]
                else "Negatif değer")
             for nr in renkler]
    metin_kutusu(sl, x, y, w, .2, "   ".join(parca), 8.5, R["INK"], hiza="r")
    return .2


def _grafik_ekle(sl, fig, x, y, w, h, veri_adi=""):
    """Çubuk, yığılmış çubuk, çubuk + nokta, çubuk + çizgi (ikincil eksen), çizgi(ler), alan."""
    izler = [t for t in fig.data if getattr(t, "meta", None) != "neg_lejant"]   # lejant için eklenen boş izler
    lay = fig.layout
    if lay.meta and isinstance(lay.meta, dict) and lay.meta.get("xy"):
        m = lay.meta
        seriler = [dict(ad=duz(t.name or ""), xs=list(t.x), ys=list(t.y), renk=t.marker.color,
                        etiketler=[duz(e) for e in (t.text if t.text is not None else [])],
                        konumlar=list(t.textposition) if t.textposition is not None
                        and not isinstance(t.textposition, str) else None)
                   for t in izler if t.type == "scatter" and "markers" in (t.mode or "")]
        yr = list(lay.yaxis.range)
        if m.get("y_log"):
            yr = [10 ** v for v in yr]
        return xy_grafigi(sl, x, y, w, h, seriler, m["x_ad"], m["y_ad"], list(lay.xaxis.range), yr,
                          m.get("cizgiler", ()), y_log=bool(m.get("y_log")))
    pastalar = [t for t in izler if t.type == "pie"]
    if pastalar:
        t = pastalar[0]
        rk = list(t.marker.colors) if t.marker and t.marker.colors is not None else [None] * len(t.labels)
        return pasta_grafigi(sl, x, y, w, h, [duz(k) for k in t.labels], list(t.values), rk, ad=veri_adi or "Değer")
    def _dolu(t):
        v = t.x if (t.orientation or "v") == "h" else t.y
        return v is not None and any(e is not None for e in list(v))
    cubuk = [t for t in izler if t.type == "bar" and _dolu(t)]   # yalnızca lejant için eklenmiş boş izler hariç
    cizgiler = [t for t in izler if t.type == "scatter" and "lines" in (t.mode or "lines")]
    isaretler = [t for t in izler if t.type == "scatter" and (t.mode or "") == "markers"]
    yazilar = [t for t in izler if t.type == "scatter" and (t.mode or "") == "text"]
    if cubuk and (cubuk[0].orientation or "v") != "h" and cubuk[0].x is not None and len(cubuk[0].x) == 2 \
            and isinstance(cubuk[0].x[0], (list, tuple)):     # iki katmanlı kategori ekseni (multicategory)
        t = cubuk[0]
        kat2 = [(duz(d), duz(i)) for d, i in zip(t.x[0], t.x[1])]
        etk = [duz(e) if e is not None else "" for e in (list(t.text) if t.text is not None and not
                                                          isinstance(t.text, str) else [""] * len(kat2))]
        yaz_r = _etiket_rengi(t)
        seri = dict(ad=duz(t.name or "") or veri_adi, degerler=list(t.y), renkler=_renkler(t.marker.color, len(kat2)),
                    etiketler=etk, etiket_boy=_yazi_boyu(t), etiket_renk=yaz_r,
                    dondur=_dondur(t), **_nokta_etiketleri(t, len(kat2)))
        dy = _negatif_lejant(sl, x, y, w, _negatif_gruplar([seri], False))
        y, h = y + dy, h - dy
        return cubuk_grafigi(sl, x, y, w, h, kat2, [seri], False, False, float(lay.bargap or .2), False, None, False,
                             7, veri_adi=veri_adi, dikey_etiket=(lay.xaxis.tickangle in (-90, 270)))
    if cubuk:
        yatay = (cubuk[0].orientation or "v") == "h"
        kat_kaynak = cubuk[0].y if yatay else cubuk[0].x
        kategoriler = [duz(k) for k in kat_kaynak]
        # açıklama (annotation) olarak yazılmış etiketler (ör. negatif değerlerin sıfırın sağındaki etiketi)
        ek_et = {}
        for a in (lay.annotations or []):
            key = a.y if yatay else a.x
            ek_et[duz(key)] = duz(a.text)
        # toplam etiketleri (yalnızca metin izi) kategori adına eklenir
        toplamlar = None
        if yazilar and (lay.barmode or "") == "stack" and not yatay:   # toplamlar sütunların üstünde
            ty = {duz(k): (duz(t), v) for k, t, v in zip(yazilar[0].x, yazilar[0].text, yazilar[0].y)}
            toplamlar = dict(etiketler=[ty.get(k, ("", None))[0] for k in kategoriler],
                             degerler=[ty.get(k, ("", None))[1] for k in kategoriler])
        elif yazilar:
            top = {duz(k): duz(t) for k, t in zip(yazilar[0].x, yazilar[0].text)}
            kategoriler = [f"{k}\n{top.get(k, '')}".strip() for k in kategoriler]
        seriler = []
        for t in cubuk:
            deg = list(t.x if yatay else t.y)
            n = len(deg)
            etk = [duz(e) if e is not None else "" for e in (list(t.text) if t.text is not None and not
                                                            isinstance(t.text, str) else [t.text] * n)]
            kk = [duz(k) for k in (t.y if yatay else t.x)]
            etk = [e if e else ek_et.get(k, "") for e, k in zip(etk, kk)]
            renk_et = _etiket_rengi(t)
            dondur = _dondur(t)
            seriler.append(dict(ad=duz(t.name or ""), degerler=deg, renkler=_renkler(t.marker.color, n),
                                etiketler=etk, etiket_boy=_yazi_boyu(t), etiket_renk=renk_et, dondur=dondur,
                                **_nokta_etiketleri(t, n)))
        yigin = (lay.barmode or "") == "stack"
        dy = _negatif_lejant(sl, x, y, w, _negatif_gruplar(seriler, yigin), len(seriler))   # negatif rengi lejantı
        y, h = y + dy, h - dy
        eks = lay.xaxis if yatay else lay.yaxis
        rng = list(eks.range) if eks.range is not None else None
        ters = bool(lay.yaxis.autorange == "reversed") if yatay else False
        lejant = len(cubuk) > 1 and lay.showlegend is not False and any(s["ad"] for s in seriler) \
            and any(t.showlegend is not False for t in cubuk)
        if cizgiler and yigin:   # yığılmış çubuk + çizgi: tek grafik, çizgi sağ (ikincil) eksende
            t = cizgiler[0]
            etk = list(t.text) if t.text is not None and not isinstance(t.text, str) else None
            return karma_grafik(sl, x, y, w, h, kategoriler, seriler, dict(
                ad=duz(t.name or ""), degerler=[float(v) for v in t.y], renk=t.line.color or R["RED"],
                etiketler=[duz(e) for e in etk] if etk else None), yazi=8.5,
                deger_ekseni=lay.yaxis.visible is not False, toplamlar=toplamlar)
        if isaretler:            # çubuk + nokta (ör. 10 yıllık ortalama): tek grafik, aynı veri sayfası
            n_kat = len(kategoriler)
            yazi = 8 if n_kat <= 12 else (7 if n_kat <= 20 else 6.5)
            kk = [duz(k) for k in kat_kaynak]
            ekler, renkler, semboller = [], [], []
            for t in isaretler:
                smb_ = str(t.marker.symbol or "diamond")
                semboller.append(("dash", 20) if smb_.startswith("line-ew") else
                                 ("circle", 7) if smb_.startswith("circle") else ("diamond", 7))
                eksen_v = list(t.x if yatay else t.y)
                eksen_k = [duz(k) for k in (t.y if yatay else t.x)]
                es = dict(zip(eksen_k, eksen_v))
                ekler.append(dict(ad=duz(t.name or ""), degerler=[es.get(k) for k in kk]))
                renkler.append(t.marker.color if isinstance(t.marker.color, str) else
                               (t.marker.line.color if t.marker.line and isinstance(t.marker.line.color, str) else R["RED"]))
            if yatay:            # dağılım serisi için kategori ortası konumları
                ekler = ekler[:1] + [dict(ad="Konum (grafik yardımcı sütunu)", degerler=[i + .5 for i in range(n_kat)],
                                          konum=True)]
            lejant_ = True
            for s_ in seriler:
                s_["ic_uc"] = True
            ch = cubuk_grafigi(sl, x, y, w, h, kategoriler, seriler, yatay, yigin, float(lay.bargap or .3), ters,
                               None, lejant_, yazi, ekler=ekler, veri_adi=veri_adi,
                               dikey_etiket=not yatay and lay.xaxis.tickangle in (-90, 270))
            if yatay:
                noktalari_ekle_yatay(ch, n_kat, renkler[0], ch._eksen_araligi or [0, 100])
            else:
                noktalari_ekle_dikey(ch, len(ekler), renkler, semboller)
            return ch
        cy, chh = y, h
        if cizgiler:  # çubuk + çizgi: çizgi üst bantta ayrı (düzenlenebilir) bir çizgi grafiği olarak
            t = cizgiler[0]
            lj = "   ".join([f'<span style="color:{t.line.color or R["RED"]}">●</span> {duz(t.name or "")}'] +
                           [f'<span style="color:{(s["renkler"] or ["#000"])[0]}">■</span> {s["ad"]}' for s in seriler])
            metin_kutusu(sl, x, y, w, .2, lj, 8, R["INK"])
            band = h * .22
            etk = list(t.text) if t.text is not None and not isinstance(t.text, str) else None
            yv = [float(v) for v in t.y]
            pay_ = (max(yv) - min(yv)) * .5 or 1
            cizgi_grafigi(sl, x, y + .2, w, band, yv, t.line.color or R["RED"],
                          kategoriler=[duz(k) for k in t.x], etiketler=[duz(e) for e in etk] if etk else None,
                          isaret=True, yazi=8, rng=[min(yv) - pay_, max(yv) + pay_])
            cy, chh = y + .2 + band, h - band - .2
            lejant = False
            rng = None
        n_kat = len(kategoriler)
        yazi = 8.5 if n_kat <= 12 else (7.5 if n_kat <= 20 else 7)
        return cubuk_grafigi(sl, x, cy, w, chh, kategoriler, seriler, yatay, yigin, float(lay.bargap or .3), ters,
                             rng, lejant, yazi, veri_adi=veri_adi, toplamlar=toplamlar)
    cz = [t for t in izler if t.type == "scatter" and ("lines" in (t.mode or "lines") or "markers" in (t.mode or ""))]
    if cizgiler and len(cz) > 1:   # birden çok çizgi / nokta serisi (kesikli, sabit ortalama, bağımsız noktalar)
        kat = [duz(v) for v in cz[0].x]
        gizli = lay.yaxis.visible is False
        rng = list(lay.yaxis.range) if lay.yaxis.range is not None else None
        return coklu_cizgi_grafigi(sl, x, y, w, h, kat, [dict(
            ad=duz(t.name or ""), degerler=list(t.y),
            renk=(t.line.color if "lines" in (t.mode or "lines") else None) or
                 (t.marker.color if isinstance(t.marker.color, str) else None) or R["NAVY"],
            kesik=(t.line.dash or "") in ("dash", "dot", "dashdot", "longdash"), kalinlik=float(t.line.width or 2) * .8,
            isaret="markers" in (t.mode or ""), cizgisiz="lines" not in (t.mode or "lines"),
            yumusak=(t.line.shape or "") == "spline",
            etiketler=[duz(e) for e in t.text] if "text" in (t.mode or "") and t.text is not None
            and not isinstance(t.text, str) else None)
            for t in cz], veri_adi=veri_adi, son_etiket=not any("text" in (t.mode or "") for t in cz),
            eksen_gizli=gizli, rng=rng, lejant=lay.showlegend is not False,
            dikey_etiket=(lay.xaxis.tickangle in (-90, 270)))
    if cizgiler:
        t = cizgiler[0]
        alan = (t.fill or "") in ("tozeroy", "tonexty")
        kat = [str(int(v)) if isinstance(v, (int, float, np.integer, np.floating)) and float(v).is_integer()
               else duz(v) for v in t.x]
        ch = cizgi_grafigi(sl, x, y, w, h, list(t.y), t.line.color or R["NAVY"], kategoriler=kat, alan=alan,
                           rng=list(lay.yaxis.range) if lay.yaxis.range is not None else None, eksen=True)
        try:
            ch.value_axis.visible = True
            ch.value_axis.tick_labels.font.size = Pt(8)
            ch.value_axis.has_major_gridlines = True
            ch.value_axis.major_gridlines.format.line.color.rgb = rgb("#E7E6E6")
            ch.category_axis.tick_labels.font.size = Pt(8)
            ch.category_axis.tick_label_position = XL_TICK_LABEL_POSITION.LOW
            if len(kat) > 20:
                ch.category_axis.tick_lbl_skip = max(len(kat) // 8, 1)
                ca = ch.category_axis._element
                for tag in ("c:tickLblSkip", "c:tickMarkSkip"):
                    el = ca.find(qn(tag))
                    if el is None:
                        el = ca.makeelement(qn(tag), {})
                        ca.append(el)
                    el.set("val", str(max(len(kat) // 8, 1)))
        except Exception:
            pass
        # açıklamalar (ör. "İlk 10 · %33,1") grafiğin sağ altına not olarak
        notlar = [duz(a.text) for a in (lay.annotations or [])]
        if notlar:
            metin_kutusu(sl, x + w * .45, y + h * .62, w * .5, .5, "\n".join(notlar), 8, R["INK"], hiza="r")
        return ch


# ---------------------------------------------------------------------------------------------- tablo
def _hucre_kenar(hucre, alt_renk="D9D9D9", alt_k=9525):
    tcPr = hucre._tc.get_or_add_tcPr()
    for ad in ("a:lnL", "a:lnR", "a:lnT", "a:lnB"):
        for el in tcPr.findall(qn(ad)):
            tcPr.remove(el)
    for ad, renk, k in (("a:lnL", None, 0), ("a:lnR", None, 0), ("a:lnT", None, 0), ("a:lnB", alt_renk, alt_k)):
        ln = tcPr.makeelement(qn(ad), {"w": str(k)})
        if renk:
            sf = ln.makeelement(qn("a:solidFill"), {})
            c = sf.makeelement(qn("a:srgbClr"), {"val": renk})
            sf.append(c)
            ln.append(sf)
        else:
            ln.append(ln.makeelement(qn("a:noFill"), {}))
        tcPr.append(ln)


def tablo_ekle(sl, x, y, w, h, basliklar, satirlar, hizalar=None, oranlar=None, boy=9, sikistir=False):
    n_s, n_k = len(satirlar) + 1, len(basliklar)
    gf = sl.shapes.add_table(n_s, n_k, Inches(x), Inches(y), Inches(w),
                             Inches(min(h, (.3 if boy >= 8 else .2) + (.27 if boy >= 8 else .17) * len(satirlar))))
    tbl = gf.table
    tblPr = tbl._tbl.tblPr
    tblPr.set("firstRow", "1")
    tblPr.set("bandRow", "0")
    sid = tblPr.find(qn("a:tableStyleId"))
    if sid is None:
        sid = tblPr.makeelement(qn("a:tableStyleId"), {})
        tblPr.append(sid)
    sid.text = "{2D5ABB26-0587-4C30-8999-92F81FD0307C}"   # No Style, No Grid
    oranlar = oranlar or [1] * n_k
    top = sum(oranlar)
    for j, o in enumerate(oranlar):
        tbl.columns[j].width = Inches(w * o / top)
    hizalar = hizalar or ["l"] + ["r"] * (n_k - 1)
    bas_h = .32 if boy >= 8 else .2
    sat_h = min((h - bas_h) / max(len(satirlar), 1), .32)
    tbl.rows[0].height = Inches(bas_h)
    for i in range(1, n_s):
        tbl.rows[i].height = Inches(sat_h)
    for i in range(n_s):
        for j in range(n_k):
            c = tbl.cell(i, j)
            c.fill.background()
            c.margin_left = c.margin_right = Inches(.02 if sikistir else .04)
            c.margin_top = c.margin_bottom = Inches(0 if sikistir else .01)
            c.vertical_anchor = MSO_ANCHOR.BOTTOM if i == 0 else MSO_ANCHOR.MIDDLE
            tf = c.text_frame
            tf.word_wrap = not sikistir
            deger = basliklar[j] if i == 0 else satirlar[i - 1][j]
            paragrafa_yaz(tf.paragraphs[0], tf, deger, (boy - 1.5) if i == 0 else boy,
                          R["MUTED"] if i == 0 else R["INK"], i == 0, hizalar[j], 1.0)
            _hucre_kenar(c, "D9D9D9" if i else "BFBFBF", 9525 if i else 15875)
    return tbl


# ---------------------------------------------------------------------------------------------- haberler
def haber_tablosu(sl, x, y, w, h, kolonlar):
    """Haberler tek tabloda: her sütun bir haber kolonu, her satır bir haber; satır ve sütunlar hizalı.
    kolonlar: [[(no, grup_basligi_veya_None, kaynak_tarih, rapor_mu, baslik, link), …], …]"""
    n_k = len(kolonlar)
    n_s = max(len(k) for k in kolonlar)
    gf = sl.shapes.add_table(n_s + 1, n_k, Inches(x), Inches(y), Inches(w), Inches(h))
    tbl = gf.table
    tblPr = tbl._tbl.tblPr
    tblPr.set("firstRow", "1")
    tblPr.set("bandRow", "0")
    sid = tblPr.find(qn("a:tableStyleId"))
    if sid is None:
        sid = tblPr.makeelement(qn("a:tableStyleId"), {})
        tblPr.append(sid)
    sid.text = "{2D5ABB26-0587-4C30-8999-92F81FD0307C}"
    ara_w = w / n_k
    for j in range(n_k):
        tbl.columns[j].width = Inches(ara_w)
    tbl.rows[0].height = Inches(.24)
    for i in range(1, n_s + 1):
        tbl.rows[i].height = Inches((h - .24) / n_s)
    for j, kol in enumerate(kolonlar):
        # başlık satırı: sütunun ilk haberinin grubu (Türkiye / uluslararası)
        grup = next((g for _, g, *_ in kol if g), "") if kol else ""
        bas = kol[0][1] if kol and kol[0][1] else grup
        c = tbl.cell(0, j)
        c.fill.background()
        c.margin_left = c.margin_right = Inches(.05)
        c.margin_top = c.margin_bottom = Inches(.01)
        c.vertical_anchor = MSO_ANCHOR.BOTTOM
        paragrafa_yaz(c.text_frame.paragraphs[0], c.text_frame, buyuk(bas or ""), 7, R["BLUE"], True, html=False)
        _hucre_kenar(c, "BFBFBF", 15875)
        for i in range(n_s):
            c = tbl.cell(i + 1, j)
            c.fill.background()
            c.margin_left = c.margin_right = Inches(.05)
            c.margin_top = c.margin_bottom = Inches(.02)
            c.vertical_anchor = MSO_ANCHOR.TOP
            tf = c.text_frame
            tf.word_wrap = True
            if i < len(kol):
                no, grp, meta, rapor, baslik, link = kol[i]
                ust = (f'<span style="color:{R["RED"]}"><b>{no:02d}</b></span>  {meta}'
                       + ("  <b>RAPOR</b>" if rapor else ""))
                if grp and i > 0:   # sütun ortasında grup değişiyorsa
                    ust = f'<b><span style="color:{R["BLUE"]}">{buyuk(grp)}</span></b>  ' + ust
                paragrafa_yaz(tf.paragraphs[0], tf, ust, 6.5, R["MUTED"], satir=1.0)
                p2 = tf.add_paragraph()
                paragrafa_yaz(p2, tf, baslik, 7.5, R["INK"], True, html=False, link=link, satir=1.0)
            _hucre_kenar(c, "D9D9D9", 9525)
    return tbl


def haber_listesi(sl, x, y, w, h, liste):
    """liste: [(no, grup_basligi_veya_None, kaynak_tarih, rapor_mu, baslik, link)]"""
    tb = sl.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = tb.text_frame
    tf.word_wrap = True
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
    ilk = True
    for no, grup, meta, rapor, baslik, link in liste:
        if grup:
            p = tf.paragraphs[0] if ilk else tf.add_paragraph()
            ilk = False
            paragrafa_yaz(p, tf, buyuk(grup), 7, R["BLUE"], True, html=False)
            p.space_after = Pt(2)
        p = tf.paragraphs[0] if ilk else tf.add_paragraph()
        ilk = False
        paragrafa_yaz(p, tf, f'<span style="color:{R["RED"]}"><b>{no:02d}</b></span>  {meta}'
                      + ("  <b>RAPOR</b>" if rapor else ""), 6.5, R["MUTED"])
        p.space_before = Pt(3)
        p2 = tf.add_paragraph()
        paragrafa_yaz(p2, tf, baslik, 8, R["INK"], True, html=False, link=link, satir=1.0)
        p2.space_after = Pt(1)


# ---------------------------------------------------------------------------------------------- haritalar
_GEO: dict = {}


def _geo(tur: str):
    if tur not in _GEO:
        f = DATA / ("tr_iller.geojson" if tur == "tr" else "dunya_ulkeler.geojson")
        g = json.loads(f.read_text(encoding="utf-8"))
        ozellik = "name" if tur == "tr" else "iso3"
        poligonlar = {}
        for ft in g["features"]:
            geo = ft["geometry"]
            pls = geo["coordinates"] if geo["type"] == "MultiPolygon" else [geo["coordinates"]]
            halkalar = []
            for pl in pls:
                halka = pl[0]
                adim = max(1, len(halka) // (90 if tur == "tr" else 120))
                halka = halka[::adim]
                if len(halka) >= 3:
                    halkalar.append(halka)
            poligonlar[ft["properties"][ozellik]] = halkalar
        _GEO[tur] = poligonlar
    return _GEO[tur]


def harita_ekle(sl, x, y, w, h, tur, degerler: dict, bicim, etiket_n=8, log=False, ozel: dict | None = None):
    """tur: 'tr' (il adları) ya da 'dunya' (ISO3). Boş bölgeler gri; renk ölçeği açık maviden laciverte.
    ozel: {bölge: renk} sabit renkler (ör. Türkiye)."""
    pol = _geo(tur)
    ad_es = {"Afyonkarahisar": "Afyon"} if tur == "tr" else {"XKX": "KOS"}
    deg = {ad_es.get(k, k): float(v) for k, v in degerler.items()
           if v is not None and not (isinstance(v, float) and math.isnan(v))}
    # izdüşüm: eşdikdörtgen (enlem kosinüsüyle düzeltilmiş)
    tum = [p for hs in pol.values() for hl in hs for p in hl]
    lon0, lon1 = min(p[0] for p in tum), max(p[0] for p in tum)
    lat0, lat1 = min(p[1] for p in tum), max(p[1] for p in tum)
    if tur == "dunya":
        lat0, lat1 = -56, 84
    kx = math.cos(math.radians((lat0 + lat1) / 2)) if tur == "tr" else 1.0
    gen_d, yuk_d = (lon1 - lon0) * kx, (lat1 - lat0)
    renk_h = .32
    olcek = min(w / gen_d, (h - renk_h) / yuk_d)
    ox = x + (w - gen_d * olcek) / 2
    oy = y + ((h - renk_h) - yuk_d * olcek) / 2
    if deg:
        vs = np.array(list(deg.values()), dtype=float)
        if log:
            vs_t = np.log10(np.clip(vs, 1e-9, None))
            lo, hi = 4.0, 7.0    # 10 mn $ – 10 mlr $ (bin $ cinsinden)
        else:
            vs_t = vs
            lo, hi = float(vs.min()), float(vs.max())
    a_renk, k_renk = ("#EEF2F9", R["NAVY"]) if log else (R["PALE"], R["NAVY"])

    def renk_bul(v):
        t = (math.log10(max(v, 1e-9)) if log else v)
        return karis(a_renk, k_renk, (t - lo) / (hi - lo) if hi > lo else 1)

    def emu(lon, lat):
        return (Inches(ox + (lon - lon0) * kx * olcek), Inches(oy + (lat1 - min(max(lat, lat0), lat1)) * olcek))

    for ad, halkalar in pol.items():
        if not halkalar:
            continue
        if ozel and ad in ozel:
            renk = ozel[ad]
        elif ad in deg:
            renk = renk_bul(deg[ad])
        else:
            renk = "#E7E6E6"
        x0, y0 = emu(*halkalar[0][0])
        fb = sl.shapes.build_freeform(x0, y0, scale=1.0)
        for i, hl in enumerate(halkalar):
            pts = [emu(*p) for p in hl]
            if i > 0:
                fb.move_to(*pts[0])
            fb.add_line_segments(pts[1:], close=True)
        try:
            s = fb.convert_to_shape()
        except Exception:
            continue
        s.fill.solid()
        s.fill.fore_color.rgb = rgb(renk)
        s.line.color.rgb = rgb("#FFFFFF")
        s.line.width = Pt(.4)
        s.shadow.inherit = False
        s.name = str(ad)
    # en büyük n bölgenin adı
    if etiket_n and deg and tur == "tr":
        yerler = []                               # yerleştirilen etiketlerin kutuları (çakışma denetimi)

        def cakisir(k):
            return any(k[0] < b[2] and b[0] < k[2] and k[1] < b[3] and b[1] < k[3] for b in yerler)
        for ad in sorted(deg, key=lambda k: -deg[k])[:etiket_n]:
            hs = pol.get(ad)
            if not hs:
                continue
            en = max(hs, key=len)
            cx, cy = np.mean([p[0] for p in en]), np.mean([p[1] for p in en])
            ex, ey = emu(cx, cy)
            mx, my = Emu(ex).inches, Emu(ey).inches
            gw, gh = len(str(ad)) * 6.5 * .55 / 72 + .04, .13
            # merkezde; çakışırsa üst, alt, sağ, sol; hiçbiri olmazsa ad yazılmaz
            for dx, dy in ((0, 0), (0, -gh), (0, gh), (gw * .6, 0), (-gw * .6, 0), (0, -2 * gh), (0, 2 * gh)):
                k = (mx + dx - gw / 2, my + dy - gh / 2, mx + dx + gw / 2, my + dy + gh / 2)
                if not cakisir(k):
                    break
            else:
                continue
            yerler.append(k)
            zemin = renk_bul(deg[ad]) if (dx, dy) == (0, 0) else "#FFFFFF"
            yazi_r = "#FFFFFF" if _parlaklik(zemin) < .5 else R["INK"]
            metin_kutusu(sl, mx + dx - .5, my + dy - .08, 1.0, .16, ad, 6.5, yazi_r, hiza="c", html=False)
    # renk ölçeği
    if deg:
        by = y + h - renk_h + .06
        g = kutu(sl, x + w * .2, by, w * .6, .07, None, sekil=MSO_SHAPE.RECTANGLE)
        g.fill.gradient()
        g.fill.gradient_angle = 0
        st_ = g.fill.gradient_stops
        st_[0].color.rgb, st_[1].color.rgb = rgb(a_renk), rgb(k_renk)
        st_[0].position, st_[1].position = 0, 1.0
        if log:
            for i, (t, ad_) in enumerate(((4, "10 mn $"), (5, "100 mn $"), (6, "1 mlr $"), (7, "10 mlr $"))):
                xx = x + w * .2 + w * .6 * (t - 4) / 3
                metin_kutusu(sl, xx - .4, by + .09, .8, .16, ad_, 6.5, R["MUTED"], hiza="c", html=False)
        else:
            metin_kutusu(sl, x + w * .2 - .5, by + .09, 1.0, .16, bicim(min(deg.values())), 6.5, R["MUTED"],
                         hiza="c", html=False)
            metin_kutusu(sl, x + w * .8 - .5, by + .09, 1.0, .16, bicim(max(deg.values())), 6.5, R["MUTED"],
                         hiza="c", html=False)
