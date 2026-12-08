"""TİM (Türkiye İhracatçılar Meclisi) ülkelere göre ihracat rakamları -> data/tim_ulke_ihracat.csv

TİM her ay "ülkeler konsolide ihracat rakamları" dosyasını yayımlar (1000 $): o ay ve yılbaşından
bu yana, bu yıl ve geçen yıl. Son 12 ay ve önceki 12 ay şu üç dosyadan türetilir (son ay = Y yılı, m. ay):
    son 12 ay     = YB(Y, m)   + [Yıl(Y-1) − YB(Y-1, m)]
    önceki 12 ay  = YB(Y-1, m) + [Yıl(Y-2) − YB(Y-2, m)]
YB = yılbaşından m. aya kadar toplam; Yıl = Ocak–Aralık toplamı.
Dosyalar: (Y, m) [YB(Y,m), YB(Y-1,m)], (Y-1, 12) [Yıl(Y-1), Yıl(Y-2)], (Y-1, m) [YB(Y-2,m)].

Kullanım: python scripts/tim.py   (scripts/guncelle.py --tim de çağırır)
"""
from __future__ import annotations

import io
import sys
from datetime import date
from pathlib import Path

import pandas as pd
import requests

ROOT = Path(__file__).resolve().parent.parent
DATA = ROOT / "data"
URL = "https://tim.org.tr/files/downloads/rakamlar/{y}/{m}/{y}-{m:02d}-ulkeler-konsolide-ihracat-rakamlari.xlsx"
UA = {"User-Agent": "sektor-veri-atlasi/1.0"}


def dosya(y: int, m: int) -> pd.DataFrame | None:
    """TİM dosyası: ulke, ay_once, ay_bu, yb_once, yb_bu (1000 $). Yoksa None."""
    r = requests.get(URL.format(y=y, m=m), headers=UA, timeout=90)
    if r.status_code != 200 or "spreadsheet" not in r.headers.get("content-type", ""):
        return None
    d = pd.read_excel(io.BytesIO(r.content), header=None)
    # başlık (3. satır) dönem adları: "1 - 31 ARALIK" (ay), "1 OCAK - 31 ARALIK" (yılbaşından bu yana); eski dosyalarda
    # başta ayrıca "31 ARALIK" (son gün) bloğu vardır. Sütunlar başlıktan bulunur: her blokta önce geçen yıl, sonra bu yıl.
    bas = [str(v).upper() for v in d.iloc[2].tolist()]
    yb = next(i for i, v in enumerate(bas) if "OCAK" in v)
    ay_ = next(i for i, v in enumerate(bas) if v.strip().startswith("1 -") and i < yb)
    d = d.iloc[4:, [0, ay_, ay_ + 1, yb, yb + 1]]
    d.columns = ["ulke", "ay_once", "ay_bu", "yb_once", "yb_bu"]
    d["ulke"] = d["ulke"].astype(str).str.strip()
    d = d[d["ulke"].ne("") & d["ulke"].ne("nan") & ~d["ulke"].str.upper().str.contains("TOPLAM")]
    for c in d.columns[1:]:
        d[c] = pd.to_numeric(d[c], errors="coerce").fillna(0.0)
    return d.set_index("ulke")


def son_donem(bugun: date | None = None) -> tuple[int, int, pd.DataFrame]:
    """Yayımlanmış en son ayın dosyası (bugünden geriye doğru dener)."""
    b = bugun or date.today()
    y, m = b.year, b.month
    for _ in range(4):
        d = dosya(y, m)
        if d is not None:
            return y, m, d
        y, m = (y, m - 1) if m > 1 else (y - 1, 12)
    raise RuntimeError("TİM ülke dosyası bulunamadı")


def main() -> pd.DataFrame:
    print("TİM ülkelere göre ihracat…")
    y, m, bu = son_donem()
    if m == 12:
        son12, once12 = bu["yb_bu"], bu["yb_once"]
    else:
        ara, gecen = dosya(y - 1, 12), dosya(y - 1, m)
        if ara is None or gecen is None:
            raise RuntimeError(f"TİM: {y - 1}-12 veya {y - 1}-{m:02d} dosyası yok")
        ulkeler = bu.index.union(ara.index).union(gecen.index)
        bu, ara, gecen = (x.reindex(ulkeler).fillna(0.0) for x in (bu, ara, gecen))
        son12 = bu["yb_bu"] + ara["yb_bu"] - bu["yb_once"]
        once12 = bu["yb_once"] + ara["yb_once"] - gecen["yb_once"]
    out = pd.DataFrame({"son12": son12, "onceki12": once12})
    out["serbest_bolge"] = out.index.str.upper().str.contains(r"SERBEST B|SERB\.\s*BÖL", regex=True)
    out["donem"] = f"{y}-{m:02d}"
    out = out.sort_values("son12", ascending=False)
    out.index.name = "ulke"
    out.to_csv(DATA / "tim_ulke_ihracat.csv")
    try:
        yillik(y, m, bu if m == 12 else dosya(y, m))
    except Exception as e:
        print("  TİM yıllık HATA:", e)
    try:
        sektor_ulke(y, m)
    except Exception as e:
        print("  TİM sektör-ülke HATA:", e)
    print(f"  tim_ulke_ihracat.csv: {len(out)} ülke, dönem {y}-{m:02d}, "
          f"toplam son 12 ay {out['son12'].sum() / 1e6:,.1f} mlr $")
    return out


def yillik(y_son: int, m_son: int, bu: pd.DataFrame, bas: int = 2019) -> pd.DataFrame:
    """Ülkelere göre yıllık ihracat (1000 $): Aralık dosyalarından tam yıllar (bas … y_son-1) ve son dosyadan
    y_son yılının yılbaşından m_son. aya kadar toplamı ile önceki yılın aynı dönemi -> data/tim_ulke_yillik.csv"""
    satir = []
    for y in range(bas + 1, y_son):           # (y, 12) dosyası: y ve y-1 yılları
        d = dosya(y, 12)
        if d is None:
            continue
        for u, r in d.iterrows():
            satir.append((u, y, "yil", 12, r["yb_bu"]))
            if y == bas + 1:
                satir.append((u, y - 1, "yil", 12, r["yb_once"]))
    if m_son < 12:
        for u, r in bu.iterrows():
            satir.append((u, y_son, "ytd", m_son, r["yb_bu"]))
            satir.append((u, y_son - 1, "ytd", m_son, r["yb_once"]))
    out = pd.DataFrame(satir, columns=["ulke", "yil", "kapsam", "ay", "deger"])
    out["serbest_bolge"] = out["ulke"].str.upper().str.contains(r"SERBEST B|SERB\.\s*BÖL", regex=True)
    out.to_csv(DATA / "tim_ulke_yillik.csv", index=False)
    print(f"  tim_ulke_yillik.csv: {out['yil'].min()}–{out['yil'].max()}, {out['ulke'].nunique()} ülke")
    return out


SU_URL = "https://tim.org.tr/files/downloads/rakamlar/{y}/{m}/{y}-{m:02d}-ulkelere-gore-sektorel-ihracat-rakamlari.xlsx"


def sektor_ulke_dosya(y: int, m: int) -> pd.DataFrame | None:
    """Ülkelere göre sektörel ihracat dosyası: sektor, ulke, yb_once, yb_bu (yılbaşından bu yana, 1000 $)."""
    r = requests.get(SU_URL.format(y=y, m=m), headers=UA, timeout=180)
    if r.status_code != 200 or "spreadsheet" not in r.headers.get("content-type", ""):
        return None
    d = pd.read_excel(io.BytesIO(r.content), header=None)
    bas = [str(v).upper() for v in d.iloc[2].tolist()]
    yb = next(i for i, v in enumerate(bas) if "OCAK" in v)
    d = d.iloc[4:, [0, 1, yb, yb + 1]]
    d.columns = ["sektor", "ulke", "yb_once", "yb_bu"]
    d["sektor"] = d["sektor"].astype(str).str.strip()
    d["ulke"] = d["ulke"].astype(str).str.strip()
    d = d[~d["sektor"].str.upper().isin(["TOPLAM", "NAN", ""]) & ~d["ulke"].str.upper().isin(["TOPLAM", "NAN", ""])]
    for c in ("yb_once", "yb_bu"):
        d[c] = pd.to_numeric(d[c], errors="coerce").fillna(0.0)
    return d


def sektor_ulke(y: int, m: int) -> pd.DataFrame:
    """Sektör × ülke: önceki iki tam yıl (Aralık dosyası) ve son yılın yılbaşından m. aya kadar toplamı
    -> data/tim_sektor_ulke.csv (1000 $)."""
    son = sektor_ulke_dosya(y, m)
    if son is None:
        raise RuntimeError(f"TİM sektör-ülke {y}-{m:02d} dosyası yok")
    if m == 12:
        yil, ytd = son.rename(columns={"yb_once": "yil_once", "yb_bu": "yil_son"}), None
    else:
        ara = sektor_ulke_dosya(y - 1, 12)
        if ara is None:
            raise RuntimeError(f"TİM sektör-ülke {y - 1}-12 dosyası yok")
        yil = ara.rename(columns={"yb_once": "yil_once", "yb_bu": "yil_son"})
        ytd = son.rename(columns={"yb_once": "ytd_once", "yb_bu": "ytd"})
    out = yil if ytd is None else yil.merge(ytd, on=["sektor", "ulke"], how="outer").fillna(0.0)
    out["yil_son_yili"] = y - 1 if m < 12 else y
    out["donem"] = f"{y}-{m:02d}"
    out.to_csv(DATA / "tim_sektor_ulke.csv", index=False)
    print(f"  tim_sektor_ulke.csv: {out['sektor'].nunique()} sektör, {out['ulke'].nunique()} ülke, dönem {y}-{m:02d}")
    return out


if __name__ == "__main__":
    main()
    sys.exit(0)
