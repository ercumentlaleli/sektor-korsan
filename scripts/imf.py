"""IMF verileri (anahtar gerekmez):
- ITG: seçili yükselen piyasaların aylık mal ihracatı (FOB, $) ve ithalatı (CIF, $) -> data/imf_dis_ticaret.csv
  (sunumda ihracatın ithalatı karşılama oranı karşılaştırması)
- IMTS: Türkiye'nin ortak ülkelere göre aylık ithalatı -> data/imf_tur_ithalat_ulke.csv (bölgelere göre ithalat)
- WEO (DataMapper): ülke gruplarının ve Türkiye'nin reel GSYH büyümesi ve tahminleri -> data/imf_weo_buyume.csv

Kaynak: IMF SDMX API (https://api.imf.org/external/sdmx/2.1), veri akışı IMF.STA:ITG; anahtar gerekmez.
Kullanım: python scripts/imf.py   (scripts/guncelle.py --imf de çağırır)
"""
from __future__ import annotations

import io
import sys
from pathlib import Path

import pandas as pd
import requests

ROOT = Path(__file__).resolve().parent.parent
DATA = ROOT / "data"
ULKELER = {"TUR": "Türkiye", "MEX": "Meksika", "POL": "Polonya", "IND": "Hindistan", "BRA": "Brezilya",
           "IDN": "Endonezya", "ZAF": "Güney Afrika"}
URL = ("https://api.imf.org/external/sdmx/2.1/data/IMF.STA,ITG,4.0.0/{ulke}.XG+MG.FOB_USD+CIF_USD.M"
       "?startPeriod=2018")


def main() -> pd.DataFrame:
    print("IMF ITG dış ticaret…")
    parca = []
    for kod in ULKELER:
        r = requests.get(URL.format(ulke=kod), timeout=120,
                         headers={"Accept": "application/vnd.sdmx.data+csv;version=1.0.0"})
        r.raise_for_status()
        d = pd.read_csv(io.StringIO(r.text))
        d = d[((d["INDICATOR"] == "XG") & (d["TYPE_OF_TRANSFORMATION"] == "FOB_USD")) |
              ((d["INDICATOR"] == "MG") & (d["TYPE_OF_TRANSFORMATION"] == "CIF_USD"))]
        d = d.pivot_table(index="TIME_PERIOD", columns="INDICATOR", values="OBS_VALUE", aggfunc="first")
        d = d.rename(columns={"XG": "ihracat", "MG": "ithalat"})
        d["ulke"] = kod
        parca.append(d.reset_index().rename(columns={"TIME_PERIOD": "donem"}))
    out = pd.concat(parca, ignore_index=True)
    out["donem"] = out["donem"].astype(str).str.replace("-M", "-", regex=False)
    out = out[["ulke", "donem", "ihracat", "ithalat"]].sort_values(["ulke", "donem"])
    out.to_csv(DATA / "imf_dis_ticaret.csv", index=False)
    print(f"  imf_dis_ticaret.csv: {out['ulke'].nunique()} ülke, son dönemler "
          + ", ".join(f"{k} {g['donem'].max()}" for k, g in out.dropna().groupby('ulke')))
    return out


ITH_URL = ("https://api.imf.org/external/sdmx/2.1/data/IMF.STA,IMTS,1.0.0/TUR.MG_CIF_USD..M?startPeriod=2018-01")
WEO_URL = "https://www.imf.org/external/datamapper/api/v1/NGDP_RPCH"
WEO_GRUP = ["WEOWORLD", "ADVEC", "EURO", "OAE", "EU", "OEMDC", "DA", "EDE", "AS5", "WE", "MECA", "SSA", "TUR"]


def ithalat_ulke() -> pd.DataFrame:
    """Türkiye'nin ortak ülkelere göre aylık ithalatı (CIF, $; IMF IMTS) -> data/imf_tur_ithalat_ulke.csv.
    Ülke toplamı ile dünya toplamı (G001) arasındaki fark 'BELIRTILMEMIS' satırına yazılır (ortak ülkesi açıklanmayan)."""
    r = requests.get(ITH_URL, timeout=600, headers={"Accept": "application/vnd.sdmx.data+csv;version=1.0.0"})
    r.raise_for_status()
    d = pd.read_csv(io.StringIO(r.text), usecols=["COUNTERPART_COUNTRY", "TIME_PERIOD", "OBS_VALUE"])
    d.columns = ["ulke", "donem", "deger"]
    d["donem"] = d["donem"].astype(str).str.replace("-M", "-", regex=False)
    dunya = d[d["ulke"] == "G001"].groupby("donem")["deger"].sum()
    ulk = d[~d["ulke"].str.match(r"^(G|TX|GX)")].copy()
    ulk["ulke"] = ulk["ulke"].replace({"KOS": "XKX", "WBG": "PSE"})
    fark = (dunya - ulk.groupby("donem")["deger"].sum()).clip(lower=0).rename("deger").reset_index()
    fark["ulke"] = "BELIRTILMEMIS"
    out = pd.concat([ulk, fark[["ulke", "donem", "deger"]]], ignore_index=True).sort_values(["donem", "ulke"])
    out.to_csv(DATA / "imf_tur_ithalat_ulke.csv", index=False)
    print(f"  imf_tur_ithalat_ulke.csv: {out['ulke'].nunique()} ortak ülke, {out['donem'].min()}–{out['donem'].max()}")
    return out


def weo() -> pd.DataFrame:
    """IMF World Economic Outlook, reel GSYH büyümesi (%), ülke grupları ve Türkiye -> data/imf_weo_buyume.csv."""
    r = requests.get(WEO_URL, timeout=180)
    r.raise_for_status()
    v = r.json()["values"]["NGDP_RPCH"]
    satir = [(g, int(y), float(x)) for g in WEO_GRUP if g in v for y, x in v[g].items() if x is not None]
    out = pd.DataFrame(satir, columns=["grup", "yil", "buyume"])
    out.to_csv(DATA / "imf_weo_buyume.csv", index=False)
    print(f"  imf_weo_buyume.csv: {out['grup'].nunique()} grup, {out['yil'].min()}–{out['yil'].max()}")
    return out


if __name__ == "__main__":
    main()
    ithalat_ulke()
    weo()
    sys.exit(0)
