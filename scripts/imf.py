"""IMF International Trade in Goods (ITG): seçili yükselen piyasaların aylık mal ihracatı (FOB, $) ve ithalatı
(CIF, $) -> data/imf_dis_ticaret.csv. Sunumda ihracatın ithalatı karşılama oranı karşılaştırması için kullanılır.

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


if __name__ == "__main__":
    main()
    sys.exit(0)
