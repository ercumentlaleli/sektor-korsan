"""TÜİK Yurtiçi Üretim Girdi-Çıktı Tablosu 2023'ten (temel fiyatlarla, 64 ürün) Rasmussen bağlantı katsayıları.

A = Z / x (girdi katsayıları; x: toplam üretim P.1), L = (I - A)^-1 (Leontief ters matrisi).
Geri bağlantı katsayısı: L'nin sütun toplamı; ileri bağlantı katsayısı: L'nin satır toplamı.
Çıktı: data/girdi_cikti_2023_baglanti.csv (no, kod, sektor, kisa, geri, ileri).
"""
from pathlib import Path

import numpy as np
import pandas as pd

KOK = Path(__file__).resolve().parent.parent
KAYNAK = KOK / "data" / "tuik_girdi_cikti_2023_yurtici.xls"
CIKTI = KOK / "data" / "girdi_cikti_2023_baglanti.csv"

KISA = {"C10-C12": "Gıda", "C13-C15": "Tekstil", "C16": "Ağaç", "C17": "Kağıt", "C18": "Basım", "C19": "Kok ve petrol",
        "C20": "Kimya", "C21": "Eczacılık", "C22": "Kauçuk ve plastik", "C23": "Metal dışı mineral",
        "C24": "Ana metaller", "C25": "Fabrikasyon metal", "C26": "Elektronik", "C27": "Elektrikli teçhizat",
        "C28": "Makine", "C29": "Motorlu taşıtlar", "C30": "Diğer ulaşım", "C31_C32": "Mobilya",
        "C33": "Kurulum ve onarım", "D35": "Enerji", "F": "İnşaat"}


def main() -> None:
    v = pd.read_excel(KAYNAK, header=None)
    kod = v.iloc[9:73, 1].astype(str).str.strip().tolist()
    ad = v.iloc[9:73, 2].astype(str).str.split("\n").str[0].str.strip().tolist()
    p1 = next(i for i in range(73, len(v)) if str(v.iloc[i, 1]).strip() == "P.1")
    Z = v.iloc[9:73, 3:67].astype(float).values
    x = v.iloc[p1, 3:67].astype(float).values
    L = np.linalg.inv(np.eye(len(x)) - Z / x)
    out = pd.DataFrame({"no": range(1, len(x) + 1), "kod": kod, "sektor": ad,
                        "kisa": [KISA.get(k, a) for k, a in zip(kod, ad)],
                        "geri": L.sum(0).round(4), "ileri": L.sum(1).round(4)})
    out.to_csv(CIKTI, index=False)
    print(f"{CIKTI.name}: {len(out)} sektör")


if __name__ == "__main__":
    main()
