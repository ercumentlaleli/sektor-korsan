# Sektör veri atlası

İmalat sanayii için TÜİK ve TCMB verilerini gösteren bir Streamlit panosu. sektorel.streamlit.app örnek alınarak yapıldı.

## Sekmeler
- **Atlas**: Yedi gösterge (üretim, ciro, kapasite kullanımı, ihracat, ithalat, ücretli çalışan (kişi sayısıyla), Yİ-ÜFE); karta tıklanınca büyük grafik ve sektör haritası o göstergeye geçer
- **Üretim ve fiyat**: Sektör seçimi, üretim endeksi, sektör sıralaması, sektörel ÜFE, son 24 ayın ısı haritası, üretici fiyatları, sektöre göre dış ticaret. Sektör seçilince alt sektörler (NACE 4'lü üretim, satış payı, üretici fiyatları) ve yıllık dış ticaret değişimi gösterilir
- **İstihdam ve ciro**: Ücretli çalışan, nominal ve reel ciro, yurt içi ve yurt dışı ciro, sektör karşılaştırması
- **TCMB**: Sektör seçimi ve dönem/para birimi ayarı; sektörün kapasite kullanım oranı (imalatla karşılaştırmalı), reel efektif kur, USD/TRY, sektör kredileri (nakdi kredi, büyüme, imalat içindeki pay, tahsili gecikmiş alacak oranı)
- **Haber**: Sektöre göre son 3 ayın öne çıkan 20 haberi (Google Haberler sıralaması; okunma sayıları açık olmadığından) ve yurt içi / yurt dışı sektör raporları
- **Ürünler**: Satış değeri (₺ ve yıllık ortalama kurla $), hacim ve birim fiyat ayrıştırması; sektörün yurt içi pazarı (Yıllık Sanayi ve Hizmet İstatistikleri üretim değeri − ihracat + ithalat, ithalat nüfuzu, 2014–); ürün bazında en büyük, ithalata en bağımlı, en hızlı büyüyen ve daralan pazarlar; ürün tablosu
- **NACE 4'lü**: 3'lü ve 4'lü NACE düzeyinde sanayi üretim endeksleri
- **Firmalar**: İSO 500 ve İkinci 500 listeleri; pazar yapısı, il haritası (satış, firma, çalışan, ihracat, FAVÖK marjı, satış değişimi) ve il seçimi, büyüme, firma listesi
- **Sunum**: Yatay çizgilerle ayrılmış slaytlar. **Sunumu indir (PPTX + Excel)** düğmesi bir ZIP indirir: her slaytı bir PowerPoint slaytına çeviren düzenlenebilir sunum (16:9) ve her slaytın grafik ve tablo verilerinin ayrı bir sayfada ("Slayt 1", "Slayt 2" …) durduğu Excel dosyası. Her sayfanın altında "Verinin özgün hali ve yapılan işlemler" bölümü vardır: kaynaktan alınan ham veri (aylık seviyeler, ürün/firma düzeyi tablolar, yıllık tutarlar) ve slayttaki sayıları üreten işlemler (yıllık değişim, 12 aylık toplam, yıllık ortalama, yılbaşından bugüne değişim, pay, oran, bileşik büyüme, hacim/fiyat ayrıştırması, endeks) Excel formülü olarak yazılır; ham veri değiştirilince sonuçlar yeniden hesaplanır (`pptx_sunum.ham_yaz`). Sunumdaki grafikler bu Excel dosyasına bağlıdır (iki dosya aynı klasördeyken Excel'deki değişiklik, PowerPoint'te bağlantılar güncellenince grafiklere yansır; `pptx_sunum.VeriKitabi`). Sunumda: metinler metin kutusu, kartlar şekil, grafikler PowerPoint'in kendi grafikleri (verileri, adı ve kaynağı yazılı gömülü Excel sayfasıyla), tablolar PowerPoint tablosu, haritalar il/ülke sınırlarından çizilmiş düzenlenebilir şekillerdir (`pptx_sunum.py`, python-pptx; dünya sınırları `data/dunya_ulkeler.geojson`, Natural Earth 1:110m). Slaytlar: 1 imalat sanayii üretimi (yılbaşından bugüne büyüme, gösterge kartları ve her kartın altında en yüksek/en düşük 3 sektör) · 2 alt sektörlerin üretim payı (TÜİK Yıllık Sanayi ve Hizmet İstatistikleri, üretim değeri; `data/tuik_yillik_uretim_degeri.csv`, `scripts/guncelle.py --tuik` ile güncellenir) · 3 alt sektörlerin üretim büyümesi · 4 kapasite kullanım oranı · 5 imalat sanayii dış ticareti 2019– (değişim, tutar, karşılama oranı ve IMF ile yükselen piyasalar, değerlendirme) · 6 bölgelere göre ihracat (TİM) · 7 ülkelere göre ihracat (harita, ilk 20 ülke) · 8 sektörlere ve pazarlara göre ihracat tablosu (TİM) · 9 sektörlere göre dış ticaret · 10 bölgelere göre ithalat (IMF IMTS) · 11 IMF büyüme tahminleri (WEO) · 12–19 seçili sektör (sekmenin üstündeki, sunuma girmeyen seçim kutusu): ürün istatistikleri (üretim değeri, yurt içi pazar, ithalatın pazardaki ve ihracatın üretimdeki payı TÜİK Yıllık Sanayi ve Hizmet İstatistikleri'nden; ürün sayısı, ilk 10 ürünün payı, hacim ve birim fiyat sanayi ürün istatistiklerinin 6 haneli CPA düzeyinden), üretim ve dış ticaret büyümesi (yıllık, yılbaşından bugüne, son ay), alt sektörler (NACE 3'lü; ağaç ve mobilyada 4'lü), dış ticaret, kredi, İSO 1000 firmaları ve illere dağılımı, haberler ve raporlar (son 31 gün) · 20–21 içi boş 16 kutulu slaytlar (doldurulmak üzere) · Ek slaytlar: 22 sektör haritası, 23 istihdam, ciro ve kapasite kullanımı, 24 kilit sektörler (TÜİK yurtiçi üretim girdi-çıktı tablosu 2023, Rasmussen ileri ve geri bağlantıları; `scripts/girdi_cikti.py`), 25 seçili sektörün üretim slaytı · Biçim: yorum metinleri #F7F8F5 dolgulu kutularda; büyük harfli başlıklar Türkçe kurala göre (i → İ); negatif değerleri kırmızı tonla boyanmış çubuk grafiklerinde bu rengin lejantı ve kırmızı veri etiketleri; yığılmış sütunlarda toplam sütunun üstünde; İSO 1000 il haritalarında tek firmalı illerin firma adları dipnotta
- **Sunum toplu**: Sunum sekmesindeki sayfanın tüm sektörler için hazırlanmış hali (**Toplu sunumu hazırla** düğmesiyle açılır, uzun sürdüğü için kapatılabilir). 1–11. imalat sanayii slaytları aynıdır; ardından her sektörün 12–21. slaytları NACE sırasıyla (gıda, içecek, tütün, tekstil …) alt alta gelir, numaralar sırayla devam eder. Ek slaytlar (sektör haritası, istihdam/ciro/KKO, kilit sektörler) ve her sektörün üretim slaytı en sondadır. **Tüm sektörler sunumunu indir (PPTX + Excel)** düğmesi Sunum sekmesindekiyle aynı ZIP'i (sunum + bağlı Excel) indirir. **Kısa sunumu hazırla** düğmesi kısa sürümü açar: ek slaytlar yok, risk slaytı her sektörde tek sayfa, 1. slaytın üretim kartı (ve altındaki sıralama) yılbaşından bugüne değişimi gösterir; içecek, tütün, deri, kok ve petrol, diğer imalat ile kurulum ve onarım sektörleri yer almaz (`KISA_HARIC`).
- **Kod analizi**: PRODTR ya da GTİP koduyla arama; ürünün TL, dolar ve reel büyümesi, NACE sınıfı, sektör içindeki yeri ve eşleşen GTİP kodları
Her sekmenin üstünde **Sunumu indir (PPTX)** düğmesi var: sekmenin ekranda görünen hali (seçili sektörle) tarayıcıda görüntüye çevrilir ve her bölüm (01, 02 …) bir slayt olur; slaytlar ekranla birebir aynıdır. Slayta sığmayacak kadar uzun bölümler satır aralarından bölünür (`sunum_js.py`, modern-screenshot + PptxGenJS, sunucuda ek kurulum gerekmez). Atlas'taki **Tüm sekmeler (PPTX)** düğmesi, Atlas'ta seçili sektör için tüm sekmeleri (Veri ve Sunum hariç) sırayla yakalayıp kapaklı tek bir sunumda birleştirir. Atlas'ta seçilen sektör diğer sekmelerin sektör seçimine de aktarılır.

- **Veri**: Tablolar, CSV ve Excel indirme

## Çalıştırma
```bash
pip install -r requirements.txt
streamlit run app.py
```

## Veri
Uygulama yalnızca `data/` klasöründeki CSV'leri okur; bu yüzden anında açılır, anahtar olmadan da çalışır. CSV'leri yenilemek için:
```bash
python scripts/guncelle.py          # EVDS + TÜİK (aylık veriler)
python scripts/guncelle.py --evds   # yalnızca EVDS
python scripts/guncelle.py --tuik   # yalnızca TÜİK
python scripts/guncelle.py --bddk   # yalnızca BDDK sektörel kredi dağılımı
python scripts/guncelle.py --imf    # yalnızca IMF dış ticaret (yükselen piyasalar)
python scripts/guncelle.py --iso    # yalnızca İSO 500 (yılda bir, yeni liste çıkınca)
```
Kenar çubuğundaki **Verileri şimdi güncelle** düğmesi de aynı betiği çalıştırır. Gerekli ortam değişkenleri `EVDS_API_KEY` ve `TUIK_API_KEY`. Betik günlük olarak cron ya da GitHub Actions ile çalıştırılabilir.

| Dosya | Kaynak | İçerik |
|---|---|---|
| `makro.csv` | EVDS | İmalat SÜE, Yİ-ÜFE, TÜFE, YD-ÜFE, kapasite kullanım oranı, reel efektif kur |
| `sektor_sue.csv` | EVDS | 23 sektörün sanayi üretim endeksi |
| `usdtry.csv` | EVDS | Aylık ortalama USD/TRY |
| `kko_sektor.csv` | EVDS | Sektörlere göre kapasite kullanım oranı |
| `kredi_sektor.csv` | EVDS (TCMB sektör bilançoları) | Sektörlere göre yıl sonu nakdi kredi ve tasfiye olunacak krediler (2009–) |
| `tuik_ucretli_calisan.csv` | TÜİK SDMX | Ücretli çalışan sayısı, sektörlere göre |
| `tuik_ciro*.csv` | TÜİK SDMX | Ciro endeksi (toplam, yurt içi, yurt dışı), sektörlere göre |
| `tuik_yiufe.csv`, `tuik_ydufe.csv` | TÜİK SDMX | Sektörel Yİ-ÜFE ve YD-ÜFE |
| `tuik_nace34.csv`, `nace_adlari.csv` | TÜİK SDMX | NACE 3'lü ve 4'lü sanayi üretim endeksleri ve adları |
| `tuik_yiufe34.csv`, `tuik_ydufe34.csv` | TÜİK SDMX | NACE 3'lü ve 4'lü Yİ-ÜFE ve YD-ÜFE (alt sektörler) |
| `dt_ihracat.csv`, `dt_ithalat.csv` | TÜİK, EVDS üzerinden | ISIC Rev.4'e göre aylık ihracat ve ithalat (bin $) |
| `iso500.csv` | iso500.org.tr | İSO 500 ve İkinci 500 (2024, 2025) |
| `tr_iller.geojson` | Turkey-Maps-GeoJSON (Apache-2.0) | İl sınırları |
| `urun_*.csv`, `prodtr_*.csv` | TÜİK Sanayi Ürün İstatistikleri (`data/ham/`) | 2005–2025 PRODTR satış değeri, miktar |
| `urun6_*.csv` | TÜİK Sanayi Ürün İstatistikleri (`data/ham/`) | 6 haneli (CPA) satış değeri, miktar, gizlilik; sunumdaki ürün ve alt sektör hesapları |
| `gtip_prodtr.csv`, `pazar_grup.csv` | TÜİK GTİP–PRODTR eşlemesi (`data/ham/`) | Eşleme ve pazar grupları |
| `comtrade_hs6.csv` | UN Comtrade (anahtarsız) | Türkiye'nin HS6 düzeyinde yıllık ithalat ve ihracatı |
| `bddk_sektor_kredi.csv` | BDDK aylık bülten (anahtarsız, `bddkdata`, `scripts/bddk.py`) | İmalat alt kalemlerinin nakdi ve takipteki kredileri, geçen yıl Aralık'tan son aya (bin TL; BDDK sınıflaması) |
| `tim_ulke_yillik.csv` | TİM (`scripts/tim.py`) | Ülkelere göre yıllık ihracat 2019– ve son yılın yılbaşından bugüne (1000 $); bölgeler `bolgeler.py` |
| `tim_sektor_ulke.csv` | TİM (`scripts/tim.py`) | Ülkelere göre sektörel ihracat: son iki tam yıl ve son yılın yılbaşından bugüne (1000 $) |
| `imf_dis_ticaret.csv` | IMF ITG, SDMX API (anahtarsız, `scripts/imf.py`) | Türkiye, Meksika, Polonya, Hindistan, Brezilya, Endonezya, Güney Afrika: aylık mal ihracatı (FOB) ve ithalatı (CIF), $ |
| `imf_tur_ithalat_ulke.csv` | IMF IMTS (`scripts/imf.py`) | Türkiye'nin ortak ülkelere göre aylık ithalatı ($); ortak ülkesi açıklanmayan kısım ayrı satırda |
| `imf_weo_buyume.csv` | IMF WEO, DataMapper (`scripts/imf.py`) | Ülke gruplarının ve Türkiye'nin reel GSYH büyümesi ve tahminleri (%) |
| `tim_ulke_ihracat.csv` | TİM (anahtarsız, `scripts/tim.py`) | Ülkelere göre ihracat, son 12 ay ve önceki 12 ay (1000 $; ihracatçı birliklerine kayıtlı ihracat) |

## TÜİK SDMX
- İstemci `tuik.py` içinde. Anahtar `giris.tuik.gov.tr` üzerinden Bearer token'a çevrilir; veri `https://nsiws.tuik.gov.tr/rest/` adresinden SDMX-CSV olarak çekilir.
- Anahtar şu sırayla aranır: `TUIK_API_KEY` ortam değişkeni, `TUIK_SDMX_API_KEY` ortam değişkeni, `.streamlit/secrets.toml` içindeki `TUIK_API_KEY`.
- Göstergelerin hangi veri akışından geleceği `tuik_seriler.toml` dosyasında tanımlıdır. TÜİK servisi joker karakterli anahtarları kabul etmediği için veri akışları `all` ile çekilip süzülür. Yeni veri akışı eklemek için:
```bash
python scripts/tuik_kesfet.py --test        # anahtar ve bağlantı testi
python scripts/tuik_kesfet.py ciro sanayi   # adında bu kelimeler geçen veri akışları
python scripts/tuik_kesfet.py --boyut DF_X  # bir veri akışının boyutları ve örnek veri
```

## Ürün verileri hakkında
- `data/ham/` klasöründeki iki TÜİK dosyası `python scripts/urunler.py` ile işlenir; yeni yıl yayımlandığında dosyaları değiştirip betiği tekrar çalıştırmak yeterli.
- Gizli (c) PRODTR değerleri, açıklanan PRODCOM toplamından kalan fark olarak "(gizli alt kalemler)" satırına yazılır. Böylece imalat toplamı TÜİK'in açıkladığı toplamla tutarlıdır (2025: 16,7 trilyon ₺).
- Sektör düzeyinde yurt içi pazar (Sunum 12. ve 22. slayt, Ürünler sekmesi) = üretim değeri (TÜİK Yıllık Sanayi ve Hizmet İstatistikleri, yıllık ortalama kurla $) − ihracat + ithalat; üretim değeri gizli olan yıllar boş kalır.
- 6 haneli (CPA) düzey: TÜİK ayrıntıda gizli tuttuğu değerleri çoğu zaman 6 haneli toplamda yayımladığı için sunumdaki ürün sayısı, ilk 10 payı, hacim/birim fiyat ve alt sektör satış payları bu düzeyden hesaplanır (`scripts/urunler.py`, `cpa6`).
- Ürün bazında iç pazar = yurt içi satış ($) − ihracat + ithalat. GTİP üzerinden birbirine bağlı PRODTR kodları tek pazar grubu olarak toplanır. Eşleme 2018 GTİP'e, Comtrade verisi HS 2022'ye dayandığı için bazı kodlarda sapma olabilir.

## Yayınlama

### 1. GitHub
Bu klasörü bir GitHub deposuna gönderin (`main` dalı).

### 2. Streamlit Community Cloud
1. share.streamlit.io adresinde GitHub hesabınızla giriş yapın → **Create app** → deponuzu, `main` dalını ve `app.py` dosyasını seçin.
2. **Advanced settings** bölümünde Python sürümünü **3.12** seçin.
3. **Secrets** alanına şunu yapıştırın (`.streamlit/secrets.toml.example` ile aynı):
   ```
   EVDS_API_KEY = "..."
   TUIK_API_KEY = "..."
   ```
4. **Deploy**. Depoya her yeni commit geldiğinde uygulama kendini yeniden yükler.

### 3. Günlük otomatik güncelleme (GitHub Actions)
`.github/workflows/veri-guncelle.yml` hafta içi her gün 10:47 ve 15:47'de (TSİ) EVDS ve TÜİK verilerini çeker. Yılda bir yayımlanan İSO 500 ve ürün verileri dahil değildir; bunlar için elle çalıştırırken kapsam alanına `--iso` ya da `--urun` yazın. Değişiklik varsa `data/` klasörünü commit'ler. Streamlit Cloud bu commit'le uygulamayı günceller.

Depoda **Settings → Secrets and variables → Actions → New repository secret** ile iki secret ekleyin:
- `EVDS_API_KEY`
- `TUIK_API_KEY`

Elle çalıştırmak için: **Actions → Verileri güncelle → Run workflow**.
