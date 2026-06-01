# YÖKTEZ → Excel

YÖK Ulusal Tez Merkezi (tez.yok.gov.tr) arama sonuçlarındaki tezlerin künye,
özet, anahtar kelime ve danışman bilgisini toplayıp düzenli, iki sayfalı
(Tezler + Özet) Excel dosyalarına çeviren basit ve açık kaynak bir araç.

> *A simple open-source tool to collect thesis metadata, abstracts, keywords and
> advisors from Turkey's National Thesis Center and export them to formatted Excel.*

Sistem iki parçadan oluşur:

1. **`yoktez_konsol_kodu.js`** — Tarayıcıda çalışır, veriyi `tez_tam.json` olarak indirir.
2. **`yoktez_to_excel.py`** — Bilgisayarında çalışır, JSON'(lar)ı Excel'e çevirir.

---

## Neden iki parça?

Künye dışındaki veriler (özet, anahtar kelime, danışman) YÖKTEZ'de yalnızca
oturum açık kullanıcı tarafından, sitenin kendi veri ucundan (`tezBilgiDetay.jsp`)
canlı çekilebiliyor. Bu yüzden toplama kısmı tarayıcıda çalışmak zorunda. Excel'e
dönüştürme ise tamamen yereldir.

---

## Kurulum

- **Python 3** gerekir.
- Tek bağımlılık:

  ```bash
  pip install openpyxl
  ```

---

## Kullanım

### Adım 1 — Veriyi toplama (tarayıcı)

1. tez.yok.gov.tr'de aramanı yap; sonuç listesi ekranda ve oturumun açık olsun.
2. **F12** → **Console**.
3. Tarayıcı yapıştırmayı engellerse konsola `allow pasting` yazıp Enter.
4. `yoktez_konsol_kodu.js` içeriğinin tamamını yapıştır, Enter.
5. İşlem bitince **`tez_tam.json`** otomatik iner.

Farklı aramalar için (anasanat/anabilim, YL/doktora) ayrı ayrı çalıştır; inen
dosyaları anlamlı adlarla yeniden adlandır. Sonuçlar çok sayfalıysa her sayfada
ayrı çalıştır.

### Adım 2 — Excel'e çevirme (yerel)

```bash
# Tek dosya:
python yoktez_to_excel.py tez_tam.json

# Birden fazla dosya:
python yoktez_to_excel.py anasanat_doktora.json anabilim_yl.json

# Klasördeki tüm json'lar:
python yoktez_to_excel.py
```

Her JSON için aynı adlı bir `.xlsx` üretilir. Windows'ta `python` çalışmazsa `py`
dene.

---

## Çıktı

- **Tezler** — 18 sütun: No, Tez No, Yazar, Yıl, Tür, Dil, Konu, Üniversite,
  Enstitü, Anasanat/Anabilim Dalı, Danışman, Anahtar Kelimeler (TR/EN),
  Başlık (TR/EN), Türkçe Özet, İngilizce Özet, Erişim Durumu.
- **Özet** — yıllara/üniversitelere göre dağılım, danışman dağılımı (≥2 tez),
  erişim durumu ve en sık 25 anahtar kelime. Dağılımlar COUNTIF formülleriyle
  yazılır; Excel/LibreOffice'te açınca otomatik hesaplanır.

---

## Sorumlu kullanım / Sorumluluk reddi

- Bu araç yalnızca **akademik amaçlı** kullanım içindir ve YÖK Ulusal Tez
  Merkezi'nin kullanım koşullarına uygun kullanılmalıdır.
- Konsol kodunda sunucuyu yormamak için istekler arasında bekleme bırakılmıştır;
  bu bekleme **kaldırılmamalıdır**.
- **Toplanan veriyi (özetler, başlıklar vb.) bu depoya veya başka bir yere toplu
  olarak yeniden yayınlamayın.** Tez içerikleri telifli olup ilgili yazarlara/
  kuruma aittir. Bu depo yalnızca *aracı* paylaşır, veriyi değil. (`.gitignore`
  veri dosyalarını dışlayacak şekilde ayarlıdır.)
- Site arayüzü değişirse koddaki seçicilerin (`.result-card`, `tezBilgiDetay.jsp`)
  güncellenmesi gerekebilir.
- Yazılım "olduğu gibi" sunulur; herhangi bir garanti verilmez (bkz. LICENSE).

---

## Lisans

[MIT](LICENSE)
