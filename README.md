# Model Dökümü (Rhino 8)

**Rhino'su olmayan biri modeli nasıl okur? Açık modeli resimli bir PDF'e, parça listesine ve ölçü dosyasına çeviren Rhino 8 aracı.**

*Model export for people without Rhino (Rhino 8, Python 3): four views, a parts list with sizes and volumes (CSV for Excel), a PDF sheet and a JSON file. English summary at the bottom.*

![Model Dökümü](gorseller/ana.png)

---

## Ne işe yarar?

Fiyat sorduğun atölyede ya da ekip arkadaşında Rhino olmayabilir. Ekran görüntüsünde ölçü yoktur, parçaları tek tek ölçmek de zaman alır. Model Dökümü bu işi tek seferde yapar:

1. **ModelDokumu yazarsın.** Görünen bütün nesneleri ya da yalnız seçtiklerini alırsın.
2. **Hangi dosyaları istediğini işaretlersin.** Excel için parça listesi, resimli PDF, görünüş resimleri ve bütün ölçülerin JSON dosyası.
3. **Görünümü seçersin.** Perspektif, üst, ön ve sağ görünüş. Rhino'daki görünüm biçimi, resim boyutu ve zemin rengi değiştirilebilir.
4. **“Dökümü al”a basarsın.** Dosyalar tek klasöre yazılır. Aynı parçadan kaç tane olduğu kendiliğinden sayılır.

Modele hiçbir şey eklenmez, hiçbir şey değiştirilmez.

| Ayar penceresi | Sonuç penceresi |
|---|---|
| ![Ayar penceresi](gorseller/ayar.png) | ![Sonuç penceresi](gorseller/sonuc.png) |

## Örnek: masa lambası

Örnek model, araçlar için hazırlanan kollu bir masa lambası.

| Dosya (`lamba_2`) | İçinde ne var? |
|---|---|
| [`lamba_2_dokum.pdf`](ornek/ornek_cikti/lamba_2_dokum.pdf) | Dört görünüş ve parça listesi, tek sayfa |
| [`lamba_2_parcalar.csv`](ornek/ornek_cikti/lamba_2_parcalar.csv) | 12 parçanın adedi, dış ölçüsü, hacmi ve yüzey alanı (toplam 368,5 cm³) |
| [`lamba_2_dokum.json`](ornek/ornek_cikti/lamba_2_dokum.json) | Aynı bilgiler, başka scriptlerin ve yapay zekânın okuyabileceği biçimde |
| Dört `.png` | Perspektif, üst, ön ve sağ görünüş |

## Nasıl ölçüyor?

| Konu | Kural |
|---|---|
| Ölçü | Parçanın dış kutusudur (X × Y × Z). Model inç ya da cm ise ölçüler mm'ye çevrilir. |
| Aynı parça | Adı, katmanı, ölçüsü ve hacmi aynı olan parçalar tek satırda toplanır, adedi yazılır. |
| Blok | Parçalarına açılır, her kopya sayılır. |
| CSV | Türkçe Excel'de doğrudan açılır: noktalı virgül ayraç, virgüllü ondalık. |
| Gizli nesne | Dökülmez. |

### Neye bakmıyor?

- Delik ve yarıçap ölçüsü vermez. Ölçüler parçanın dış kutusudur.
- Teknik resmin yerine geçmez.

## Kurulum ve kullanım

Gereken: **Rhino 8** (Windows). Rhino 8'in kendi Python 3'ü kullanılır, ayrıca bir şey kurmak gerekmez. Araç 8.38 sürümünde denendi, daha eski bir 8 sürümün varsa önce Rhino'yu güncelle.

1. Bu depoyu indir: **Code → Download ZIP**, sonra bir klasöre çıkar.
2. Rhino'nun komut satırına bir kez şunu yaz (yolu kendi klasörüne göre düzelt):
   ```
   _-RunPythonScript "C:\...\rhino-model-dokumu-main\kurulum.py"
   ```
   Bu komut Rhino'ya **`ModelDokumu`** adında bir kısayol ekler.
3. Bundan sonra komut satırına **`ModelDokumu`** yazman yeterli. Ayar penceresi açılır.

Denemek için `ornek` klasöründeki bir modeli aç. Başka bir ayar gerekmez, doğrudan çalıştırabilirsin.

- Dosyalar modelin yanındaki `<model adı>_dokum` klasörüne yazılır. Başka bir klasör de seçilebilir.
- Parça adı nesnenin adından, nesnenin adı yoksa katmanın adından alınır. Nesnelere ad vermek raporu okunur yapar.
- Klasörü taşırsan 2. adımı yinele. Kaldırmak için Rhino'da **Options → Aliases** listesinden `ModelDokumu` satırını, sonra klasörü sil.

## Proje yapısı

```
model_dokumu.py     Araç: hesap + Eto penceresi
kurulum.py          'ModelDokumu' kısayolunu ekler
testler/sinama.py   Cevabı bilinen örneklerle sınama (Rhino'da çalışır)
ornek/              Örnek masa lambası ve aracın çıktısı
gorseller/          Ekran görüntüleri
kilavuz.pdf         Resimli kullanım kılavuzu
```

## Nasıl test edildi?

- **14 karşılaştırma.** Ölçüsü bilinen kutular, miller, bloklar, bir çizgi ve inç birimli model. Adet, hacim, yüzey alanı ve CSV satırları elle bulunan değerlerle aynı çıktı.
- **Gerçek kullanım.** ZIP dosyası, adında boşluk ve Türkçe harf olan bir klasöre çıkarıldı. Kurulum, kısayol, ayar penceresi ve sonuç penceresi Rhino 8.38'de sırayla denendi.

Sınamayı kendin çalıştırmak için Rhino'nun komut satırına `_-RunPythonScript "C:\...\rhino-model-dokumu-main\testler\sinama.py"` yaz. Açık modeline dokunmaz, geçici ve görünmeyen bir belge kullanır.

## Geliştirme notu

Bu aracı kendi projelerimde kullanmak için **yapay zekâ destekli bir iş akışıyla (Claude Code)** Python'da yazdım. Bu depodaki sürüm, onun herkesin Rhino'da pencereden kullanabileceği hâli. Projelerime ait tasarım dosyası ya da veri içermiyor.

Yedi araçlık serinin öteki parçaları: [Montaj Testi](https://github.com/AybarsYilmaz4/rhino-montaj-testi), [Dayanım Testi](https://github.com/AybarsYilmaz4/rhino-dayanim-testi), [Baskı Testi](https://github.com/AybarsYilmaz4/rhino-baski-testi), [Tolerans Testi](https://github.com/AybarsYilmaz4/rhino-tolerans-testi), [Devrilme Testi](https://github.com/AybarsYilmaz4/rhino-devrilme-testi), [Teslim Kontrolü](https://github.com/AybarsYilmaz4/rhino-teslim-kontrolu). Hepsi bir arada: [rhino-tasarim-testleri](https://github.com/AybarsYilmaz4/rhino-tasarim-testleri).

**Aybars Yılmaz**, Endüstriyel Tasarım (İstanbul Beykent Üniversitesi)

Lisans: [MIT](LICENSE)

---

### English summary

A Rhino 8 (CPython 3) tool with an Eto dialog that turns the open model into files anyone can read: four viewport images, a parts list for Excel (count, bounding size, volume, area), a PDF sheet that combines both, and a JSON file for scripts and AI assistants. Identical parts are counted, blocks are expanded and units are converted to mm. The model is not changed. Verified with 14 cases that have known answers. The interface and reports are in Turkish. Install by running `kurulum.py` once, then type `ModelDokumu` in Rhino. MIT licensed.
