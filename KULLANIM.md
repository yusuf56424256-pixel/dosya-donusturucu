# Dosya Dönüştürücü

Dosyaları başka formatlara çeviren küçük bir Windows programı.

## Nasıl açılır?

**`Dönüştürücüyü Aç.bat`** dosyasına çift tıkla.

1. Dosyayı pencereye sürükle (ya da kutuya tıklayıp seç).
2. Hedef formatı seç.
3. **Dönüştür**'e bas. Yeni dosya, aksi seçilmedikçe asıl dosyanın yanına kaydedilir.
   Aynı adda bir dosya varsa üzerine yazılmaz; `ad (1).png` gibi yeni bir ad verilir.

## Küçültme (sıkıştırma)

Pencerenin üstündeki **Küçült (sıkıştır)** sekmesine geç, dosyayı bırak, seviyeyi seç:

| Seviye | Ne yapar |
|---|---|
| Az | Kalite neredeyse aynı kalır; çok büyük fotoğraflar en fazla 3840 piksele indirilir |
| Orta (önerilen) | Fark gözle neredeyse görülmez; fotoğraflar en fazla 2560 piksel olur |
| Çok | En küçük boyut (e-posta / WhatsApp için); fotoğraflar en fazla 1600 piksel olur |

- Küçültülebilenler: fotoğraflar (JPG, PNG, WEBP, HEIC, AVIF, TIFF, BMP…), PDF ve
  DOCX / PPTX / XLSX (içlerindeki fotoğraflar küçültülür, yazı ve düzen aynen kalır).
- Asıl dosyaya dokunulmaz; sonuç `ad (küçük).jpg` gibi yeni bir dosyaya kaydedilir ve
  ne kadar küçüldüğü gösterilir.
- HEIC, BMP gibi formatlar küçültülünce JPG olarak kaydedilir (saydamsa PNG).
- PNG kayıpsız bir formattır; kaliteyi bozmamak için yalnızca boyutu küçültülür. Çok daha
  küçük dosya için **Dönüştür** sekmesinden JPG ya da WEBP'ye çevir.
- Dosya zaten iyi sıkıştırılmışsa ve daha küçük olmuyorsa yeni dosya oluşturulmaz.

## Neler dönüştürülebilir?

| Kaynak | Hedefler |
|---|---|
| Resim: JPG, PNG, WEBP, BMP, GIF, ICO, TIFF, HEIC (iPhone), AVIF | PNG, JPG, WEBP, BMP, GIF, ICO, TIFF, AVIF, PDF |
| Word: DOC, DOCX, RTF, ODT, TXT | PDF, DOCX, DOC, RTF, ODT, TXT, HTML |
| Excel: XLS, XLSX, ODS, CSV | PDF, XLSX, XLS, ODS, CSV |
| PowerPoint: PPT, PPTX, ODP | PDF, PPTX, PPT, ODP, PNG / JPG (her slayt ayrı resim) |
| PDF | DOCX (Word), PNG / JPG / WEBP (her sayfa ayrı resim), TXT |

Notlar:
- Word, Excel ve PowerPoint dönüşümleri bilgisayardaki Microsoft Office ile yapılır.
  Arka planda görünmez açılır, senin açık belgelerine dokunmaz.
- Çok sayfalı PDF ya da sunum resme çevrilince, sayfalar `… sayfaları` / `… slaytları`
  adlı yeni bir klasöre kaydedilir.
- Hareketli GIF → WEBP (ve tersi) dönüşümünde animasyon korunur.
- Saydam bir resim JPG / BMP / PDF'e çevrilince saydam alanlar beyaz olur
  (bu formatlar saydamlığı desteklemez).
- Excel'den CSV'ye çevirirken yalnızca ilk sayfa (aktif sayfa) kaydedilir.
- PDF → Word dönüşümünde düzen büyük ölçüde korunur, ama karmaşık PDF'lerde
  küçük kaymalar olabilir.
- Şifreli dosyalar dönüştürülemez; önce şifreyi kaldırman gerekir.

## Başka bilgisayarda kullanmak (flash bellek)

`Taşınabilir` klasöründe Python gerektirmeyen hazır bir sürüm var:

- **`Dosya Dönüştürücü.zip`** (93 MB): Flash belleğe bunu kopyala, diğer bilgisayarda
  zip'ten çıkar, içindeki `Dosya Dönüştürücü.exe`'ye çift tıkla. Tek dosya olduğu için
  kopyalaması çok daha hızlıdır.
- **`Dosya Dönüştürücü\`** klasörü (235 MB): Zip'ten çıkarılmış hâli. Doğrudan flash
  bellekten de çalışır. `_internal` klasörünü exe'nin yanından ayırma.

Diğer bilgisayarda Windows 10/11 (64 bit) yeterli. Word/Excel/PowerPoint dönüşümleri için
orada da Microsoft Office kurulu olmalı; resim ve PDF dönüşümleri Office olmadan çalışır.
İlk açılışta Windows "Bilgisayarınız korundu" derse: **Ek bilgi → Yine de çalıştır**.

Kodda değişiklik yaptıktan sonra taşınabilir sürümü yenilemek için:

```
python exe_olustur.py
```

## Python ile çalıştırmak

Python 3.10 veya daha yenisi gerekir. Klasörde bir terminal açıp:

```
python -m pip install -r requirements.txt pyinstaller
```

## Dosyalar

- `donusturucu.pyw`: pencereli arayüz
- `motor.py`: dönüştürme işlemleri
- `exe_olustur.py`: taşınabilir sürümü (exe + zip) oluşturur
- `simge.ico`: program simgesi
