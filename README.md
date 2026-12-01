# Dosya Dönüştürücü

Fotoğraf, PDF, Word, Excel ve PowerPoint dosyalarını başka formatlara çeviren ve küçülten, ücretsiz bir Windows programı. Dosyalar internete yüklenmez; her şey kendi bilgisayarınızda yapılır.

**[⬇ İndir (Windows 10 / 11, 64 bit)](https://github.com/yusuf56424256-pixel/dosya-donusturucu/releases/latest/download/Dosya-Donusturucu-Windows.zip)** · [techsai.com.tr](https://techsai.com.tr/donusturucu/)

## Neler yapar?

| Kaynak | Hedefler |
|---|---|
| Resim: JPG, PNG, WEBP, BMP, GIF, ICO, TIFF, HEIC (iPhone), AVIF | PNG, JPG, WEBP, BMP, GIF, ICO, TIFF, AVIF, PDF |
| Word: DOC, DOCX, RTF, ODT, TXT | PDF, DOCX, DOC, RTF, ODT, TXT, HTML |
| Excel: XLS, XLSX, ODS, CSV | PDF, XLSX, XLS, ODS, CSV |
| PowerPoint: PPT, PPTX, ODP | PDF, PPTX, PPT, ODP, PNG / JPG (her slayt ayrı resim) |
| PDF | DOCX (Word), PNG / JPG / WEBP (her sayfa ayrı resim), TXT |

**Küçültme:** fotoğrafları, PDF'leri ve DOCX / PPTX / XLSX dosyalarını (içlerindeki fotoğrafları) kaliteyi gözle görülür bozmadan küçültür. Asıl dosyaya dokunulmaz; sonuç yeni bir dosyaya kaydedilir.

Ayrıntılı kullanım: [KULLANIM.md](KULLANIM.md)

## Kurulum

1. Yukarıdaki bağlantıdan zip dosyasını indirin ve bir klasöre çıkarın.
2. `Dosya Dönüştürücü.exe` dosyasına çift tıklayın. Kurulum gerekmez.
3. Windows "Bilgisayarınız korundu" derse: **Ek bilgi → Yine de çalıştır**. Program dijital olarak imzalanmadığı için bu uyarı görünür.

Word, Excel ve PowerPoint dönüşümleri için bilgisayarda Microsoft Office kurulu olmalıdır. Resim ve PDF dönüşümleri Office olmadan çalışır.

## Kaynak koddan çalıştırma

Python 3.10 veya daha yenisi gerekir:

```
python -m pip install -r requirements.txt
pythonw donusturucu.pyw
```

Taşınabilir sürümü (exe + zip) oluşturmak için: `python -m pip install pyinstaller` ve ardından `python exe_olustur.py`.

## Lisans

Bu program [GNU Affero Genel Kamu Lisansı v3](LICENSE) (AGPL-3.0) ile dağıtılır. Ücretsizdir; kaynak kodu bu depodadır. Program **olduğu gibi** sunulur, hiçbir garanti verilmez. Dönüştürmeden önce önemli dosyalarınızın yedeğini almanızı öneririz.

Programın içinde kullanılan açık kaynak bileşenler ve lisansları:

| Bileşen | Lisans |
|---|---|
| [PyMuPDF](https://github.com/pymupdf/PyMuPDF) | AGPL-3.0 |
| [pdf2docx](https://github.com/ArtifexSoftware/pdf2docx) | MIT |
| [Pillow](https://github.com/python-pillow/Pillow) | MIT-CMU |
| [pillow-heif](https://github.com/bigcat88/pillow_heif) (libheif, libde265: LGPL-3.0; x265: GPL-2.0+) | BSD-3-Clause |
| [OpenCV](https://github.com/opencv/opencv-python) | Apache-2.0 / MIT |
| [NumPy](https://numpy.org) | BSD-3-Clause |
| [pywin32](https://github.com/mhammond/pywin32) | PSF |
| [tkinterdnd2](https://github.com/Eliav2/tkinterdnd2) | MIT |
| [psutil](https://github.com/giampaolo/psutil) | BSD-3-Clause |
| [Python](https://www.python.org) | PSF |
| [PyInstaller](https://pyinstaller.org) | GPL-2.0 (paketlenen programlar için istisnalı) |

Bileşenlerin kaynak kodları yukarıdaki bağlantılardadır.
