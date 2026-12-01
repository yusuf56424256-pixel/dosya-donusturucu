"""Dönüştürme motoru: hangi dosyanın neye dönüşebileceğini bilir ve dönüşümü yapar.

Resimler Pillow ile, PDF'ler PyMuPDF / pdf2docx ile, Word-Excel-PowerPoint
dosyaları ise bilgisayardaki Microsoft Office üzerinden dönüştürülür.
"""

import csv
import ctypes
import io
import locale
import tempfile
import threading
import time
import zipfile
from concurrent.futures import ThreadPoolExecutor
from pathlib import Path

from PIL import Image, ImageOps

try:
    import pillow_heif

    pillow_heif.register_heif_opener()
except ImportError:
    pass


class DonusumHatasi(Exception):
    """Kullanıcıya gösterilebilecek, anlaşılır bir hata."""


RESIM_GIRIS = {
    ".jpg", ".jpeg", ".jfif", ".png", ".webp", ".bmp", ".gif", ".ico",
    ".tif", ".tiff", ".heic", ".heif", ".avif", ".tga", ".ppm",
}
WORD_GIRIS = {".doc", ".docx", ".docm", ".rtf", ".odt", ".txt"}
EXCEL_GIRIS = {".xls", ".xlsx", ".xlsm", ".ods", ".csv"}
POWERPOINT_GIRIS = {".ppt", ".pptx", ".pptm", ".odp"}
PDF_GIRIS = {".pdf"}

RESIM_CIKIS = ["PNG", "JPG", "WEBP", "BMP", "GIF", "ICO", "TIFF", "AVIF", "PDF"]
WORD_CIKIS = ["PDF", "DOCX", "DOC", "RTF", "ODT", "TXT", "HTML"]
EXCEL_CIKIS = ["PDF", "XLSX", "XLS", "ODS", "CSV"]
POWERPOINT_CIKIS = ["PDF", "PPTX", "PPT", "ODP", "PNG", "JPG"]
PDF_CIKIS = ["DOCX", "PNG", "JPG", "WEBP", "TXT"]

# Aynı formatın farklı uzantıları ("jpeg" seçiliyken "JPG" teklif edilmesin diye)
_ESDEGER = {".jpeg": "JPG", ".jfif": "JPG", ".jpg": "JPG", ".tif": "TIFF", ".tiff": "TIFF"}

_PILLOW_FORMATI = {"JPG": "JPEG"}

# Office kayıt kodları (Microsoft'un sabitleri)
_WORD_KODLARI = {"DOCX": 16, "DOC": 0, "RTF": 6, "ODT": 23, "TXT": 2, "HTML": 10}
_EXCEL_KODLARI = {"XLSX": 51, "XLS": 56, "ODS": 60, "CSV": 6}
_POWERPOINT_KODLARI = {"PDF": 32, "PPTX": 24, "PPT": 1, "ODP": 35}

PDF_SAYFA_DPI = 200

_SAHTE_SIFRE = "sifre-yok-0"


def tur(yol):
    """Dosyanın türünü döndürür: 'resim', 'word', 'excel', 'powerpoint', 'pdf' ya da None."""
    uzanti = Path(yol).suffix.lower()
    for ad, kume in (
        ("resim", RESIM_GIRIS),
        ("word", WORD_GIRIS),
        ("excel", EXCEL_GIRIS),
        ("powerpoint", POWERPOINT_GIRIS),
        ("pdf", PDF_GIRIS),
    ):
        if uzanti in kume:
            return ad
    return None


def hedefler(yol):
    """Bu dosyanın dönüştürülebileceği formatların listesi (kendi formatı hariç)."""
    secenekler = {
        "resim": RESIM_CIKIS,
        "word": WORD_CIKIS,
        "excel": EXCEL_CIKIS,
        "powerpoint": POWERPOINT_CIKIS,
        "pdf": PDF_CIKIS,
    }.get(tur(yol), [])
    uzanti = Path(yol).suffix.lower()
    kendisi = _ESDEGER.get(uzanti, uzanti.lstrip(".").upper())
    return [h for h in secenekler if h != kendisi]


def bos_yol(yol):
    """Var olan bir dosyanın üzerine yazmamak için 'ad (1).png' gibi boş bir yol bulur."""
    yol = Path(yol)
    if not yol.exists():
        return yol
    i = 1
    while True:
        aday = yol.with_name(f"{yol.stem} ({i}){yol.suffix}")
        if not aday.exists():
            return aday
        i += 1


def donustur(kaynak, hedef, cikis_klasoru=None, durum=lambda metin: None):
    """Dosyayı `hedef` formatına dönüştürür.

    Oluşan dosyanın yolunu döndürür. Çok sayfalı PDF'ten ya da sunumdan resim
    çıkarıldığında tek dosya yerine bir klasör oluşur ve onun yolu döner.
    """
    kaynak = Path(kaynak).resolve()
    if not kaynak.is_file():
        raise DonusumHatasi("Dosya bulunamadı. Taşınmış ya da silinmiş olabilir.")
    hedef = hedef.upper()
    if hedef not in hedefler(kaynak):
        raise DonusumHatasi(f"{kaynak.suffix} dosyası {hedef} formatına dönüştürülemiyor.")

    klasor = Path(cikis_klasoru) if cikis_klasoru else kaynak.parent
    klasor.mkdir(parents=True, exist_ok=True)
    cikti = bos_yol(klasor / f"{kaynak.stem}.{hedef.lower()}")

    if _sifreli_office_mi(kaynak):
        raise DonusumHatasi("Bu dosya şifreli. Önce Office'te açıp şifresini kaldırman gerekiyor.")

    islem = {
        "resim": _resimden,
        "word": _worddan,
        "excel": _excelden,
        "powerpoint": _powerpointten,
        "pdf": _pdften,
    }[tur(kaynak)]
    try:
        if islem in (_worddan, _excelden, _powerpointten):
            return _office_is_parcaciginda(islem, kaynak, hedef, cikti, durum)
        return islem(kaynak, hedef, cikti, durum)
    except DonusumHatasi:
        raise
    except Exception as hata:
        raise DonusumHatasi(f"Dönüştürme başarısız oldu:\n{hata}") from hata


def _sifreli_office_mi(kaynak):
    """Şifreli docx/xlsx/pptx, ZIP yerine eski OLE kabının içinde saklanır; ondan tanınır."""
    if kaynak.suffix.lower() not in {".docx", ".docm", ".xlsx", ".xlsm", ".pptx", ".pptm"}:
        return False
    with open(kaynak, "rb") as f:
        return f.read(8) == b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1"


# --- Sıkıştırma (küçültme) ---------------------------------------------------

SIKISTIRMA_SEVIYELERI = {
    # kalite: JPEG/WEBP kalitesi, kenar: en uzun kenarın en fazla piksel sayısı,
    # dpi: PDF içindeki resimlerin hedef çözünürlüğü
    "Az": {"kalite": 85, "kenar": 3840, "dpi": 200},
    "Orta": {"kalite": 75, "kenar": 2560, "dpi": 150},
    "Çok": {"kalite": 60, "kenar": 1600, "dpi": 100},
}

# Bu formatlar küçültülürken kendi formatında kalır; diğerleri (HEIC, BMP...) JPG/PNG olur
_FORMATI_KORUNAN = {"JPG", "PNG", "WEBP", "AVIF", "TIFF"}
# İçinde resimleri ZIP olarak taşıyan belge türleri
_ZIPLI_BELGE = {".docx", ".docm", ".pptx", ".pptm", ".xlsx", ".xlsm", ".odt", ".odp", ".ods"}


def _resim_formati(yol):
    uzanti = Path(yol).suffix.lower()
    return _ESDEGER.get(uzanti, uzanti.lstrip(".").upper())


def sikistirilabilir_mi(yol):
    return tur(yol) in ("resim", "pdf") or Path(yol).suffix.lower() in _ZIPLI_BELGE


def sikistirma_notu(yol):
    """Küçültülünce formatı değişecek dosyalar için kullanıcıya gösterilecek not."""
    if tur(yol) == "resim" and _resim_formati(yol) not in _FORMATI_KORUNAN:
        return f"{_resim_formati(yol)} dosyaları küçültülünce JPG (saydamsa PNG) olarak kaydedilir."
    if _resim_formati(yol) in ("PNG", "TIFF"):
        return (f"{_resim_formati(yol)} kayıpsız bir formattır, kalite bozulmadan yalnızca biraz "
                "küçülür. Çok daha küçük boyut için “Dönüştür”den JPG ya da WEBP'ye çevir.")
    if Path(yol).suffix.lower() in _ZIPLI_BELGE:
        return "Belgenin içindeki fotoğraflar küçültülür; yazılar ve düzen aynen kalır."
    return None


def sikistir(kaynak, seviye="Orta", cikis_klasoru=None, durum=lambda metin: None):
    """Dosyayı küçültür. (oluşan dosyanın yolu, eski boyut, yeni boyut) döndürür."""
    kaynak = Path(kaynak).resolve()
    if not kaynak.is_file():
        raise DonusumHatasi("Dosya bulunamadı. Taşınmış ya da silinmiş olabilir.")
    if not sikistirilabilir_mi(kaynak):
        raise DonusumHatasi(f"{kaynak.suffix} dosyaları küçültülemiyor.")
    if _sifreli_office_mi(kaynak):
        raise DonusumHatasi("Bu dosya şifreli. Önce Office'te açıp şifresini kaldırman gerekiyor.")
    ayar = SIKISTIRMA_SEVIYELERI[seviye]
    klasor = Path(cikis_klasoru) if cikis_klasoru else kaynak.parent
    klasor.mkdir(parents=True, exist_ok=True)
    ad = f"{kaynak.stem} (küçük)"

    try:
        if tur(kaynak) == "resim":
            cikti = _resmi_sikistir(kaynak, ayar, klasor, ad, durum)
        elif tur(kaynak) == "pdf":
            cikti = bos_yol(klasor / f"{ad}.pdf")
            _pdf_sikistir(kaynak, ayar, cikti, durum)
        else:
            cikti = bos_yol(klasor / f"{ad}{kaynak.suffix}")
            _belge_sikistir(kaynak, ayar, cikti, durum)
    except DonusumHatasi:
        raise
    except Exception as hata:
        raise DonusumHatasi(f"Küçültme başarısız oldu:\n{hata}") from hata

    eski, yeni = kaynak.stat().st_size, cikti.stat().st_size
    if yeni >= eski:
        cikti.unlink()
        ipucu = "" if seviye == "Çok" else " “Çok” seviyesini deneyebilirsin."
        raise DonusumHatasi(f"Bu dosya zaten iyi sıkıştırılmış, daha fazla küçültülemedi.{ipucu}")
    return cikti, eski, yeni


def _kucult_ve_kaydet(resim, bicim, ayar, hedef):
    """Resmi ayara göre küçültüp `bicim` formatında `hedef`e (yol ya da bellek) yazar."""
    if max(resim.size) > ayar["kenar"]:
        resim = resim.copy()
        resim.thumbnail((ayar["kenar"], ayar["kenar"]), Image.LANCZOS)
    saydam = "A" in resim.getbands() or (resim.mode == "P" and "transparency" in resim.info)
    icc = resim.info.get("icc_profile")
    ek = {"icc_profile": icc} if icc else {}

    if bicim == "JPG":
        if resim.mode not in ("RGB", "L", "CMYK"):
            resim = _saydamligi_duzlestir(resim)
        resim.save(hedef, "JPEG", quality=ayar["kalite"], optimize=True, progressive=True, **ek)
        return
    if resim.mode not in ("RGB", "RGBA", "L", "LA", "P"):
        resim = resim.convert("RGBA" if saydam else "RGB")
    if bicim == "PNG":
        # PNG kayıpsız kalır: renk sayısını azaltmak fotoğraflarda belirgin bantlanma yapıyor
        resim.save(hedef, "PNG", optimize=True)
    elif bicim == "WEBP":
        resim.save(hedef, "WEBP", quality=ayar["kalite"], method=6, **ek)
    elif bicim == "AVIF":
        resim.save(hedef, "AVIF", quality=ayar["kalite"], **ek)
    elif bicim == "TIFF":
        resim.save(hedef, "TIFF", compression="tiff_adobe_deflate", **ek)


def _resmi_sikistir(kaynak, ayar, klasor, ad, durum):
    durum("Resim küçültülüyor…")
    try:
        resim = Image.open(kaynak)
    except Exception as hata:
        raise DonusumHatasi("Bu resim açılamadı. Dosya bozuk olabilir.") from hata
    with resim:
        if getattr(resim, "is_animated", False):
            raise DonusumHatasi("Hareketli resimler küçültülemiyor.")
        duz = ImageOps.exif_transpose(resim)
        duz.info.setdefault("icc_profile", resim.info.get("icc_profile"))
        bicim = _resim_formati(kaynak)
        if bicim in _FORMATI_KORUNAN:
            uzanti = kaynak.suffix.lower()
        else:
            saydam = "A" in duz.getbands() or "transparency" in duz.info
            bicim, uzanti = ("PNG", ".png") if saydam else ("JPG", ".jpg")
        cikti = bos_yol(klasor / f"{ad}{uzanti}")
        _kucult_ve_kaydet(duz, bicim, ayar, cikti)
    return cikti


def _pdf_sikistir(kaynak, ayar, cikti, durum):
    belge = _pdf_ac(kaynak)
    with belge:
        durum("PDF içindeki resimler küçültülüyor…")
        belge.rewrite_images(
            dpi_threshold=int(ayar["dpi"] * 1.25), dpi_target=ayar["dpi"], quality=ayar["kalite"]
        )
        durum("PDF kaydediliyor…")
        belge.save(cikti, garbage=4, deflate=True, deflate_images=True,
                   deflate_fonts=True, use_objstms=1)


def _belge_sikistir(kaynak, ayar, cikti, durum):
    """docx/pptx/xlsx/odt gibi ZIP tabanlı belgelerin içindeki fotoğrafları küçültür."""
    try:
        giris = zipfile.ZipFile(kaynak)
    except zipfile.BadZipFile as hata:
        raise DonusumHatasi("Belge açılamadı. Dosya bozuk olabilir.") from hata
    with giris, zipfile.ZipFile(cikti, "w") as cikis:
        resimler = [b for b in giris.infolist()
                    if b.filename.lower().endswith((".jpg", ".jpeg", ".png"))]
        sira = 0
        for bilgi in giris.infolist():
            veri = giris.read(bilgi)
            if bilgi in resimler:
                sira += 1
                durum(f"Resim {sira} / {len(resimler)} küçültülüyor…")
                veri = _gomulu_resmi_kucult(veri, bilgi.filename, ayar)
            # ODF belgelerinde "mimetype" sıkıştırılmadan ve ilk sırada durmalı
            yontem = zipfile.ZIP_STORED if bilgi.filename == "mimetype" else zipfile.ZIP_DEFLATED
            cikis.writestr(bilgi, veri, compress_type=yontem, compresslevel=9)


def _gomulu_resmi_kucult(veri, ad, ayar):
    """Belgeye gömülü bir resmi küçültür; küçülmezse ya da açılamazsa olduğu gibi bırakır.

    Belgedeki görünen boyut piksel sayısından bağımsız olduğu için düzen bozulmaz.
    Uzantı (dolayısıyla format) korunur, çünkü belge resmi bu adla arıyor.
    """
    try:
        with Image.open(io.BytesIO(veri)) as resim:
            resim.load()
            bellek = io.BytesIO()
            bicim = "PNG" if ad.lower().endswith(".png") else "JPG"
            _kucult_ve_kaydet(resim, bicim, ayar, bellek)
    except Exception:
        return veri
    yeni = bellek.getvalue()
    return yeni if len(yeni) < len(veri) else veri


# --- Resimler ---------------------------------------------------------------

def _saydamligi_duzlestir(resim, zemin=(255, 255, 255)):
    """Saydam alanları beyaz zemine oturtur (JPG gibi saydamlık desteklemeyen formatlar için)."""
    if resim.mode in ("RGBA", "LA") or (resim.mode == "P" and "transparency" in resim.info):
        resim = resim.convert("RGBA")
        arka = Image.new("RGB", resim.size, zemin)
        arka.paste(resim, mask=resim.getchannel("A"))
        return arka
    return resim.convert("RGB")


def _resmi_kaydet(resim, hedef, cikti):
    """Tek bir Pillow resmini hedef formatta kaydeder, formatın kısıtlarını gözeterek."""
    ayarlar = {}
    if hedef in ("JPG", "BMP", "PDF"):
        resim = _saydamligi_duzlestir(resim)
        if hedef == "JPG":
            ayarlar = {"quality": 95, "subsampling": 0}
        elif hedef == "PDF":
            ayarlar = {"resolution": 150}
    else:
        if resim.mode not in ("RGB", "RGBA", "L", "LA", "P"):
            resim = resim.convert("RGBA" if "A" in resim.getbands() else "RGB")
        if resim.mode == "P":
            resim = resim.convert("RGBA")
        if hedef == "WEBP":
            ayarlar = {"quality": 95, "method": 6}
        elif hedef == "AVIF":
            ayarlar = {"quality": 90}
        elif hedef == "ICO":
            ayarlar = {"sizes": [(s, s) for s in (16, 24, 32, 48, 64, 128, 256)]}
        elif hedef == "TIFF":
            ayarlar = {"compression": "tiff_lzw"}
    resim.save(cikti, _PILLOW_FORMATI.get(hedef, hedef), **ayarlar)


def _resimden(kaynak, hedef, cikti, durum):
    durum("Resim dönüştürülüyor…")
    try:
        resim = Image.open(kaynak)
    except Exception as hata:
        raise DonusumHatasi("Bu resim açılamadı. Dosya bozuk olabilir.") from hata

    with resim:
        # Hareketli GIF/WEBP, yine hareketli bir formata gidiyorsa animasyonu koru
        if getattr(resim, "is_animated", False) and hedef in ("GIF", "WEBP"):
            ayarlar = {"save_all": True, "loop": resim.info.get("loop", 0)}
            if "duration" in resim.info:
                ayarlar["duration"] = resim.info["duration"]
            if hedef == "WEBP":
                ayarlar["quality"] = 95
            resim.save(cikti, hedef, **ayarlar)
            return cikti

        resim.seek(0)
        # Telefon fotoğraflarının yan dönmemesi için EXIF yönünü uygula
        _resmi_kaydet(ImageOps.exif_transpose(resim), hedef, cikti)
    return cikti


# --- PDF ----------------------------------------------------------------------

def _pdf_ac(kaynak):
    import pymupdf

    try:
        belge = pymupdf.open(kaynak)
    except Exception as hata:
        raise DonusumHatasi("PDF açılamadı. Dosya bozuk olabilir.") from hata
    if belge.needs_pass:
        belge.close()
        raise DonusumHatasi("Bu PDF şifreli. Önce şifresini kaldırman gerekiyor.")
    return belge


def _pdften(kaynak, hedef, cikti, durum):
    if hedef == "DOCX":
        durum("PDF, Word belgesine çevriliyor… (sayfa sayısına göre biraz sürebilir)")
        _pdf_ac(kaynak).close()  # şifre / bozukluk kontrolü
        from pdf2docx import Converter

        cevirici = Converter(str(kaynak))
        try:
            cevirici.convert(str(cikti))
        finally:
            cevirici.close()
        return cikti

    belge = _pdf_ac(kaynak)
    with belge:
        if hedef == "TXT":
            durum("Metin çıkarılıyor…")
            metin = "\n\n".join(sayfa.get_text() for sayfa in belge)
            cikti.write_text(metin, encoding="utf-8")
            return cikti

        # Sayfaları resme çevir: tek sayfa tek dosya, çok sayfa bir klasör
        sayfa_sayisi = belge.page_count
        if sayfa_sayisi == 1:
            hedef_yollar = [cikti]
            sonuc = cikti
        else:
            sonuc = bos_yol(cikti.parent / f"{kaynak.stem} sayfaları")
            sonuc.mkdir()
            hane = len(str(sayfa_sayisi))
            hedef_yollar = [
                sonuc / f"sayfa-{i:0{hane}d}.{hedef.lower()}" for i in range(1, sayfa_sayisi + 1)
            ]
        for i, (sayfa, yol) in enumerate(zip(belge, hedef_yollar), start=1):
            durum(f"Sayfa {i} / {sayfa_sayisi} resme çevriliyor…")
            pix = sayfa.get_pixmap(dpi=PDF_SAYFA_DPI, alpha=False)
            resim = Image.frombytes("RGB", (pix.width, pix.height), pix.samples)
            _resmi_kaydet(resim, hedef, yol)
        return sonuc


# --- Microsoft Office -----------------------------------------------------------

_MESGUL = (-2147418111, -2147417846)  # RPC_E_CALL_REJECTED, RPC_E_SERVERCALL_RETRYLATER


def _israrla(islem, deneme=20):
    """Office "şu an meşgulüm" diye çağrıyı geri çevirirse biraz bekleyip yeniden dener."""
    import pywintypes

    for i in range(deneme):
        try:
            return islem()
        except pywintypes.com_error as hata:
            if hata.hresult not in _MESGUL or i == deneme - 1:
                raise
            time.sleep(0.25)


_OFFICE_EXE = {"Word": "WINWORD.EXE", "Excel": "EXCEL.EXE", "PowerPoint": "POWERPNT.EXE"}

_office_havuzu = None
_office_kilidi = threading.Lock()


def _office_is_parcaciginda(islev, *argumanlar):
    """Office işlerini, COM'un bir kez açılıp hiç kapatılmadığı tek bir iş parçacığında yürütür.

    COM her dönüşümde açılıp kapatılınca pywin32'nin sakladığı eski nesneler geçersiz
    kalıyor ve ikinci dönüşümde program çöküyor (özellikle exe hâlinde).
    """
    global _office_havuzu
    with _office_kilidi:
        if _office_havuzu is None:
            import pythoncom

            _office_havuzu = ThreadPoolExecutor(
                max_workers=1, thread_name_prefix="office", initializer=pythoncom.CoInitialize
            )
    return _office_havuzu.submit(islev, *argumanlar).result()


def _otomasyon_kopyalari(ad):
    """Programların başlattığı (kullanıcının açmadığı) görünmez Office kopyalarının PID'leri."""
    import psutil

    pidler = set()
    for islem in psutil.process_iter(["name", "cmdline"]):
        try:
            if (islem.info["name"] or "").upper() == _OFFICE_EXE[ad] and \
                    "/Automation" in " ".join(islem.info["cmdline"] or []):
                pidler.add(islem.pid)
        except (psutil.Error, TypeError):
            pass
    return pidler


class _Office:
    """Office uygulamasını görünmez açar, iş bitince kapatır.

    Word ve Excel her seferinde ayrı bir kopya olarak açılır, kullanıcının açık
    belgelerine dokunulmaz. PowerPoint tek kopya çalıştığı için, kullanıcının
    açık sunumu varsa kapatılmaz.
    """

    def __init__(self, progid, ad):
        self.progid, self.ad = progid, ad
        self.pid = None

    def __enter__(self):
        import win32com.client

        onceki = _otomasyon_kopyalari(self.ad)
        try:
            self.uygulama = win32com.client.DispatchEx(self.progid)
        except Exception as hata:
            raise DonusumHatasi(
                f"Microsoft {self.ad} başlatılamadı. Bu dönüşüm için {self.ad} kurulu olmalı."
            ) from hata
        yeni = _otomasyon_kopyalari(self.ad) - onceki
        if len(yeni) == 1:
            self.pid = yeni.pop()
        return self.uygulama

    def __exit__(self, *_):
        kapatilacak = True
        try:
            if self.ad == "PowerPoint":
                kapatilacak = _israrla(lambda: self.uygulama.Presentations.Count) == 0
            if kapatilacak:
                _israrla(self.uygulama.Quit)
        except Exception:
            pass
        self.uygulama = None
        if kapatilacak and self.pid:
            self._kapanmazsa_sonlandir()

    def _kapanmazsa_sonlandir(self):
        """Office bazen (ör. açılamayan bir dosyadan sonra) kapat komutunu yok sayıp
        arka planda asılı kalıyor. Yalnızca bizim başlattığımız kopyayı sonlandırır."""
        import psutil

        try:
            islem = psutil.Process(self.pid)
            islem.wait(timeout=5)
        except psutil.TimeoutExpired:
            try:
                islem.kill()
                islem.wait(timeout=3)
            except psutil.Error:
                pass
        except psutil.Error:
            pass


def _worddan(kaynak, hedef, cikti, durum):
    durum("Word ile dönüştürülüyor…")
    with _Office("Word.Application", "Word") as word:
        word.Visible = False
        word.DisplayAlerts = 0
        # Office isimli parametrelerin bir kısmını sessizce yok sayıyor, bu yüzden
        # hepsi sırayla veriliyor. Sahte şifre: şifreli dosyada görünmez pencere
        # şifre sorup sonsuza dek beklemesin, hata versin.
        # Open(FileName, ConfirmConversions, ReadOnly, AddToRecentFiles, PasswordDocument)
        try:
            belge = word.Documents.Open(str(kaynak), False, True, False, _SAHTE_SIFRE)
        except Exception as hata:
            raise DonusumHatasi("Belge açılamadı. Şifreli ya da bozuk olabilir.") from hata
        try:
            if hedef == "PDF":
                belge.ExportAsFixedFormat(str(cikti), 17)  # wdExportFormatPDF
            else:
                # SaveAs2'nin 12. parametresi Encoding: 65001 = UTF-8 (Türkçe karakterler için)
                belge.SaveAs2(str(cikti), _WORD_KODLARI[hedef], False, "", False, "",
                              False, False, False, False, False, 65001)
        finally:
            belge.Close(False)
    return cikti


def _csv_hazirla(kaynak, klasor):
    """CSV'yi Excel'in doğru okuyacağı hale getirir: virgülle ayrılmış, BOM'lu UTF-8.

    Excel 2013, noktalı virgüllü ya da BOM'suz UTF-8 dosyaları tek sütuna yığıp
    Türkçe karakterleri bozabiliyor.
    """
    ham = kaynak.read_bytes()
    try:
        metin = ham.decode("utf-8-sig")
    except UnicodeDecodeError:
        metin = ham.decode(locale.getpreferredencoding(False), errors="replace")
    try:
        lehce = csv.Sniffer().sniff(metin[:8192], delimiters=",;\t|")
    except csv.Error:
        lehce = csv.excel
    gecici = Path(klasor) / kaynak.name
    with open(gecici, "w", encoding="utf-8-sig", newline="") as f:
        csv.writer(f).writerows(csv.reader(io.StringIO(metin), lehce))
    return gecici


def _excelden(kaynak, hedef, cikti, durum):
    durum("Excel ile dönüştürülüyor…")
    with tempfile.TemporaryDirectory() as gecici_klasor:
        acilacak = kaynak
        if kaynak.suffix.lower() == ".csv":
            acilacak = _csv_hazirla(kaynak, gecici_klasor)
        with _Office("Excel.Application", "Excel") as excel:
            excel.Visible = False
            excel.DisplayAlerts = False
            # Open(Filename, UpdateLinks, ReadOnly, Format, Password)
            try:
                kitap = excel.Workbooks.Open(str(acilacak), 0, True, 2, _SAHTE_SIFRE)
            except Exception as hata:
                raise DonusumHatasi("Tablo açılamadı. Şifreli ya da bozuk olabilir.") from hata
            try:
                if hedef == "PDF":
                    kitap.ExportAsFixedFormat(0, str(cikti))  # xlTypePDF
                else:
                    kitap.SaveAs(str(cikti), _EXCEL_KODLARI[hedef])
            finally:
                kitap.Close(False)
    if hedef == "CSV":
        # Excel 2013 CSV'yi Windows kodlamasıyla yazıyor; Türkçe karakterler her yerde
        # doğru görünsün diye BOM'lu UTF-8'e çevir
        ansi = f"cp{ctypes.windll.kernel32.GetACP()}"
        metin = cikti.read_bytes().decode(ansi, errors="replace")
        cikti.write_text(metin, encoding="utf-8-sig", newline="")
    return cikti


def _powerpointten(kaynak, hedef, cikti, durum):
    durum("PowerPoint ile dönüştürülüyor…")
    with _Office("PowerPoint.Application", "PowerPoint") as powerpoint:
        # Open(FileName, ReadOnly, Untitled, WithWindow)
        try:
            sunum = powerpoint.Presentations.Open(str(kaynak), True, False, False)
        except Exception as hata:
            raise DonusumHatasi("Sunum açılamadı. Şifreli ya da bozuk olabilir.") from hata
        try:
            if hedef in ("PNG", "JPG"):
                klasor = bos_yol(cikti.parent / f"{kaynak.stem} slaytları")
                klasor.mkdir()
                adet = sunum.Slides.Count
                hane = len(str(adet))
                for i in range(1, adet + 1):
                    durum(f"Slayt {i} / {adet} kaydediliyor…")
                    yol = klasor / f"slayt-{i:0{hane}d}.{hedef.lower()}"
                    sunum.Slides(i).Export(str(yol), hedef)
                return klasor
            sunum.SaveAs(str(cikti), _POWERPOINT_KODLARI[hedef])
        finally:
            sunum.Close()
    return cikti
