"""Programı Python gerektirmeyen, flash belleğe kopyalanabilir bir klasöre ve zip'e paketler.

Kullanım:  python exe_olustur.py
Sonuç:     Taşınabilir\\Dosya Dönüştürücü\\  ve  Taşınabilir\\Dosya Dönüştürücü.zip
"""

import shutil
import subprocess
import sys
import tempfile
from pathlib import Path

AD = "Dosya Dönüştürücü"
PROJE = Path(__file__).resolve().parent
CIKIS = PROJE / "Taşınabilir"

OKU_BENI = """\
DOSYA DÖNÜŞTÜRÜCÜ
=================

Açmak için "Dosya Dönüştürücü.exe" dosyasına çift tıkla.
Kurulum gerekmez; bu klasörü flash belleğe ya da başka bir bilgisayara olduğu gibi
kopyalaman yeterli. "_internal" klasörünü silme ve exe'nin yanından ayırma.

Gereksinimler
- Windows 10 veya 11 (64 bit)
- Word, Excel ve PowerPoint dönüşümleri için o bilgisayarda Microsoft Office kurulu
  olmalı. Resim ve PDF dönüşümleri Office olmadan da çalışır.

Windows "Bilgisayarınız korundu" (SmartScreen) uyarısı verirse:
"Ek bilgi" > "Yine de çalıştır" de. Program imzalı olmadığı için bu uyarı normaldir.
"""


def main():
    with tempfile.TemporaryDirectory() as gecici:
        gecici = Path(gecici)
        subprocess.run(
            [
                sys.executable, "-m", "PyInstaller", "--noconfirm", "--windowed", "--onedir",
                "--name", AD,
                "--icon", str(PROJE / "simge.ico"),
                "--add-data", f"{PROJE / 'simge.ico'};.",
                "--collect-all", "tkinterdnd2",
                "--collect-all", "pillow_heif",
                "--hidden-import", "win32timezone",
                *[a for m in ("onnxruntime", "matplotlib", "scipy", "pandas", "IPython", "pytest")
                  for a in ("--exclude-module", m)],
                "--distpath", str(gecici / "dist"),
                "--workpath", str(gecici / "build"),
                "--specpath", str(gecici),
                str(PROJE / "donusturucu.pyw"),
            ],
            check=True,
        )
        paket = gecici / "dist" / AD
        # OpenCV'nin video okuma parçası (~30 MB) hiç kullanılmıyor
        for dll in (paket / "_internal" / "cv2").glob("opencv_videoio_ffmpeg*.dll"):
            dll.unlink()
        (paket / "OKU BENİ.txt").write_text(OKU_BENI, encoding="utf-8-sig")

        hedef = CIKIS / AD
        if hedef.exists():
            shutil.rmtree(hedef)
        CIKIS.mkdir(exist_ok=True)
        shutil.copytree(paket, hedef)

    zip_yolu = shutil.make_archive(str(CIKIS / AD), "zip", root_dir=CIKIS, base_dir=AD)
    boyut = sum(p.stat().st_size for p in hedef.rglob("*") if p.is_file())
    print(f"\nHazır: {hedef}  ({boyut / 2**20:.0f} MB)")
    print(f"Zip:   {zip_yolu}  ({Path(zip_yolu).stat().st_size / 2**20:.0f} MB)")


if __name__ == "__main__":
    main()
