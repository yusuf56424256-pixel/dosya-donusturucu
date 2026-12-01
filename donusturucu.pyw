"""Dosya Dönüştürücü — pencereli arayüz.

Çift tıklayarak açılır. Dosyayı pencereye sürükle, hedef formatı seç, Dönüştür'e bas.
"""

import os
import queue
import subprocess
import sys
import threading
import tkinter as tk
from pathlib import Path
from tkinter import filedialog, ttk

# pythonw ile açıldığında konsol yoktur; çıktı yazan kütüphaneler çökmesin
if sys.stdout is None:
    sys.stdout = open(os.devnull, "w", encoding="utf-8")
if sys.stderr is None:
    sys.stderr = open(os.devnull, "w", encoding="utf-8")

# exe içinden çalışırken dosyalar PyInstaller'ın açtığı klasörde durur
KLASOR = Path(getattr(sys, "_MEIPASS", Path(__file__).resolve().parent))
sys.path.insert(0, str(KLASOR))
import motor  # noqa: E402

try:
    from tkinterdnd2 import DND_FILES, TkinterDnD
except ImportError:  # sürükle-bırak olmadan da çalışsın
    TkinterDnD = None

ZEMIN = "#f5f6fa"
KART = "#ffffff"
KENAR = "#c9cede"
YAZI = "#1f2333"
SOLUK = "#6b7084"
VURGU = "#4f46e5"
VURGU_KOYU = "#4338ca"
VURGU_ACIK = "#eef0ff"
BASARI = "#15803d"
HATA = "#b91c1c"
SEKME_ZEMIN = "#e6e8f2"

SEVIYE_ACIKLAMALARI = {
    "Az": "Kalite neredeyse hiç değişmez, boyut bir miktar küçülür. "
          "Çok büyük fotoğraflar en fazla 3840 piksele indirilir.",
    "Orta": "Önerilen. Fark gözle neredeyse görülmez, boyut belirgin şekilde küçülür. "
            "Fotoğraflar en fazla 2560 piksel olur.",
    "Çok": "En küçük boyut; e-posta ve WhatsApp ile göndermek için ideal. "
           "Fotoğraflar en fazla 1600 piksel olur, kalitede hafif kayıp olabilir.",
}

TUR_ADLARI = {
    "resim": "Resim",
    "word": "Word / metin belgesi",
    "excel": "Excel tablosu",
    "powerpoint": "PowerPoint sunumu",
    "pdf": "PDF belgesi",
}


def boyut_yazisi(bayt):
    for birim in ("bayt", "KB", "MB", "GB"):
        if bayt < 1024 or birim == "GB":
            return f"{bayt:.0f} {birim}" if birim == "bayt" else f"{bayt:.1f} {birim}".replace(".", ",")
        bayt /= 1024


class Uygulama:
    def __init__(self, kok):
        self.kok = kok
        self.kaynak = None
        self.ozel_klasor = None
        self.son_klasor = str(Path.home() / "Desktop")
        self.sonuc = None
        self.calisiyor = False
        self.kuyruk = queue.Queue()
        self.hedef = tk.StringVar()
        self.mod = tk.StringVar(value="donustur")
        self.seviye = tk.StringVar(value="Orta")
        self.klasor_yazisi = tk.StringVar(value="Dosya seçince burada görünecek")

        kok.title("Dosya Dönüştürücü")
        kok.configure(bg=ZEMIN)
        try:
            kok.iconbitmap(default=str(KLASOR / "simge.ico"))
        except tk.TclError:
            pass
        kok.minsize(520, 0)
        self._stiller()
        self._arayuz()

        if TkinterDnD is not None:
            for parca in (kok, self.alan):
                parca.drop_target_register(DND_FILES)
                parca.dnd_bind("<<Drop>>", self._birakildi)
                parca.dnd_bind("<<DropEnter>>", lambda e: self._alani_ciz(vurgulu=True) or e.action)
                parca.dnd_bind("<<DropLeave>>", lambda e: self._alani_ciz() or e.action)

        if len(sys.argv) > 1:
            self.dosya_sec(sys.argv[1])

    # --- görünüm -----------------------------------------------------------

    def _stiller(self):
        s = ttk.Style(self.kok)
        s.theme_use("clam")
        govde = ("Segoe UI", 10)
        s.configure(".", background=ZEMIN, foreground=YAZI, font=govde)
        s.configure("TLabel", background=ZEMIN, foreground=YAZI)
        s.configure("Baslik.TLabel", font=("Segoe UI Semibold", 17))
        s.configure("Soluk.TLabel", foreground=SOLUK)
        s.configure("Bolum.TLabel", font=("Segoe UI Semibold", 10))
        s.configure("Durum.TLabel", foreground=SOLUK)

        s.configure("Format.Toolbutton", background=KART, foreground=YAZI, bordercolor=KENAR,
                    lightcolor=KART, darkcolor=KART, padding=(12, 6), relief="solid",
                    font=("Segoe UI Semibold", 10), anchor="center")
        s.map("Format.Toolbutton",
              background=[("selected", VURGU), ("active", VURGU_ACIK)],
              foreground=[("selected", "#ffffff")],
              bordercolor=[("selected", VURGU), ("active", VURGU)],
              lightcolor=[("selected", VURGU)], darkcolor=[("selected", VURGU)])

        s.configure("Sekme.Toolbutton", background=SEKME_ZEMIN, foreground=SOLUK,
                    bordercolor=SEKME_ZEMIN, lightcolor=SEKME_ZEMIN, darkcolor=SEKME_ZEMIN,
                    padding=(12, 8), font=("Segoe UI Semibold", 10), anchor="center")
        s.map("Sekme.Toolbutton",
              background=[("selected", KART), ("active", "#f0f1f8")],
              foreground=[("selected", VURGU)],
              bordercolor=[("selected", KENAR)],
              lightcolor=[("selected", KART)], darkcolor=[("selected", KART)])

        s.configure("Vurgu.TButton", background=VURGU, foreground="#ffffff", bordercolor=VURGU,
                    lightcolor=VURGU, darkcolor=VURGU, padding=(16, 10),
                    font=("Segoe UI Semibold", 11), focuscolor=VURGU)
        s.map("Vurgu.TButton",
              background=[("disabled", "#b9bce0"), ("pressed", VURGU_KOYU), ("active", VURGU_KOYU)],
              bordercolor=[("disabled", "#b9bce0")],
              lightcolor=[("disabled", "#b9bce0"), ("active", VURGU_KOYU)],
              darkcolor=[("disabled", "#b9bce0"), ("active", VURGU_KOYU)],
              foreground=[("disabled", "#ffffff")])

        s.configure("TButton", background=KART, bordercolor=KENAR, lightcolor=KART,
                    darkcolor=KART, padding=(10, 4), focuscolor=KART)
        s.map("TButton", background=[("active", VURGU_ACIK)])
        s.configure("TEntry", fieldbackground=KART, bordercolor=KENAR, lightcolor=KART, padding=4)
        s.configure("Horizontal.TProgressbar", background=VURGU, troughcolor="#e3e5ef",
                    bordercolor="#e3e5ef", lightcolor=VURGU, darkcolor=VURGU)

    def _arayuz(self):
        govde = ttk.Frame(self.kok, padding=(22, 18, 22, 20))
        govde.pack(fill="both", expand=True)

        ttk.Label(govde, text="Dosya Dönüştürücü", style="Baslik.TLabel").pack(anchor="w")
        ttk.Label(govde, text="Resim, PDF, Word, Excel ve PowerPoint dosyalarını çevir ya da küçült.",
                  style="Soluk.TLabel").pack(anchor="w", pady=(0, 14))

        sekmeler = ttk.Frame(govde)
        sekmeler.pack(fill="x", pady=(0, 12))
        sekmeler.columnconfigure((0, 1), weight=1, uniform="sekme")
        for i, (deger, yazi) in enumerate((("donustur", "Dönüştür"), ("kucult", "Küçült (sıkıştır)"))):
            ttk.Radiobutton(sekmeler, text=yazi, value=deger, variable=self.mod,
                            style="Sekme.Toolbutton", command=self._mod_degisti).grid(
                row=0, column=i, sticky="we")

        self.alan = tk.Canvas(govde, height=128, bg=KART, highlightthickness=0, cursor="hand2")
        self.alan.pack(fill="x")
        self.alan.bind("<Configure>", lambda e: self._alani_ciz())
        self.alan.bind("<Button-1>", lambda e: self._gozat())

        self.secenek_basligi = ttk.Label(govde, style="Bolum.TLabel")
        self.secenek_basligi.pack(anchor="w", pady=(18, 6))
        self.formatlar = ttk.Frame(govde)
        self.formatlar.pack(fill="x")

        ttk.Label(govde, text="Kaydedilecek klasör", style="Bolum.TLabel").pack(anchor="w", pady=(18, 6))
        satir = ttk.Frame(govde)
        satir.pack(fill="x")
        ttk.Entry(satir, textvariable=self.klasor_yazisi, state="readonly").pack(
            side="left", fill="x", expand=True)
        ttk.Button(satir, text="Değiştir…", command=self._klasor_sec).pack(side="left", padx=(8, 0))

        self.dugme = ttk.Button(govde, text="Dönüştür", style="Vurgu.TButton",
                                command=self._baslat, state="disabled")
        self.dugme.pack(fill="x", pady=(20, 0))

        self.ilerleme = ttk.Progressbar(govde, mode="indeterminate")
        self.durum = ttk.Label(govde, text="", style="Durum.TLabel", wraplength=470, justify="left")
        self.durum.pack(anchor="w", pady=(10, 0))

        self.sonuc_satiri = ttk.Frame(govde)
        ttk.Button(self.sonuc_satiri, text="Aç", command=self._sonucu_ac).pack(side="left")
        ttk.Button(self.sonuc_satiri, text="Klasörde göster", command=self._klasorde_goster).pack(
            side="left", padx=(8, 0))

        self._secenekleri_goster()

    def _alani_ciz(self, vurgulu=False):
        c = self.alan
        c.delete("all")
        g, y = c.winfo_width(), c.winfo_height()
        renk = VURGU if vurgulu else KENAR
        c.configure(bg=VURGU_ACIK if vurgulu else KART)
        c.create_rectangle(2, 2, g - 3, y - 3, outline=renk, width=2, dash=(7, 5))
        if self.kaynak is None:
            c.create_text(g / 2, y / 2 - 12, text="Dosyayı buraya sürükle",
                          font=("Segoe UI Semibold", 13), fill=YAZI)
            c.create_text(g / 2, y / 2 + 14, text="ya da seçmek için tıkla",
                          font=("Segoe UI", 10), fill=SOLUK)
        else:
            k = self.kaynak
            c.create_text(g / 2, y / 2 - 22, text=k.name, font=("Segoe UI Semibold", 12),
                          fill=YAZI, width=g - 40)
            bilgi = f"{TUR_ADLARI[motor.tur(k)]}  ·  {boyut_yazisi(k.stat().st_size)}"
            c.create_text(g / 2, y / 2 + 6, text=bilgi, font=("Segoe UI", 10), fill=SOLUK)
            c.create_text(g / 2, y / 2 + 30, text="Başka dosya için tıkla ya da sürükle",
                          font=("Segoe UI", 9), fill=VURGU)

    # --- dosya seçimi -----------------------------------------------------------

    def _birakildi(self, olay):
        self._alani_ciz()
        if self.calisiyor:
            return olay.action
        yollar = self.kok.tk.splitlist(olay.data)
        if yollar:
            self.dosya_sec(yollar[0])
            if len(yollar) > 1:
                self._durum_yaz("Birden fazla dosya bıraktın; yalnızca ilki alındı.")
        return olay.action

    def _gozat(self):
        if self.calisiyor:
            return
        tum = sorted(motor.RESIM_GIRIS | motor.WORD_GIRIS | motor.EXCEL_GIRIS
                     | motor.POWERPOINT_GIRIS | motor.PDF_GIRIS)
        yol = filedialog.askopenfilename(
            title="Dönüştürülecek dosyayı seç",
            initialdir=self.son_klasor,
            filetypes=[("Desteklenen dosyalar", " ".join(f"*{u}" for u in tum)),
                       ("Tüm dosyalar", "*.*")],
        )
        if yol:
            self.dosya_sec(yol)

    def dosya_sec(self, yol):
        yol = Path(yol)
        if yol.is_dir():
            self._durum_yaz("Klasör değil, tek bir dosya bırakmalısın.", HATA)
            return
        if motor.tur(yol) is None:
            self._durum_yaz(f"Bu dosya türü desteklenmiyor: {yol.suffix or yol.name}", HATA)
            return
        self.kaynak = yol
        self.son_klasor = str(yol.parent)
        self.sonuc_satiri.pack_forget()
        self._durum_yaz("")
        self._alani_ciz()
        self._secenekleri_goster()
        self.klasor_yazisi.set(str(self.ozel_klasor or yol.parent))

    def _mod_degisti(self):
        self.sonuc_satiri.pack_forget()
        self._durum_yaz("")
        self._secenekleri_goster()

    def _kucult_modu(self):
        return self.mod.get() == "kucult"

    def _secenekleri_goster(self):
        """Seçili sekmeye göre format düğmelerini ya da küçültme seviyelerini gösterir."""
        for parca in self.formatlar.winfo_children():
            parca.destroy()
        kucult = self._kucult_modu()
        self.secenek_basligi.configure(text="Ne kadar küçültülsün?" if kucult else "Neye dönüştürülsün?")
        self.dugme.configure(text="Küçült" if kucult else "Dönüştür")

        def ipucu(metin):
            ttk.Label(self.formatlar, text=metin, style="Soluk.TLabel", wraplength=470,
                      justify="left").grid(row=0, column=0, sticky="w")
            self.dugme.configure(state="disabled")

        if self.kaynak is None:
            return ipucu("Önce bir dosya seç." + (
                " Fotoğraflar, PDF'ler ve DOCX, PPTX, XLSX belgeleri küçültülebilir." if kucult else ""))

        if not kucult:
            secenekler = motor.hedefler(self.kaynak)
            if self.hedef.get() not in secenekler:  # geçerliyse son seçim korunur
                self.hedef.set(secenekler[0] if secenekler else "")
            for i, ad in enumerate(secenekler):
                ttk.Radiobutton(self.formatlar, text=ad, value=ad, variable=self.hedef,
                                style="Format.Toolbutton", width=6).grid(
                    row=i // 6, column=i % 6, padx=(0, 6), pady=(0, 6), sticky="we")
            self.dugme.configure(state="normal" if secenekler else "disabled")
            return

        if not motor.sikistirilabilir_mi(self.kaynak):
            return ipucu(f"{self.kaynak.suffix} dosyaları küçültülemiyor. Fotoğraflar, PDF'ler ve "
                         "DOCX, PPTX, XLSX belgeleri küçültülebilir.")
        for i, ad in enumerate(motor.SIKISTIRMA_SEVIYELERI):
            ttk.Radiobutton(self.formatlar, text=ad, value=ad, variable=self.seviye,
                            style="Format.Toolbutton", width=8,
                            command=self._seviye_aciklamasini_yaz).grid(
                row=0, column=i, padx=(0, 6), pady=(0, 6), sticky="we")
        self.seviye_aciklamasi = ttk.Label(self.formatlar, wraplength=470, justify="left")
        self.seviye_aciklamasi.grid(row=1, column=0, columnspan=6, sticky="w", pady=(2, 0))
        not_ = motor.sikistirma_notu(self.kaynak)
        if not_:
            ttk.Label(self.formatlar, text=not_, style="Soluk.TLabel", wraplength=470,
                      justify="left").grid(row=2, column=0, columnspan=6, sticky="w", pady=(6, 0))
        self._seviye_aciklamasini_yaz()
        self.dugme.configure(state="normal")

    def _seviye_aciklamasini_yaz(self):
        self.seviye_aciklamasi.configure(text=SEVIYE_ACIKLAMALARI[self.seviye.get()])

    def _klasor_sec(self):
        baslangic = self.ozel_klasor or (self.kaynak.parent if self.kaynak else None)
        klasor = filedialog.askdirectory(title="Kaydedilecek klasörü seç", initialdir=baslangic)
        if klasor:
            self.ozel_klasor = Path(klasor)
            self.klasor_yazisi.set(str(self.ozel_klasor))

    # --- dönüştürme -----------------------------------------------------------

    def _baslat(self):
        if self.calisiyor or not self.kaynak:
            return
        kucult = self._kucult_modu()
        if not kucult and not self.hedef.get():
            return
        self.calisiyor = True
        self.dugme.configure(state="disabled", text="Küçültülüyor…" if kucult else "Dönüştürülüyor…")
        self.sonuc_satiri.pack_forget()
        self.ilerleme.pack(fill="x", pady=(12, 0), before=self.durum)
        self.ilerleme.start(12)
        self._durum_yaz("Başlıyor…")

        secim = self.seviye.get() if kucult else self.hedef.get()
        threading.Thread(target=self._calis, args=(kucult, self.kaynak, secim, self.ozel_klasor),
                         daemon=True).start()
        self.kok.after(100, self._kuyrugu_oku)

    def _calis(self, kucult, kaynak, secim, klasor):
        durum = lambda m: self.kuyruk.put(("durum", m))  # noqa: E731
        try:
            if kucult:
                sonuc = motor.sikistir(kaynak, secim, klasor, durum=durum)
            else:
                sonuc = (motor.donustur(kaynak, secim, klasor, durum=durum), None, None)
            self.kuyruk.put(("bitti", sonuc))
        except motor.DonusumHatasi as hata:
            self.kuyruk.put(("hata", str(hata)))
        except Exception as hata:  # beklenmeyen her şey yine de ekranda görünsün
            self.kuyruk.put(("hata", f"Beklenmeyen bir hata oluştu:\n{hata}"))

    def _kuyrugu_oku(self):
        try:
            while True:
                tur, veri = self.kuyruk.get_nowait()
                if tur == "durum":
                    self._durum_yaz(veri)
                else:
                    self._bitir(tur, veri)
                    return
        except queue.Empty:
            pass
        self.kok.after(100, self._kuyrugu_oku)

    def _bitir(self, tur, veri):
        self.calisiyor = False
        self.ilerleme.stop()
        self.ilerleme.pack_forget()
        self.dugme.configure(state="normal")
        if tur == "bitti":
            yol, eski, yeni = veri
            self.sonuc = Path(yol)
            ne = "klasörüne kaydedildi" if self.sonuc.is_dir() else "olarak kaydedildi"
            metin = f"Bitti!  “{self.sonuc.name}” {ne}."
            if eski:
                oran = min(99, max(1, round(100 * (1 - yeni / eski))))
                metin += f"\n{boyut_yazisi(eski)} → {boyut_yazisi(yeni)}  (%{oran} daha küçük)"
            self._durum_yaz(metin + "\nYeni bir dosya sürükleyebilir ya da seçebilirsin.", BASARI)
            self.sonuc_satiri.pack(anchor="w", pady=(10, 0))
            # Kutuyu boşalt ki sıradaki dosya hemen bırakılabilsin
            self.kaynak = None
            self._alani_ciz()
        else:
            self._durum_yaz(veri, HATA)
        self._secenekleri_goster()

    def _durum_yaz(self, metin, renk=SOLUK):
        self.durum.configure(text=metin, foreground=renk)

    def _sonucu_ac(self):
        if self.sonuc and self.sonuc.exists():
            os.startfile(self.sonuc)

    def _klasorde_goster(self):
        if self.sonuc and self.sonuc.exists():
            subprocess.run(["explorer", "/select,", str(self.sonuc)])


def main():
    try:  # yüksek çözünürlüklü ekranlarda bulanık görünmesin
        import ctypes

        ctypes.windll.shcore.SetProcessDpiAwareness(1)
    except Exception:
        pass
    kok = TkinterDnD.Tk() if TkinterDnD is not None else tk.Tk()
    Uygulama(kok)
    kok.mainloop()


if __name__ == "__main__":
    main()
