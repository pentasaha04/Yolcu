# -*- coding: utf-8 -*-
"""
Dosya Tarih Düzenleyici (v2)
----------------------------
Windows için: Seçtiğiniz PDF/Excel/Word/PowerPoint dosyalarının
oluşturma, değiştirme ve erişim tarihlerini BİRBİRİNDEN BAĞIMSIZ
olarak istediğiniz tarihlere ayarlar.

Bu betiği .exe yapmak için (GitHub Actions ile, önceki build.yml dosyası
kullanılabilir): dosyayı aynı isimle (dosya_tarih_duzenleyici.py) repoya
tekrar yükleyip commit etmeniz yeterli, workflow otomatik yeniden derler.
"""

import sys
import os
import datetime
import tkinter as tk
from tkinter import ttk, filedialog, messagebox

IS_WINDOWS = sys.platform.startswith("win")

if IS_WINDOWS:
    import ctypes
    from ctypes import wintypes

    FILE_SHARE_READ = 0x00000001
    FILE_SHARE_WRITE = 0x00000002
    OPEN_EXISTING = 3
    FILE_ATTRIBUTE_NORMAL = 0x80
    FILE_WRITE_ATTRIBUTES = 0x100

    EPOCH_DIFF_100NS = 116444736000000000  # 1601 -> 1970 farkı (100ns birim)

    def _to_filetime(dt: datetime.datetime):
        if dt is None:
            return None
        timestamp_100ns = int(dt.timestamp() * 10_000_000) + EPOCH_DIFF_100NS
        low = timestamp_100ns & 0xFFFFFFFF
        high = timestamp_100ns >> 32
        return wintypes.FILETIME(low, high)

    def set_file_times(path, creation=None, access=None, modified=None):
        handle = ctypes.windll.kernel32.CreateFileW(
            path,
            FILE_WRITE_ATTRIBUTES,
            FILE_SHARE_READ | FILE_SHARE_WRITE,
            None,
            OPEN_EXISTING,
            FILE_ATTRIBUTE_NORMAL,
            None,
        )
        if handle in (0, -1):
            raise ctypes.WinError(ctypes.get_last_error())

        try:
            ft_c = _to_filetime(creation)
            ft_a = _to_filetime(access)
            ft_m = _to_filetime(modified)

            ok = ctypes.windll.kernel32.SetFileTime(
                handle,
                ctypes.byref(ft_c) if ft_c else None,
                ctypes.byref(ft_a) if ft_a else None,
                ctypes.byref(ft_m) if ft_m else None,
            )
            if not ok:
                raise ctypes.WinError(ctypes.get_last_error())
        finally:
            ctypes.windll.kernel32.CloseHandle(handle)


class TarihSecici(ttk.LabelFrame):
    """Açma/kapama kutucuklu, kendi gün/ay/yıl/saat alanlarına sahip bir tarih bloğu."""

    def __init__(self, parent, baslik, varsayilan_acik=True):
        super().__init__(parent, text=baslik)

        simdi = datetime.datetime.now()

        self.aktif_var = tk.BooleanVar(value=varsayilan_acik)
        ttk.Checkbutton(
            self, text="Bu tarihi değiştir", variable=self.aktif_var
        ).pack(anchor="w", padx=8, pady=(4, 2))

        satir = ttk.Frame(self)
        satir.pack(fill="x", padx=8, pady=(0, 8))

        ttk.Label(satir, text="Gün:").pack(side="left")
        self.gun_var = tk.StringVar(value=f"{simdi.day:02d}")
        ttk.Entry(satir, textvariable=self.gun_var, width=4).pack(side="left", padx=(2, 8))

        ttk.Label(satir, text="Ay:").pack(side="left")
        self.ay_var = tk.StringVar(value=f"{simdi.month:02d}")
        ttk.Entry(satir, textvariable=self.ay_var, width=4).pack(side="left", padx=(2, 8))

        ttk.Label(satir, text="Yıl:").pack(side="left")
        self.yil_var = tk.StringVar(value=f"{simdi.year}")
        ttk.Entry(satir, textvariable=self.yil_var, width=6).pack(side="left", padx=(2, 8))

        ttk.Label(satir, text="Saat:").pack(side="left")
        self.saat_var = tk.StringVar(value=f"{simdi.hour:02d}")
        ttk.Entry(satir, textvariable=self.saat_var, width=4).pack(side="left", padx=(2, 8))

        ttk.Label(satir, text="Dk:").pack(side="left")
        self.dakika_var = tk.StringVar(value=f"{simdi.minute:02d}")
        ttk.Entry(satir, textvariable=self.dakika_var, width=4).pack(side="left", padx=(2, 8))

        ttk.Label(satir, text="Sn:").pack(side="left")
        self.saniye_var = tk.StringVar(value=f"{simdi.second:02d}")
        ttk.Entry(satir, textvariable=self.saniye_var, width=4).pack(side="left")

    def aktif_mi(self):
        return self.aktif_var.get()

    def tarihi_al(self):
        """Aktifse datetime döner, değilse None. Hatalıysa ValueError fırlatır."""
        if not self.aktif_mi():
            return None
        gun = int(self.gun_var.get())
        ay = int(self.ay_var.get())
        yil = int(self.yil_var.get())
        saat = int(self.saat_var.get())
        dakika = int(self.dakika_var.get())
        saniye = int(self.saniye_var.get())
        return datetime.datetime(yil, ay, gun, saat, dakika, saniye)


class DosyaTarihApp(tk.Tk):
    FILTRE = [
        ("Desteklenen dosyalar",
         "*.pdf;*.xlsx;*.xls;*.xlsm;*.docx;*.doc;*.pptx;*.ppt"),
        ("PDF dosyaları", "*.pdf"),
        ("Excel dosyaları", "*.xlsx;*.xls;*.xlsm"),
        ("Word dosyaları", "*.docx;*.doc"),
        ("PowerPoint dosyaları", "*.pptx;*.ppt"),
        ("Tüm dosyalar", "*.*"),
    ]

    def __init__(self):
        super().__init__()
        self.title("Dosya Tarih Düzenleyici")
        self.geometry("640x620")
        self.resizable(False, False)

        self.secili_dosyalar = []

        self._arayuzu_olustur()

        if not IS_WINDOWS:
            messagebox.showwarning(
                "Uyarı",
                "Bu araç tarihleri yalnızca Windows'ta değiştirebilir.\n"
                "Şu an Windows dışında çalışıyor, sadece deneme amaçlı görüntülenir."
            )

    def _arayuzu_olustur(self):
        pad = {"padx": 10, "pady": 6}

        ust_cerceve = ttk.Frame(self)
        ust_cerceve.pack(fill="x", **pad)

        ttk.Button(ust_cerceve, text="Dosya Seç...", command=self.dosya_sec).pack(side="left")
        ttk.Button(ust_cerceve, text="Listeyi Temizle", command=self.listeyi_temizle).pack(side="left", padx=6)

        liste_cerceve = ttk.Frame(self)
        liste_cerceve.pack(fill="both", expand=False, **pad)

        self.dosya_listesi = tk.Listbox(liste_cerceve, selectmode="extended", height=8)
        self.dosya_listesi.pack(side="left", fill="both", expand=True)

        scrollbar = ttk.Scrollbar(liste_cerceve, orient="vertical", command=self.dosya_listesi.yview)
        scrollbar.pack(side="right", fill="y")
        self.dosya_listesi.config(yscrollcommand=scrollbar.set)

        # Her tarih türü için ayrı, bağımsız tarih seçici bloğu
        self.olusturma_secici = TarihSecici(self, "Oluşturma Tarihi", varsayilan_acik=True)
        self.olusturma_secici.pack(fill="x", **pad)

        self.degistirme_secici = TarihSecici(self, "Değiştirme Tarihi", varsayilan_acik=True)
        self.degistirme_secici.pack(fill="x", **pad)

        self.erisim_secici = TarihSecici(self, "Erişim Tarihi", varsayilan_acik=False)
        self.erisim_secici.pack(fill="x", **pad)

        alt_cerceve = ttk.Frame(self)
        alt_cerceve.pack(fill="x", **pad)

        ttk.Button(alt_cerceve, text="Uygula", command=self.tarihleri_uygula).pack(side="right")

        self.durum_etiketi = ttk.Label(self, text="Hazır.", anchor="w")
        self.durum_etiketi.pack(fill="x", padx=10, pady=(0, 8))

    def dosya_sec(self):
        secilenler = filedialog.askopenfilenames(
            title="Tarihi değiştirilecek dosyaları seçin",
            filetypes=self.FILTRE,
        )
        for yol in secilenler:
            if yol not in self.secili_dosyalar:
                self.secili_dosyalar.append(yol)
                self.dosya_listesi.insert("end", yol)
        self.durum_etiketi.config(text=f"{len(self.secili_dosyalar)} dosya seçili.")

    def listeyi_temizle(self):
        self.secili_dosyalar.clear()
        self.dosya_listesi.delete(0, "end")
        self.durum_etiketi.config(text="Liste temizlendi.")

    def tarihleri_uygula(self):
        if not self.secili_dosyalar:
            messagebox.showwarning("Dosya Yok", "Önce en az bir dosya seçin.")
            return

        if not IS_WINDOWS:
            messagebox.showerror("Desteklenmiyor", "Bu işlem yalnızca Windows'ta yapılabilir.")
            return

        try:
            creation = self.olusturma_secici.tarihi_al()
            modified = self.degistirme_secici.tarihi_al()
            access = self.erisim_secici.tarihi_al()
        except ValueError:
            messagebox.showerror("Hatalı Tarih", "Lütfen tüm aktif tarih alanlarına geçerli değerler girin.")
            return

        if creation is None and modified is None and access is None:
            messagebox.showwarning("Hiçbir Tarih Seçilmedi", "En az bir tarih türünü aktif edin.")
            return

        basarili = 0
        hatalar = []

        for yol in self.secili_dosyalar:
            try:
                set_file_times(yol, creation=creation, access=access, modified=modified)
                basarili += 1
            except Exception as e:
                hatalar.append(f"{os.path.basename(yol)}: {e}")

        if hatalar:
            mesaj = f"{basarili} dosya güncellendi.\n\nHata alanlar:\n" + "\n".join(hatalar)
            messagebox.showwarning("Kısmen Tamamlandı", mesaj)
        else:
            messagebox.showinfo("Tamamlandı", f"{basarili} dosyanın tarihi başarıyla güncellendi.")

        self.durum_etiketi.config(text=f"Son işlem: {basarili} dosya güncellendi.")


if __name__ == "__main__":
    app = DosyaTarihApp()
    app.mainloop()
