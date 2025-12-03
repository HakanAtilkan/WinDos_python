import os
from pathlib import Path
import platform
import tkinter as tk
from tkinter import ttk, messagebox, filedialog
from openpyxl import Workbook


def dosya_ara(aranan: str, baslangic_klasoru: str | None = None) -> list[str]:
    arama_kokleri: list[Path] = []
    if baslangic_klasoru is not None and baslangic_klasoru.strip() != "":
        baslangic = Path(baslangic_klasoru)
        if not baslangic.exists():
            raise FileNotFoundError(f"Başlangıç klasörü bulunamadı: {baslangic}")
        arama_kokleri.append(baslangic)
    else:
        for drive in ["C:\\", "D:\\"]:
            p = Path(drive)
            if p.exists():
                arama_kokleri.append(p)

        if not arama_kokleri:
            raise FileNotFoundError("Arama yapılacak sürücü bulunamadı (C:\\ veya D:\\).")

    aranan_lower = aranan.lower().strip() if aranan is not None else ""
    bulunan_dosyalar: list[str] = []

    for kok in arama_kokleri:
        for root, _dirs, files in os.walk(kok, topdown=True):
            for dosya_adi in files:
                try:
                    if not aranan_lower or aranan_lower in dosya_adi.lower():
                        tam_yol = os.path.join(root, dosya_adi)
                        bulunan_dosyalar.append(tam_yol)
                except OSError:
                    continue

    return bulunan_dosyalar

def sonuclari_excele_yaz(dosyalar: list[str], excel_dosya_adi: str) -> None:
 
    wb = Workbook()
    ws = wb.active
    ws.title = "Bulunan Dosyalar"

    ws["A1"] = "Dosya Adı"

    if not dosyalar:
        ws["A2"] = "Hiç dosya bulunamadı."
    else:
        satir = 2
        for yol in dosyalar:
            dosya_adi = os.path.basename(yol)
            ws.cell(row=satir, column=1, value=dosya_adi)
            satir += 1

    wb.save(excel_dosya_adi)


def run_gui() -> None:
    root = tk.Tk()
    root.title("Windows Dosya Bulma Aracı")
    root.geometry("700x500")

    if platform.system().lower() != "windows":
        messagebox.showwarning(
            "Uyarı",
            f"Bu sürüm esas olarak Windows için tasarlandı.\nMevcut sistem: {platform.system()}",
        )

    aranan_var = tk.StringVar()
    baslangic_var = tk.StringVar()

    main_frame = ttk.Frame(root, padding=10)
    main_frame.pack(fill="both", expand=True)

    entry_frame = ttk.LabelFrame(main_frame, text="Arama Ayarları", padding=10)
    entry_frame.pack(fill="x", pady=(0, 10))

    ttk.Label(entry_frame, text="Aranacak dosya ismi / ifadesi:").grid(
        row=0, column=0, sticky="w"
    )
    aranan_entry = ttk.Entry(entry_frame, textvariable=aranan_var, width=40)
    aranan_entry.grid(row=0, column=1, padx=5, pady=5, sticky="ew")

    ttk.Label(entry_frame, text="Başlangıç klasörü (boş bırakılabilir):").grid(
        row=1, column=0, sticky="w"
    )
    baslangic_entry = ttk.Entry(entry_frame, textvariable=baslangic_var, width=40)
    baslangic_entry.grid(row=1, column=1, padx=5, pady=5, sticky="ew")

    def klasor_sec():
        secilen = filedialog.askdirectory(title="Başlangıç klasörü seçin")
        if secilen:
            baslangic_var.set(secilen)

    ttk.Button(entry_frame, text="Klasör Seç", command=klasor_sec).grid(
        row=1, column=2, padx=5
    )

    entry_frame.columnconfigure(1, weight=1)

    results_frame = ttk.LabelFrame(main_frame, text="Sonuçlar", padding=10)
    results_frame.pack(fill="both", expand=True)

    scrollbar = ttk.Scrollbar(results_frame, orient="vertical")
    listbox = tk.Listbox(results_frame, yscrollcommand=scrollbar.set)
    scrollbar.config(command=listbox.yview)

    listbox.grid(row=0, column=0, sticky="nsew")
    scrollbar.grid(row=0, column=1, sticky="ns")

    results_frame.rowconfigure(0, weight=1)
    results_frame.columnconfigure(0, weight=1)

    status_var = tk.StringVar(value="Hazır.")
    status_label = ttk.Label(main_frame, textvariable=status_var)
    status_label.pack(fill="x", pady=(5, 0))

    eslesmeler: list[str] = []

    def aramayi_baslat():
        nonlocal eslesmeler
        aranan = aranan_var.get().strip()
        baslangic = baslangic_var.get().strip() or None

        if not aranan and not baslangic:
            messagebox.showerror(
                "Hata",
                "En az birini doldurmalısınız:\n"
                "- Aranacak dosya ismi/ifadesi veya\n"
                "- Başlangıç klasörü",
            )
            return

        status_var.set("Arama yapılıyor, lütfen bekleyin...")
        root.update_idletasks()

        try:
            eslesmeler = dosya_ara(aranan, baslangic)
        except (ValueError, FileNotFoundError) as e:
            messagebox.showerror("Hata", str(e))
            status_var.set("Hata oluştu.")
            return

        listbox.delete(0, tk.END)
        if not eslesmeler:
            status_var.set("Hiç eşleşen dosya bulunamadı.")
        else:
            for yol in eslesmeler:
                listbox.insert(tk.END, yol)
            status_var.set(f"{len(eslesmeler)} dosya bulundu.")

    def excel_kaydet():
        if not eslesmeler:
            messagebox.showinfo("Bilgi", "Kaydedilecek sonuç yok.")
            return

        dosya_adi = filedialog.asksaveasfilename(
            title="Excel dosyası kaydet",
            defaultextension=".xlsx",
            filetypes=[("Excel Dosyası", "*.xlsx"), ("Tüm Dosyalar", "*.*")],
            initialfile="bulunan_dosyalar_windows.xlsx",
        )

        if not dosya_adi:
            return

        try:
            sonuclari_excele_yaz(eslesmeler, dosya_adi)
        except Exception as e:  # noqa: BLE001
            messagebox.showerror("Hata", f"Dosya kaydedilirken hata oluştu:\n{e}")
            return

        messagebox.showinfo("Başarılı", f"Sonuçlar kaydedildi:\n{dosya_adi}")


    button_frame = ttk.Frame(main_frame)
    button_frame.pack(fill="x", pady=(10, 0))

    ara_button = ttk.Button(button_frame, text="Ara", command=aramayi_baslat)
    ara_button.pack(side="left")

    kaydet_button = ttk.Button(
        button_frame, text="Sonuçları Excel'e Kaydet", command=excel_kaydet
    )
    kaydet_button.pack(side="left", padx=5)

    ttk.Button(button_frame, text="Kapat", command=root.destroy).pack(side="right")

    aranan_entry.focus()

    root.mainloop()


def main() -> None:
    run_gui()


if __name__ == "__main__":
    main()


