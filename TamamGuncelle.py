import os
import re
import tkinter as tk
from tkinter import filedialog, messagebox
from openpyxl import load_workbook

class App:
    def __init__(self, root):
        self.root = root
        root.title("Dosya Tamam Güncelleyici")
        root.geometry("700x230")
        root.resizable(False, False)

        self.excel = tk.StringVar()
        self.folder = tk.StringVar()

        tk.Label(root, text="Excel Dosyası").pack(anchor="w", padx=10, pady=(10,0))
        f1 = tk.Frame(root)
        f1.pack(fill="x", padx=10)
        tk.Entry(f1, textvariable=self.excel).pack(side="left", fill="x", expand=True)
        tk.Button(f1, text="Seç", command=self.pick_excel).pack(side="left", padx=5)

        tk.Label(root, text="Dosya Klasörü").pack(anchor="w", padx=10, pady=(10,0))
        f2 = tk.Frame(root)
        f2.pack(fill="x", padx=10)
        tk.Entry(f2, textvariable=self.folder).pack(side="left", fill="x", expand=True)
        tk.Button(f2, text="Seç", command=self.pick_folder).pack(side="left", padx=5)

        tk.Button(root, text="GÜNCELLE", height=2, command=self.run).pack(pady=20)

    def pick_excel(self):
        p = filedialog.askopenfilename(filetypes=[("Excel","*.xlsx")])
        if p:
            self.excel.set(p)

    def pick_folder(self):
        p = filedialog.askdirectory()
        if p:
            self.folder.set(p)

    def run(self):
        if not self.excel.get() or not self.folder.get():
            messagebox.showerror("Hata","Excel dosyası ve klasörü seçin.")
            return

        try:
            wb = load_workbook(self.excel.get())
        except PermissionError:
            messagebox.showerror("Hata","Excel dosyası açık. Lütfen kapatıp tekrar deneyin.")
            return

        ws = wb.active

        index = {}
        for r in range(2, ws.max_row + 1):
            val = ws[f"A{r}"].value
            if val:
                index[str(val).strip().upper()] = r

        updated = 0
        already = 0
        missing = []

        for item in os.listdir(self.folder.get()):
            full = os.path.join(self.folder.get(), item)
            if not os.path.isdir(full):
                continue

            m = re.match(r"^(\d+)-.*-TAMAM$", item, re.IGNORECASE)
            if not m:
                continue

            key = f"U{m.group(1)}".upper()

            if key not in index:
                missing.append(key)
                continue

            row = index[key]
            cell = ws[f"R{row}"]

            if str(cell.value).strip().upper() == "TAMAM":
                already += 1
            else:
                cell.value = "TAMAM"
                updated += 1

        wb.save(self.excel.get())
        wb.close()

        msg = f"""İşlem tamamlandı.

Yeni güncellenen : {updated}
Zaten TAMAM olan : {already}
Bulunamayan : {len(missing)}
"""
        if missing:
            msg += "\nBulunamayanlar:\n" + "\n".join(missing[:30])

        messagebox.showinfo("Başarılı", msg)

root = tk.Tk()
App(root)
root.mainloop()
