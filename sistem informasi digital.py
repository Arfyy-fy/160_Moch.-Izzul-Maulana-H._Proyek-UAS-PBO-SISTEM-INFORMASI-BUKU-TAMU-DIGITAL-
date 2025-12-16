import tkinter as tk
from tkinter import ttk, messagebox, filedialog
from datetime import datetime
from openpyxl import Workbook

from reportlab.lib.pagesizes import A4
from reportlab.platypus import SimpleDocTemplate, Paragraph, Table, TableStyle
from reportlab.lib.styles import getSampleStyleSheet
from reportlab.lib import colors


# ======================
# OOP MODEL
# ======================

class Person:
    def __init__(self, nama, telepon):
        self._nama = nama
        self._telepon = telepon


class Guest(Person):
    def __init__(self, nama, telepon, tujuan, host, instansi, waktu=None):
        super().__init__(nama, telepon)
        self.__tujuan = tujuan
        self.__host = host
        self.__instansi = instansi
        self.__waktu = waktu if waktu else datetime.now().strftime("%Y-%m-%d %H:%M:%S")

    # === Getter & Setter menggunakan @property ===
    @property
    def nama(self):
        return self._nama

    @nama.setter
    def nama(self, value):
        self._nama = value

    @property
    def telepon(self):
        return self._telepon

    @telepon.setter
    def telepon(self, value):
        self._telepon = value

    @property
    def tujuan(self):
        return self.__tujuan

    @tujuan.setter
    def tujuan(self, value):
        self.__tujuan = value

    @property
    def host(self):
        return self.__host

    @host.setter
    def host(self, value):
        self.__host = value

    @property
    def instansi(self):
        return self.__instansi

    @instansi.setter
    def instansi(self, value):
        self.__instansi = value

    @property
    def waktu(self):
        return self.__waktu

    # === Methods ===
    def detail(self):
        return (
            f"Nama                  : {self.nama}\n"
            f"Keperluan             : {self.tujuan}\n"
            f"Telepon               : {self.telepon}\n"
            f"Ingin Bertemu Dengan  : {self.host}\n"
            f"Asal Instansi         : {self.instansi}\n"
            f"Waktu Datang          : {self.waktu}"
        )

    def to_row(self):
        return (self.nama, self.tujuan, self.telepon, self.host, self.instansi, self.waktu)


# ======================
# MAIN APPLICATION CLASS (Full OOP)
# ======================

class GuestbookApp:
    def __init__(self, root):
        self.root = root
        self.root.title("Guestbook Digital")
        self.root.geometry("1100x600")

        self.guest_list = []           # private data
        self.selected_index = None     # private selection

        self._build_ui()
        self._setup_bindings()

    def _build_ui(self):
        # HEADER
        header = tk.Frame(self.root, bg="#f2f2f2", pady=10)
        header.pack(fill="x")

        tk.Label(header, text="GUESTBOOK DIGITAL", font=("Arial", 16, "bold"), bg="#f2f2f2").pack(anchor="w", padx=20)

        search_frame = tk.Frame(header, bg="#f2f2f2")
        search_frame.pack(fill="x", padx=20, pady=5)

        tk.Label(search_frame, text="Cari Tamu:", bg="#f2f2f2").pack(side="left")
        self.search_var = tk.StringVar()
        tk.Entry(search_frame, textvariable=self.search_var, width=50).pack(side="left", padx=10)

        # TOOLBAR
        toolbar = tk.Frame(self.root, pady=5)
        toolbar.pack(fill="x", padx=20)

        tk.Button(toolbar, text="Tambah", command=self.tambah_tamu).pack(side="left", padx=5)
        tk.Button(toolbar, text="Update", command=self.update_tamu).pack(side="left", padx=5)
        tk.Button(toolbar, text="Hapus", command=self.hapus_tamu).pack(side="left", padx=5)
        tk.Button(toolbar, text="Export Excel", command=self.export_excel).pack(side="left", padx=5)
        tk.Button(toolbar, text="Cetak PDF", command=self.cetak_laporan_pdf).pack(side="left", padx=5)

        # MAIN CONTENT
        main = tk.Frame(self.root)
        main.pack(fill="both", expand=True, padx=20, pady=10)

        # LEFT: Form Input
        form = tk.Frame(main)
        form.pack(side="left", padx=10)

        def form_input(label):
            tk.Label(form, text=label).pack(anchor="w")
            entry = tk.Entry(form, width=30)
            entry.pack(pady=2)
            return entry

        self.entry_nama = form_input("Nama")
        self.entry_telepon = form_input("Telepon")
        self.entry_tujuan = form_input("Keperluan")
        self.entry_host = form_input("Ingin Bertemu Dengan")
        self.entry_instansi = form_input("Asal Instansi")

        # CENTER: Table
        table_frame = tk.Frame(main)
        table_frame.pack(side="left", fill="both", expand=True, padx=10)

        columns = ("Nama", "Keperluan", "Telepon", "Ingin Bertemu Dengan", "Asal Instansi", "Waktu Datang")
        self.tree = ttk.Treeview(table_frame, columns=columns, show="headings")

        for col in columns:
            self.tree.heading(col, text=col)
            self.tree.column(col, width=130)

        self.tree.pack(fill="both", expand=True)

        # RIGHT: Detail Box
        detail_frame = tk.Frame(main)
        detail_frame.pack(side="right", fill="both", expand=True, padx=10)

        tk.Label(detail_frame, text="Detail Tamu", font=("Arial", 10, "bold")).pack(anchor="w")
        self.detail_box = tk.Text(detail_frame, state="disabled", width=40, height=15)
        self.detail_box.pack(fill="both", expand=True, pady=5)

    def _setup_bindings(self):
        self.tree.bind("<<TreeviewSelect>>", self.pilih_tamu)
        self.search_var.trace_add("write", lambda *args: self.cari_tamu())

    # ======================
    # VALIDATION & UTILITIES
    # ======================

    def validasi_telepon(self, telepon):
        if not telepon:
            messagebox.showwarning("Error", "Nomor telepon wajib diisi!")
            return False
        if not telepon.isdigit():
            messagebox.showerror("Input Salah", "Nomor telepon hanya boleh berisi angka!")
            return False
        return True

    def clear_form(self):
        self.selected_index = None
        for entry in (self.entry_nama, self.entry_telepon, self.entry_tujuan,
                      self.entry_host, self.entry_instansi):
            entry.delete(0, tk.END)
        self.detail_box.config(state="normal")
        self.detail_box.delete("1.0", tk.END)
        self.detail_box.config(state="disabled")

    def refresh_table(self, data=None):
        for row in self.tree.get_children():
            self.tree.delete(row)

        source = data if data is not None else self.guest_list
        for i, guest in enumerate(source):
            self.tree.insert("", "end", iid=i, values=guest.to_row())

    # ======================
    # CRUD OPERATIONS
    # ======================

    def tambah_tamu(self):
        if not self.entry_nama.get().strip() or not self.entry_tujuan.get().strip():
            messagebox.showwarning("Error", "Nama dan Keperluan wajib diisi!")
            return

        if not self.validasi_telepon(self.entry_telepon.get().strip()):
            return

        guest = Guest(
            nama=self.entry_nama.get().strip(),
            telepon=self.entry_telepon.get().strip(),
            tujuan=self.entry_tujuan.get().strip(),
            host=self.entry_host.get().strip(),
            instansi=self.entry_instansi.get().strip()
        )

        self.guest_list.append(guest)
        self.refresh_table()
        messagebox.showinfo("Sukses", "Data tamu berhasil ditambahkan!")
        self.clear_form()

    def pilih_tamu(self, event=None):
        selected = self.tree.focus()
        if not selected:
            return

        self.selected_index = int(selected)
        guest = self.guest_list[self.selected_index]

        # Isi form dengan getter
        self.entry_nama.delete(0, tk.END)
        self.entry_nama.insert(0, guest.nama)

        self.entry_telepon.delete(0, tk.END)
        self.entry_telepon.insert(0, guest.telepon)

        self.entry_tujuan.delete(0, tk.END)
        self.entry_tujuan.insert(0, guest.tujuan)

        self.entry_host.delete(0, tk.END)
        self.entry_host.insert(0, guest.host)

        self.entry_instansi.delete(0, tk.END)
        self.entry_instansi.insert(0, guest.instansi)

        # Tampilkan detail
        self.detail_box.config(state="normal")
        self.detail_box.delete("1.0", tk.END)
        self.detail_box.insert(tk.END, guest.detail())
        self.detail_box.config(state="disabled")

    def update_tamu(self):
        if self.selected_index is None:
            messagebox.showwarning("Error", "Pilih data terlebih dahulu!")
            return

        if not self.validasi_telepon(self.entry_telepon.get().strip()):
            return

        guest = self.guest_list[self.selected_index]

        # Update menggunakan setter
        guest.nama = self.entry_nama.get().strip()
        guest.telepon = self.entry_telepon.get().strip()
        guest.tujuan = self.entry_tujuan.get().strip()
        guest.host = self.entry_host.get().strip()
        guest.instansi = self.entry_instansi.get().strip()

        self.refresh_table()
        messagebox.showinfo("Sukses", "Data berhasil diperbarui!")
        self.clear_form()

    def hapus_tamu(self):
        if self.selected_index is None:
            messagebox.showwarning("Error", "Pilih data terlebih dahulu!")
            return

        if not messagebox.askyesno("Konfirmasi", "Hapus data tamu ini?"):
            return

        self.guest_list.pop(self.selected_index)
        self.refresh_table()
        self.clear_form()

    def cari_tamu(self):
        keyword = self.search_var.get().lower()
        hasil = [
            g for g in self.guest_list
            if keyword in g.nama.lower()
            or keyword in g.tujuan.lower()
            or keyword in g.host.lower()
        ]
        self.refresh_table(hasil)

    # ======================
    # EXPORT FEATURES
    # ======================

    def export_excel(self):
        if not self.guest_list:
            messagebox.showwarning("Error", "Belum ada data!")
            return

        path = filedialog.asksaveasfilename(defaultextension=".xlsx", filetypes=[("Excel File", "*.xlsx")])
        if not path:
            return

        wb = Workbook()
        ws = wb.active
        ws.append(["Nama", "Keperluan", "Telepon", "Ingin Bertemu Dengan", "Asal Instansi", "Waktu Datang"])

        for guest in self.guest_list:
            ws.append(guest.to_row())

        wb.save(path)
        messagebox.showinfo("Sukses", "Data berhasil diexport ke Excel")

    def cetak_laporan_pdf(self):
        if not self.guest_list:
            messagebox.showwarning("Error", "Belum ada data!")
            return

        path = filedialog.asksaveasfilename(defaultextension=".pdf", filetypes=[("PDF File", "*.pdf")])
        if not path:
            return

        doc = SimpleDocTemplate(path, pagesize=A4)
        styles = getSampleStyleSheet()
        elements = []

        elements.append(Paragraph("<b>LAPORAN DATA TAMU</b>", styles["Title"]))
        elements.append(Paragraph(f"Tanggal Cetak: {datetime.now().strftime('%d %B %Y %H:%M')}<br/><br/>", styles["Normal"]))

        data = [["No", "Nama", "Keperluan", "Telepon", "Ingin Bertemu Dengan", "Asal Instansi", "Waktu Datang"]]
        for i, guest in enumerate(self.guest_list, start=1):
            data.append([i, *guest.to_row()])

        table = Table(data, repeatRows=1)
        table.setStyle(TableStyle([
            ("BACKGROUND", (0, 0), (-1, 0), colors.lightgrey),
            ("GRID", (0, 0), (-1, -1), 1, colors.black),
            ("ALIGN", (0, 0), (-1, 0), "CENTER"),
        ]))

        elements.append(table)
        doc.build(elements)
        messagebox.showinfo("Sukses", "Laporan PDF berhasil dibuat")


# ======================
# RUN APPLICATION
# ======================

if __name__ == "__main__":
    root = tk.Tk()
    app = GuestbookApp(root)
    root.mainloop()