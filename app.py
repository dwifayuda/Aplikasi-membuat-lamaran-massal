import tkinter as tk
from tkinter import messagebox
from docx import Document
from docx.shared import Cm, Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH
from datetime import datetime
import subprocess
import os
import re
import json


# ================= DATA =================
data_diri = {}
perusahaan_list = []

# ================= CARI SOFFICE =================
def find_soffice():
    kandidat = [
        r"C:\Program Files\LibreOffice\program\soffice.exe",
        r"C:\Program Files (x86)\LibreOffice\program\soffice.exe",
        "soffice"
    ]
    for p in kandidat:
        if p == "soffice" or os.path.exists(p):
            return p
    return None

# ================= TEMPLATE =================
def buat_surat(data, perusahaan):
    tanggal = datetime.now().strftime("%d %B %Y")
    lampiran_opsional = ""
    if data["opsional"]:
        for item in data["opsional"]:
            lampiran_opsional += f"• {item}\n"
    return f"""{tanggal}
Perihal: Lamaran pekerjaan

Kepada Yth.
HRD {perusahaan['nama']}
{perusahaan['alamat']}
Ditempat

Dengan hormat,
Bersama surat ini, saya mengajukan lamaran kerja secara inisiatif. Saya sangat berminat untuk menjadi bagian dari perusahaan Bapak/Ibu dan berharap pengalaman serta keahlian yang saya miliki dapat menjadi pertimbangan. Untuk itu, saya yang bertanda tangan di bawah ini:
Nama\t\t\t\t: {data['nama']}
Tempat/Tanggal Lahir\t: {data['ttl']}
Pendidikan Terakhir\t\t: {data['pendidikan']}
Alamat\t\t\t\t: {data['alamat']}
No. Telp\t\t\t: {data['telp']}
Email\t\t\t\t: {data['email']}
Sebagai bahan pertimbangan, bersama surat ini saya lampirkan:
• CV terbaru
• {data['ijazah']} Ijazah
• {data['transkrip']} Transkip Nilai
{lampiran_opsional}
Demikian surat permohonan ini saya buat dengan sebenar-benarnya. Atas perhatian dan kesempatan yang diberikan saya ucapkan terima kasih.

Hormat saya,

{data['nama']}
"""

def simpan_docx(nama_file, isi):
    doc = Document()
    section = doc.sections[0]
    section.page_width = Cm(21)
    section.page_height = Cm(29.7)
    section.top_margin = Cm(3)
    section.left_margin = Cm(3)
    section.right_margin = Cm(2.5)
    section.bottom_margin = Cm(2.5)
    baris = isi.split("\n")
    for i, text in enumerate(baris):
        p = doc.add_paragraph(text)
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        p.paragraph_format.line_spacing = 1.5
        p.alignment = WD_ALIGN_PARAGRAPH.RIGHT if i == 0 else WD_ALIGN_PARAGRAPH.JUSTIFY
        for r in p.runs:
            r.font.name = "Times New Roman"
            r.font.size = Pt(12)
    doc.save(nama_file)

# ================= APP =================
root = tk.Tk()
root.title("Generator Surat Lamaran")
root.geometry("500x600")
root.minsize(500, 600)

frame_setting = tk.Frame(root)
frame_perusahaan = tk.Frame(root)

def show_setting():
    frame_perusahaan.pack_forget()
    frame_setting.pack(fill="both", expand=True)

def show_perusahaan():
    frame_setting.pack_forget()
    frame_perusahaan.pack(fill="both", expand=True)

# ================= FRAME 1 =================
tk.Label(frame_setting, text="DATA DIRI", font=("Arial", 14, "bold")).pack(pady=10)

def field(label):
    tk.Label(frame_setting, text=label).pack(anchor="w", padx=20)
    e = tk.Entry(frame_setting, width=50)
    e.pack(padx=20, pady=2)
    return e

entry_nama = field("Nama")
entry_ttl = field("Tempat / Tanggal Lahir")
entry_pendidikan = field("Pendidikan Terakhir")
entry_alamat = field("Alamat")
entry_telp = field("No. Telp")
entry_email = field("Email")

tk.Label(frame_setting, text="Lampiran Opsional", font=("Arial", 12, "bold")).pack(pady=5)
opsional_frame = tk.Frame(frame_setting)
opsional_frame.pack()
opsional_entries = []

def tambah_opsional():
    f = tk.Frame(opsional_frame)
    f.pack(fill="x", pady=2)
    e = tk.Entry(f, width=40)
    e.pack(side="left", padx=5)
    def hapus():
        f.destroy()
        opsional_entries.remove(e)
    tk.Button(f, text="X", fg="red", command=hapus).pack(side="right")
    opsional_entries.append(e)

tk.Button(frame_setting, text="+ Tambah Lampiran", command=tambah_opsional).pack()

var_ijazah = tk.StringVar(value="Fotocopy")
var_transkrip = tk.StringVar(value="Fotocopy")
rb_frame = tk.Frame(frame_setting)
rb_frame.pack(pady=10)
tk.Radiobutton(rb_frame, text="Fotocopy Ijazah", variable=var_ijazah, value="Fotocopy").grid(row=0, column=0, padx=5)
tk.Radiobutton(rb_frame, text="Scan Ijazah", variable=var_ijazah, value="Scan").grid(row=0, column=1, padx=5)
tk.Radiobutton(rb_frame, text="Fotocopy Transkip", variable=var_transkrip, value="Fotocopy").grid(row=1, column=0, padx=5)
tk.Radiobutton(rb_frame, text="Scan Transkip", variable=var_transkrip, value="Scan").grid(row=1, column=1, padx=5)


# ================= SIMPAN DATA =================
def simpan_data():
    data_diri["nama"] = entry_nama.get()
    data_diri["ttl"] = entry_ttl.get()
    data_diri["pendidikan"] = entry_pendidikan.get()
    data_diri["alamat"] = entry_alamat.get()
    data_diri["telp"] = entry_telp.get()
    data_diri["email"] = entry_email.get()
    data_diri["ijazah"] = var_ijazah.get()
    data_diri["transkrip"] = var_transkrip.get()
    data_diri["opsional"] = [e.get() for e in opsional_entries if e.get()]

# ================= SIMPAN KE FILE =================
def simpan_ke_file():
    simpan_data()  # pakai fungsi Simpan yang sudah ada
    with open("data_diri.json", "w", encoding="utf-8") as f:
        json.dump(data_diri, f, ensure_ascii=False, indent=2)
    messagebox.showinfo("Simpan", "Data disimpan ke file")

# ================= LOAD DARI FILE =================
def load_dari_file():
    if not os.path.exists("data_diri.json"):
        messagebox.showwarning("Load", "File belum ada")
        return
    with open("data_diri.json", "r", encoding="utf-8") as f:
        data = json.load(f)

    entry_nama.delete(0, tk.END); entry_nama.insert(0, data.get("nama",""))
    entry_ttl.delete(0, tk.END); entry_ttl.insert(0, data.get("ttl",""))
    entry_pendidikan.delete(0, tk.END); entry_pendidikan.insert(0, data.get("pendidikan",""))
    entry_alamat.delete(0, tk.END); entry_alamat.insert(0, data.get("alamat",""))
    entry_telp.delete(0, tk.END); entry_telp.insert(0, data.get("telp",""))
    entry_email.delete(0, tk.END); entry_email.insert(0, data.get("email",""))

    var_ijazah.set(data.get("ijazah","Fotocopy"))
    var_transkrip.set(data.get("transkrip","Fotocopy"))

    messagebox.showinfo("Load", "Data berhasil dimuat")

def next_dengan_simpan():
    simpan_data()      # simpan ke data_diri (memori)
    show_perusahaan()  # pindah frame


tk.Button(rb_frame, text="Load Data", command=load_dari_file).grid(row=2, column=0, pady=5)
tk.Button(rb_frame, text="Simpan", command=simpan_ke_file).grid(row=2, column=1, pady=5)
tk.Button(rb_frame, text="Next", command=next_dengan_simpan).grid(row=2, column=2, pady=5)

# ================= FRAME 2 =================
tk.Label(frame_perusahaan, text="DAFTAR PERUSAHAAN", font=("Arial", 14, "bold")).pack(pady=10)

# Pilihan konversi ke PDF (tidak diimplementasikan dalam fungsi simpan_docx)
var_pdf = tk.BooleanVar(value=True)
tk.Checkbutton(frame_perusahaan, text="Konversi ke PDF", variable=var_pdf).pack()

# Modifikasi: Gunakan Canvas dan Scrollbar untuk scroll
canvas = tk.Canvas(frame_perusahaan)
scrollbar = tk.Scrollbar(frame_perusahaan, orient="vertical", command=canvas.yview)
canvas.configure(yscrollcommand=scrollbar.set)

scrollbar.pack(side="right", fill="y")
canvas.pack(side="left", fill="both", expand=True)

inner_frame = tk.Frame(canvas)
canvas.create_window((0, 0), window=inner_frame, anchor="nw")

# Fungsi untuk update scrollregion saat konten berubah
def update_scrollregion(event):
    canvas.configure(scrollregion=canvas.bbox("all"))

inner_frame.bind("<Configure>", update_scrollregion)

# Opsional: Dukungan mouse wheel untuk scroll
def on_mousewheel(event):
    canvas.yview_scroll(int(-1 * (event.delta / 120)), "units")

canvas.bind_all("<MouseWheel>", on_mousewheel)  # Windows/Mac
canvas.bind_all("<Button-4>", lambda e: canvas.yview_scroll(-1, "units"))  # Linux scroll up
canvas.bind_all("<Button-5>", lambda e: canvas.yview_scroll(1, "units"))   # Linux scroll down

def tambah_perusahaan():
    frame = tk.Frame(inner_frame, relief="groove", borderwidth=2)  # Modifikasi: Pack ke inner_frame
    frame.pack(padx=10, pady=5, fill="x")
    tk.Label(frame, text="Nama Perusahaan").pack(anchor="w")
    e_nama = tk.Entry(frame, width=50)
    e_nama.pack()
    tk.Label(frame, text="Alamat").pack(anchor="w")
    e_alamat = tk.Entry(frame, width=50)
    e_alamat.pack()
    data = {"nama": e_nama, "alamat": e_alamat}
    perusahaan_list.append(data)
    def hapus():
        frame.destroy()
        perusahaan_list.remove(data)
        # Update scrollregion setelah hapus
        canvas.configure(scrollregion=canvas.bbox("all"))
    tk.Button(frame, text="X", fg="red", command=hapus).pack(anchor="e")

def generate():
    sukses = 0
    for p in perusahaan_list:
        nama = p["nama"].get().strip()
        alamat = p["alamat"].get().strip()
        if not nama:
            continue

        safe = re.sub(r'[\\/:*?"<>|]', "_", nama)
        docx = f"Lamaran_{data_diri['nama']}_{safe}.docx"
        isi = buat_surat(data_diri, {"nama": nama, "alamat": alamat})

        simpan_docx(docx, isi)
        if var_pdf.get():
            convert_to_pdf(docx)
        sukses += 1

    messagebox.showinfo("Selesai", f"{sukses} surat dibuat")

# ================= CONVERT PDF =================
def convert_to_pdf(docx_path):
    soffice = find_soffice()
    if not soffice:
        raise Exception("LibreOffice belum terinstal")

    outdir = os.path.dirname(os.path.abspath(docx_path))
    subprocess.run([
        soffice,
        "--headless",
        "--convert-to", "pdf",
        "--outdir", outdir,
        docx_path
    ], check=True)

    pdf_path = docx_path.replace(".docx", ".pdf")
    if not os.path.exists(pdf_path):
        raise Exception("PDF gagal dibuat")

    return pdf_path

tk.Button(frame_perusahaan, text="Tambah Perusahaan", command=tambah_perusahaan).pack()
tk.Button(frame_perusahaan, text="Generate", command=generate).pack(pady=5)
tk.Button(frame_perusahaan, text="Back", command=show_setting).pack()

# ================= START =================
show_setting()
root.mainloop()