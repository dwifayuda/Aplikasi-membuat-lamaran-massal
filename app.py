import tkinter as tk
from tkinter import messagebox, filedialog
from docx import Document
from docx.shared import Cm, Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH
from datetime import datetime
from docx2pdf import convert
import os
import re
import json


# dekarasi variabel global
data_diri = {}
perusahaan_list = []



# isi surat lamaran
def buat_surat(data, perusahaan):
    tanggal = datetime.now().strftime("%d %B %Y")
    lampiran_opsional = ""

    if data.get("opsional"):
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


def safe_filename(text):
    return re.sub(r'[\\/:*?"<>|]', "_", text).strip()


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


def convert_to_pdf(docx_path, pdf_path):
    convert(str(docx_path), str(pdf_path))

    if not os.path.exists(pdf_path):
        raise Exception("PDF gagal dibuat oleh docx2pdf.")

    return pdf_path


# gui
root = tk.Tk()
root.title("Generator Surat Lamaran")
root.geometry("650x700")
root.minsize(600, 650)

output_folder = tk.StringVar(value=os.getcwd())

frame_setting = tk.Frame(root)
frame_perusahaan = tk.Frame(root)


def show_setting():
    frame_perusahaan.pack_forget()
    frame_setting.pack(fill="both", expand=True)


def show_perusahaan():
    frame_setting.pack_forget()
    frame_perusahaan.pack(fill="both", expand=True)


# frame setting
tk.Label(
    frame_setting,
    text="DATA DIRI",
    font=("Arial", 14, "bold")
).pack(pady=10)


def field(label):
    tk.Label(frame_setting, text=label).pack(anchor="w", padx=20)
    e = tk.Entry(frame_setting, width=60)
    e.pack(padx=20, pady=2)
    return e


entry_nama = field("Nama")
entry_ttl = field("Tempat / Tanggal Lahir")
entry_pendidikan = field("Pendidikan Terakhir")
entry_alamat = field("Alamat")
entry_telp = field("No. Telp")
entry_email = field("Email")

tk.Label(
    frame_setting,
    text="Lampiran Opsional",
    font=("Arial", 12, "bold")
).pack(pady=5)

opsional_frame = tk.Frame(frame_setting)
opsional_frame.pack()

opsional_entries = []


def tambah_opsional():
    f = tk.Frame(opsional_frame)
    f.pack(fill="x", pady=2)

    e = tk.Entry(f, width=50)
    e.pack(side="left", padx=5)

    def hapus():
        f.destroy()
        opsional_entries.remove(e)

    tk.Button(
        f,
        text="X",
        fg="red",
        command=hapus
    ).pack(side="right")

    opsional_entries.append(e)


tk.Button(
    frame_setting,
    text="+ Tambah Lampiran",
    command=tambah_opsional
).pack(pady=5)

var_ijazah = tk.StringVar(value="Fotocopy")
var_transkrip = tk.StringVar(value="Fotocopy")

rb_frame = tk.Frame(frame_setting)
rb_frame.pack(pady=10)

tk.Radiobutton(
    rb_frame,
    text="Fotocopy Ijazah",
    variable=var_ijazah,
    value="Fotocopy"
).grid(row=0, column=0, padx=5)

tk.Radiobutton(
    rb_frame,
    text="Scan Ijazah",
    variable=var_ijazah,
    value="Scan"
).grid(row=0, column=1, padx=5)

tk.Radiobutton(
    rb_frame,
    text="Fotocopy Transkip",
    variable=var_transkrip,
    value="Fotocopy"
).grid(row=1, column=0, padx=5)

tk.Radiobutton(
    rb_frame,
    text="Scan Transkip",
    variable=var_transkrip,
    value="Scan"
).grid(row=1, column=1, padx=5)


# Smpan data ke dictionary
def simpan_data():
    data_diri["nama"] = entry_nama.get().strip()
    data_diri["ttl"] = entry_ttl.get().strip()
    data_diri["pendidikan"] = entry_pendidikan.get().strip()
    data_diri["alamat"] = entry_alamat.get().strip()
    data_diri["telp"] = entry_telp.get().strip()
    data_diri["email"] = entry_email.get().strip()
    data_diri["ijazah"] = var_ijazah.get()
    data_diri["transkrip"] = var_transkrip.get()
    data_diri["opsional"] = [e.get().strip() for e in opsional_entries if e.get().strip()]


def simpan_ke_file():
    simpan_data()

    with open("data_diri.json", "w", encoding="utf-8") as f:
        json.dump(data_diri, f, ensure_ascii=False, indent=2)

    messagebox.showinfo("Simpan", "Data disimpan ke file.")


def load_dari_file():
    if not os.path.exists("data_diri.json"):
        messagebox.showwarning("Load", "File data_diri.json belum ada.")
        return

    with open("data_diri.json", "r", encoding="utf-8") as f:
        data = json.load(f)

    entry_nama.delete(0, tk.END)
    entry_nama.insert(0, data.get("nama", ""))

    entry_ttl.delete(0, tk.END)
    entry_ttl.insert(0, data.get("ttl", ""))

    entry_pendidikan.delete(0, tk.END)
    entry_pendidikan.insert(0, data.get("pendidikan", ""))

    entry_alamat.delete(0, tk.END)
    entry_alamat.insert(0, data.get("alamat", ""))

    entry_telp.delete(0, tk.END)
    entry_telp.insert(0, data.get("telp", ""))

    entry_email.delete(0, tk.END)
    entry_email.insert(0, data.get("email", ""))

    var_ijazah.set(data.get("ijazah", "Fotocopy"))
    var_transkrip.set(data.get("transkrip", "Fotocopy"))

    messagebox.showinfo("Load", "Data berhasil dimuat.")


def next_dengan_simpan():
    simpan_data()

    if not data_diri["nama"]:
        messagebox.showwarning("Peringatan", "Nama masih kosong.")
        return

    show_perusahaan()


tk.Button(
    rb_frame,
    text="Load Data",
    command=load_dari_file
).grid(row=2, column=0, pady=5)

tk.Button(
    rb_frame,
    text="Simpan",
    command=simpan_ke_file
).grid(row=2, column=1, pady=5)

tk.Button(
    rb_frame,
    text="Next",
    command=next_dengan_simpan
).grid(row=2, column=2, pady=5)


# frame perusahaan
tk.Label(
    frame_perusahaan,
    text="DAFTAR PERUSAHAAN",
    font=("Arial", 14, "bold")
).pack(pady=10)

frame_output = tk.Frame(frame_perusahaan)
frame_output.pack(fill="x", padx=10, pady=5)

tk.Label(frame_output, text="Folder Output:").pack(anchor="w")

entry_output = tk.Entry(frame_output, textvariable=output_folder)
entry_output.pack(side="left", fill="x", expand=True, padx=(0, 5))


def pilih_folder_output():
    folder = filedialog.askdirectory(
        title="Pilih Folder Output",
        initialdir=output_folder.get()
    )

    if folder:
        output_folder.set(folder)


tk.Button(
    frame_output,
    text="Pilih Folder",
    command=pilih_folder_output
).pack(side="left")


var_pdf = tk.BooleanVar(value=True)

tk.Checkbutton(
    frame_perusahaan,
    text="Konversi ke PDF memakai docx2pdf",
    variable=var_pdf
).pack(pady=5)


# scrollable frame untuk daftar perusahaan
frame_canvas = tk.Frame(frame_perusahaan)
frame_canvas.pack(fill="both", expand=True, padx=5, pady=5)

canvas = tk.Canvas(frame_canvas)
scrollbar = tk.Scrollbar(frame_canvas, orient="vertical", command=canvas.yview)
canvas.configure(yscrollcommand=scrollbar.set)

scrollbar.pack(side="right", fill="y")
canvas.pack(side="left", fill="both", expand=True)

inner_frame = tk.Frame(canvas)
canvas.create_window((0, 0), window=inner_frame, anchor="nw")


def update_scrollregion(event):
    canvas.configure(scrollregion=canvas.bbox("all"))


inner_frame.bind("<Configure>", update_scrollregion)


def on_mousewheel(event):
    canvas.yview_scroll(int(-1 * (event.delta / 120)), "units")


canvas.bind_all("<MouseWheel>", on_mousewheel)
canvas.bind_all("<Button-4>", lambda e: canvas.yview_scroll(-1, "units"))
canvas.bind_all("<Button-5>", lambda e: canvas.yview_scroll(1, "units"))


def tambah_perusahaan():
    frame = tk.Frame(inner_frame, relief="groove", borderwidth=2)
    frame.pack(padx=10, pady=5, fill="x")

    tk.Label(frame, text="Nama Perusahaan").pack(anchor="w", padx=5)
    e_nama = tk.Entry(frame, width=60)
    e_nama.pack(padx=5)

    tk.Label(frame, text="Alamat").pack(anchor="w", padx=5)
    e_alamat = tk.Entry(frame, width=60)
    e_alamat.pack(padx=5)

    data = {
        "nama": e_nama,
        "alamat": e_alamat,
        "status": None
    }

    perusahaan_list.append(data)

    label_status = tk.Label(
        frame,
        text="Belum diproses",
        fg="gray"
    )
    label_status.pack(anchor="w", padx=5)

    data["status"] = label_status

    def hapus():
        frame.destroy()
        perusahaan_list.remove(data)
        canvas.configure(scrollregion=canvas.bbox("all"))

    tk.Button(
        frame,
        text="X",
        fg="red",
        command=hapus
    ).pack(anchor="e", padx=5, pady=5)


# generate surat lamaran untuk semua perusahaan
def generate():
    simpan_data()

    if not data_diri.get("nama"):
        messagebox.showwarning("Peringatan", "Nama pelamar masih kosong.")
        return

    if not perusahaan_list:
        messagebox.showwarning("Peringatan", "Belum ada perusahaan.")
        return

    folder_out = output_folder.get().strip()

    if not folder_out:
        folder_out = os.getcwd()

    os.makedirs(folder_out, exist_ok=True)

    sukses = 0
    gagal = 0
    pesan = []

    for p in perusahaan_list:
        nama = p["nama"].get().strip()
        alamat = p["alamat"].get().strip()

        if not nama:
            p["status"].config(text="Gagal: nama perusahaan kosong", fg="red")
            gagal += 1
            continue

        try:
            safe_nama = safe_filename(data_diri["nama"])
            safe_perusahaan = safe_filename(nama)

            nama_docx = f"Lamaran_{safe_nama}_{safe_perusahaan}.docx"
            docx_path = os.path.join(folder_out, nama_docx)

            isi = buat_surat(
                data_diri,
                {"nama": nama, "alamat": alamat}
            )

            simpan_docx(docx_path, isi)

            if var_pdf.get():
                pdf_path = docx_path.replace(".docx", ".pdf")
                convert_to_pdf(docx_path, pdf_path)
                p["status"].config(text="Sukses: DOCX + PDF", fg="green")
            else:
                p["status"].config(text="Sukses: DOCX", fg="green")

            sukses += 1

        except Exception as e:
            p["status"].config(text=f"Gagal: {str(e)[:40]}", fg="red")
            pesan.append(f"{nama}: {str(e)}")
            gagal += 1

    hasil = f"Sukses: {sukses}\nGagal: {gagal}"

    if pesan:
        hasil += "\n\nDetail error:\n" + "\n".join(pesan[:10])

    messagebox.showinfo("Selesai", hasil)


# tombol-tombol di bawah frame perusahaan
frame_button = tk.Frame(frame_perusahaan)
frame_button.pack(fill="x", padx=10, pady=5)

tk.Button(
    frame_button,
    text="Tambah Perusahaan",
    command=tambah_perusahaan
).pack(side="left", padx=5)

tk.Button(
    frame_button,
    text="Generate",
    command=generate
).pack(side="left", padx=5)

tk.Button(
    frame_button,
    text="Buka Folder Output",
    command=lambda: os.startfile(output_folder.get())
).pack(side="left", padx=5)

tk.Button(
    frame_button,
    text="Back",
    command=show_setting
).pack(side="right", padx=5)


# tampilkan frame setting pertama kali
show_setting()
root.mainloop()