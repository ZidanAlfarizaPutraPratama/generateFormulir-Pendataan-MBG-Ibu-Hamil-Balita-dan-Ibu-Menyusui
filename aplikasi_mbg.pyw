cat << 'EOF' > aplikasi_mbg.pyw
import os
import re
import tkinter as tk
from tkinter import filedialog, messagebox
from datetime import date, datetime
from dateutil.relativedelta import relativedelta
import pandas as pd
import docx
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn

BULAN_ID = {
    "januari": 1, "februari": 2, "maret": 3, "april": 4,
    "mei": 5, "juni": 6, "juli": 7, "agustus": 8,
    "september": 9, "oktober": 10, "november": 11, "desember": 12
}

def parse_tanggal(val):
    if pd.isna(val) or str(val).strip() == "":
        return None
    s = str(val).strip().lstrip("'")
    m_iso = re.match(r"^(\d{4})-(\d{2})-(\d{2})", s)
    if m_iso:
        return date(int(m_iso.group(1)), int(m_iso.group(2)), int(m_iso.group(3)))
    m_dmy = re.match(r"^(\d{1,2})[/-](\d{1,2})[/-](\d{4})$", s)
    if m_dmy:
        return date(int(m_dmy.group(3)), int(m_dmy.group(2)), int(m_dmy.group(1)))
    m_indo = re.match(r"^(\d{1,2})\s+([A-Za-z]+)\s+(\d{4})$", s)
    if m_indo:
        bln = BULAN_ID.get(m_indo.group(2).lower())
        if bln:
            return date(int(m_indo.group(3)), bln, int(m_indo.group(1)))
    return None

def ekstrak_nik(nik_str, tahun_acuan=2026):
    if pd.isna(nik_str):
        return None, None
    s = re.sub(r"\D", "", str(nik_str))
    if len(s) != 16 or s == "0" * 16:
        return None, None
    dd = int(s[6:8])
    mm = int(s[8:10])
    yy = int(s[10:12])
    jk = "P" if dd > 40 else "L"
    if dd > 40:
        dd -= 40
    abad = 2000 if yy <= (tahun_acuan % 100) else 1900
    try:
        dob = date(abad + yy, mm, dd)
    except ValueError:
        dob = None
    return jk, dob

def set_cell_margins(cell, top=65, bottom=65, left=80, right=80):
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement('w:tcMar')
    for m, val in [('top', top), ('bottom', bottom), ('left', left), ('right', right)]:
        node = OxmlElement(f'w:{m}')
        node.set(qn('w:w'), str(val))
        node.set(qn('w:type'), 'dxa')
        tcMar.append(node)
    tcPr.append(tcMar)

def buat_tabel_polos(doc, judul, headers, widths, rows, center_cols):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(8)
    p.paragraph_format.space_after = Pt(4)
    r = p.add_run(judul)
    r.font.name = "Calibri"
    r.font.size = Pt(11)
    r.font.bold = True
    r.font.color.rgb = RGBColor(0, 0, 0)

    table = doc.add_table(rows=1, cols=len(headers))
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = False
    tblPr = table._tbl.tblPr
    tblPr.append(parse_xml(f'''
        <w:tblBorders {nsdecls("w")}>
            <w:top w:val="single" w:sz="6" w:space="0" w:color="000000"/>
            <w:bottom w:val="single" w:sz="6" w:space="0" w:color="000000"/>
            <w:left w:val="single" w:sz="6" w:space="0" w:color="000000"/>
            <w:right w:val="single" w:sz="6" w:space="0" w:color="000000"/>
            <w:insideH w:val="single" w:sz="4" w:space="0" w:color="000000"/>
            <w:insideV w:val="single" w:sz="4" w:space="0" w:color="000000"/>
        </w:tblBorders>
    '''))

    for i, text in enumerate(headers):
        cell = table.rows[0].cells[i]
        cell.width = widths[i]
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        set_cell_margins(cell, top=80, bottom=80)
        cp = cell.paragraphs[0]
        cp.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run = cp.add_run(text)
        run.font.name = "Calibri"
        run.font.size = Pt(10)
        run.font.bold = True
        run.font.color.rgb = RGBColor(0, 0, 0)

    for row_data in rows:
        cells = table.add_row().cells
        for i, val in enumerate(row_data):
            cell = cells[i]
            cell.width = widths[i]
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            set_cell_margins(cell, top=65, bottom=65)
            cp = cell.paragraphs[0]
            cp.alignment = WD_ALIGN_PARAGRAPH.CENTER if i in center_cols else WD_ALIGN_PARAGRAPH.LEFT
            run = cp.add_run(val)
            run.font.name = "Calibri"
            run.font.size = Pt(10)
            run.font.color.rgb = RGBColor(0, 0, 0)

def proses_file_excel(filepath, tgl_acuan):
    df = pd.read_excel(filepath, sheet_name="template", dtype=str)
    df = df.iloc[1:].reset_index(drop=True)

    # A. Data Penerima Manfaat Anak / Balita
    balita_rows = []
    for idx, row in enumerate(df[df["sub_kategori"].str.strip() == "POS - Balita"].itertuples(), 1):
        nama = str(row.nama_lengkap).strip()
        nik = str(row.identity_code).strip() if pd.notna(row.identity_code) else ""
        dob = parse_tanggal(row.tanggal_lahir) or parse_tanggal(row.date_of_birth)
        jk_nik, dob_nik = ekstrak_nik(nik, tgl_acuan.year)
        dob = dob or dob_nik
        jk_col = str(row.gender).strip().upper() if pd.notna(row.gender) else ""
        jk = jk_col if jk_col in ("L", "P") else (jk_nik or "")
        tgl_str = dob.strftime("%d/%m/%Y") if dob else ""
        usia_bln = f"{relativedelta(tgl_acuan, dob).years * 12 + relativedelta(tgl_acuan, dob).months} bulan" if dob else ""
        nama_ortu = str(row.nama_ibu).strip() if "nama_ibu" in df.columns and pd.notna(row.nama_ibu) else ""
        balita_rows.append([str(idx), nama, tgl_str, usia_bln, jk, nik, nama_ortu])

    # B. Data Penerima Manfaat Ibu Hamil
    hamil_rows = []
    for idx, row in enumerate(df[df["sub_kategori"].str.strip() == "POS - Ibu Hamil"].itertuples(), 1):
        nama = str(row.nama_lengkap).strip()
        nik = str(row.identity_code).strip() if pd.notna(row.identity_code) else ""
        dob = parse_tanggal(row.tanggal_lahir) or parse_tanggal(row.date_of_birth)
        usia_ibu = f"{relativedelta(tgl_acuan, dob).years} tahun" if dob else ""
        hpht = parse_tanggal(row.hpht)
        usia_hamil = f"{(tgl_acuan - hpht).days // 7} minggu" if hpht else ""
        hamil_rows.append([str(idx), nama, nik, usia_ibu, usia_hamil])

    # C. Data Penerima Manfaat Ibu Menyusui
    busui_rows = []
    for idx, row in enumerate(df[df["sub_kategori"].str.strip() == "POS - Ibu Menyusui"].itertuples(), 1):
        nama_ibu = str(row.nama_lengkap).strip()
        nik_ibu = str(row.identity_code).strip() if pd.notna(row.identity_code) else ""
        nama_anak = str(row.nama_anak).strip() if pd.notna(row.nama_anak) else ""
        nik_anak = str(row.identity_code_anak).strip() if pd.notna(row.identity_code_anak) else ""
        dob_ibu = parse_tanggal(row.tanggal_lahir) or parse_tanggal(row.date_of_birth)
        dob_anak_col = parse_tanggal(row.tanggal_lahir_anak)
        _, dob_anak_nik = ekstrak_nik(nik_anak, tgl_acuan.year)
        dob_anak = dob_anak_nik or (dob_anak_col if dob_anak_col != dob_ibu else None)
        usia_anak = f"{relativedelta(tgl_acuan, dob_anak).years * 12 + relativedelta(tgl_acuan, dob_anak).months} bulan" if dob_anak else ""
        busui_rows.append([str(idx), nama_ibu, nik_ibu, nama_anak, usia_anak])

    doc = docx.Document()
    sec = doc.sections[0]
    sec.top_margin = sec.bottom_margin = sec.left_margin = sec.right_margin = Inches(0.6)

    buat_tabel_polos(
        doc,
        "A. DATA PENERIMA MANFAAT ANAK / BALITA",
        ["No", "Nama Anak", "Tanggal Lahir", "Usia", "JK", "NIK", "Nama Orang Tua"],
        [Inches(0.38), Inches(1.65), Inches(0.92), Inches(0.75), Inches(0.35), Inches(1.45), Inches(1.60)],
        balita_rows,
        (0, 2, 3, 4, 5)
    )
    buat_tabel_polos(
        doc,
        "B. DATA PENERIMA MANFAAT IBU HAMIL",
        ["No.", "Nama Ibu Hamil", "NIK", "Usia Ibu Hamil", "Usia Kehamilan\n(minggu)"],
        [Inches(0.5), Inches(2.2), Inches(1.8), Inches(1.3), Inches(1.3)],
        hamil_rows,
        (0, 2, 3, 4)
    )
    buat_tabel_polos(
        doc,
        "C. DATA PENERIMA MANFAAT IBU MENYUSUI",
        ["No.", "Nama Ibu", "NIK", "Nama Anak", "Usia Anak\n(bulan)"],
        [Inches(0.5), Inches(1.9), Inches(1.8), Inches(1.6), Inches(1.3)],
        busui_rows,
        (0, 2, 4)
    )

    folder = os.path.dirname(filepath)
    nama_dasar = os.path.splitext(os.path.basename(filepath))[0]
    output_path = os.path.normpath(os.path.join(folder, f"FORMULIR_MBG_{nama_dasar}.docx"))
    doc.save(output_path)
    return output_path, len(balita_rows), len(hamil_rows), len(busui_rows)

class AplikasiMBG:
    def __init__(self, root):
        self.root = root
        self.root.title("generateFormulir Pendataan MBG Ibu Hamil, Balita dan Ibu Menyusui")
        self.root.geometry("560x270")
        self.root.resizable(False, False)
        self.filepath = ""

        tk.Label(
            root,
            text="generateFormulir Pendataan MBG\nIbu Hamil, Balita dan Ibu Menyusui",
            font=("Segoe UI", 11, "bold"),
            justify="center"
        ).pack(pady=(15, 10))

        frame_file = tk.Frame(root)
        frame_file.pack(fill="x", padx=25, pady=5)
        self.lbl_file = tk.Label(frame_file, text="Belum ada file Excel dipilih...", fg="#555", anchor="w", width=44, relief="sunken", padx=6, pady=4)
        self.lbl_file.pack(side="left", fill="x", expand=True)
        tk.Button(frame_file, text="Pilih Excel", command=self.pilih_file, width=12).pack(side="right", padx=(8, 0))

        frame_tgl = tk.Frame(root)
        frame_tgl.pack(fill="x", padx=25, pady=10)
        tk.Label(frame_tgl, text="Tanggal Acuan Hitung (DD/MM/YYYY):", font=("Segoe UI", 9)).pack(side="left")
        self.ent_tgl = tk.Entry(frame_tgl, width=15, justify="center")
        self.ent_tgl.insert(0, date.today().strftime("%d/%m/%Y"))
        self.ent_tgl.pack(side="right")

        self.btn_gen = tk.Button(root, text="GENERATE FORMULIR WORD", command=self.generate, font=("Segoe UI", 10, "bold"), bg="#1F4E79", fg="white", height=2, width=30)
        self.btn_gen.pack(pady=12)

        self.lbl_status = tk.Label(root, text="Siap digunakan", font=("Segoe UI", 9), fg="#333")
        self.lbl_status.pack()

    def pilih_file(self):
        path = filedialog.askopenfilename(
            title="Pilih File Excel Posyandu",
            filetypes=[("File Excel", "*.xlsx *.xls")]
        )
        if path:
            self.filepath = path
            self.lbl_file.config(text=os.path.basename(path), fg="#000")
            self.lbl_status.config(text="File siap di-generate", fg="#1F4E79")

    def generate(self):
        if not self.filepath:
            messagebox.showwarning("Peringatan", "Silakan pilih file Excel terlebih dahulu!")
            return
        try:
            tgl_acuan = datetime.strptime(self.ent_tgl.get().strip(), "%d/%m/%Y").date()
        except ValueError:
            messagebox.showerror("Format Salah", "Format tanggal harus DD/MM/YYYY (contoh: 29/11/2026).")
            return

        try:
            out_path, jml_balita, jml_hamil, jml_busui = proses_file_excel(self.filepath, tgl_acuan)
            total_penerima = jml_balita + jml_hamil + jml_busui
            self.lbl_status.config(text=f"Selesai! Tersimpan: {os.path.basename(out_path)}", fg="green")
            messagebox.showinfo(
                "Berhasil",
                f"Formulir Word berhasil dibuat!\n\n"
                f"• Balita / Anak: {jml_balita} data\n"
                f"• Ibu Hamil: {jml_hamil} data\n"
                f"• Ibu Menyusui: {jml_busui} data\n"
                f"• Total Penerima Manfaat: {total_penerima} data\n\n"
                f"Lokasi file:\n{out_path}"
            )
            if os.name == "nt":
                os.startfile(out_path)
        except Exception as e:
            messagebox.showerror("Terjadi Kesalahan", f"Gagal memproses file:\n{e}")

if __name__ == "__main__":
    root = tk.Tk()
    app = AplikasiMBG(root)
    root.mainloop()
EOF