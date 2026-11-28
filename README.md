cat << 'EOF' > README.md
# generateFormulir Pendataan MBG Ibu Hamil, Balita dan Ibu Menyusui

Aplikasi desktop berbasis Python untuk mengonversi dan mengelompokkan data template Excel Posyandu menjadi formulir Microsoft Word (`.docx`) tanpa warna yang siap salin untuk kategori:
- **A. Data Penerima Manfaat Anak / Balita**
- **B. Data Penerima Manfaat Ibu Hamil**
- **C. Data Penerima Manfaat Ibu Menyusui**

## Cara Menjalankan via Git Bash
1. `python -m venv venv`
2. `source venv/Scripts/activate`
3. `pip install -r requirements.txt`
4. `python aplikasi_mbg.pyw`
EOF