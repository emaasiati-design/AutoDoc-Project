import os
import pandas as pd
from docxtpl import DocxTemplate

# (Opsional) Hilangkan tanda '#' di bawah ini jika ingin otomatis jadi PDF
# from docx2pdf import convert

# 1. Buat folder khusus untuk menyimpan hasil dokumen
output_folder = "Hasil_Dokumen"
os.makedirs(output_folder, exist_ok=True)

# 2. Baca data dari file Excel
df = pd.read_excel("data.xlsx")

# 3. Proses setiap baris data
for index, row in df.iterrows():
    doc = DocxTemplate("template.docx")
    
    # Hubungkan penanda {{ ... }} di Word dengan judul kolom di Excel
    context = {
        "ID": row["ID"],
        "Nama_Lengkap": row["Nama Lengkap"],
        "Divisi": row["Divisi"],
        "Tanggal": row["Tanggal"],
        "Nama_Program": row["Nama Program"],
        "Status": row["Status"],
        "Catatan": row["Catatan"],
        "Nama_PIC": row["Nama PIC"],
    }
    
    # Isi template dengan data baris ini
    doc.render(context)
    
    # Bersihkan nama file agar aman dari karakter terlarang
    nama_bersih = str(row["Nama Lengkap"]).strip().replace("/", "-")
    output_docx = os.path.join(output_folder, f"Dokumen_{nama_bersih}.docx")
    
    # Simpan file DOCX
    doc.save(output_docx)
    print(f"[OK] Berhasil dibuat: {output_docx}")

# 4. (Opsional) Konversi seluruh folder ke PDF
# Hilangkan tanda '#' di baris bawah jika ingin mengubah semua DOCX ke PDF
# convert(output_folder)
# print("[SELESAI] Semua file telah dikonversi ke PDF!")