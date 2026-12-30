import io
import zipfile
import pandas as pd
import streamlit as st
import re
from docxtpl import DocxTemplate
from datetime import date

st.set_page_config(page_title="AutoDoc Generator", page_icon="📄", layout="centered")

st.title("📄 AutoDoc Generator")
st.write("Buat dokumen Word otomatis hanya untuk baris data yang kamu butuhkan.")

# 1. Pilih sumber data (Excel atau Google Sheet)
sumber_data = st.radio(
    "1. Pilih Sumber Data:",
    ["Upload Data Excel (.xlsx)", "Link Google Sheet"],
    horizontal=True
)

df = None  # Siapkan variabel kosong agar aman dari NameError

if sumber_data == "Upload Data Excel (.xlsx)":
    excel_file = st.file_uploader("Upload file Excel (.xlsx)", type=["xlsx"])
    if excel_file:
        df = pd.read_excel(excel_file)
else:
    sheet_url = st.text_input("Tempel Link Google Sheet di sini:")
    if sheet_url:
        try:
            sheet_id = sheet_url.split("/d/")[1].split("/")[0]
            csv_url = f"https://docs.google.com/spreadsheets/d/{sheet_id}/export?format=csv"
            df = pd.read_csv(csv_url)
        except Exception:
            st.error("Gagal membaca Google Sheet. Pastikan link benar dan akses Share sudah diset ke 'Anyone with the link - Viewer'.")
            st.stop()

# 2. Upload Template Word
template_file = st.file_uploader("2. Upload Template Word (.docx)", type=["docx"])

# 3. Proses hanya jika data (df) DAN template sudah tersedia
if df is not None and template_file:
    # Hapus jam 00:00:00 dari semua kolom tanggal (contoh: Hire Date)
    for col in df.columns:
        if "date" in str(col).lower() or "tanggal" in str(col).lower():
            parsed = pd.to_datetime(df[col], errors="coerce")
            df[col] = parsed.dt.strftime("%d-%m-%Y").fillna(df[col])

    # Tampilkan pratinjau data yang sudah rapi
    st.subheader("Pratinjau Data")
    st.dataframe(df, use_container_width=True)

    # Pilih kolom penanda nama (misal kolom pertama atau kolom Nama)
    kolom_list = df.columns.tolist()
    kolom_nama = st.selectbox("Pilih kolom untuk penamaan file / pencarian:", kolom_list)

    # Pilih baris mana saja yang mau dibuatkan dokumennya
    pilihan_mode = st.radio(
        "Mau buat dokumen untuk siapa?",
        ["Pilih data tertentu saja", "Buat semua baris sekaligus"]
    )

    if pilihan_mode == "Pilih data tertentu saja":
        daftar_opsi = [f"{i+1} - {row[kolom_nama]}" for i, row in df.iterrows()]
        pilihan_user = st.multiselect("Pilih baris yang dibutuhkan:", daftar_opsi)
        indeks_terpilih = [int(item.split(" - ")[0]) - 1 for item in pilihan_user]
        df_target = df.iloc[indeks_terpilih]
    else:
        df_target = df

    # 4. Tombol Generate
    if st.button("🚀 Generate Dokumen", type="primary"):
        if df_target.empty:
            st.warning("Pilih minimal satu baris data terlebih dahulu.")
        else:
            zip_buffer = io.BytesIO()
            with zipfile.ZipFile(zip_buffer, "w") as zf:
                for _, row in df_target.iterrows():
                    template_file.seek(0)
                    doc = DocxTemplate(template_file)

                    # Bersihkan nama kolom: hapus tanda kurung, %, -, lalu ubah spasi jadi _
                    context = {}
                    # Bersihkan nama kolom & rapikan angka bulat (.0)
                    context = {}
                    for col, val in row.items():
                        clean_key = str(col).strip()
                        clean_key = re.sub(r"[()%]", "", clean_key)   # hapus (, ), %
                        clean_key = clean_key.replace("-", "_")      # ubah - jadi _
                        clean_key = re.sub(r"\s+", "_", clean_key).strip("_")  # ubah spasi jadi _

                        if pd.isna(val):
                            clean_val = ""
                        elif isinstance(val, float) and val.is_integer():
                            clean_val = int(val)  # ubah 11.0 -> 11, 0.0 -> 0
                        else:
                            clean_val = val

                        context[clean_key] = clean_val

                    # Tambahkan tanggal hari ini otomatis
                    tanggal_hari_ini = date.today().strftime("%d %B %Y")
                    context["Tanggal"] = tanggal_hari_ini
                    context["Tanggal_Laporan"] = tanggal_hari_ini

                    # Alias tambahan supaya cocok dengan template kamu
                    context["Sick_Leave_Taken"] = context.get("Sick_Leave_Taken_Days", "")
                    # Ubah singkatan bulan menjadi nama lengkap (contoh: Mar -> Maret 2026)
                    map_bulan = {
                        "Jan": "Januari", "Feb": "Februari", "Mar": "Maret",
                        "Apr": "April", "May": "Mei", "Jun": "Juni",
                        "Jul": "Juli", "Aug": "Agustus", "Sep": "September",
                        "Oct": "Oktober", "Nov": "November", "Dec": "Desember"
                    }
                    bulan_asli = str(context.get("Month_2026", "")).strip()
                    if bulan_asli in map_bulan:
                        context["Month_2026"] = f"{map_bulan[bulan_asli]} 2026"
                    doc.render(context)

                    doc_buffer = io.BytesIO()
                    doc.save(doc_buffer)
                    nama_bersih = str(row[kolom_nama]).strip().replace("/", "-")
                    zf.writestr(f"Dokumen_{nama_bersih}.docx", doc_buffer.getvalue())

            st.success(f"Selesai! {len(df_target)} dokumen berhasil dibuat.")
            st.download_button(
                label="⬇️ Download Hasil (.zip)",
                data=zip_buffer.getvalue(),
                file_name="Hasil_AutoDoc.zip",
                mime="application/zip"
            )