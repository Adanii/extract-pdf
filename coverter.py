import streamlit as st
import pdfplumber
import re
import xlsxwriter
import os
import time
from io import BytesIO

# --- 1. CONFIG & STYLING (WARM INDUSTRIAL BLUE) ---
st.set_page_config(page_title="Fin-Extractor Pro", layout="wide", page_icon="📊")

# Custom CSS untuk tema Profesional Industrial
st.markdown("""
    <style>
    .main {
        background-color: #F0F2F5;
    }
    /* Sidebar styling */
    [data-testid="stSidebar"] {
        background-color: #1B263B;
    }
    [data-testid="stSidebar"] * {
        color: #E0E1DD !important;
    }
    /* Button styling - Industrial Blue */
    .stButton>button {
        width: 100%;
        border-radius: 4px;
        height: 3.5em;
        background-color: #415A77;
        color: white;
        font-weight: 600;
        border: none;
        transition: 0.3s;
        box-shadow: 0 2px 4px rgba(0,0,0,0.1);
    }
    .stButton>button:hover {
        background-color: #778DA9;
        border: none;
        color: white;
        box-shadow: 0 4px 8px rgba(0,0,0,0.2);
    }
    /* Header & Typography */
    h1, h2, h3 {
        color: #0D1B2A;
        font-family: 'Segoe UI', Tahoma, Geneva, Verdana, sans-serif;
    }
    .stTabs [data-baseweb="tab-list"] {
        gap: 24px;
    }
    .stTabs [data-baseweb="tab"] {
        height: 50px;
        font-weight: 600;
    }
    </style>
    """, unsafe_allow_html=True)

# --- 2. FUNGSI LOGIKA ---
def clean_money_precise(val):
    if not val: return 0.0
    s = str(val).strip().replace(' ', '')
    if len(s) > 3 and (s[-3] == '.' or s[-3] == ','):
        decimal_part = re.sub(r'[^\d]', '', s[-2:])
        main_part = re.sub(r'[^\d]', '', s[:-3])
        try: return float(f"{main_part}.{decimal_part}")
        except: return 0.0
    else:
        main_part = re.sub(r'[^\d-]', '', s)
        try: return float(main_part)
        except: return 0.0

def extract_buku_besar(text_line):
    match_tgl = re.match(r'^(\d{2}/\d{2}/\d{4})\s+', text_line)
    if not match_tgl: return None
    tanggal = match_tgl.group(1)
    sisa_teks = text_line[len(tanggal):].strip()
    match_split = re.search(r'(.*?/\d{4}-)(.*)', sisa_teks)
    if match_split:
        no_bukti_awal, sisa_kanan = match_split.group(1).strip(), match_split.group(2).strip()
        match_angka_bulan = re.match(r'^(\d+)(.*)', sisa_kanan)
        if match_angka_bulan:
            no_bukti = no_bukti_awal + match_angka_bulan.group(1)
            keterangan_raw = match_angka_bulan.group(2).strip()
        else:
            no_bukti, keterangan_raw = no_bukti_awal, sisa_kanan
    else:
        parts = sisa_teks.split(maxsplit=1)
        if len(parts) < 2: return None
        no_bukti, keterangan_raw = parts[0], parts[1]

    parts_back = keterangan_raw.split()
    if len(parts_back) < 2: return None
    cf_src, saldo = parts_back[-1], clean_money_precise(parts_back[-2])
    p_vals, idx_stop = [], len(parts_back) - 2
    for i in range(len(parts_back)-3, -1, -1):
        if (',' in parts_back[i] or '.' in parts_back[i]) and re.search(r'\d', parts_back[i]):
            p_vals.append(parts_back[i]); idx_stop = i
            if len(p_vals) == 2: break
        else:
            if len(p_vals) > 0: break
    vals = p_vals[::-1]
    debet, kredit = 0.0, 0.0
    if len(vals) >= 1:
        if len(vals) == 2: debet, kredit = clean_money_precise(vals[0]), clean_money_precise(vals[1])
        else:
            val_num = clean_money_precise(vals[0])
            if "SETORAN" in keterangan_raw.upper(): kredit = val_num
            else: debet = val_num
    return [tanggal, no_bukti, " ".join(parts_back[:idx_stop]), debet, kredit, saldo, cf_src]

def extract_bca_header_info(pdf_obj):
    info = {"nasabah": "NASABAH", "norek": "-", "periode": "-"}
    txt = pdf_obj.pages[0].extract_text()
    if txt:
        lines = txt.split('\n')
        if len(lines) > 2: info["nasabah"] = lines[2].strip()
        nr = re.search(r'NO\.\s*REKENING\s*:\s*([\d]+)', txt)
        if nr: info["norek"] = nr.group(1)
    return info

def process_mutasi_bca(pdf_obj):
    data_bca = []
    for page in pdf_obj.pages:
        lines = page.extract_text().split('\n')
        temp_desc, current_row = [], None
        for line in lines:
            match_tgl = re.match(r'^(\d{2}/\d{2})\s+', line)
            if match_tgl:
                if current_row: current_row[1] = " ".join(temp_desc); data_bca.append(current_row)
                parts = line.split()
                s_raw, mut_idx = parts[-1], -2
                if s_raw.upper() in ['DB', 'CR']: s_val, mut_idx = clean_money_precise(parts[-2]), -3
                else: s_val = clean_money_precise(parts[-1])
                temp_desc = [" ".join(parts[1:mut_idx])]
                current_row = [match_tgl.group(1), "", clean_money_precise(parts[mut_idx]), s_val]
            elif current_row and len(line.strip()) > 0:
                if not any(x in line.upper() for x in ["SALDO AWAL", "HALAMAN", "PERIODE"]): temp_desc.append(line.strip())
        if current_row: current_row[1] = " ".join(temp_desc); data_bca.append(current_row)
    return data_bca

def process_laba_rugi(pdf_obj):
    data_lr = []
    header_keywords = ["KSP MITRA", "JELAMBAR", "BULAN :", "LABA (RUGI)", "KETERANGAN", "05/12/2025"]
    for page in pdf_obj.pages:
        lines = page.extract_text().split('\n')
        for line in lines:
            if any(kw in line.upper() for kw in header_keywords): continue
            parts = line.split()
            if len(parts) >= 2 and re.search(r'\d+\.\d{2}$', line):
                num_count = sum(1 for p in reversed(parts) if re.search(r'\d', p))
                if num_count >= 1:
                    limit = min(num_count, 4)
                    vals = [clean_money_precise(p) for p in parts[-limit:]]
                    desc = " ".join(parts[:-limit])
                    ls = len(line) - len(line.lstrip())
                    data_lr.append({"desc": desc, "vals": vals, "indent": max(0, ls // 2)})
    return data_lr

# --- 3. UI LAYOUT ---
with st.sidebar:
    st.image("https://cdn-icons-png.flaticon.com/512/1055/1055644.png", width=80)
    st.title("System Control")
    mode = st.radio("Laporan Aktif:", ["Buku Besar", "Mutasi BCA", "Laba Rugi"])
    st.divider()
    st.write("**Panduan Cepat:**")
    st.caption("• Pastikan dokumen PDF asli (bukan hasil scan).")
    st.caption("• Proses dilakukan di memori RAM (tanpa file sampah).")

# Header
st.title("📊 Financial Data Converter")
st.markdown(f"Mode Operasi: **{mode}**")

# Area Kerja Utama
tab_upload, tab_help = st.tabs(["📤 Proses Dokumen", "❓ Informasi"])

with tab_upload:
    uploaded_file = st.file_uploader(f"Unggah PDF {mode}", type=["pdf"])

    if uploaded_file:
        output = BytesIO()
        original_name = os.path.splitext(uploaded_file.name)[0]
        
        st.info(f"📍 File siap diproses: **{uploaded_file.name}**")

        if st.button(f"⚡ EKSEKUSI KONVERSI"):
            # Menggunakan st.status untuk UI yang lebih profesional daripada spinner biasa
            with st.status(f"Mengekstrak data {mode}...", expanded=True) as status:
                progress_bar = st.progress(0)
                
                with pdfplumber.open(uploaded_file) as pdf:
                    workbook = xlsxwriter.Workbook(output, {'constant_memory': True})
                    # Format cell
                    f_money = workbook.add_format({'num_format': '#,##0.00', 'border': 1, 'font_name': 'Arial', 'valign': 'vcenter'})
                    f_head = workbook.add_format({'bold': True, 'bg_color': '#1B263B', 'font_color': 'white', 'border': 1, 'align': 'center'})
                    f_txt = workbook.add_format({'border': 1, 'font_name': 'Arial', 'text_wrap': True, 'valign': 'vcenter'})
                    sheet = workbook.add_worksheet("Data")

                    if mode == "Buku Besar":
                        headers = ["TANGGAL", "NO. BUKTI", "KETERANGAN", "DEBET", "KREDIT", "SALDO", "CF/SRC"]
                        for c, h in enumerate(headers): sheet.write(0, c, h, f_head)
                        sheet.set_column('A:A', 12); sheet.set_column('B:B', 25); sheet.set_column('C:C', 50)
                        sheet.set_column('D:F', 18); sheet.set_column('G:G', 10)
                        curr = 1
                        for p in pdf.pages:
                            text = p.extract_text()
                            if text:
                                for line in text.split('\n'):
                                    res = extract_buku_besar(line)
                                    if res:
                                        for ci, v in enumerate(res): sheet.write(curr, ci, v, f_money if ci in [3,4,5] else f_txt)
                                        curr += 1

                    elif mode == "Mutasi BCA":
                        info = extract_bca_header_info(pdf)
                        sheet.write(0, 0, f"Nama: {info['nasabah']}"); sheet.write(1, 0, f"No. Rek: {info['norek']}")
                        headers = ["TANGGAL", "KETERANGAN", "MUTASI", "SALDO"]
                        for c, h in enumerate(headers): sheet.write(3, c, h, f_head)
                        sheet.set_column('B:B', 60); sheet.set_column('C:D', 20)
                        data_bca = process_mutasi_bca(pdf)
                        for r, row in enumerate(data_bca):
                            sheet.write(r+4, 0, row[0], f_txt); sheet.write(r+4, 1, row[1], f_txt)
                            sheet.write(r+4, 2, row[2], f_money); sheet.write(r+4, 3, row[3], f_money)

                    elif mode == "Laba Rugi":
                        lines = pdf.pages[0].extract_text().split('\n')
                        sheet.write(0, 0, lines[0] if len(lines)>0 else "PT", workbook.add_format({'bold': True}))
                        sheet.write(1, 0, lines[1] if len(lines)>1 else "LOKASI", workbook.add_format({'bold': True}))
                        headers = ["KETERANGAN", "BULAN INI", "BULAN LALU", "S/D BLN INI", "S/D BLN LALU"]
                        for c, h in enumerate(headers): sheet.write(3, c, h, f_head)
                        sheet.set_column('A:A', 60); sheet.set_column('B:E', 18)
                        data_lr = process_laba_rugi(pdf)
                        for r, item in enumerate(data_lr):
                            style = workbook.add_format({'border': 1, 'font_name': 'Arial', 'text_wrap': True, 'indent': item['indent']})
                            if any(kw in item['desc'].upper() for kw in ["TOTAL", "LABA"]): style.set_bold()
                            sheet.write(r+4, 0, item['desc'], style)
                            for i, val in enumerate(item['vals']): sheet.write(r+4, i+1, val, f_money)

                    workbook.close()
                    progress_bar.progress(100)
                
                status.update(label="Konversi Selesai!", state="complete", expanded=False)
            
            st.toast("Data berhasil diekstrak.", icon="✅")
            st.download_button(
                label="📥 UNDUH HASIL EXCEL",
                data=output.getvalue(),
                file_name=f"{original_name}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                use_container_width=True
            )

with tab_help:
    st.markdown("""
    ### 📂 Kategori Laporan:
    * **Buku Besar**: Rincian transaksi per perkiraan.
    * **Mutasi BCA**: Rekening koran format PDF Bank BCA.
    * **Laba Rugi**: Laporan performa dengan struktur hierarki.
    
    ### 🛠️ Keunggulan Sistem:
    * **High Privacy**: File tidak disimpan permanen di server.
    * **Smart Detection**: Otomatis mendeteksi nomor bukti yang terpotong.
    * **Auto Indent**: Menjaga struktur tabulasi pada laporan Laba Rugi.
    """)

# Footer
st.divider()
st.caption("AI Financial Extractor Pro - Professional Enterprise Version | © 2025")