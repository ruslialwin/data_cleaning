import streamlit as st
import pandas as pd
import requests
import re
import calendar
from io import BytesIO
from datetime import datetime
from auth import require_login

require_login()

st.title("Cleaning Laporan Laba Rugi")

source = st.radio(
    "Sumber Data",
    ["Upload File Excel", "API", "API (Harian)"],
    horizontal=True
)

if source == "Upload File Excel":
    st.write("*Realisasi*: data laporan laba rugi dari modul Accounting. File yang diupload harus dalam format Excel (.xlsx) dengan struktur: **:green[perusahaan_periode]**, contoh: **:green[bimp_des25.xlsx]**")

    uploaded_files = st.file_uploader("Upload File Laporan Laba Rugi (Excel)", type=['xlsx'], accept_multiple_files=True)

    if not uploaded_files:
        st.warning("Silakan upload minimal 1 file")

    if uploaded_files:
        df_list = []
        periode_list = []
        
        pd.set_option("display.max_columns", None)

        with st.spinner("Sedang memproses..."):
            for uploaded_file in uploaded_files:
                # 1) Buka file Excel
                df = pd.read_excel(uploaded_file, skiprows=1)

                # 2) Ambil Tahun dan Bulan dari nama file
                file_name = uploaded_file.name  # contoh: bimp_des25.xlsx
                file_name = file_name.replace(".xlsx", "").lower()

                parts = file_name.split("_")  # ["bimp", "des25"]

                bulan_map = {
                    "jan": "Januari", "feb": "Februari", "mar": "Maret",
                    "apr": "April", "mei": "Mei", "jun": "Juni",
                    "jul": "Juli", "agu": "Agustus", "sep": "September",
                    "okt": "Oktober", "nov": "November", "des": "Desember"
                }

                bulan = None
                tahun = None

                # ambil bagian terakhir (des25)
                last = parts[-1]
                periode_list.append(last)

                match = re.match(r"([a-z]{3})(\d{2})", last)
                if match:
                    bulan_code = match.group(1)
                    tahun_code = match.group(2)

                    bulan = bulan_map.get(bulan_code[:3])  # ambil 3 huruf awal
                    tahun = int("20" + tahun_code) if len(tahun_code) == 2 else int(tahun_code)

                if bulan is None or tahun is None:
                    st.warning(f"Gagal ekstrak bulan/tahun dari nama file: {file_name}. Pastikan format nama file benar.")
                    st.stop()

                # 3) Simpan baris yang tidak diawali dengan huruf
                df = df[~df[df.columns[0]].astype(str).str.match(r'^[^\d]+')]

                # 4) Tambahkan kolom baru
                df.insert(0, "Tahun", tahun)
                df.insert(1, "Bulan", bulan)
                df.insert(2, "Overview", "")
                df.insert(3, "Deskripsi", "")
                df.insert(4, "No Akun", "")
                df.columns.values[5] = "Rincian Deskripsi"
                df.columns.values[6] = "Realisasi Biaya"

                # 5) Pisah kolom "Rincian Deskripsi" menjadi "No Akun" dan "Rincian Deskripsi"
                df["No Akun"] = df["Rincian Deskripsi"].str.extract(r'^([\d\.]+)')
                df["Rincian Deskripsi"] = df["Rincian Deskripsi"].str.replace(r'^([\d\.]+)\s*', '', regex=True)
                
                # 6) Kategorikan "Deskripsi" berdasarkan aturan yang diberikan
                df.loc[df["No Akun"].str.startswith("41"), "Deskripsi"] = "Pendapatan"

                df.loc[df["Rincian Deskripsi"].str.contains("Pembelian", case=False, na=False), "Deskripsi"] = "Pembelian"
                df.loc[df["Rincian Deskripsi"].str.contains("Harga Pokok", case=False, na=False), "Deskripsi"] = "Persediaan Awal"
                df.loc[df["Rincian Deskripsi"].str.contains("Transit", case=False, na=False), "Deskripsi"] = "Persediaan Akhir"
                df.loc[df["No Akun"].str.startswith("51.02"), "Deskripsi"] = "Biaya Pembelian"
                df.loc[df["No Akun"].str.startswith("51.03"), "Deskripsi"] = "Biaya Gaji"
                df.loc[df["No Akun"].str.startswith("52"), "Deskripsi"] = "Biaya Overhead"

                df.loc[df["No Akun"].str.startswith("62"), "Deskripsi"] = "Beban Penjualan"

                df.loc[df["No Akun"].str.startswith("70"), "Deskripsi"] = "Beban Administrasi"

                df.loc[df["No Akun"].str.startswith("80"), "Deskripsi"] = "Pendapatan Lain-lain"
                df.loc[df["No Akun"].eq("41.01.01.0000.11"), "Deskripsi"] = "Pendapatan Lain-lain"

                df.loc[df["No Akun"].str.startswith("81"), "Deskripsi"] = "Beban Lain-lain"
                df.loc[df["No Akun"].eq("81.07.00.0000.02"), "Deskripsi"] = "Pendapatan Lain-lain"

                # 7) Kategorikan "Overview" berdasarkan "Deskripsi"
                df["Deskripsi"].astype(str)

                mapping = {
                    "Pendapatan/Penjualan": ["Pendapatan"],
                    "Beban Pokok Pendapatan/COGS": ["Pembelian", "Persediaan Awal", "Persediaan Akhir", "Biaya Pembelian", "Biaya Gaji", "Biaya Overhead"],
                    "Beban Operasional": ["Beban Penjualan", "Beban Administrasi"],
                    "Pendapatan Non-Operasional": ["Pendapatan Lain-lain"],
                    "Beban Non-Operasional": ["Beban Lain-lain"]
                }

                for overview, deskripsi in mapping.items():
                    pattern = "|".join(deskripsi)
                    df.loc[df["Deskripsi"].str.contains(pattern, case=False, na=False), "Overview"] = overview

                # Hapus baris yang memiliki nilai kosong 
                df = df.dropna()

                df = df[df["Overview"] != ""]
                
                cost_type_mapping = [
                    (
                        {
                            "51.02.01.0000.01", "51.02.01.0000.02", "51.02.01.0000.04",
                            "51.02.01.0000.05", "51.02.02.0000.01", "51.02.03.0000.01",
                            "51.02.03.0000.03", "51.02.03.0000.04", "51.02.04.0000.04",
                            "51.02.05.0000.01", "52.08.00.0000.01", "52.08.00.0000.02",
                            "52.08.00.0000.03", "52.10.00.0000.02", "52.10.00.0000.03", 
                            "52.12.00.0000.01", "62.01.01.0000.01", "62.01.01.0000.02", 
                            "62.01.01.0000.03", "62.01.02.0000.01", "62.01.02.0000.03", 
                            "62.01.03.0000.01", "62.01.03.0000.03", "62.01.05.0000.01", 
                            "62.01.05.0000.02", "62.01.13.0001.01", "62.02.01.0000.01", 
                            "62.02.02.0000.01", "62.02.03.0000.01"
                        }, 
                        "Variable Cost"
                    ),
                    (
                        { 
                            "51.03.01.0000.01", "51.03.01.0000.02", "51.03.02.0000.01", 
                            "51.03.03.0000.01", "52.09.00.0000.01", "52.09.00.0000.02",
                            "52.09.00.0000.03", "52.09.00.0000.04", "52.09.00.0000.05",
                            "52.09.00.0000.07", "52.09.00.0000.09", "52.10.00.0000.01",
                            "52.11.00.0000.01", "70.01.00.0000.01", "70.01.00.0000.02", 
                            "70.01.00.0000.03", "70.01.00.0000.04", "70.02.00.0000.01", 
                            "70.03.00.0000.01", "70.03.00.0000.03", "70.03.00.0000.04", 
                            "70.03.00.0000.05", "70.03.00.0000.06", "70.03.00.0000.07", 
                            "70.04.00.0000.01", "70.05.00.0000.01", "70.05.00.0000.02", 
                            "70.05.00.0000.03", "70.05.00.0000.04", "70.05.00.0000.06", 
                            "70.05.00.0000.07", "70.05.00.0000.09", "70.05.00.0000.10", 
                            "70.06.00.0000.01", "70.06.00.0000.02", "70.06.00.0000.03", 
                            "70.06.00.0000.04", "70.06.00.0000.05", "70.06.00.0000.06", 
                            "70.06.00.0000.07", "70.06.00.0000.08", "70.07.00.0000.01", 
                            "70.07.00.0000.02", "70.07.00.0000.03", "70.07.00.0000.04", 
                            "70.07.00.0000.05", "70.07.00.0000.06", "70.08.00.0000.03", 
                            "70.09.00.0000.01", "70.10.00.0000.01", "70.10.00.0000.03", 
                            "70.10.00.0000.04", "70.10.00.0000.05", "70.11.00.0000.01", 
                            "70.11.00.0000.02", "70.11.00.0000.03", "70.11.00.0000.04", 
                            "70.11.00.0000.05", "70.11.00.0000.06", "70.12.00.0000.01", 
                            "70.12.00.0000.02", "70.12.00.0000.03", "70.12.00.0000.04", 
                            "70.12.00.0000.05", "70.12.00.0000.06", "70.12.00.0000.07", 
                            "70.12.00.0000.08", "70.12.00.0000.09", "70.14.00.0000.01", 
                            "70.15.00.0000.01", "70.16.00.0000.01", "70.17.00.0000.01", 
                            "70.18.00.0000.01", "70.19.00.0000.01", "70.19.00.0000.02", 
                            "70.19.00.0000.03", "70.19.00.0000.04", "70.19.00.0000.05", 
                            "70.19.00.0000.06", "70.19.00.0000.07", "70.20.00.0000.01", 
                            "70.20.00.0000.02", "70.21.00.0000.01", "70.21.00.0000.02", 
                            "70.21.00.0000.03", "70.22.00.0000.01", "70.22.00.0000.02", 
                            "70.22.00.0000.03", "70.22.00.0000.04", "70.22.00.0000.05", 
                            "70.22.00.0000.06", "70.22.00.0000.07", "70.23.00.0000.01", 
                            "81.01.00.0000.01", "81.01.00.0000.02", "81.02.00.0000.01", 
                            "81.03.00.0000.01", "81.04.00.0000.01", "81.07.00.0000.02", 
                            "81.07.00.0000.03"
                        }, 
                        "Fixed Cost"
                    ),
                    (
                        {
                            "52.01.00.0000.01", "52.02.00.0000.01", "52.03.00.0000.01", 
                            "52.03.00.0000.02", "52.03.00.0000.03", "52.04.00.0000.01", 
                            "52.05.00.0000.01", "52.05.00.0000.02", "52.05.00.0000.03", 
                            "52.05.00.0000.04", "52.05.00.0000.05", "52.06.00.0000.01", 
                            "52.06.00.0000.02", "52.06.00.0000.03", "52.06.00.0000.04", 
                            "52.06.00.0000.06", "52.07.00.0000.02", "52.07.00.0000.03",
                            "52.07.00.0000.04", "52.07-00-0000-05"
                        }, 
                        "Overhead Cost"
                    )
                ]
                
                # tambah kolom baru cost type dengan ketentuan mapping di atas berdasarkan no akun
                def map_cost_type(no_akun):
                    for akun_set, cost_type in cost_type_mapping:
                        if no_akun in akun_set:
                            return cost_type
                    return ""
                
                df["Cost Type"] = df["No Akun"].apply(map_cost_type)
                
                # Susun kolom akhir
                final_cols = [
                    "Tahun", "Bulan", "Overview", "Deskripsi", "No Akun", "Rincian Deskripsi", "Cost Type", "Realisasi Biaya"
                ]

                df = df[final_cols].copy()

                df_list.append(df)

            # gabungkan semua
            df_final_all = pd.concat(df_list, ignore_index=True)

            st.success("Selesai!")
            st.dataframe(df_final_all.head())

            # Tombol Download
            output = BytesIO()
            with pd.ExcelWriter(output, engine='xlsxwriter') as writer:
                df_final_all.to_excel(writer, index=False, sheet_name="Realisasi")

                workbook  = writer.book
                worksheet = writer.sheets["Realisasi"]

                format_angka = workbook.add_format({
                    "num_format": '#,##0.00;(#,##0.00);-'
                })

                col_idx = df_final_all.columns.get_loc("Realisasi Biaya")
                worksheet.set_column(col_idx, col_idx, 18, format_angka)
            
            # Kondisi untuk filename berdasarkan jumlah periode yang diproses
            if len(periode_list) == 1:
                periode_str = periode_list[0]
            else:
                periode_str = f"{periode_list[0]}-{periode_list[-1]}"

            st.download_button(
                label="Download Hasil Cleaning",
                data=output.getvalue(),
                file_name=f"{parts[0]}_{periode_str}_cleaned.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                key="download_cleaned_realisasi",
                icon=":material/download:",
                type="primary"
            )

elif source == "API":
    st.info(
        "Data laporan laba rugi diambil langsung dari API Dashboard. "
        "Klik **Ambil Data Laba Rugi** untuk memuat data dan mengunduh hasil dalam format Excel (.xlsx). "
        "Nama file akan dibuat otomatis berdasarkan perusahaan dan periode, misalnya "
        "`bimp_jul25.xlsx`."
    )

    company_options = {
        "BIMP": [
            "https://dashboard.mahkotagroup.com/api/powerbi-feed/laba-dan-rugi-bimp-20250701-20251231",
            "https://dashboard.mahkotagroup.com/api/powerbi-feed/laba-dan-rugi-bimp-20260101-20260630",
            "https://dashboard.mahkotagroup.com/api/powerbi-feed/laba-dan-rugi-bimp-20260701-20260930",
            "https://dashboard.mahkotagroup.com/api/powerbi-feed/laba-dan-rugi-bimp-20261001-20261231",
            "https://dashboard.mahkotagroup.com/api/powerbi-feed/laba-dan-rugi-bimp-20270101-20270331",
            "https://dashboard.mahkotagroup.com/api/powerbi-feed/laba-dan-rugi-bimp-20270401-20270630"
        ],
        "BIMR": [
            "https://dashboard.mahkotagroup.com/api/powerbi-feed/laba-dan-rugi-bimr-20250701-20251231",
            "https://dashboard.mahkotagroup.com/api/powerbi-feed/laba-dan-rugi-bimr-20260101-20260630",
            "https://dashboard.mahkotagroup.com/api/powerbi-feed/laba-dan-rugi-bimr-20260701-20260930",
            "https://dashboard.mahkotagroup.com/api/powerbi-feed/laba-dan-rugi-bimr-20261001-20261231",
            "https://dashboard.mahkotagroup.com/api/powerbi-feed/laba-dan-rugi-bimr-20270101-20270331",
            "https://dashboard.mahkotagroup.com/api/powerbi-feed/laba-dan-rugi-bimr-20270401-20270630"
        ],
        "BIMS": [
            "https://dashboard.mahkotagroup.com/api/powerbi-feed/laba-dan-rugi-bims-20250701-20250930",
            "https://dashboard.mahkotagroup.com/api/powerbi-feed/laba-dan-rugi-bims-20251001-20251231",
            "https://dashboard.mahkotagroup.com/api/powerbi-feed/laba-dan-rugi-bims-20260101-20260331",
            "https://dashboard.mahkotagroup.com/api/powerbi-feed/laba-dan-rugi-bims-20260401-20260630",
            "https://dashboard.mahkotagroup.com/api/powerbi-feed/laba-dan-rugi-bims-20260701-20260930",
            "https://dashboard.mahkotagroup.com/api/powerbi-feed/laba-dan-rugi-bims-20261001-20261231",
            "https://dashboard.mahkotagroup.com/api/powerbi-feed/laba-dan-rugi-bims-20270101-20270331",
            "https://dashboard.mahkotagroup.com/api/powerbi-feed/laba-dan-rugi-bims-20270401-20270630"
        ],
        "MUL": [
            "https://dashboard.mahkotagroup.com/api/powerbi-feed/laba-dan-rugi-mul-20250701-20251231",
            "https://dashboard.mahkotagroup.com/api/powerbi-feed/laba-dan-rugi-mul-20260101-20260630",
            "https://dashboard.mahkotagroup.com/api/powerbi-feed/laba-dan-rugi-mul-20260701-20260930",
            "https://dashboard.mahkotagroup.com/api/powerbi-feed/laba-dan-rugi-mul-20261001-20261231",
            "https://dashboard.mahkotagroup.com/api/powerbi-feed/laba-dan-rugi-mul-20270101-20270331",
            "https://dashboard.mahkotagroup.com/api/powerbi-feed/laba-dan-rugi-mul-20270401-20270630"
        ],
        "KPNJ": [
            "https://dashboard.mahkotagroup.com/api/powerbi-feed/laba-dan-rugi-kpnj-20250701-20251231",
            "https://dashboard.mahkotagroup.com/api/powerbi-feed/laba-dan-rugi-kpnj-20260101-20260331",
            "https://dashboard.mahkotagroup.com/api/powerbi-feed/laba-dan-rugi-kpnj-20260401-20260630",
            "https://dashboard.mahkotagroup.com/api/powerbi-feed/laba-dan-rugi-kpnj-20260701-20260930",
            "https://dashboard.mahkotagroup.com/api/powerbi-feed/laba-dan-rugi-kpnj-20261001-20261231",
            "https://dashboard.mahkotagroup.com/api/powerbi-feed/laba-dan-rugi-kpnj-20270101-20270331",
            "https://dashboard.mahkotagroup.com/api/powerbi-feed/laba-dan-rugi-kpnj-20270401-20270630"
        ],
        "ISA": [
            "https://dashboard.mahkotagroup.com/api/powerbi-feed/laba-dan-rugi-isa-20250701-20250831",
            "https://dashboard.mahkotagroup.com/api/powerbi-feed/laba-dan-rugi-isa-20250901-20251031",
            "https://dashboard.mahkotagroup.com/api/powerbi-feed/laba-dan-rugi-isa-20251101-20251231",
            "https://dashboard.mahkotagroup.com/api/powerbi-feed/laba-dan-rugi-isa-20260101-20260228",
            "https://dashboard.mahkotagroup.com/api/powerbi-feed/laba-dan-rugi-isa-20260301-20260430",
            "https://dashboard.mahkotagroup.com/api/powerbi-feed/laba-dan-rugi-isa-20260501-20260630",
            "https://dashboard.mahkotagroup.com/api/powerbi-feed/laba-dan-rugi-isa-20260701-20260831",
            'https://dashboard.mahkotagroup.com/api/powerbi-feed/laba-dan-rugi-isa-20260901-20261031',
            'https://dashboard.mahkotagroup.com/api/powerbi-feed/laba-dan-rugi-isa-20261101-20261231'
        ]
    }

    selected_company = st.selectbox(
        "Pilih Perusahaan",
        list(company_options.keys())
    )

    API_URLS = company_options[selected_company]
    month_names = [
        "Januari", "Februari", "Maret", "April", "Mei", "Juni",
        "Juli", "Agustus", "September", "Oktober", "November", "Desember"
    ]
    month_numbers = {name: number for number, name in enumerate(month_names, start=1)}
    month_aliases = {
        "jan": 1, "january": 1, "feb": 2, "february": 2,
        "mar": 3, "march": 3, "apr": 4, "april": 4, "may": 5,
        "jun": 6, "june": 6, "jul": 7, "july": 7, "agu": 8,
        "aug": 8, "august": 8, "sep": 9, "sept": 9, "september": 9,
        "okt": 10, "oct": 10, "october": 10, "nov": 11,
        "november": 11, "des": 12, "dec": 12, "december": 12,
    }
    month_aliases.update({
        name.lower(): number for name, number in month_numbers.items()
    })
    available_years = sorted({
        int(year)
        for api_url in API_URLS
        for date_range in re.findall(r"(\d{8})-(\d{8})$", api_url)
        for year in (date_range[0][:4], date_range[1][:4])
    })
    pilihan_periode = st.radio(
        "Pilih Periode",
        ["All Periode", "Custom Periode"],
        horizontal=True
    )

    if pilihan_periode == "Custom Periode":
        col1, col2 = st.columns(2)

        with col1:
            bulan_mulai = st.selectbox("Bulan Mulai", month_names)
            tahun_mulai = st.selectbox("Tahun Mulai", available_years)

        with col2:
            bulan_akhir = st.selectbox("Bulan Akhir", month_names, index=11)
            tahun_akhir = st.selectbox(
                "Tahun Akhir",
                available_years,
                index=len(available_years) - 1
            )

        periode_mulai = (tahun_mulai, month_numbers[bulan_mulai])
        periode_akhir_pilihan = (tahun_akhir, month_numbers[bulan_akhir])
        if periode_mulai > periode_akhir_pilihan:
            st.error("Periode mulai tidak boleh lebih besar dari periode akhir.")
            st.stop()

    if st.button("Ambil Data Laba Rugi"):
        with st.spinner("Mengambil data dari API...."):
            df_list = []
            start_dates = []
            end_dates = []
            
            for API_URL in API_URLS:
                response = requests.get(API_URL)

                if response.status_code != 200:
                    st.error(f"Gagal mengambil data dari {API_URL}. Status: {response.status_code}")
                    st.stop()

                result = response.json()

                # langsung pakai hasil transformasi dari API
                df = pd.DataFrame(result["data"])
                
                if df.empty:
                    st.warning(f"Tidak ada data dari endpoint: {API_URL}")
                    continue

                # Balik tanda nominal untuk Pendapatan dan Pendapatan Lain-lain
                mask_pendapatan = df["Deskripsi"].isin(["Pendapatan", "Pendapatan Lain-lain"])
                df.loc[mask_pendapatan, "Realisasi Biaya"] = df.loc[mask_pendapatan, "Realisasi Biaya"] * -1
                
                cost_type_mapping = [
                    (
                        {
                            "51.02.01.0000.01", "51.02.01.0000.02", "51.02.01.0000.04",
                            "51.02.01.0000.05", "51.02.02.0000.01", "51.02.03.0000.01",
                            "51.02.03.0000.03", "51.02.03.0000.04", "51.02.04.0000.04",
                            "51.02.05.0000.01", "52.08.00.0000.01", "52.08.00.0000.02",
                            "52.08.00.0000.03", "52.10.00.0000.02", "52.10.00.0000.03", 
                            "52.12.00.0000.01", "62.01.01.0000.01", "62.01.01.0000.02", 
                            "62.01.01.0000.03", "62.01.02.0000.01", "62.01.02.0000.03", 
                            "62.01.03.0000.01", "62.01.03.0000.03", "62.01.05.0000.01", 
                            "62.01.05.0000.02", "62.01.13.0001.01", "62.02.01.0000.01", 
                            "62.02.02.0000.01", "62.02.03.0000.01"
                        }, 
                        "Variable Cost"
                    ),
                    (
                        { 
                            "51.03.01.0000.01", "51.03.01.0000.02", "51.03.02.0000.01", 
                            "51.03.03.0000.01", "52.09.00.0000.01", "52.09.00.0000.02",
                            "52.09.00.0000.03", "52.09.00.0000.04", "52.09.00.0000.05",
                            "52.09.00.0000.07", "52.09.00.0000.09", "52.10.00.0000.01",
                            "52.11.00.0000.01", "70.01.00.0000.01", "70.01.00.0000.02", 
                            "70.01.00.0000.03", "70.01.00.0000.04", "70.02.00.0000.01", 
                            "70.03.00.0000.01", "70.03.00.0000.03", "70.03.00.0000.04", 
                            "70.03.00.0000.05", "70.03.00.0000.06", "70.03.00.0000.07", 
                            "70.04.00.0000.01", "70.05.00.0000.01", "70.05.00.0000.02", 
                            "70.05.00.0000.03", "70.05.00.0000.04", "70.05.00.0000.06", 
                            "70.05.00.0000.07", "70.05.00.0000.09", "70.05.00.0000.10", 
                            "70.06.00.0000.01", "70.06.00.0000.02", "70.06.00.0000.03", 
                            "70.06.00.0000.04", "70.06.00.0000.05", "70.06.00.0000.06", 
                            "70.06.00.0000.07", "70.06.00.0000.08", "70.07.00.0000.01", 
                            "70.07.00.0000.02", "70.07.00.0000.03", "70.07.00.0000.04", 
                            "70.07.00.0000.05", "70.07.00.0000.06", "70.08.00.0000.03", 
                            "70.09.00.0000.01", "70.10.00.0000.01", "70.10.00.0000.03", 
                            "70.10.00.0000.04", "70.10.00.0000.05", "70.11.00.0000.01", 
                            "70.11.00.0000.02", "70.11.00.0000.03", "70.11.00.0000.04", 
                            "70.11.00.0000.05", "70.11.00.0000.06", "70.12.00.0000.01", 
                            "70.12.00.0000.02", "70.12.00.0000.03", "70.12.00.0000.04", 
                            "70.12.00.0000.05", "70.12.00.0000.06", "70.12.00.0000.07", 
                            "70.12.00.0000.08", "70.12.00.0000.09", "70.14.00.0000.01", 
                            "70.15.00.0000.01", "70.16.00.0000.01", "70.17.00.0000.01", 
                            "70.18.00.0000.01", "70.19.00.0000.01", "70.19.00.0000.02", 
                            "70.19.00.0000.03", "70.19.00.0000.04", "70.19.00.0000.05", 
                            "70.19.00.0000.06", "70.19.00.0000.07", "70.20.00.0000.01", 
                            "70.20.00.0000.02", "70.21.00.0000.01", "70.21.00.0000.02", 
                            "70.21.00.0000.03", "70.22.00.0000.01", "70.22.00.0000.02", 
                            "70.22.00.0000.03", "70.22.00.0000.04", "70.22.00.0000.05", 
                            "70.22.00.0000.06", "70.22.00.0000.07", "70.23.00.0000.01", 
                            "81.01.00.0000.01", "81.01.00.0000.02", "81.02.00.0000.01", 
                            "81.03.00.0000.01", "81.04.00.0000.01", "81.07.00.0000.02", 
                            "81.07.00.0000.03"
                        }, 
                        "Fixed Cost"
                    ),
                    (
                        {
                            "52.01.00.0000.01", "52.02.00.0000.01", "52.03.00.0000.01", 
                            "52.03.00.0000.02", "52.03.00.0000.03", "52.04.00.0000.01", 
                            "52.05.00.0000.01", "52.05.00.0000.02", "52.05.00.0000.03", 
                            "52.05.00.0000.04", "52.05.00.0000.05", "52.06.00.0000.01", 
                            "52.06.00.0000.02", "52.06.00.0000.03", "52.06.00.0000.04", 
                            "52.06.00.0000.06", "52.07.00.0000.02", "52.07.00.0000.03",
                            "52.07.00.0000.04", "52.07-00-0000-05"
                        }, 
                        "Overhead Cost"
                    )
                ]
                
                # tambah kolom baru cost type dengan ketentuan mapping di atas berdasarkan no akun
                def map_cost_type(no_akun):
                    for akun_set, cost_type in cost_type_mapping:
                        if no_akun in akun_set:
                            return cost_type
                    return ""
                
                df["Cost Type"] = df["No Akun"].apply(map_cost_type)
                
                # Susun kolom akhir
                final_cols = [
                    "Tahun", "Bulan", "Overview", "Deskripsi", "No Akun", "Rincian Deskripsi", "Cost Type", "Realisasi Biaya"
                ]

                df = df[final_cols].copy()
                
                df_list.append(df)

                # mengambil informasi id perusahaan dari respons API
                company_id = result["config"]["context"]["allowed_company_ids"][0]

                company_map = {
                    2: "mul",
                    3: "isa",
                    4: "bimp",
                    5: "bimr",
                    6: "bims",
                    10: "kpnj"
                }

                # mengambil informasi periode dari respons API
                custom_domain = result["config"]["customDomain"]

                start_date = None
                end_date = None

                for item in custom_domain:
                    if isinstance(item, list):
                        if item[0] == "date" and item[1] == ">=":
                            start_date = item[2]

                        if item[0] == "date" and item[1] == "<=":
                            end_date = item[2]
                
                start_dates.append(datetime.strptime(start_date, "%Y-%m-%d"))
                end_dates.append(datetime.strptime(end_date, "%Y-%m-%d"))

            df = pd.concat(df_list, ignore_index=True)

            if pilihan_periode == "Custom Periode":
                bulan_data = df["Bulan"].astype(str).str.strip().str.lower()
                bulan_data_angka = pd.to_numeric(bulan_data, errors="coerce")
                bulan_data_angka = bulan_data_angka.fillna(
                    bulan_data.map(month_aliases)
                )
                tahun_data = pd.to_numeric(df["Tahun"], errors="coerce")

                if bulan_data_angka.isna().any() or tahun_data.isna().any():
                    st.error("Format kolom Tahun atau Bulan dari API tidak valid.")
                    st.stop()

                periode_data = tahun_data * 12 + bulan_data_angka
                periode_mulai_angka = tahun_mulai * 12 + month_numbers[bulan_mulai]
                periode_akhir_angka = tahun_akhir * 12 + month_numbers[bulan_akhir]
                df = df.loc[
                    (periode_data >= periode_mulai_angka)
                    & (periode_data <= periode_akhir_angka)
                ].copy()

                if df.empty:
                    st.warning("Tidak ada data pada periode yang dipilih.")
                    st.stop()

                periode_awal = datetime(tahun_mulai, month_numbers[bulan_mulai], 1)
                bulan_akhir_angka = month_numbers[bulan_akhir]
                periode_akhir = datetime(
                    tahun_akhir,
                    bulan_akhir_angka,
                    calendar.monthrange(tahun_akhir, bulan_akhir_angka)[1]
                )
            else:
                periode_awal = min(start_dates)
                periode_akhir = max(end_dates)
            
            if periode_awal.strftime("%b%y") == periode_akhir.strftime("%b%y"):
                periode = periode_awal.strftime("%b%y").lower()
            else:
                periode = (
                    periode_awal.strftime("%b%y").lower()
                    + "-"
                    + periode_akhir.strftime("%b%y").lower()
                )
            
            filename=f"{company_map.get(company_id, company_id)}_{periode}_terekam_cleaned.xlsx"

            st.caption(
                f"Perusahaan: {company_map.get(company_id, company_id).upper()} | "
                f"Periode: {periode_awal.strftime('%Y-%m-%d')} s.d. {periode_akhir.strftime('%Y-%m-%d')}"
            )
                
        st.success("Selesai!")
        st.dataframe(df.head())

        # Tombol Download
        output = BytesIO()
        with pd.ExcelWriter(output, engine='xlsxwriter') as writer:
            df.to_excel(writer, index=False, sheet_name="Realisasi")

            workbook  = writer.book
            worksheet = writer.sheets["Realisasi"]

            format_angka = workbook.add_format({
                "num_format": '#,##0.00;(#,##0.00);-'
            })
            
            col_idx = df.columns.get_loc("Realisasi Biaya")
            worksheet.set_column(col_idx, col_idx, 18, format_angka)

        st.write("Company ID :", company_id)
        st.write("Start Date :", periode_awal.strftime('%Y-%m-%d'))
        st.write("End Date :", periode_akhir.strftime('%Y-%m-%d'))

        st.download_button(
            label=f"Download Hasil Cleaning: {filename}",
            data=output.getvalue(),
            file_name=filename, 
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            key="download_cleaned_realisasi_terekam",
            icon=":material/download:",
            type="primary"
        )
        
elif source == "API (Harian)":
    st.info(
        "Data laporan laba rugi harian diambil langsung dari API Dashboard. "
        "Klik **Ambil Data Laba Rugi Harian** untuk memuat data dan mengunduh hasil dalam format Excel (.xlsx). "
        "Nama file akan dibuat otomatis berdasarkan perusahaan dan periode, misalnya "
        "`harian_bimp_jul25.xlsx`."
    )

    company_options = {
        "BIMP": [
            "https://dashboard.mahkotagroup.com/api/powerbi-feed/laba-rugi-harian-bimp-20250701-20251231",
            "https://dashboard.mahkotagroup.com/api/powerbi-feed/laba-rugi-harian-bimp-20260101-20260630",
            "https://dashboard.mahkotagroup.com/api/powerbi-feed/laba-rugi-harian-bimp-20260701-20260930",
            "https://dashboard.mahkotagroup.com/api/powerbi-feed/laba-rugi-harian-bimp-20261001-20261231",
            "https://dashboard.mahkotagroup.com/api/powerbi-feed/laba-rugi-harian-bimp-20270101-20270331",
            "https://dashboard.mahkotagroup.com/api/powerbi-feed/laba-rugi-harian-bimp-20270401-20270630"
        ],
        "BIMR": [
            "https://dashboard.mahkotagroup.com/api/powerbi-feed/laba-rugi-harian-bimr-20250701-20251231",
            "https://dashboard.mahkotagroup.com/api/powerbi-feed/laba-rugi-harian-bimr-20260101-20260630",
            "https://dashboard.mahkotagroup.com/api/powerbi-feed/laba-rugi-harian-bimr-20260701-20260930",
            "https://dashboard.mahkotagroup.com/api/powerbi-feed/laba-rugi-harian-bimr-20261001-20261231",
            "https://dashboard.mahkotagroup.com/api/powerbi-feed/laba-rugi-harian-bimr-20270101-20270331",
            "https://dashboard.mahkotagroup.com/api/powerbi-feed/laba-rugi-harian-bimr-20270401-20270630"
        ],
        "BIMS": [
            "https://dashboard.mahkotagroup.com/api/powerbi-feed/laba-rugi-harian-bims-20250701-20250930",
            "https://dashboard.mahkotagroup.com/api/powerbi-feed/laba-rugi-harian-bims-20251001-20251231",
            "https://dashboard.mahkotagroup.com/api/powerbi-feed/laba-rugi-harian-bims-20260101-20260331",
            "https://dashboard.mahkotagroup.com/api/powerbi-feed/laba-rugi-harian-bims-20260401-20260630",
            "https://dashboard.mahkotagroup.com/api/powerbi-feed/laba-rugi-harian-bims-20260701-20260930",
            "https://dashboard.mahkotagroup.com/api/powerbi-feed/laba-rugi-harian-bims-20261001-20261231",
            "https://dashboard.mahkotagroup.com/api/powerbi-feed/laba-rugi-harian-bims-20270101-20270331",
            "https://dashboard.mahkotagroup.com/api/powerbi-feed/laba-rugi-harian-bims-20270401-20270630"
        ],
        "MUL": [
            "https://dashboard.mahkotagroup.com/api/powerbi-feed/laba-rugi-harian-mul-20250701-20251231",
            "https://dashboard.mahkotagroup.com/api/powerbi-feed/laba-rugi-harian-mul-20260101-20260630",
            "https://dashboard.mahkotagroup.com/api/powerbi-feed/laba-rugi-harian-mul-20260701-20260930",
            "https://dashboard.mahkotagroup.com/api/powerbi-feed/laba-rugi-harian-mul-20261001-20261231",
            "https://dashboard.mahkotagroup.com/api/powerbi-feed/laba-rugi-harian-mul-20270101-20270331",
            "https://dashboard.mahkotagroup.com/api/powerbi-feed/laba-rugi-harian-mul-20270401-20270630"
        ],
        "KPNJ": [
            "https://dashboard.mahkotagroup.com/api/powerbi-feed/laba-rugi-harian-kpnj-20250701-20251231",
            "https://dashboard.mahkotagroup.com/api/powerbi-feed/laba-rugi-harian-kpnj-20260101-20260331",
            "https://dashboard.mahkotagroup.com/api/powerbi-feed/laba-rugi-harian-kpnj-20260401-20260630",
            "https://dashboard.mahkotagroup.com/api/powerbi-feed/laba-rugi-harian-kpnj-20260701-20260930",
            "https://dashboard.mahkotagroup.com/api/powerbi-feed/laba-rugi-harian-kpnj-20261001-20261231",
            "https://dashboard.mahkotagroup.com/api/powerbi-feed/laba-rugi-harian-kpnj-20270101-20270331",
            "https://dashboard.mahkotagroup.com/api/powerbi-feed/laba-rugi-harian-kpnj-20270401-20270630"
        ],
        'ISA': [
            "https://dashboard.mahkotagroup.com/api/powerbi-feed/laba-rugi-harian-isa-20250701-20250831",
            "https://dashboard.mahkotagroup.com/api/powerbi-feed/laba-rugi-harian-isa-20250901-20251031",
            "https://dashboard.mahkotagroup.com/api/powerbi-feed/laba-rugi-harian-isa-20251101-20251231",
            "https://dashboard.mahkotagroup.com/api/powerbi-feed/laba-rugi-harian-isa-20260101-20260228",
            "https://dashboard.mahkotagroup.com/api/powerbi-feed/laba-rugi-harian-isa-20260301-20260430",
            "https://dashboard.mahkotagroup.com/api/powerbi-feed/laba-rugi-harian-isa-20260501-20260630",
            "https://dashboard.mahkotagroup.com/api/powerbi-feed/laba-rugi-harian-isa-20260701-20260831",
            'https://dashboard.mahkotagroup.com/api/powerbi-feed/laba-rugi-harian-isa-20260901-20261031',
            'https://dashboard.mahkotagroup.com/api/powerbi-feed/laba-rugi-harian-isa-20261101-20261231'
        ]
    }

    selected_company = st.selectbox(
        "Pilih Perusahaan",
        list(company_options.keys())
    )

    pilihan_periode = st.radio(
        "Pilih Periode",
        ["All Periode", "Custom Periode"],
        horizontal=True
    )

    if pilihan_periode == "Custom Periode":
        col1, col2 = st.columns(2)

        with col1:
            tanggal_mulai = st.date_input(
                "Tanggal Mulai"
            )

        with col2:
            tanggal_akhir = st.date_input(
                "Tanggal Akhir"
            )

        if tanggal_mulai > tanggal_akhir:
            st.error(
                "Tanggal mulai tidak boleh lebih besar "
                "dari tanggal akhir."
            )
            st.stop()

    if st.button("Ambil Data Laba Rugi Harian"):
        API_URLS = company_options[selected_company]

        with st.spinner("Mengambil data dari API...."):
            df_list = []
            start_dates = []
            end_dates = []
            
            for API_URL in API_URLS:
                response = requests.get(API_URL)

                if response.status_code != 200:
                    st.error(f"Gagal mengambil data. Status: {response.status_code}")
                    st.stop()

                result = response.json()

                # langsung pakai hasil transformasi dari API
                df = pd.DataFrame(result["data"])
                
                if df.empty:
                    st.warning(f"Tidak ada data dari endpoint: {API_URL}")
                    continue

                # Balik tanda nominal untuk Pendapatan dan Pendapatan Lain-lain
                mask_pendapatan = df["Deskripsi"].isin(["Pendapatan", "Pendapatan Lain-lain"])
                df.loc[mask_pendapatan, "Realisasi Biaya"] = df.loc[mask_pendapatan, "Realisasi Biaya"] * -1

                # format tanggal
                df["Tanggal"] = pd.to_datetime(df["Tanggal"])

                if pilihan_periode == "Custom Periode":
                    # filter sesuai input user
                    df = df[
                        (df["Tanggal"].dt.date >= tanggal_mulai) &
                        (df["Tanggal"].dt.date <= tanggal_akhir)
                    ].copy()
                
                cost_type_mapping = [
                    (
                        {
                            "51.02.01.0000.01", "51.02.01.0000.02", "51.02.01.0000.04",
                            "51.02.01.0000.05", "51.02.02.0000.01", "51.02.03.0000.01",
                            "51.02.03.0000.03", "51.02.03.0000.04", "51.02.04.0000.04",
                            "51.02.05.0000.01", "52.08.00.0000.01", "52.08.00.0000.02",
                            "52.08.00.0000.03", "52.10.00.0000.02", "52.10.00.0000.03", 
                            "52.12.00.0000.01", "62.01.01.0000.01", "62.01.01.0000.02", 
                            "62.01.01.0000.03", "62.01.02.0000.01", "62.01.02.0000.03", 
                            "62.01.03.0000.01", "62.01.03.0000.03", "62.01.05.0000.01", 
                            "62.01.05.0000.02", "62.01.13.0001.01", "62.02.01.0000.01", 
                            "62.02.02.0000.01", "62.02.03.0000.01"
                        }, 
                        "Variable Cost"
                    ),
                    (
                        { 
                            "51.03.01.0000.01", "51.03.01.0000.02", "51.03.02.0000.01", 
                            "51.03.03.0000.01", "52.09.00.0000.01", "52.09.00.0000.02",
                            "52.09.00.0000.03", "52.09.00.0000.04", "52.09.00.0000.05",
                            "52.09.00.0000.07", "52.09.00.0000.09", "52.10.00.0000.01",
                            "52.11.00.0000.01", "70.01.00.0000.01", "70.01.00.0000.02", 
                            "70.01.00.0000.03", "70.01.00.0000.04", "70.02.00.0000.01", 
                            "70.03.00.0000.01", "70.03.00.0000.03", "70.03.00.0000.04", 
                            "70.03.00.0000.05", "70.03.00.0000.06", "70.03.00.0000.07", 
                            "70.04.00.0000.01", "70.05.00.0000.01", "70.05.00.0000.02", 
                            "70.05.00.0000.03", "70.05.00.0000.04", "70.05.00.0000.06", 
                            "70.05.00.0000.07", "70.05.00.0000.09", "70.05.00.0000.10", 
                            "70.06.00.0000.01", "70.06.00.0000.02", "70.06.00.0000.03", 
                            "70.06.00.0000.04", "70.06.00.0000.05", "70.06.00.0000.06", 
                            "70.06.00.0000.07", "70.06.00.0000.08", "70.07.00.0000.01", 
                            "70.07.00.0000.02", "70.07.00.0000.03", "70.07.00.0000.04", 
                            "70.07.00.0000.05", "70.07.00.0000.06", "70.08.00.0000.03", 
                            "70.09.00.0000.01", "70.10.00.0000.01", "70.10.00.0000.03", 
                            "70.10.00.0000.04", "70.10.00.0000.05", "70.11.00.0000.01", 
                            "70.11.00.0000.02", "70.11.00.0000.03", "70.11.00.0000.04", 
                            "70.11.00.0000.05", "70.11.00.0000.06", "70.12.00.0000.01", 
                            "70.12.00.0000.02", "70.12.00.0000.03", "70.12.00.0000.04", 
                            "70.12.00.0000.05", "70.12.00.0000.06", "70.12.00.0000.07", 
                            "70.12.00.0000.08", "70.12.00.0000.09", "70.14.00.0000.01", 
                            "70.15.00.0000.01", "70.16.00.0000.01", "70.17.00.0000.01", 
                            "70.18.00.0000.01", "70.19.00.0000.01", "70.19.00.0000.02", 
                            "70.19.00.0000.03", "70.19.00.0000.04", "70.19.00.0000.05", 
                            "70.19.00.0000.06", "70.19.00.0000.07", "70.20.00.0000.01", 
                            "70.20.00.0000.02", "70.21.00.0000.01", "70.21.00.0000.02", 
                            "70.21.00.0000.03", "70.22.00.0000.01", "70.22.00.0000.02", 
                            "70.22.00.0000.03", "70.22.00.0000.04", "70.22.00.0000.05", 
                            "70.22.00.0000.06", "70.22.00.0000.07", "70.23.00.0000.01", 
                            "81.01.00.0000.01", "81.01.00.0000.02", "81.02.00.0000.01", 
                            "81.03.00.0000.01", "81.04.00.0000.01", "81.07.00.0000.02", 
                            "81.07.00.0000.03"
                        }, 
                        "Fixed Cost"
                    ),
                    (
                        {
                            "52.01.00.0000.01", "52.02.00.0000.01", "52.03.00.0000.01", 
                            "52.03.00.0000.02", "52.03.00.0000.03", "52.04.00.0000.01", 
                            "52.05.00.0000.01", "52.05.00.0000.02", "52.05.00.0000.03", 
                            "52.05.00.0000.04", "52.05.00.0000.05", "52.06.00.0000.01", 
                            "52.06.00.0000.02", "52.06.00.0000.03", "52.06.00.0000.04", 
                            "52.06.00.0000.06", "52.07.00.0000.02", "52.07.00.0000.03",
                            "52.07.00.0000.04", "52.07-00-0000-05"
                        }, 
                        "Overhead Cost"
                    )
                ]
                
                # tambah kolom baru cost type dengan ketentuan mapping di atas berdasarkan no akun
                def map_cost_type(no_akun):
                    for akun_set, cost_type in cost_type_mapping:
                        if no_akun in akun_set:
                            return cost_type
                    return ""
                
                df["Cost Type"] = df["No Akun"].apply(map_cost_type)
                
                # Susun kolom akhir
                final_cols = [
                    "Tanggal", "Tahun", "Bulan", "Overview", "Deskripsi", "No Akun", "Rincian Deskripsi", "Cost Type", "Realisasi Biaya"
                ]

                df = df[final_cols].copy()
                
                # df digabung ke dalam list
                df_list.append(df)

                # mengambil informasi id perusahaan dari respons API
                company_id = result["config"]["context"]["allowed_company_ids"][0]

                company_map = {
                    2: "mul",
                    3: "isa",
                    4: "bimp",
                    5: "bimr",
                    6: "bims",
                    10: "kpnj"
                }

                if pilihan_periode == "Custom Periode":
                    start_date = tanggal_mulai
                    end_date = tanggal_akhir

                    start_dates.append(start_date)
                    end_dates.append(end_date)
                else:
                    # mengambil informasi periode dari respons API
                    custom_domain = result["config"]["customDomain"]

                    start_date = None
                    end_date = None

                    for item in custom_domain:
                        if isinstance(item, list):
                            if item[0] == "date" and item[1] == ">=":
                                start_date = item[2]

                            if item[0] == "date" and item[1] == "<=":
                                end_date = item[2]

                    start_dates.append(datetime.strptime(start_date, "%Y-%m-%d"))
                    end_dates.append(datetime.strptime(end_date, "%Y-%m-%d"))

                if pilihan_periode == "Custom Periode":
                    periode_awal = tanggal_mulai
                    periode_akhir = tanggal_akhir
                else:
                    periode_awal = min(start_dates)
                    periode_akhir = max(end_dates)
        
                if periode_awal.strftime("%b%y") == periode_akhir.strftime("%b%y"):
                    periode = periode_awal.strftime("%b%y").lower()
                else:
                    periode = (
                        periode_awal.strftime("%b%y").lower()
                        + "-"
                        + periode_akhir.strftime("%b%y").lower()
                )

            st.write(df.columns.tolist())
            
            if pilihan_periode == "Custom Periode":
                periode_awal = tanggal_mulai
                periode_akhir = tanggal_akhir

            else:
                periode_awal = min(start_dates)
                periode_akhir = max(end_dates)
            
            filename=f"{company_map.get(company_id, company_id)}_{periode}_terekam_harian_cleaned.xlsx"

            st.caption(
                f"Perusahaan: {company_map.get(company_id, company_id).upper()} | "
                f"Periode: {start_date} s.d. {end_date}"
            )
            df = pd.concat(df_list, ignore_index=True)
            df["Tanggal"] = df["Tanggal"].dt.strftime("%d/%m/%Y")

        st.success("Selesai!")
        st.dataframe(df.head())

        # Tombol Download
        output = BytesIO()
        with pd.ExcelWriter(output, engine='xlsxwriter') as writer:
            df.to_excel(writer, index=False, sheet_name="Realisasi")

            workbook  = writer.book
            worksheet = writer.sheets["Realisasi"]

            format_angka = workbook.add_format({
                "num_format": '#,##0.00;(#,##0.00);-'
            })
            
            col_idx = df.columns.get_loc("Realisasi Biaya")
            worksheet.set_column(col_idx, col_idx, 18, format_angka)

        st.write("Company ID :", company_id)
        st.write("Start Date :", periode_awal.strftime('%Y-%m-%d'))
        st.write("End Date :", periode_akhir.strftime('%Y-%m-%d'))

        st.download_button(
            label=f"Download Hasil Cleaning: {filename}",
            data=output.getvalue(),
            file_name=filename, 
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            key="download_cleaned_realisasi_harian_terekam",
            icon=":material/download:",
            type="primary"
        )