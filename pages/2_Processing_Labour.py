import streamlit as st
import pandas as pd
import requests
import re
import calendar
from io import BytesIO
from datetime import datetime
from auth import require_login

require_login()

st.title("Cleaning Processing & Labour") 

source = st.radio(
    "Sumber Data",
    ["Upload File Excel", "API"],
    horizontal=True
)

if source == "Upload File Excel":
    st.write("*Processing & Labour* : data realisasi hanya biaya gaji, overhead dan beban administrasi (exclude biaya penyusutan) dengan penambahan kolom tipe. File yang diupload harus **file realisasi yang telah di-cleaned** dengan struktur: **:green[perusahaan_periode_cleaned]**, contoh: **:green[bimp_des25_cleaned.xlsx]**")

    uploaded_files = st.file_uploader("Upload File Realisasi yang telah di-cleaned (Excel)", type=['xlsx'], accept_multiple_files=True)

    if not uploaded_files:
        st.warning("Silakan upload minimal 1 file")

    if uploaded_files:
        df_list = []

        pd.set_option("display.max_columns", None)

        with st.spinner("Sedang memproses..."):
            for uploaded_file in uploaded_files:
                # 1) Buka file Excel
                df_realisasi = pd.read_excel(uploaded_file)

                # 2) Mengambil nama file untuk digunakan sebagai nama file hasil download
                file_name = uploaded_file.name  # contoh: bimp_des25_cleaned.xlsx

                # tambah prolab_ di depan nama file dan hapus _cleaned
                file_name = "prolab_" + file_name.replace("_cleaned.xlsx", "").replace(".xlsx", "")

                # 3) Mengambil data yang tidak mengandung kata "Peny" pada kolom "Rincian Deskripsi"
                df_realisasi = df_realisasi[~df_realisasi["Rincian Deskripsi"].str.contains("Peny", case=False, na=False)]

                # 4) Mengambil data yang memiliki nilai "Deskripsi" sesuai dengan daftar yang diberikan
                df_filtered = df_realisasi[
                    df_realisasi["Deskripsi"].isin([
                        "Biaya Gaji",
                        "Biaya Overhead",
                        "Beban Administrasi"
                    ])
                ]

                # 5) Menambahkan kolom "Tipe" berdasarkan nilai pada kolom "Deskripsi"
                mapping = {
                    "Biaya Gaji": "Labour Cost",
                    "Beban Administrasi": "Labour Cost",
                    "Biaya Overhead": "Processing Cost"
                }

                # Buat kolom baru dulu
                df_filtered["Tipe_temp"] = df_filtered["Deskripsi"].map(mapping)

                # Ambil posisi kolom "Deskripsi"
                pos = df_filtered.columns.get_loc("Deskripsi")

                # Insert kolom "Tipe" di sebelahnya
                df_filtered.insert(pos + 1, "Tipe", df_filtered.pop("Tipe_temp"))
                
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
                
                df_filtered["Cost Type"] = df_filtered["No Akun"].apply(map_cost_type)
                
                # Susun kolom akhir
                final_cols = [
                    "Tahun", "Bulan", "Overview", "Deskripsi", "Tipe", "No Akun", "Rincian Deskripsi", "Cost Type", "Realisasi Biaya"
                ]

                df_filtered = df_filtered[final_cols].copy()

                df_list.append(df_filtered)

            # gabungkan semua
            df_final_all = pd.concat(df_list, ignore_index=True)

            st.success("Selesai!")
            st.dataframe(df_final_all.head())

            # Tombol Download
            output = BytesIO()
            with pd.ExcelWriter(output, engine='xlsxwriter') as writer:
                df_final_all.to_excel(writer, index=False, sheet_name="Processing & Labour")

                workbook  = writer.book
                worksheet = writer.sheets["Processing & Labour"]

                format_angka = workbook.add_format({
                    "num_format": '#,##0.00;(#,##0.00);-'
                })

                col_idx = df_final_all.columns.get_loc("Realisasi Biaya")
                worksheet.set_column(col_idx, col_idx, 18, format_angka)

            st.download_button(
                label=f"Download {file_name}.xlsx",
                data=output.getvalue(),
                file_name=f"{file_name}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                key="download_processing_labour",
                icon=":material/download:",
                type="primary"
            )

elif source == "API":
    st.info(
        "Data processing & labour diambil langsung dari API Dashboard. "
        "Klik **Ambil Data Processing & Labour** untuk memuat data dan mengunduh hasil dalam format Excel (.xlsx). "
        "Nama file akan dibuat otomatis berdasarkan perusahaan dan periode, misalnya "
        "`prolab_bimp_jul25.xlsx`."
    )

    company_options = {
        "BIMP": [
            "https://dashboard.mahkotagroup.com/api/powerbi-feed/processing-labour-bimp-20250701-20251231",
            "https://dashboard.mahkotagroup.com/api/powerbi-feed/processing-labour-bimp-20260101-20260630",
            "https://dashboard.mahkotagroup.com/api/powerbi-feed/processing-labour-bimp-20260701-20260930",
            "https://dashboard.mahkotagroup.com/api/powerbi-feed/processing-labour-bimp-20261001-20261231",
            "https://dashboard.mahkotagroup.com/api/powerbi-feed/processing-labour-bimp-20270101-20270331",
            "https://dashboard.mahkotagroup.com/api/powerbi-feed/processing-labour-bimp-20270401-20270630"
        ],
        "BIMR": [
            "https://dashboard.mahkotagroup.com/api/powerbi-feed/processing-labour-bimr-20250701-20251231",
            "https://dashboard.mahkotagroup.com/api/powerbi-feed/processing-labour-bimr-20260101-20260630",
            "https://dashboard.mahkotagroup.com/api/powerbi-feed/processing-labour-bimr-20260701-20260930",
            "https://dashboard.mahkotagroup.com/api/powerbi-feed/processing-labour-bimr-20261001-20261231",
            "https://dashboard.mahkotagroup.com/api/powerbi-feed/processing-labour-bimr-20270101-20270331",
            "https://dashboard.mahkotagroup.com/api/powerbi-feed/processing-labour-bimr-20270401-20270630"
        ],
        "BIMS": [
            "https://dashboard.mahkotagroup.com/api/powerbi-feed/processing-labour-bims-20250701-20250930",
            "https://dashboard.mahkotagroup.com/api/powerbi-feed/processing-labour-bims-20251001-20251231",
            "https://dashboard.mahkotagroup.com/api/powerbi-feed/processing-labour-bims-20260101-20260331",
            "https://dashboard.mahkotagroup.com/api/powerbi-feed/processing-labour-bims-20260401-20260630",
            "https://dashboard.mahkotagroup.com/api/powerbi-feed/processing-labour-bims-20260701-20260930",
            "https://dashboard.mahkotagroup.com/api/powerbi-feed/processing-labour-bims-20261001-20261231",
            "https://dashboard.mahkotagroup.com/api/powerbi-feed/processing-labour-bims-20270101-20270331",
            "https://dashboard.mahkotagroup.com/api/powerbi-feed/processing-labour-bims-20270401-20270630"
        ],
        "MUL": [
            "https://dashboard.mahkotagroup.com/api/powerbi-feed/processing-labour-mul-20250701-20251231",
            "https://dashboard.mahkotagroup.com/api/powerbi-feed/processing-labour-mul-20260101-20260630",
            "https://dashboard.mahkotagroup.com/api/powerbi-feed/processing-labour-mul-20260701-20260930",
            "https://dashboard.mahkotagroup.com/api/powerbi-feed/processing-labour-mul-20261001-20261231",
            "https://dashboard.mahkotagroup.com/api/powerbi-feed/processing-labour-mul-20270101-20270331",
            "https://dashboard.mahkotagroup.com/api/powerbi-feed/processing-labour-mul-20270401-20270630"
        ],
        "KPNJ": [
            "https://dashboard.mahkotagroup.com/api/powerbi-feed/processing-labour-kpnj-20250701-20251231",
            "https://dashboard.mahkotagroup.com/api/powerbi-feed/processing-labour-kpnj-20260101-20260331",
            "https://dashboard.mahkotagroup.com/api/powerbi-feed/processing-labour-kpnj-20260401-20260630",
            "https://dashboard.mahkotagroup.com/api/powerbi-feed/processing-labour-kpnj-20260701-20260930",
            "https://dashboard.mahkotagroup.com/api/powerbi-feed/processing-labour-kpnj-20261001-20261231",
            "https://dashboard.mahkotagroup.com/api/powerbi-feed/processing-labour-kpnj-20270101-20270331",
            "https://dashboard.mahkotagroup.com/api/powerbi-feed/processing-labour-kpnj-20270401-20270630"
        ],
        "ISA": [
            "https://dashboard.mahkotagroup.com/api/powerbi-feed/processing-labour-isa-20250701-20250831",
            "https://dashboard.mahkotagroup.com/api/powerbi-feed/processing-labour-isa-20250901-20251031",
            "https://dashboard.mahkotagroup.com/api/powerbi-feed/processing-labour-isa-20251101-20251231",
            "https://dashboard.mahkotagroup.com/api/powerbi-feed/processing-labour-isa-20260101-20260228",
            "https://dashboard.mahkotagroup.com/api/powerbi-feed/processing-labour-isa-20260301-20260430",
            "https://dashboard.mahkotagroup.com/api/powerbi-feed/processing-labour-isa-20260501-20260630",
            "https://dashboard.mahkotagroup.com/api/powerbi-feed/processing-labour-isa-20260701-20260831",
            "https://dashboard.mahkotagroup.com/api/powerbi-feed/processing-labour-isa-20260901-20261031",
            "https://dashboard.mahkotagroup.com/api/powerbi-feed/processing-labour-isa-20261101-20261231"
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

    if st.button("Ambil Data Processing & Labour"):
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
                    "Tahun", "Bulan", "Overview", "Deskripsi", "Tipe", "No Akun", "Rincian Deskripsi", "Cost Type", "Realisasi Biaya"
                ]

                df = df[final_cols].copy()

                df = df[~df["Rincian Deskripsi"].str.contains("Peny", case=False, na=False)]
                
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
            
            st.write(df.columns.tolist())

            if periode_awal.strftime("%b").lower() == periode_akhir.strftime("%b").lower():
                periode = periode_awal.strftime("%b%y").lower()
            else:
                periode = periode_awal.strftime("%b%y").lower() + "-" + periode_akhir.strftime("%b%y").lower()
            
            filename=f"prolab_{company_map.get(company_id, company_id)}_{periode}_cleaned.xlsx"

            st.caption(
                f"Perusahaan: {company_map.get(company_id, company_id).upper()} | "
                f"Periode: {periode_awal.strftime('%Y-%m-%d')} s.d. {periode_akhir.strftime('%Y-%m-%d')}"
            )

        st.success("Selesai!")
        st.dataframe(df.head())

        # Tombol Download
        output = BytesIO()
        with pd.ExcelWriter(output, engine='xlsxwriter') as writer:
            df.to_excel(writer, index=False, sheet_name="Processing & Labour")

            workbook  = writer.book
            worksheet = writer.sheets["Processing & Labour"]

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
            key="download_processing_labour",
            icon=":material/download:",
            type="primary"
        )