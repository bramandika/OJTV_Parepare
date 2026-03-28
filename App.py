import streamlit as st
import pandas as pd
from io import BytesIO

st.set_page_config(layout="wide")

st.title("📊 TXT to Excel Converter - Fidusia Cleaner")
st.markdown("Upload file TXT → otomatis clean → download Excel")

# upload file
uploaded_file = st.file_uploader("Upload file TXT", type=["txt"])

if uploaded_file is not None:
    
    # =========================
    # READ FILE
    # =========================
    df = pd.read_fwf(uploaded_file, dtype=str)
    
    # =========================
    # FIX UNNAMED COLUMN
    # =========================
    cols = list(df.columns)

    i = 0
    while i < len(cols):
        if "Unnamed" in cols[i]:
            left_col = cols[i - 1]
            
            df[left_col] = (
                df[left_col].fillna('') + ' ' + df[cols[i]].fillna('')
            ).str.strip()
            
            df.drop(columns=[cols[i]], inplace=True)
            cols.pop(i)
        else:
            i += 1

    # =========================
    # RENAME
    # =========================
    rename_dict = {
        'PEMBERI_FIDUSIA': 'Pemberi Fidusia',
        'GENDER': 'JenisKelamin',
        'TEMPAT_LAHIR': 'Tempat Lahir',
        'TGL_LAHIR': 'Tanggal Lahir',
        'PEKERJAAN': 'Pekerjaan',
        'ALAMAT': 'Alamat',
        'RT': 'RT',
        'RW': 'RW',
        'KELURAHAN': 'Kelurahan',
        'KECAMATAN': 'Kecamatan',
        'KABUPATEN': 'Kabupaten',
        'PROVINSI': 'Provinsi',
        'KODE_POS': 'Kode Pos',
        'IDENTITAS_NUMBER': 'KTP',
        'NO_NPWP': 'NPWP',
        'NO_TELP': 'No Telp',
        'MARITAL_STATUS': 'StatusPerkawinan',
        'NAMA_PASANGAN': 'Nama Pasangan',
        'TGL_KUASA': 'Tanggal Kuasa',
        'NO_AGGR': 'No_Perjanjian_Kontrak',
        'NAMA_DEBITUR': 'Nama Debitur',
        'HUTANG_POKOK': 'Hutang Pokok',
        'NILAI_JAMINAN': 'Nilai Jaminan',
        'NILAI_BARANG': 'Nilai Barang',
        'MERK': 'Merk',
        'TIPE': 'Tipe',
        'YEAR': 'Tahun',
        'WARNA': 'Warna',
        'NOMOR_RANGKA': 'Nomor Rangka',
        'NOMOR_MESIN': 'Nomor Mesin',
        'NAMA BPKB': 'Pemilik BPKB',
        'NO_BPKB': 'Nomor BPKB',
        'CUST_TYPE': 'CustomerType',
        'TGL_AWAL_TENOR': 'Tanggal Awal Tenor',
        'TGL_AKHIR_TENOR': 'Tanggal Akhir Tenor',
        'LOAN_TYPE': 'Tipe Produk'
    }

    df = df.rename(columns=rename_dict)

    # =========================
    # ADD COLUMN
    # =========================
    df['Branch'] = '60097300'
    df['Nomor Polisi'] = ''

    # =========================
    # FINAL STRUCTURE
    # =========================
    final_columns = [
        'Branch','Pemberi Fidusia','JenisKelamin','Tempat Lahir','Tanggal Lahir',
        'Pekerjaan','Alamat','RT','RW','Kelurahan','Kecamatan','Kabupaten',
        'Provinsi','Kode Pos','KTP','NPWP','No Telp','StatusPerkawinan',
        'Nama Pasangan','Tanggal Kuasa','No_Perjanjian_Kontrak','Nama Debitur',
        'Hutang Pokok','Nilai Jaminan','Nilai Barang','Merk','Tipe','Tahun',
        'Warna','Nomor Rangka','Nomor Mesin','Nomor Polisi','Pemilik BPKB',
        'Nomor BPKB','CustomerType','Tanggal Awal Tenor','Tanggal Akhir Tenor',
        'Tipe Produk'
    ]

    for col in final_columns:
        if col not in df.columns:
            df[col] = ''

    df = df[final_columns]

    # =========================
    # DATE CLEANING
    # =========================
    df['Tanggal Lahir'] = pd.to_datetime(df['Tanggal Lahir'], format='%d/%m/%Y', errors='coerce')
    df['Tanggal Kuasa'] = pd.to_datetime(df['Tanggal Kuasa'], format='%d/%m/%Y', errors='coerce')
    df['Tanggal Awal Tenor'] = pd.to_datetime(df['Tanggal Awal Tenor'], format='%d/%m/%Y', errors='coerce')
    df['Tanggal Akhir Tenor'] = pd.to_datetime(df['Tanggal Akhir Tenor'], format='%d-%b-%Y', errors='coerce')

    date_cols = [
    'Tanggal Lahir',
    'Tanggal Kuasa',
    'Tanggal Awal Tenor',
    'Tanggal Akhir Tenor'
    ]

    for col in date_cols:
        df[col] = df[col].dt.date

    # =========================
    # MAPPING
    # =========================
    df['StatusPerkawinan'] = df['StatusPerkawinan'].replace({
        'M': 'Menikah'
    })

    df['CustomerType'] = df['CustomerType'].replace({
        'P': 'Perorangan',
        'C': 'Perusahaan'
    })

    # =========================
    # NUMERIC
    # =========================
    cols_numeric = ['Hutang Pokok', 'Nilai Jaminan', 'Nilai Barang']
    df[cols_numeric] = df[cols_numeric].apply(pd.to_numeric, errors='coerce')

    # =========================
    # DISPLAY
    # =========================
    st.subheader("📋 Preview Data (Scrollable & Full Column)")
    
    st.dataframe(
        df,
        use_container_width=True,
        height=500
    )

    # =========================
    # DOWNLOAD EXCEL
    # =========================
    def to_excel(dataframe):
        output = BytesIO()
        with pd.ExcelWriter(output, engine='openpyxl') as writer:
            dataframe.to_excel(writer, index=False)
        return output.getvalue()

    excel_data = to_excel(df)

    st.download_button(
        label="📥 Download Excel",
        data=excel_data,
        file_name="cleaned_fidusia.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    )

else:
    st.info("Silakan upload file TXT terlebih dahulu 📂")