import io
import pandas as pd
import openpyxl
import plotly.graph_objects as go
import streamlit as st

st.set_page_config(
    page_title="Dashboard Monitoring Peralatan Pengolahan Ikan",
    page_icon="🐟",
    layout="wide",
)

PAKET_LIST = [
    ("1. Daging Lumatan", "Paket Peralatan Pengolahan Produk Berbasis Daging Lumatan"),
    ("2. Kerupuk Ikan", "Paket Peralatan Pengolahan Kerupuk Ikan"),
    ("3. Keripik Ikan", "Paket Peralatan Pengolahan Keripik Ikan"),
    ("4. Pindang Ikan", "Paket Peralatan Pengolahan Pindang Ikan"),
    ("5. Pindang Presto", "Paket Peralatan Pengolahan Pindang Presto Ikan"),
    ("6. Kering-Terasi-Kecap", "Paket Peralatan Pengolahan Ikan Kering-Terasi-Kecap Ikan"),
]

# Data contoh bawaan (otomatis terganti saat user upload file Excel)
DEFAULT_SAMPLE = {
    "1. Daging Lumatan": [
        (1, "Poklahsar", "Pasakan", "Satria Wiguna", "Kp. Pasanggrahan Desa Pangalengan, Kab. Bandung", 2200, "Ikan Tenggiri", 65000, 40, "Bakso Ikan", "Chest Freezer", "-", "100 Liter", 1, 24, 0.12, "Menyala 24 jam"),
        ("", "", "", "", "", "", "", "", "", "Bakso Ikan", "Food Processor", "-", "10 Kg/Batch", 1, 3, 1.10, ""),
        ("", "", "", "", "", "", "", "", "", "Bakso Ikan", "Meat Grinder", "-", "120 Kg/Jam", 1, 3, 1.50, ""),
        ("", "", "", "", "", "", "", "", "", "Bakso Ikan", "Vacuum Sealer", "-", "40 cm", 1, 2, 0.90, ""),
        ("", "", "", "", "", "", "", "", "", "Bakso Ikan", "Timbangan Digital", "-", "min. 5 kg", 1, 4, 0.01, ""),
        ("", "", "", "", "", "", "", "", "", "Bakso Ikan", "Insect Killer", "-", "20 Watt", 1, 12, 0.02, ""),
        ("", "", "", "", "", "", "", "", "", "Bakso Ikan", "Meja Stainless Steel", "-", "120 x 60 cm", 1, 6, 0, "Non-listrik"),
        ("", "", "", "", "", "", "", "", "", "Bakso Ikan", "Panci Perebus", "-", "100 Liter", 1, 4, 0, "Non-listrik"),
        (2, "Poklahsar", "Jaya Lestari", "Ahmad Fauzi", "Kab. Indramayu, Jawa Barat", 1300, "Ikan Kakap", 55000, 50, "Otak-otak", "Chest Freezer", "-", "100 Liter", 1, 24, 0.12, "Daya PLN kecil (1300 VA)"),
        ("", "", "", "", "", "", "", "", "", "Otak-otak", "Food Processor", "-", "10 Kg/Batch", 1, 4, 1.10, ""),
        ("", "", "", "", "", "", "", "", "", "Otak-otak", "Meat Grinder", "-", "120 Kg/Jam", 1, 4, 1.50, ""),
        ("", "", "", "", "", "", "", "", "", "Otak-otak", "Insect Killer", "-", "20 Watt", 1, 12, 0.02, ""),
        ("", "", "", "", "", "", "", "", "", "Otak-otak", "Vacuum Sealer", "-", "min. 5 kg", 1, 2, 0.90, ""),
        ("", "", "", "", "", "", "", "", "", "Otak-otak", "Timbangan Digital", "-", "min. 5 kg", 1, 4, 0.01, ""),
        ("", "", "", "", "", "", "", "", "", "Otak-otak", "Meja Stainless Steel", "-", "120 x 60 cm", 1, 6, 0, "Non-listrik"),
        ("", "", "", "", "", "", "", "", "", "Otak-otak", "Panci Perebus", "-", "100 Liter", 1, 4, 0, "Non-listrik"),
        (3, "Koperasi", "Bahari Nusantara Indah", "Siti Aminah", "Kab. Pati, Jawa Tengah", 5500, "Ikan Kurisi", 40000, 60, "Nugget Ikan", "Chest Freezer", "-", "100 Liter", 1, 24, 0.12, "Kapasitas listrik masih longgar"),
        ("", "", "", "", "", "", "", "", "", "Nugget Ikan", "Food Processor", "-", "10 Kg/Batch", 1, 2, 1.10, ""),
        ("", "", "", "", "", "", "", "", "", "Nugget Ikan", "Meat Grinder", "-", "120 Kg/Jam", 1, 2, 1.50, ""),
        ("", "", "", "", "", "", "", "", "", "Nugget Ikan", "Insect Killer", "-", "20 Watt", 1, 12, 0.02, ""),
        ("", "", "", "", "", "", "", "", "", "Nugget Ikan", "Vacuum Sealer", "-", "min. 5 kg", 1, 2, 0.90, ""),
        ("", "", "", "", "", "", "", "", "", "Nugget Ikan", "Timbangan Digital", "-", "min. 5 kg", 1, 3, 0.01, ""),
        ("", "", "", "", "", "", "", "", "", "Nugget Ikan", "Meja Stainless Steel", "-", "120 x 60 cm", 1, 5, 0, "Non-listrik"),
        ("", "", "", "", "", "", "", "", "", "Nugget Ikan", "Panci Perebus", "-", "100 Liter", 1, 3, 0, "Non-listrik"),
    ],
    "2. Kerupuk Ikan": [
        (1, "Poklahsar", "Sari Laut", "Dedi Kurniawan", "Kab. Sidoarjo, Jawa Timur", 2200, "Ikan Payus", 32000, 50, "Kerupuk Ikan", "Mixer Adonan", "Fomac DMX-B20", "20 Kg/Batch", 1, 5, 1.10, "Cukup optimal"),
        ("", "", "", "", "", "", "", "", "", "Kerupuk Ikan", "Mesin Pengiris Kerupuk", "Lokal Stainless", "50 Kg/Jam", 1, 4, 0.75, ""),
        ("", "", "", "", "", "", "", "", "", "Kerupuk Ikan", "Chest Freezer", "Gea AB-318", "318 Liter", 1, 24, 0.22, ""),
    ],
    "3. Keripik Ikan": [
        (1, "UMKM", "Berkah Pesisir", "Rina Wijaya", "Kab. Cirebon, Jawa Barat", 2200, "Ikan Layur", 28000, 30, "Keripik Ikan", "Spinner Peniris Minyak", "Maksindo SP-20", "20 Kg/Proses", 1, 4, 0.55, "Normal"),
        ("", "", "", "", "", "", "", "", "", "Keripik Ikan", "Vacuum Sealer", "Powerpack DZ-400", "40 cm", 1, 2, 0.90, ""),
    ],
    "4. Pindang Ikan": [
        (1, "Poklahsar", "Sinar Nelayan", "Hendra Gunawan", "Kab. Pekalongan, Jawa Tengah", 2200, "Ikan Tongkol", 24000, 100, "Pindang Cue", "Vacuum Sealer", "Powerpack DZ-400", "40 cm", 1, 5, 0.90, "Sesuai jadwal"),
        ("", "", "", "", "", "", "", "", "", "Pindang Cue", "Chest Freezer", "Gea AB-318", "318 Liter", 1, 24, 0.22, ""),
        ("", "", "", "", "", "", "", "", "", "Pindang Cue", "Panci Perebus", "Custom 100L", "100 Liter", 2, 6, 0, "Non-listrik"),
    ],
    "5. Pindang Presto": [
        (1, "KUB", "Bandeng Jaya", "Bambang Sutrisno", "Kota Semarang, Jawa Tengah", 2200, "Ikan Bandeng", 30000, 80, "Bandeng Presto", "Autoclave Presto Listrik", "Custom Industri", "50 Kg/Batch", 1, 8, 3.00, "Melebihi daya 2200 VA"),
        ("", "", "", "", "", "", "", "", "", "Bandeng Presto", "Chest Freezer", "Gea AB-318", "318 Liter", 1, 24, 0.22, ""),
    ],
    "6. Kering-Terasi-Kecap": [
        (1, "Poklahsar", "Udang Makmur", "Wahyu Pratama", "Kab. Cirebon, Jawa Barat", 3500, "Rebon Segar", 18000, 70, "Terasi Otomatis", "Mesin Pengemas Terasi", "Otomatis Packing", "30 Pcs/Menit", 1, 5, 1.40, "Cukup"),
        ("", "", "", "", "", "", "", "", "", "Ikan Kering", "Oven Pengering", "Maksindo MKS-DR24", "24 Rak", 1, 6, 2.00, ""),
    ],
}


def to_float(val, default=0.0):
    if val is None or val == "" or str(val).strip() == "-":
        return default
    try:
        return float(val)
    except (ValueError, TypeError):
        return default


def clean_str(val):
    if val is None:
        return ""
    return str(val).strip()


def read_from_excel(file_bytes):
    wb = openpyxl.load_workbook(io.BytesIO(file_bytes), data_only=True)

    # Baca parameter default dari sheet Referensi_Standar jika tersedia
    params = {
        "hari_bulan": 25,
        "batas_bawah": 60.0,
        "batas_atas": 100.0,
        "default_va": 2200,
        "faktor_daya": 1.0,
        "jam_standar": 8.0,
    }
    if "Referensi_Standar" in wb.sheetnames:
        ws_ref = wb["Referensi_Standar"]
        hb = to_float(ws_ref["B2"].value, 25)
        bb = to_float(ws_ref["B3"].value, 0.60)
        ba = to_float(ws_ref["B4"].value, 1.00)
        dv = to_float(ws_ref["B5"].value, 2200)
        fd = to_float(ws_ref["B6"].value, 1.0)
        js = to_float(ws_ref["B7"].value, 8.0)

        params["hari_bulan"] = int(hb) if hb > 0 else 25
        params["batas_bawah"] = bb * 100 if bb <= 2.0 else bb
        params["batas_atas"] = ba * 100 if ba <= 2.0 else ba
        params["default_va"] = int(dv) if dv > 0 else 2200
        params["faktor_daya"] = fd if fd > 0 else 1.0
        params["jam_standar"] = js if js > 0 else 8.0

    records = []
    for s_name, full_paket in PAKET_LIST:
        if s_name not in wb.sheetnames:
            continue
        ws = wb[s_name]
        cur_group = ""
        cur_daya = params["default_va"]

        for row in ws.iter_rows(min_row=3, max_col=24, values_only=True):
            nama_kel = clean_str(row[3])
            nama_alat = clean_str(row[12])
            if not nama_kel and not nama_alat:
                continue

            is_first = False
            if nama_kel and nama_kel != cur_group:
                is_first = True
                cur_group = nama_kel
                daya_raw = to_float(row[6], 0.0)
                cur_daya = daya_raw if daya_raw > 0 else params["default_va"]
            elif not cur_group:
                continue

            harga_rp = to_float(row[8], 0.0) if is_first else 0.0
            kg_hari = to_float(row[9], 0.0) if is_first else 0.0
            jml_alat = to_float(row[15], 0.0)
            jam_hari = to_float(row[16], 0.0)
            kwh_jam = to_float(row[17], 0.0)

            records.append({
                "Key_Paket": full_paket,
                "Key_Kelompok": cur_group,
                "Key_Daya_VA": cur_daya,
                "Is_First": is_first,
                "No": clean_str(row[0]) if is_first else "",
                "Nama Paket Bantuan": full_paket if is_first else "",
                "Bentuk Kelompok": clean_str(row[2]) if is_first else "",
                "Nama Kelompok": cur_group if is_first else "",
                "Nama Ketua Kelompok": clean_str(row[4]) if is_first else "",
                "Alamat Calon Penerima Bantuan": clean_str(row[5]) if is_first else "",
                "Daya Listrik Dimiliki (VA)": cur_daya if is_first else None,
                "Jenis Ikan": clean_str(row[7]) if is_first else "",
                "Harga Bahan Baku (Rp/Kg)": harga_rp if (is_first and harga_rp > 0) else None,
                "Jumlah (Kg/Hari)": kg_hari if (is_first and kg_hari > 0) else None,
                "Total (Rp)": (harga_rp * kg_hari) if (is_first and harga_rp * kg_hari > 0) else None,
                "Bentuk Olahan": clean_str(row[11]),
                "Nama Peralatan": nama_alat,
                "Merek/Model": clean_str(row[13]),
                "Kapasitas/Spesifikasi": clean_str(row[14]),
                "Jumlah Peralatan": int(jml_alat) if jml_alat else 0,
                "Lama Pemakaian (Jam/Hari)": jam_hari,
                "Penggunaan Listrik (kWh/Jam)": kwh_jam,
                "Catatan": clean_str(row[23]),
            })

    return pd.DataFrame(records), params


def read_sample_data():
    params = {
        "hari_bulan": 25,
        "batas_bawah": 60.0,
        "batas_atas": 100.0,
        "default_va": 2200,
        "faktor_daya": 1.0,
        "jam_standar": 8.0,
    }
    records = []
    for s_name, full_paket in PAKET_LIST:
        cur_group = ""
        cur_daya = params["default_va"]
        for d in DEFAULT_SAMPLE.get(s_name, []):
            nama_kel = clean_str(d[2])
            is_first = bool(nama_kel and nama_kel != cur_group)
            if is_first:
                cur_group = nama_kel
                cur_daya = to_float(d[5], params["default_va"]) or params["default_va"]
            harga_rp = to_float(d[7], 0.0) if is_first else 0.0
            kg_hari = to_float(d[8], 0.0) if is_first else 0.0

            records.append({
                "Key_Paket": full_paket,
                "Key_Kelompok": cur_group,
                "Key_Daya_VA": cur_daya,
                "Is_First": is_first,
                "No": str(d[0]) if (is_first and d[0] != "") else "",
                "Nama Paket Bantuan": full_paket if is_first else "",
                "Bentuk Kelompok": clean_str(d[1]) if is_first else "",
                "Nama Kelompok": cur_group if is_first else "",
                "Nama Ketua Kelompok": clean_str(d[3]) if is_first else "",
                "Alamat Calon Penerima Bantuan": clean_str(d[4]) if is_first else "",
                "Daya Listrik Dimiliki (VA)": cur_daya if is_first else None,
                "Jenis Ikan": clean_str(d[6]) if is_first else "",
                "Harga Bahan Baku (Rp/Kg)": harga_rp if (is_first and harga_rp > 0) else None,
                "Jumlah (Kg/Hari)": kg_hari if (is_first and kg_hari > 0) else None,
                "Total (Rp)": (harga_rp * kg_hari) if (is_first and harga_rp * kg_hari > 0) else None,
                "Bentuk Olahan": clean_str(d[9]),
                "Nama Peralatan": clean_str(d[10]),
                "Merek/Model": clean_str(d[11]),
                "Kapasitas/Spesifikasi": clean_str(d[12]),
                "Jumlah Peralatan": int(to_float(d[13], 0)),
                "Lama Pemakaian (Jam/Hari)": to_float(d[14], 0.0),
                "Penggunaan Listrik (kWh/Jam)": to_float(d[15], 0.0),
                "Catatan": clean_str(d[16]),
            })
    return pd.DataFrame(records), params


def compute_metrics(df, hari_bulan, batas_bawah, batas_atas, faktor_daya, jam_standar):
    if df.empty:
        return df, pd.DataFrame(), pd.DataFrame()

    df = df.copy()
    df["Total Daya (kW)"] = df["Jumlah Peralatan"] * df["Penggunaan Listrik (kWh/Jam)"]
    df["Total Utilitas (kWh/Hari)"] = df["Jumlah Peralatan"] * df["Lama Pemakaian (Jam/Hari)"] * df["Penggunaan Listrik (kWh/Jam)"]
    df["Utilitas/Bulan (kWh)"] = df["Total Utilitas (kWh/Hari)"] * hari_bulan

    def klasifikasi_label(pct):
        if pct > batas_atas:
            return "Kelebihan Beban"
        elif pct >= batas_bawah:
            return "Cukup"
        return "Kurang Beban / Sisa Banyak"

    # Rekap Per Penerima Bantuan
    rekap_rows = []
    for (paket, kel), grp in df.groupby(["Key_Paket", "Key_Kelompok"], sort=False):
        daya_va = grp["Key_Daya_VA"].iloc[0]
        daya_kw = daya_va / 1000.0
        listrik_tersedia_bln = daya_kw * faktor_daya * jam_standar * hari_bulan
        total_daya_alat = grp["Total Daya (kW)"].sum()
        pemakaian_bln = grp["Utilitas/Bulan (kWh)"].sum()
        utilitas_pct = (pemakaian_bln / listrik_tersedia_bln * 100.0) if listrik_tersedia_bln > 0 else 0.0
        klas = klasifikasi_label(utilitas_pct)
        cek_daya = "Melebihi Daya (Atur Giliran)" if total_daya_alat > daya_kw else "Aman Nyala Bersamaan"

        alat_listrik = grp.loc[grp["Penggunaan Listrik (kWh/Jam)"] > 0, "Nama Peralatan"].tolist()
        daftar_alat_str = ", ".join(alat_listrik) if alat_listrik else "Tidak ada alat listrik"

        rekap_rows.append({
            "Nama Kelompok": kel,
            "Nama Paket Bantuan": paket,
            "Klasifikasi": klas,
            "Cek Daya Nyala Bersamaan": cek_daya,
            "Daftar Alat Listrik": daftar_alat_str,
            "Daya Dimiliki (kW)": daya_kw,
            "Total Daya Alat (kW)": total_daya_alat,
            "Listrik Tersedia (kWh/Bln)": listrik_tersedia_bln,
            "Pemakaian (kWh/Bln)": pemakaian_bln,
            "Utilitas/Bln (%)": utilitas_pct,
        })
    df_penerima = pd.DataFrame(rekap_rows)

    # Gabungkan Utilitas % dan Klasifikasi ke baris pertama tiap penerima pada tabel detail
    map_pct = {(r["Nama Paket Bantuan"], r["Nama Kelompok"]): r["Utilitas/Bln (%)"] for _, r in df_penerima.iterrows()}
    map_klas = {(r["Nama Paket Bantuan"], r["Nama Kelompok"]): r["Klasifikasi"] for _, r in df_penerima.iterrows()}

    df["Utilitas Kelompok (%)"] = [
        round(map_pct.get((r["Key_Paket"], r["Key_Kelompok"]), 0.0), 1) if r["Is_First"] else None
        for _, r in df.iterrows()
    ]
    df["Klasifikasi"] = [
        map_klas.get((r["Key_Paket"], r["Key_Kelompok"]), "") if r["Is_First"] else ""
        for _, r in df.iterrows()
    ]

    # Rekap Per Paket (semua 6 paket tetap muncul agar urut)
    paket_rows = []
    for _, full_paket in PAKET_LIST:
        sub = df_penerima[df_penerima["Nama Paket Bantuan"] == full_paket]
        jml_kel = len(sub)
        daya_dimiliki = sub["Daya Dimiliki (kW)"].sum() if jml_kel else 0.0
        daya_alat = sub["Total Daya Alat (kW)"].sum() if jml_kel else 0.0
        tersedia_bln = sub["Listrik Tersedia (kWh/Bln)"].sum() if jml_kel else 0.0
        pakai_bln = sub["Pemakaian (kWh/Bln)"].sum() if jml_kel else 0.0
        pct_bln = (pakai_bln / tersedia_bln * 100.0) if tersedia_bln > 0 else 0.0
        klas_dom = klasifikasi_label(pct_bln) if jml_kel > 0 else "-"

        paket_rows.append({
            "Nama Paket Bantuan": full_paket,
            "Jml Kelompok": jml_kel,
            "Daya Dimiliki (kW)": daya_dimiliki,
            "Total Daya Alat (kW)": daya_alat,
            "Listrik Tersedia (kWh/Bln)": tersedia_bln,
            "Pemakaian (kWh/Bln)": pakai_bln,
            "Utilitas/Bln (%)": pct_bln,
            "Status Dominan": klas_dom,
        })
    df_paket = pd.DataFrame(paket_rows)

    return df, df_penerima, df_paket


def style_klasifikasi_col(series):
    colors = {
        "Kelebihan Beban": "background-color: #FFC7CE; color: #9C0006; font-weight: bold;",
        "Cukup": "background-color: #C6EFCE; color: #006100; font-weight: bold;",
        "Kurang Beban / Sisa Banyak": "background-color: #FFEB9C; color: #9C6500; font-weight: bold;",
    }
    return [colors.get(v, "") for v in series]


def to_excel_bytes(df_detail, df_penerima, df_paket):
    output = io.BytesIO()
    cols_detail = [
        "No", "Nama Paket Bantuan", "Bentuk Kelompok", "Nama Kelompok",
        "Nama Ketua Kelompok", "Alamat Calon Penerima Bantuan", "Daya Listrik Dimiliki (VA)",
        "Jenis Ikan", "Harga Bahan Baku (Rp/Kg)", "Jumlah (Kg/Hari)", "Total (Rp)",
        "Bentuk Olahan", "Nama Peralatan", "Merek/Model", "Kapasitas/Spesifikasi",
        "Jumlah Peralatan", "Lama Pemakaian (Jam/Hari)", "Penggunaan Listrik (kWh/Jam)",
        "Total Daya (kW)", "Total Utilitas (kWh/Hari)", "Utilitas/Bulan (kWh)",
        "Utilitas Kelompok (%)", "Klasifikasi", "Catatan"
    ]
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        df_penerima.to_excel(writer, sheet_name="Rekap_Per_Penerima", index=False)
        df_paket.to_excel(writer, sheet_name="Rekap_Per_Paket", index=False)
        df_detail[cols_detail].to_excel(writer, sheet_name="Keseluruhan_Data", index=False)
    return output.getvalue()


# =============================================================================
# SIDEBAR: UPLOAD EXCEL, PARAMETER STANDAR, & FILTER
# =============================================================================
st.sidebar.title("⚙️ Panel Kontrol")

uploaded_file = st.sidebar.file_uploader(
    "📤 Upload File Excel (.xlsx)",
    type=["xlsx"],
    help="Upload file Excel monitoring Anda (format 6 sheet paket). Setiap upload baru otomatis memperbarui seluruh dashboard."
)

if uploaded_file is not None:
    file_bytes = uploaded_file.getvalue()
    if st.session_state.get("last_file_name") != uploaded_file.name or st.session_state.get("last_file_bytes") != file_bytes:
        df_raw, loaded_params = read_from_excel(file_bytes)
        st.session_state["df_raw"] = df_raw
        st.session_state["params"] = loaded_params
        st.session_state["last_file_name"] = uploaded_file.name
        st.session_state["last_file_bytes"] = file_bytes
        st.session_state["is_sample"] = False
else:
    if "df_raw" not in st.session_state:
        df_raw, loaded_params = read_sample_data()
        st.session_state["df_raw"] = df_raw
        st.session_state["params"] = loaded_params
        st.session_state["is_sample"] = True

df_raw = st.session_state["df_raw"]
p = st.session_state["params"]

st.sidebar.markdown("---")
st.sidebar.subheader("📏 Parameter Standar Listrik")
hari_bulan = st.sidebar.number_input("Hari Operasi / Bulan", min_value=1, max_value=31, value=int(p["hari_bulan"]))
jam_standar = st.sidebar.number_input("Standar Jam Operasi / Hari", min_value=1.0, max_value=24.0, value=float(p["jam_standar"]), step=0.5)
faktor_daya = st.sidebar.number_input("Faktor Daya PLN (1.0 / 0.85)", min_value=0.5, max_value=1.0, value=float(p["faktor_daya"]), step=0.05)
batas_bawah = st.sidebar.slider("Batas Bawah 'Cukup' (%)", min_value=10, max_value=95, value=int(p["batas_bawah"]))
batas_atas = st.sidebar.slider("Batas Atas Aman (%)", min_value=50, max_value=150, value=int(p["batas_atas"]))

df_full, df_penerima_all, df_paket_all = compute_metrics(
    df_raw, hari_bulan, batas_bawah, batas_atas, faktor_daya, jam_standar
)

st.sidebar.markdown("---")
st.sidebar.subheader("🔍 Filter Data")
opsi_paket = ["Semua Paket"] + [fp for _, fp in PAKET_LIST]
pilih_paket = st.sidebar.selectbox("Pilih Jenis Paket", opsi_paket)

if pilih_paket == "Semua Paket":
    daftar_kel = sorted(df_full["Key_Kelompok"].unique().tolist())
else:
    daftar_kel = sorted(df_full.loc[df_full["Key_Paket"] == pilih_paket, "Key_Kelompok"].unique().tolist())

opsi_penerima = ["Semua Penerima"] + daftar_kel
pilih_penerima = st.sidebar.selectbox("Pilih Penerima Bantuan", opsi_penerima)

# Terapkan Filter
mask_detail = pd.Series(True, index=df_full.index)
mask_penerima = pd.Series(True, index=df_penerima_all.index)
if pilih_paket != "Semua Paket":
    mask_detail &= (df_full["Key_Paket"] == pilih_paket)
    mask_penerima &= (df_penerima_all["Nama Paket Bantuan"] == pilih_paket)
if pilih_penerima != "Semua Penerima":
    mask_detail &= (df_full["Key_Kelompok"] == pilih_penerima)
    mask_penerima &= (df_penerima_all["Nama Kelompok"] == pilih_penerima)

df_detail_filt = df_full[mask_detail].copy()
df_penerima_filt = df_penerima_all[mask_penerima].copy()

# =============================================================================
# HEADER & STATUS DATA
# =============================================================================
st.title("🐟 Dashboard Monitoring Peralatan & Utilitas Listrik")
if st.session_state.get("is_sample", True):
    st.info("ℹ️ Saat ini menampilkan **Data Contoh**. Untuk memperbarui dengan data asli Anda, silakan **Upload File Excel (.xlsx)** di panel sebelah kiri.")
else:
    st.success(f"✅ Data aktif dari file: **{st.session_state.get('last_file_name')}** — otomatis diperbarui!")

if df_detail_filt.empty:
    st.warning("Tidak ada data yang sesuai dengan filter saat ini.")
    st.stop()

# KPI CARDS
c1, c2, c3, c4, c5, c6 = st.columns(6)
tot_kel = len(df_penerima_filt)
tot_unit = int(df_detail_filt["Jumlah Peralatan"].sum())
tot_daya_alat = df_penerima_filt["Total Daya Alat (kW)"].sum()
tot_daya_pln = df_penerima_filt["Daya Dimiliki (kW)"].sum()
tot_kwh_bln = df_penerima_filt["Pemakaian (kWh/Bln)"].sum()
tot_tersedia_bln = df_penerima_filt["Listrik Tersedia (kWh/Bln)"].sum()
avg_util_pct = (tot_kwh_bln / tot_tersedia_bln * 100.0) if tot_tersedia_bln > 0 else 0.0

c1.metric("Kelompok Penerima", f"{tot_kel:,}")
c2.metric("Total Unit Alat", f"{tot_unit:,}")
c3.metric("Total Daya Alat", f"{tot_daya_alat:,.2f} kW")
c4.metric("Daya Dimiliki (PLN)", f"{tot_daya_pln:,.2f} kW")
c5.metric("Pemakaian / Bulan", f"{tot_kwh_bln:,.1f} kWh")
c6.metric("Utilitas Listrik", f"{avg_util_pct:.1f}%")

st.markdown("---")

# =============================================================================
# TABS UTAMA
# =============================================================================
tab1, tab2, tab3 = st.tabs([
    "📊 Dashboard & Diagram",
    "📋 Keseluruhan Data Rinci",
    "📖 Panduan Update Excel"
])

with tab1:
    # -------------------------------------------------------------------------
    # BAGIAN 1: DETAIL ALAT LISTRIK PER PENERIMA BANTUAN
    # -------------------------------------------------------------------------
    st.subheader("1️⃣ Detail Penggunaan Alat Listrik vs Daya Dimiliki (Per Penerima Bantuan)")

    if pilih_penerima != "Semua Penerima":
        target_penerima = pilih_penerima
    else:
        target_penerima = st.selectbox(
            "Pilih penerima yang ingin dilihat rincian alat listriknya:",
            df_penerima_filt["Nama Kelompok"].tolist(),
            key="detail_penerima_selector"
        )

    info_pen = df_penerima_filt[df_penerima_filt["Nama Kelompok"] == target_penerima].iloc[0]
    alat_listrik_pen = df_full[
        (df_full["Key_Kelompok"] == target_penerima) &
        (df_full["Penggunaan Listrik (kWh/Jam)"] > 0)
    ].copy()

    col_left, col_right = st.columns([1.4, 1.0])

    with col_left:
        # Bangun data Diagram 1: Daya Dimiliki, Total Penggunaan, + Masing-masing alat listrik
        labels_1 = ["⚡ DAYA LISTRIK DIMILIKI (PLN)", "🔌 TOTAL PENGGUNAAN DAYA ALAT"]
        values_dimiliki = [info_pen["Daya Dimiliki (kW)"], None]
        values_pakai = [None, info_pen["Total Daya Alat (kW)"]]

        for _, r_alat in alat_listrik_pen.iterrows():
            labels_1.append(f"• {r_alat['Nama Peralatan']} ({r_alat['Jumlah Peralatan']} unit)")
            values_dimiliki.append(None)
            values_pakai.append(r_alat["Total Daya (kW)"])

        warna_total = "#E74C3C" if info_pen["Total Daya Alat (kW)"] > info_pen["Daya Dimiliki (kW)"] else "#2874A6"
        bar_colors_pakai = ["#FFFFFF", warna_total] + ["#5DADE2"] * len(alat_listrik_pen)

        fig1 = go.Figure()
        fig1.add_trace(go.Bar(
            y=labels_1,
            x=values_dimiliki,
            name="Daya Listrik Dimiliki (kW)",
            orientation="h",
            marker_color="#27AE60",
            text=[f"{v:.2f} kW" if v is not None else "" for v in values_dimiliki],
            textposition="outside",
        ))
        fig1.add_trace(go.Bar(
            y=labels_1,
            x=values_pakai,
            name="Penggunaan Daya (kW)",
            orientation="h",
            marker_color=bar_colors_pakai,
            text=[f"{v:.2f} kW" if v is not None else "" for v in values_pakai],
            textposition="outside",
        ))
        fig1.update_layout(
            title=f"Rincian Daya Alat Listrik vs Daya PLN — {target_penerima}",
            barmode="overlay",
            yaxis=dict(autorange="reversed"),
            xaxis_title="Daya (kW)",
            height=max(360, 45 * len(labels_1)),
            legend=dict(orientation="h", yanchor="bottom", y=1.02, xanchor="right", x=1),
            margin=dict(l=10, r=60, t=60, b=30),
        )
        st.plotly_chart(fig1, use_container_width=True)

    with col_right:
        # Diagram 2: Klasifikasi Utilitas (Merah / Hijau / Kuning)
        klas_counts = df_penerima_filt["Klasifikasi"].value_counts()
        klas_order = ["Kelebihan Beban", "Cukup", "Kurang Beban / Sisa Banyak"]
        klas_vals = [int(klas_counts.get(k, 0)) for k in klas_order]
        klas_colors = ["#E74C3C", "#27AE60", "#F1C40F"]

        fig2 = go.Figure(data=[go.Pie(
            labels=klas_order,
            values=klas_vals,
            hole=0.5,
            marker=dict(colors=klas_colors),
            textinfo="label+value+percent",
        )])
        fig2.update_layout(
            title="Diagram Klasifikasi Utilitas (Sesuai Filter)",
            height=340,
            margin=dict(l=10, r=10, t=50, b=20),
            showlegend=True,
            legend=dict(orientation="h", yanchor="bottom", y=-0.15, xanchor="center", x=0.5),
        )
        st.plotly_chart(fig2, use_container_width=True)

    # Ringkasan singkat penerima terpilih
    st.caption(
        f"**Ringkasan {target_penerima}** | Paket: *{info_pen['Nama Paket Bantuan']}* | "
        f"Daya PLN: **{info_pen['Daya Dimiliki (kW)']:.2f} kW** ({info_pen['Listrik Tersedia (kWh/Bln)']:,.0f} kWh/bln) | "
        f"Pemakaian: **{info_pen['Pemakaian (kWh/Bln)']:,.1f} kWh/bln ({info_pen['Utilitas/Bln (%)']:.1f}%)** | "
        f"Status: **{info_pen['Klasifikasi']}** ({info_pen['Cek Daya Nyala Bersamaan']})"
    )

    st.markdown("---")

    # -------------------------------------------------------------------------
    # BAGIAN 2: PERBANDINGAN ANTAR PENERIMA BANTUAN
    # -------------------------------------------------------------------------
    st.subheader("2️⃣ Perbandingan Penggunaan Listrik vs Listrik Tersedia (Antar Penerima Bantuan)")

    col_c3, col_c4 = st.columns(2)
    with col_c3:
        fig3 = go.Figure()
        fig3.add_trace(go.Bar(
            x=df_penerima_filt["Nama Kelompok"],
            y=df_penerima_filt["Listrik Tersedia (kWh/Bln)"],
            name="Listrik Tersedia (kWh/Bln)",
            marker_color="#2ECC71",
            text=df_penerima_filt["Listrik Tersedia (kWh/Bln)"].round(0),
            textposition="auto",
        ))
        fig3.add_trace(go.Bar(
            x=df_penerima_filt["Nama Kelompok"],
            y=df_penerima_filt["Pemakaian (kWh/Bln)"],
            name="Penggunaan Listrik (kWh/Bln)",
            marker_color="#2874A6",
            text=df_penerima_filt["Pemakaian (kWh/Bln)"].round(1),
            textposition="auto",
        ))
        fig3.update_layout(
            title="Pemakaian vs Listrik Tersedia per Penerima (kWh/Bulan)",
            barmode="group",
            yaxis_title="Energi (kWh/Bulan)",
            height=380,
            legend=dict(orientation="h", yanchor="bottom", y=1.02, xanchor="right", x=1),
        )
        st.plotly_chart(fig3, use_container_width=True)

    with col_c4:
        warna_bar_pct = []
        for k in df_penerima_filt["Klasifikasi"]:
            if k == "Kelebihan Beban":
                warna_bar_pct.append("#E74C3C")
            elif k == "Cukup":
                warna_bar_pct.append("#27AE60")
            else:
                warna_bar_pct.append("#F1C40F")

        fig4 = go.Figure()
        fig4.add_trace(go.Bar(
            x=df_penerima_filt["Nama Kelompok"],
            y=df_penerima_filt["Utilitas/Bln (%)"],
            marker_color=warna_bar_pct,
            text=[f"{v:.1f}%" for v in df_penerima_filt["Utilitas/Bln (%)"]],
            textposition="outside",
            name="Utilitas (%)",
        ))
        fig4.add_hline(y=batas_atas, line_dash="dash", line_color="#E74C3C", annotation_text=f"Batas Maks ({batas_atas}%)")
        fig4.add_hline(y=batas_bawah, line_dash="dash", line_color="#27AE60", annotation_text=f"Batas Min Cukup ({batas_bawah}%)")
        fig4.update_layout(
            title="Persentase Utilitas Listrik per Bulan (%) — Per Penerima",
            yaxis_title="Utilitas (%)",
            height=380,
            showlegend=False,
        )
        st.plotly_chart(fig4, use_container_width=True)

    st.markdown("**Tabel Rekap Per Penerima Bantuan**")
    st.dataframe(
        df_penerima_filt.style.apply(style_klasifikasi_col, subset=["Klasifikasi"]).format({
            "Daya Dimiliki (kW)": "{:.2f}",
            "Total Daya Alat (kW)": "{:.2f}",
            "Listrik Tersedia (kWh/Bln)": "{:,.1f}",
            "Pemakaian (kWh/Bln)": "{:,.1f}",
            "Utilitas/Bln (%)": "{:.1f}%",
        }),
        use_container_width=True,
        hide_index=True,
    )

    st.markdown("---")

    # -------------------------------------------------------------------------
    # BAGIAN 3: REKAPITULASI PER PAKET (6 JENIS PAKET)
    # -------------------------------------------------------------------------
    st.subheader("3️⃣ Rekapitulasi Keseluruhan per Paket Peralatan (6 Jenis Paket)")

    col_p1, col_p2 = st.columns([1.3, 1.0])
    with col_p1:
        st.dataframe(
            df_paket_all.style.apply(style_klasifikasi_col, subset=["Status Dominan"]).format({
                "Daya Dimiliki (kW)": "{:.2f}",
                "Total Daya Alat (kW)": "{:.2f}",
                "Listrik Tersedia (kWh/Bln)": "{:,.1f}",
                "Pemakaian (kWh/Bln)": "{:,.1f}",
                "Utilitas/Bln (%)": "{:.1f}%",
            }),
            use_container_width=True,
            hide_index=True,
        )
    with col_p2:
        fig5 = go.Figure()
        short_names = [n.replace("Paket Peralatan Pengolahan ", "") for n in df_paket_all["Nama Paket Bantuan"]]
        fig5.add_trace(go.Bar(x=short_names, y=df_paket_all["Listrik Tersedia (kWh/Bln)"], name="Tersedia (kWh/Bln)", marker_color="#2ECC71"))
        fig5.add_trace(go.Bar(x=short_names, y=df_paket_all["Pemakaian (kWh/Bln)"], name="Pemakaian (kWh/Bln)", marker_color="#2874A6"))
        fig5.update_layout(
            title="Pemakaian vs Kapasitas Listrik per Paket (kWh/Bulan)",
            barmode="group",
            height=320,
            legend=dict(orientation="h", yanchor="bottom", y=1.02, xanchor="right", x=1),
            margin=dict(l=10, r=10, t=55, b=20),
        )
        st.plotly_chart(fig5, use_container_width=True)

with tab2:
    st.subheader("📋 Keseluruhan Data Rinci (Tanpa Pengulangan Identitas)")
    cols_show = [
        "No", "Nama Paket Bantuan", "Bentuk Kelompok", "Nama Kelompok",
        "Nama Ketua Kelompok", "Alamat Calon Penerima Bantuan", "Daya Listrik Dimiliki (VA)",
        "Jenis Ikan", "Harga Bahan Baku (Rp/Kg)", "Jumlah (Kg/Hari)", "Total (Rp)",
        "Bentuk Olahan", "Nama Peralatan", "Merek/Model", "Kapasitas/Spesifikasi",
        "Jumlah Peralatan", "Lama Pemakaian (Jam/Hari)", "Penggunaan Listrik (kWh/Jam)",
        "Total Daya (kW)", "Total Utilitas (kWh/Hari)", "Utilitas/Bulan (kWh)",
        "Utilitas Kelompok (%)", "Klasifikasi", "Catatan"
    ]
    df_show = df_detail_filt[cols_show].copy()

    def highlight_electric_tool(row):
        styles = [""] * len(row)
        idx_alat = cols_show.index("Nama Peralatan")
        if to_float(row["Penggunaan Listrik (kWh/Jam)"], 0) > 0:
            styles[idx_alat] = "background-color: #FFFF00; color: #000000; font-weight: bold;"
        return styles

    styled_detail = (
        df_show.style
        .apply(highlight_electric_tool, axis=1)
        .apply(style_klasifikasi_col, subset=["Klasifikasi"])
        .format({
            "Daya Listrik Dimiliki (VA)": lambda x: f"{x:,.0f}" if pd.notnull(x) else "",
            "Harga Bahan Baku (Rp/Kg)": lambda x: f"Rp{x:,.0f}" if pd.notnull(x) else "",
            "Jumlah (Kg/Hari)": lambda x: f"{x:,.2f}" if pd.notnull(x) else "",
            "Total (Rp)": lambda x: f"Rp{x:,.0f}" if pd.notnull(x) else "",
            "Lama Pemakaian (Jam/Hari)": "{:,.2f}",
            "Penggunaan Listrik (kWh/Jam)": "{:,.2f}",
            "Total Daya (kW)": "{:,.2f}",
            "Total Utilitas (kWh/Hari)": "{:,.2f}",
            "Utilitas/Bulan (kWh)": "{:,.2f}",
            "Utilitas Kelompok (%)": lambda x: f"{x:.1f}%" if pd.notnull(x) else "",
        })
    )
    st.dataframe(styled_detail, use_container_width=True, hide_index=True, height=520)

    excel_out = to_excel_bytes(df_detail_filt, df_penerima_filt, df_paket_all)
    st.download_button(
        label="⬇️ Download Laporan Rekap & Data Rinci (.xlsx)",
        data=excel_out,
        file_name="Laporan_Dashboard_Monitoring_Listrik.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )

with tab3:
    st.subheader("📖 Cara Mudah Update Data Lewat Upload Excel")
    st.markdown("""
    1. **Edit / Tambah Data di File Excel Anda (`Dashboard_Monitoring_Peralatan_v3_2021.xlsx`):**
       * Buka salah satu dari 6 *sheet* paket (`1. Daging Lumatan` s.d. `6. Kering-Terasi-Kecap`).
       * Isi identitas kelompok, `Daya Listrik Dimiliki (VA)`, dan `Penggunaan Bahan Baku` cukup pada **baris pertama** tiap penerima.
       * Tambahkan alat-alat di bawahnya menggunakan *dropdown* `Nama Peralatan`, lalu isi jumlah unit, lama pemakaian (jam/hari), dan penggunaan listrik (`kWh/Jam`).
    2. **Simpan File Excel (`Ctrl + S`).**
    3. **Upload ke Aplikasi:**
       * Klik **Browse files** pada kotak **📤 Upload File Excel (.xlsx)** di panel sebelah kiri.
       * Dalam hitungan detik, seluruh KPI, grafik per penerima, grafik per paket, klasifikasi Merah/Hijau/Kuning, serta tabel rekap otomatis ter-update!
    """)