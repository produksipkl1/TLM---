import streamlit as st
import pandas as pd
import plotly.express as px
from io import BytesIO
import json
import re

from google.oauth2.service_account import Credentials
from googleapiclient.discovery import build
from googleapiclient.http import MediaIoBaseUpload, MediaIoBaseDownload

# ==========================================
# 1. KONFIGURASI
# ==========================================

st.set_page_config(
    page_title="TLM Production Monitoring",
    page_icon="🏭",
    layout="wide"
)

# Penyimpanan permanen menggunakan Google Drive API.
DRIVE_FOLDER_ID = "1WH7rU5ki4QFMqyvHuLBqxG6cx8Br0oKv"
DRIVE_SCOPES = ["https://www.googleapis.com/auth/drive"]

@st.cache_resource
def drive_service():
    info = dict(st.secrets["gcp_service_account"])
    # Secrets yang disalin dari JSON kadang menyimpan newline sebagai teks \n.
    if "private_key" in info:
        info["private_key"] = info["private_key"].replace("\\n", "\n")
    credentials = Credentials.from_service_account_info(
        info, scopes=DRIVE_SCOPES
    )
    return build("drive", "v3", credentials=credentials, cache_discovery=False)


@st.cache_data(ttl=300, show_spinner=False)
def drive_list_files():
    """Cache daftar file Drive selama 5 menit agar tidak meminta daftar berulang."""
    service = drive_service()
    hasil = []
    token = None
    while True:
        response = service.files().list(
            q=f"'{DRIVE_FOLDER_ID}' in parents and trashed = false",
            fields="nextPageToken, files(id,name,mimeType)",
            pageSize=1000,
            pageToken=token
        ).execute()
        hasil.extend(response.get("files", []))
        token = response.get("nextPageToken")
        if not token:
            break
    return hasil


def drive_find_file(nama):
    return next((f for f in drive_list_files() if f["name"] == nama), None)


def drive_download_bytes(file_id):
    request = drive_service().files().get_media(fileId=file_id)
    output = BytesIO()
    downloader = MediaIoBaseDownload(output, request)
    selesai = False
    while not selesai:
        _, selesai = downloader.next_chunk()
    return output.getvalue()


def drive_upload_bytes(nama, isi, file_id=None):
    media = MediaIoBaseUpload(
        BytesIO(isi), mimetype="application/octet-stream", resumable=True
    )
    service = drive_service()
    if file_id:
        return service.files().update(
            fileId=file_id, media_body=media, fields="id,name"
        ).execute()
    return service.files().create(
        body={"name": nama, "parents": [DRIVE_FOLDER_ID]},
        media_body=media,
        fields="id,name"
    ).execute()


def drive_delete_file(file_id):
    drive_service().files().delete(fileId=file_id).execute()


def excel_bytes(data):
    output = BytesIO()
    data.to_excel(output, index=False, engine="openpyxl")
    return output.getvalue()

# ==========================================
# 2. DESAIN APLIKASI
# ==========================================

st.markdown("""
<style>
.main {
    background-color: #f4f6fa;
}
[data-testid="stSidebar"] {
    background-color: #172b4d;
}

[data-testid="stSidebar"] * {
    color: white !important;
}

/* KOTAK PILIH PERIODE: SELALU HITAM */
[data-testid="stSidebar"] div[data-baseweb="select"] > div,
[data-testid="stSidebar"] div[data-baseweb="select"] [role="combobox"] {
    background: #000000 !important;
    background-color: #000000 !important;
    color: #ffffff !important;
    border-color: #000000 !important;
    box-shadow: none !important;
}
[data-testid="stSidebar"] div[data-baseweb="select"] span,
[data-testid="stSidebar"] div[data-baseweb="select"] input {
    color: #ffffff !important;
    -webkit-text-fill-color: #ffffff !important;
}
[data-testid="stSidebar"] div[data-baseweb="select"] svg {
    fill: #ffffff !important;
    color: #ffffff !important;
}
div[data-testid="stMetric"] {
    background: white;
    padding: 18px;
    border-radius: 12px;
    border: 1px solid #e2e8f0;
}

div[data-testid="stMetric"] [data-testid="stMetricLabel"],
div[data-testid="stMetric"] [data-testid="stMetricLabel"] *,
div[data-testid="stMetric"] [data-testid="stMetricValue"],
div[data-testid="stMetric"] [data-testid="stMetricValue"] *,
div[data-testid="stMetric"] [data-testid="stMetricDelta"],
div[data-testid="stMetric"] [data-testid="stMetricDelta"] * {
    color: #172b4d !important;
}
h1, h2, h3 {
    color: #172b4d;
}

/* PANAH PILIH PERIODE: HITAM */
[data-testid="stSidebar"] [data-baseweb="select"] svg {
    fill: #000000 !important;
    color: #000000 !important;
}
[data-testid="stSidebar"] [data-baseweb="select"] svg path {
    fill: #000000 !important;
    stroke: #000000 !important;
}

</style>
""", unsafe_allow_html=True)

# ==========================================
# 3. FUNGSI MEMBACA ARSIP
# ==========================================

@st.cache_data(ttl=600, show_spinner="Memuat arsip produksi dari Google Drive...")
def baca_arsip():
    hasil = {}
    files = sorted(
        [f for f in drive_list_files()
         if re.fullmatch(r"Laporan_Produksi_\d{4}-\d{2}\.xlsx", f["name"])],
        key=lambda x: x["name"]
    )
    for file in files:
        try:
            data = pd.read_excel(BytesIO(drive_download_bytes(file["id"])))
            data.columns = data.columns.astype(str).str.strip()
            if not {"Date", "Produksi"}.issubset(data.columns):
                continue
            data["Date"] = pd.to_datetime(data["Date"], errors="coerce")
            data["Produksi"] = pd.to_numeric(data["Produksi"], errors="coerce")
            hasil[file["name"].replace("Laporan_Produksi_", "").replace(".xlsx", "")] = data
        except Exception as e:
            st.warning(f"Gagal membaca {file['name']}: {e}")
    return hasil


def buat_excel(data):
    output = BytesIO()
    with pd.ExcelWriter(
        output, engine="openpyxl"
    ) as writer:
        data.to_excel(
            writer, index=False, sheet_name="Laporan"
        )
    return output.getvalue()

def buat_laporan_rekap_excel(data):
    data = data.copy()

    data["Date"] = pd.to_datetime(data["Date"], errors="coerce")
    data["Produksi"] = pd.to_numeric(data["Produksi"], errors="coerce")

    data = data.dropna(subset=["Date", "Produksi"]).copy()
    data["Tanggal"] = data["Date"].dt.normalize()

    if "Efficiency of loom" not in data.columns:
        data["Efficiency of loom"] = float("nan")

    data["Efficiency of loom"] = pd.to_numeric(
        data["Efficiency of loom"], errors="coerce"
    )

    # A. Ringkasan
    total_produksi = data["Produksi"].sum()
    hari_aktif = data["Tanggal"].nunique()
    jumlah_mesin = (
        data["Loom No."].nunique()
        if "Loom No." in data.columns else 0
    )

    ringkasan = pd.DataFrame({
        "Keterangan": [
            "Total Produksi",
            "Hari Aktif",
            "Jumlah Mesin",
            "Rata-rata Produksi per Hari",
            "Rata-rata Efisiensi"
        ],
        "Nilai": [
            total_produksi,
            hari_aktif,
            jumlah_mesin,
            total_produksi / hari_aktif if hari_aktif else 0,
            data["Efficiency of loom"].mean()
        ]
    })

    # B. Produksi Harian
    if not data.empty:
        awal_bulan = data["Date"].min().replace(day=1)
        tanggal_lengkap = pd.date_range(
            awal_bulan,
            awal_bulan + pd.offsets.MonthEnd(0),
            freq="D"
        )

        harian = (
            data.groupby("Tanggal")
            .agg(
                **{
                    "Total Produksi": ("Produksi", "sum"),
                    "Efisiensi Harian": ("Efficiency of loom", "mean")
                }
            )
            .reindex(tanggal_lengkap)
            .rename_axis("Tanggal")
            .reset_index()
        )

        harian["Total Produksi"] = harian["Total Produksi"].fillna(0)
        harian["Akumulasi Produksi"] = harian["Total Produksi"].cumsum()
    else:
        harian = pd.DataFrame(columns=[
            "Tanggal", "Total Produksi",
            "Efisiensi Harian", "Akumulasi Produksi"
        ])

    # C. Monitoring Mesin
    if all(k in data.columns for k in ["Loom No.", "Kode Produksi"]):
        mesin_data = data.copy()
        mesin_data["Kode Produksi"] = (
            mesin_data["Kode Produksi"]
            .fillna("Tidak diketahui").astype(str)
        )

        mesin = mesin_data.groupby(
            ["Loom No.", "Kode Produksi"], dropna=False
        ).agg(
            **{
                "Total Produksi": ("Produksi", "sum"),
                "Hari Aktif": ("Tanggal", "nunique")
            }
        ).reset_index()

        mesin["Rata-rata Produksi per Hari"] = (
            mesin["Total Produksi"] /
            mesin["Hari Aktif"].replace(0, pd.NA)
        )
        mesin = mesin.sort_values("Total Produksi", ascending=False)
    else:
        mesin = pd.DataFrame()

    # D. Monitoring Shift
    if "Grup Shift" in data.columns:
        shift = data.groupby(
            "Grup Shift", dropna=False
        ).agg(
            **{
                "Produksi Total": ("Produksi", "sum"),
                "Hari Aktif": ("Tanggal", "nunique")
            }
        ).reset_index()

        shift["Rata-rata Produksi per Hari"] = (
            shift["Produksi Total"] /
            shift["Hari Aktif"].replace(0, pd.NA)
        )

        urutan = {
            "Grup Shift A": 1,
            "Grup Shift B": 2,
            "Grup Shift C": 3
        }
        shift["_urutan"] = shift["Grup Shift"].map(urutan).fillna(99)
        shift = shift.sort_values("_urutan").drop(columns="_urutan")
    else:
        shift = pd.DataFrame()

    # E. Analisis Jenis Mesin
    if "Jenis mc" in data.columns:
        jenis_data = data.copy()
        jenis_data["Jenis mc"] = (
            jenis_data["Jenis mc"].fillna("Tidak diketahui").astype(str)
        )

        jenis = jenis_data[
            ~jenis_data["Jenis mc"].str.strip().str.upper().isin(
                ["KOSONG", "PROYEK"]
            )
        ].groupby("Jenis mc", dropna=False).agg(
            **{
                "Hari Aktif": ("Tanggal", "nunique"),
                "Produksi Total": ("Produksi", "sum"),
                "Jumlah Mesin": ("Loom No.", "nunique")
                if "Loom No." in data.columns
                else ("Tanggal", "nunique"),
                "Efisiensi": ("Efficiency of loom", "mean")
            }
        ).reset_index()

        jenis = jenis[jenis["Produksi Total"] > 0].copy()
        jenis["Produksi/Hari"] = (
            jenis["Produksi Total"] /
            jenis["Hari Aktif"].replace(0, 1)
        )
        jenis["Rata-rata/Hari"] = (
            jenis["Produksi Total"] /
            (jenis["Hari Aktif"] * jenis["Jumlah Mesin"]).replace(0, 1)
        )
        jenis = jenis.sort_values("Produksi Total", ascending=False)
    else:
        jenis = pd.DataFrame()

    # F. Analisis Kode Produksi
    if "Kode Produksi" in data.columns:
        kode_data = data.copy()
        kode_data["Kode Produksi"] = (
            kode_data["Kode Produksi"]
            .fillna("Tidak diketahui").astype(str)
        )

        kode = kode_data[
            kode_data["Kode Produksi"].str.strip().str.upper() != "KOSONG"
        ].groupby("Kode Produksi", dropna=False).agg(
            **{
                "Jumlah Mesin": ("Loom No.", "nunique")
                if "Loom No." in data.columns
                else ("Tanggal", "nunique"),
                "Jumlah Hari Aktif": ("Tanggal", "nunique"),
                "Produksi Total": ("Produksi", "sum"),
                "Efisiensi": ("Efficiency of loom", "mean")
            }
        ).reset_index()

        kode = kode[kode["Produksi Total"] > 0].copy()
        kode["Produksi/Hari"] = (
            kode["Produksi Total"] /
            kode["Jumlah Hari Aktif"].replace(0, 1)
        )
        kode = kode.sort_values("Produksi Total", ascending=False)
    else:
        kode = pd.DataFrame()

    # Buat satu file Excel dengan beberapa sheet
    output = BytesIO()

    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        ringkasan.to_excel(writer, index=False, sheet_name="Ringkasan")
        harian.to_excel(writer, index=False, sheet_name="Produksi Harian")
        mesin.to_excel(writer, index=False, sheet_name="Monitoring Mesin")
        shift.to_excel(writer, index=False, sheet_name="Monitoring Shift")
        jenis.to_excel(writer, index=False, sheet_name="Analisis Jenis Mesin")
        kode.to_excel(writer, index=False, sheet_name="Analisis Kode Produksi")

    return output.getvalue()



# ==========================================
# 4. MEMUAT DATA
# ==========================================

arsip = baca_arsip()
bulan_tersedia = sorted(arsip.keys())

# ==========================================
# 5. SIDEBAR
# ==========================================

st.sidebar.title("🏭 TLM MONITORING")
st.sidebar.caption("Production Management System")

menu = st.sidebar.radio(
    "MENU UTAMA",
    [
        "Dashboard Utama",
        "Upload Data Produksi",
        "Arsip Bulanan",
        "Perbandingan Bulanan",
        "Monitoring Mesin",
        "Monitoring Shift",
        "Deteksi Masalah Produksi",
        "Analisis Produksi",
        "Produksi Harian",
        "Laporan & Ekspor",
        "Data Mentah"
    ]
)

st.sidebar.divider()
st.sidebar.write("Arsip tersedia:", len(arsip), "bulan")

# ==========================================
# 6. UPLOAD DATA
# ==========================================


# ======================================
# PEMETAAN GRUP SHIFT
# ======================================

def tentukan_grup_shift(row):
    tanggal = pd.to_datetime(row["Date"], errors="coerce")
    nomor = pd.to_numeric(row["Shift No."], errors="coerce")

    if pd.isna(tanggal) or pd.isna(nomor):
        return None

    if float(nomor) not in [1.0, 2.0, 3.0]:
        return None

    tanggal = tanggal.normalize()

    # Patokan rotasi: Senin, 26 Oktober 2026
    tanggal_patokan = pd.Timestamp("2026-10-26")

    # Pergantian pola setiap hari Senin
    minggu_ke = (tanggal - tanggal_patokan).days // 7

    pola_rotasi = [
        ["B", "C", "A"],
        ["C", "A", "B"],
        ["A", "B", "C"]
    ]

    pola = pola_rotasi[minggu_ke % 3]

    return "Grup Shift " + pola[int(nomor) - 1]


def tambahkan_grup_shift_cepat(data):
    """Menentukan Grup Shift secara vektor, tanpa iterasi baris per baris."""
    hasil = data.copy()
    if "Shift No." not in hasil.columns:
        hasil["Grup Shift"] = None
        return hasil

    tanggal = pd.to_datetime(hasil["Date"], errors="coerce").dt.normalize()
    nomor = pd.to_numeric(hasil["Shift No."], errors="coerce")
    tanggal_patokan = pd.Timestamp("2026-10-26")
    minggu_ke = ((tanggal - tanggal_patokan).dt.days // 7) % 3

    # Pola mingguan sama dengan fungsi tentukan_grup_shift yang sudah ada.
    pemetaan = {
        (0, 1): "Grup Shift B", (0, 2): "Grup Shift C", (0, 3): "Grup Shift A",
        (1, 1): "Grup Shift C", (1, 2): "Grup Shift A", (1, 3): "Grup Shift B",
        (2, 1): "Grup Shift A", (2, 2): "Grup Shift B", (2, 3): "Grup Shift C",
    }
    pasangan = pd.Series(
        list(zip(minggu_ke.tolist(), nomor.tolist())),
        index=hasil.index
    )
    hasil["Grup Shift"] = pasangan.map(pemetaan)
    return hasil

def deteksi_masalah_produksi(data):
    hasil = data.copy()

    ambang = {
        "warp stop times": 24.7,
        "warp stop minutes": 58.4,
        "filling stop times": 99,
        "filling stop minutes": 83.4,
        "total stop times": 117,
        "total stop minutes": 202
    }

    for kolom in ambang:
        hasil[kolom] = pd.to_numeric(
            hasil[kolom], errors="coerce"
        )

    hasil_diagnosis = []

    for _, baris in hasil.iterrows():
        masalah = []
        penyebab = []

        def tinggi(kolom):
            nilai = baris[kolom]
            return pd.notna(nilai) and nilai >= ambang[kolom]

        if tinggi("warp stop times") or tinggi("warp stop minutes"):
            masalah.append("Indikasi gangguan lusi")
            penyebab.append("Stop lusi relatif tinggi")

        if tinggi("filling stop times") or tinggi("filling stop minutes"):
            masalah.append("Indikasi gangguan pakan")
            penyebab.append("Stop pakan relatif tinggi")

        if tinggi("total stop times") or tinggi("total stop minutes"):
            masalah.append("Total berhenti mesin tinggi")
            penyebab.append("Frekuensi atau durasi stop tinggi")

        pasangan = [
            ("warp stop times", "warp stop minutes", "lusi"),
            ("filling stop times", "filling stop minutes", "pakan"),
            ("total stop times", "total stop minutes", "total stop")
        ]

        for kolom_kali, kolom_menit, nama in pasangan:
            kali = baris[kolom_kali]
            menit = baris[kolom_menit]

            if (
                pd.notna(kali) and kali > 0
                and pd.notna(menit) and menit == 0
            ):
                masalah.append("Perlu pemeriksaan data")
                penyebab.append(
                    f"{nama}: jumlah stop ada, tetapi menit tercatat nol"
                )

        if masalah:
            hasil_diagnosis.append({
                "Tanggal": baris["Date"],
                "Grup Shift": baris.get("Grup Shift"),
                "Mesin": baris["Loom No."],
                "Produksi": baris["Produksi"],
                "Warp Stop (Kali)": baris["warp stop times"],
                "Warp Stop (Menit)": baris["warp stop minutes"],
                "Filling Stop (Kali)": baris["filling stop times"],
                "Filling Stop (Menit)": baris["filling stop minutes"],
                "Total Stop (Kali)": baris["total stop times"],
                "Total Stop (Menit)": baris["total stop minutes"],
                "Masalah Terdeteksi": "; ".join(masalah),
                "Status": "Perlu konfirmasi operator"
            })

    return pd.DataFrame(hasil_diagnosis)



def format_angka_id(nilai, desimal=0):
    """Format angka Indonesia dengan titik pemisah ribuan."""
    if pd.isna(nilai):
        return "-"

    teks = f"{float(nilai):,.0f}"
    return teks.replace(",", ".")


def tampilkan_tabel_produksi(data, **kwargs):
    konfigurasi = dict(kwargs.pop("column_config", {}) or {})

    if isinstance(data, pd.DataFrame):
        data = data.copy()

        for kolom in data.columns:
            nama = str(kolom).lower()

            if ("produksi" in nama or "target produksi" in nama) and nama != "kode produksi":
                angka = pd.to_numeric(data[kolom], errors="coerce")
                data[kolom] = angka.map(
                    lambda nilai: format_angka_id(nilai)
                    if pd.notna(nilai) else ""
                )
                konfigurasi.pop(kolom, None)

    st.dataframe(
        data,
        column_config=konfigurasi,
        **kwargs
    )


_grafik_produksi_counter = 0

def tampilkan_grafik_produksi(fig, **kwargs):
    global _grafik_produksi_counter
    _grafik_produksi_counter += 1

    # Format angka Indonesia: titik ribuan, tanpa desimal
    fig.update_layout(separators=",.")
    fig.update_yaxes(tickformat=",.0f")

    fig.update_traces(
        texttemplate="%{y:,.0f}",
        textposition="outside",
        cliponaxis=False,
        selector={"type": "bar"}
    )

    kwargs.setdefault(
        "key",
        f"grafik_produksi_{_grafik_produksi_counter}"
    )

    st.plotly_chart(fig, **kwargs)


def atur_tanggal_grafik_bulanan(fig, bulan):
    awal = pd.Timestamp(f"{bulan}-01")

    tanggal = pd.date_range(
        start=awal,
        end=awal + pd.offsets.MonthEnd(0),
        freq="D"
    )

    fig.update_xaxes(
        tickmode="array",
        tickvals=tanggal,
        ticktext=[str(t.day) for t in tanggal],
        tickangle=0,
        range=[
            awal,
            awal + pd.offsets.MonthEnd(0) + pd.Timedelta(days=1)
        ]
    )

    return fig


if menu == "Upload Data Produksi":

    st.title("Upload Data Produksi")

    st.write(
        "Upload data produksi harian atau bulanan. "
        "Semua data akan disimpan dalam arsip bulanan."
    )

    mode_upload = st.radio(
        "Pilih jenis upload",
        ["Harian", "Bulanan"],
        horizontal=True
    )

    if mode_upload == "Harian":
        st.info(
            "Upload file yang hanya berisi satu tanggal. "
            "Jika tanggal tersebut sudah ada, data tanggal lama "
            "akan diganti dengan data terbaru."
        )
    else:
        st.info(
            "Upload file yang berisi data satu bulan penuh. "
            "Jika arsip bulan sudah ada, seluruh arsip bulan "
            "akan diganti setelah konfirmasi."
        )

    file_upload = st.file_uploader(
        "Pilih file Excel",
        type=["xlsx"],
        key="upload_data_produksi"
    )

    if file_upload is not None:

        try:
            data_upload = pd.read_excel(file_upload)

            # Normalisasi nama kolom wajib agar tidak membedakan kapital
            nama_kolom_baku = {
                "date": "Date",
                "produksi": "Produksi"
            }

            data_upload.columns = [
                nama_kolom_baku.get(
                    str(kolom).strip().replace("\ufeff", "").lower(),
                    str(kolom).strip().replace("\ufeff", "")
                )
                for kolom in data_upload.columns
            ]

            st.subheader("Pratinjau Data")
            st.write("Jumlah baris:", len(data_upload))
            st.write("Jumlah kolom:", len(data_upload.columns))

            tampilkan_tabel_produksi(
                data_upload.head(10),
                use_container_width=True
            )

            wajib = ["Date", "Produksi"]

            if not all(k in data_upload.columns for k in wajib):
                st.error(
                    "Upload gagal. Kolom Date dan Produksi wajib tersedia."
                )

            elif data_upload.empty:
                st.error("File Excel tidak berisi data.")

            else:
                tanggal = pd.to_datetime(
                    data_upload["Date"],
                    errors="coerce"
                )

                if tanggal.isna().any():
                    st.error(
                        "Ada tanggal kosong atau tidak terbaca. "
                        "Perbaiki file Excel terlebih dahulu."
                    )

                elif mode_upload == "Harian" and (
                    tanggal.dt.normalize().nunique() != 1
                ):
                    st.error(
                        "Upload harian harus berisi tepat satu tanggal. "
                        "Pisahkan file jika berisi beberapa tanggal."
                    )

                elif tanggal.dt.to_period("M").nunique() != 1:
                    st.error(
                        "Satu file harus berisi data dari satu bulan saja."
                    )

                else:
                    data_upload["Date"] = tanggal
                    bulan_upload = str(
                        tanggal.dt.to_period("M").iloc[0]
                    )

                    nama_arsip = f"Laporan_Produksi_{bulan_upload}.xlsx"
                    file_arsip_ada = drive_find_file(nama_arsip)

                    data_simpan = data_upload.copy()
                    konfirmasi = True
                    pesan_konfirmasi = None

                    if mode_upload == "Harian":

                        tanggal_target = tanggal.iloc[0].normalize()

                        st.success(
                            f"Data valid untuk tanggal "
                            f"{tanggal_target.strftime('%d-%m-%Y')}"
                        )

                        if file_arsip_ada:

                            data_lama = pd.read_excel(BytesIO(drive_download_bytes(file_arsip_ada["id"])))
                            data_lama.columns = (
                                data_lama.columns.astype(str).str.strip()
                            )

                            if "Date" not in data_lama.columns:
                                st.error(
                                    "Arsip lama tidak memiliki kolom Date. "
                                    "Arsip tidak diubah."
                                )
                                konfirmasi = False

                            else:
                                data_lama["Date"] = pd.to_datetime(
                                    data_lama["Date"],
                                    errors="coerce"
                                )

                                if data_lama["Date"].isna().any():
                                    st.error(
                                        "Ada tanggal tidak valid pada arsip "
                                        "lama. Arsip tidak diubah."
                                    )
                                    konfirmasi = False

                                else:
                                    tanggal_ada = (
                                        data_lama["Date"]
                                        .dt.normalize()
                                        .eq(tanggal_target)
                                        .any()
                                    )

                                    if tanggal_ada:
                                        st.warning(
                                            "Tanggal ini sudah ada di arsip. "
                                            "Seluruh data tanggal tersebut "
                                            "akan diganti."
                                        )

                                        konfirmasi = st.checkbox(
                                            "Saya yakin ingin mengganti "
                                            "seluruh data tanggal ini."
                                        )

                                    # Pertahankan semua tanggal lain
                                    data_lama = data_lama.loc[
                                        data_lama["Date"].dt.normalize()
                                        != tanggal_target
                                    ].copy()

                                    # Tambahkan data tanggal terbaru
                                    data_simpan = pd.concat(
                                        [data_lama, data_upload],
                                        ignore_index=True,
                                        sort=False
                                    )

                                    data_simpan = data_simpan.sort_values(
                                        "Date",
                                        kind="stable"
                                    ).reset_index(drop=True)

                        if konfirmasi:
                            pesan_konfirmasi = (
                                f"Data tanggal "
                                f"{tanggal_target.strftime('%d-%m-%Y')} "
                                f"siap disimpan."
                            )

                    else:

                        st.success(
                            f"Data valid untuk periode {bulan_upload}"
                        )

                        if file_arsip_ada:
                            st.warning(
                                "Arsip bulan ini sudah tersedia. "
                                "Seluruh isi arsip bulan akan diganti."
                            )

                            konfirmasi = st.checkbox(
                                "Saya yakin ingin mengganti seluruh "
                                "arsip bulan ini."
                            )

                        pesan_konfirmasi = (
                            f"Arsip bulan {bulan_upload} siap disimpan."
                        )

                    if pesan_konfirmasi:
                        st.info(pesan_konfirmasi)

                    if st.button(
                        "Simpan ke Arsip",
                        key="simpan_arsip_produksi"
                    ):

                        if konfirmasi:

                            drive_upload_bytes(
                                nama_arsip,
                                excel_bytes(data_simpan),
                                file_arsip_ada["id"] if file_arsip_ada else None
                            )

                            st.cache_data.clear()

                            st.success(
                                f"Berhasil menyimpan arsip "
                                f"{bulan_upload}!"
                            )

                            st.write(
                                "Jumlah baris dalam arsip:",
                                len(data_simpan)
                            )

                            st.rerun()

                        else:
                            st.error(
                                "Penyimpanan dibatalkan. "
                                "Centang konfirmasi terlebih dahulu "
                                "jika ingin mengganti data."
                            )

        except Exception as e:
            st.error(f"File tidak dapat diproses: {e}")



    # FITUR PENGELOLAAN DAN PENGHAPUSAN ARSIP
    # ==========================================

    st.divider()
    st.subheader("Pengelolaan Arsip")

    daftar_arsip_hapus = sorted(
        [f for f in drive_list_files()
         if re.fullmatch(r"Laporan_Produksi_\d{4}-\d{2}\.xlsx", f["name"])],
        key=lambda x: x["name"]
    )

    if not daftar_arsip_hapus:
        st.info("Belum ada arsip yang dapat dihapus.")

    else:

        # --------------------------------------
        # A. HAPUS DATA BERDASARKAN TANGGAL
        # --------------------------------------
        with st.expander("Hapus Data Berdasarkan Tanggal"):

            pilihan_bulan_tanggal = st.selectbox(
                "Pilih arsip bulan",
                [
                    f["name"].replace("Laporan_Produksi_", "").replace(".xlsx", "")
                    for f in daftar_arsip_hapus
                ],
                key="hapus_pilih_bulan_tanggal"
            )

            file_tanggal_hapus = drive_find_file(
                f"Laporan_Produksi_{pilihan_bulan_tanggal}.xlsx"
            )

            try:
                data_tanggal_hapus = pd.read_excel(
                    BytesIO(drive_download_bytes(file_tanggal_hapus["id"]))
                )

                if "Date" not in data_tanggal_hapus.columns:
                    st.error("Arsip tidak memiliki kolom Date.")

                else:
                    data_tanggal_hapus["Date"] = pd.to_datetime(
                        data_tanggal_hapus["Date"],
                        errors="coerce"
                    )

                    pilihan_tanggal_hapus = sorted(
                        data_tanggal_hapus["Date"]
                        .dropna()
                        .dt.strftime("%Y-%m-%d")
                        .unique()
                        .tolist()
                    )

                    if not pilihan_tanggal_hapus:
                        st.warning(
                            "Tidak ada tanggal valid dalam arsip."
                        )

                    else:
                        tanggal_dihapus = st.selectbox(
                            "Pilih tanggal yang akan dihapus",
                            pilihan_tanggal_hapus,
                            key="hapus_pilih_tanggal"
                        )

                        jumlah_target = int(
                            data_tanggal_hapus["Date"]
                            .dt.strftime("%Y-%m-%d")
                            .eq(tanggal_dihapus)
                            .sum()
                        )

                        st.write(
                            f"Jumlah baris yang akan dihapus: "
                            f"{jumlah_target}"
                        )

                        yakin_hapus_tanggal = st.checkbox(
                            "Saya yakin ingin menghapus seluruh "
                            "data pada tanggal tersebut.",
                            key="konfirmasi_hapus_tanggal"
                        )

                        if st.button(
                            "Hapus Data Tanggal",
                            key="tombol_hapus_tanggal",
                            type="secondary"
                        ):

                            if not yakin_hapus_tanggal:
                                st.error(
                                    "Centang konfirmasi terlebih dahulu."
                                )

                            else:
                                waktu_backup = pd.Timestamp.now().strftime("%Y%m%d_%H%M%S")
                                nama_backup = (
                                    f"Backup_Laporan_{pilihan_bulan_tanggal}"
                                    f"_sebelum_hapus_tanggal_{tanggal_dihapus}_{waktu_backup}.xlsx"
                                )
                                drive_upload_bytes(
                                    nama_backup,
                                    drive_download_bytes(file_tanggal_hapus["id"])
                                )

                                tanggal_arsip = (
                                    data_tanggal_hapus["Date"]
                                    .dt.strftime("%Y-%m-%d")
                                )

                                data_setelah_hapus = (
                                    data_tanggal_hapus.loc[
                                        tanggal_arsip != tanggal_dihapus
                                    ].copy()
                                )

                                drive_upload_bytes(
                                    file_tanggal_hapus["name"],
                                    excel_bytes(data_setelah_hapus),
                                    file_tanggal_hapus["id"]
                                )

                                st.cache_data.clear()

                                st.success(
                                    f"Berhasil menghapus {jumlah_target} "
                                    f"baris pada tanggal {tanggal_dihapus}."
                                )

                                st.info(
                                    f"Backup tersimpan: {nama_backup}"
                                )

                                st.rerun()

            except Exception as e:
                st.error(
                    f"Gagal memproses penghapusan tanggal: {e}"
                )

        # --------------------------------------
        # B. HAPUS SELURUH ARSIP BULANAN
        # --------------------------------------
        with st.expander("Hapus Seluruh Arsip Bulanan"):

            pilihan_arsip_bulanan = st.selectbox(
                "Pilih arsip bulanan yang akan dihapus",
                [
                    f["name"].replace("Laporan_Produksi_", "").replace(".xlsx", "")
                    for f in daftar_arsip_hapus
                ],
                key="hapus_pilih_arsip_bulanan"
            )

            file_arsip_bulanan = drive_find_file(
                f"Laporan_Produksi_{pilihan_arsip_bulanan}.xlsx"
            )

            st.warning(
                f"Seluruh data arsip bulan "
                f"{pilihan_arsip_bulanan} akan dihapus."
            )

            yakin_hapus_bulanan = st.checkbox(
                "Saya benar-benar yakin ingin menghapus "
                "seluruh arsip bulan ini.",
                key="konfirmasi_hapus_bulanan"
            )

            if st.button(
                "Hapus Seluruh Arsip Bulanan",
                key="tombol_hapus_bulanan",
                type="secondary"
            ):

                if not yakin_hapus_bulanan:
                    st.error(
                        "Centang konfirmasi terlebih dahulu."
                    )

                elif not file_arsip_bulanan:
                    st.error("File arsip tidak ditemukan.")

                else:
                    waktu_backup = pd.Timestamp.now().strftime("%Y%m%d_%H%M%S")
                    nama_backup = (
                        f"Backup_Laporan_{pilihan_arsip_bulanan}"
                        f"_sebelum_hapus_bulanan_{waktu_backup}.xlsx"
                    )
                    drive_upload_bytes(
                        nama_backup,
                        drive_download_bytes(file_arsip_bulanan["id"])
                    )
                    drive_delete_file(file_arsip_bulanan["id"])

                    st.cache_data.clear()

                    st.success(
                        f"Arsip bulan {pilihan_arsip_bulanan} "
                        "berhasil dihapus."
                    )

                    st.info(
                        f"Backup tersimpan: {nama_backup}"
                    )

                    st.rerun()


# 7. PILIH DATA BULAN
# ==========================================

else:

    if not arsip:
        st.title("TLM Production Monitoring")
        st.warning(
            "Belum ada arsip bulanan yang dapat dibaca. "
            "Silakan buka menu Upload Data Produksi."
        )

    else:

        bulan_pilihan = st.sidebar.selectbox(
            "Pilih Periode",
            bulan_tersedia,
            index=len(bulan_tersedia) - 1
        )

        df = arsip[bulan_pilihan].copy()

        # Grup Shift hanya dihitung pada menu yang benar-benar memerlukannya.
        # Perhitungan vektor jauh lebih cepat daripada df.apply(axis=1).
        menu_perlu_grup_shift = {
            "Dashboard Utama",
            "Monitoring Shift",
            "Deteksi Masalah Produksi",
            "Laporan & Ekspor",
            "Data Mentah"
        }
        if menu in menu_perlu_grup_shift:
            df = tambahkan_grup_shift_cepat(df)



        # ======================================
        # 8. DASHBOARD UTAMA
        # ======================================

        if menu == "Dashboard Utama":

            st.title("🏭 TLM Production Dashboard")
            st.markdown("""
                <style>
                [data-testid="stMetricValue"] {
                    color: #1E3A8A !important;
                    font-weight: 700 !important;
                }

                [data-testid="stMetricLabel"] {
                    color: #334155 !important;
                    font-weight: 600 !important;
                }

                [data-testid="stMetricDelta"] {
                    color: #166534 !important;
                }
                </style>
            """, unsafe_allow_html=True)

            st.caption(
                f"Ringkasan produksi periode {bulan_pilihan}"
            )

            total_produksi = df["Produksi"].sum()
            jumlah_data = len(df)

            jumlah_mesin = (
                df["Loom No."].nunique()
                if "Loom No." in df.columns else 0
            )

            jumlah_hari = df["Date"].dt.date.nunique()

            # Rata-rata efisiensi loom pada bulan yang dipilih
            if "Efficiency of loom" in df.columns:
                data_efisiensi = pd.to_numeric(
                    df["Efficiency of loom"],
                    errors="coerce"
                )
                rata_efisiensi = data_efisiensi.mean()
            else:
                rata_efisiensi = float("nan")

            teks_efisiensi = (
                f"{rata_efisiensi:.2f}%".replace(".", ",")
                if pd.notna(rata_efisiensi) else "-"
            )

            c1, c2, c3, c4 = st.columns(4)

            c1.metric("Jumlah Mesin", format_angka_id(jumlah_mesin))
            c2.metric("Total Produksi", format_angka_id(total_produksi))
            c3.metric("Rata-rata Efisiensi Bulanan", teks_efisiensi)
            c4.metric("Hari Tercatat", format_angka_id(jumlah_hari))

            st.divider()

            awal_bulan = pd.Timestamp(
                f"{bulan_pilihan}-01"
            )

            tanggal_lengkap = pd.date_range(
                start=awal_bulan,
                end=awal_bulan + pd.offsets.MonthEnd(0),
                freq="D"
            )

            harian = (
                df.assign(Tanggal=df["Date"].dt.normalize())
                .groupby("Tanggal")["Produksi"]
                .sum()
                .reindex(tanggal_lengkap, fill_value=0)
                .rename("Produksi")
                .reset_index()
                .rename(columns={"index": "Tanggal"})
            )

            # Grafik tren produksi ditampilkan penuh
            st.subheader("Tren Produksi Harian")

            fig = px.line(
                harian,
                x="Tanggal",
                y="Produksi",
                markers=True,
                title="Total Produksi per Hari",
                labels={
                    "Tanggal": "Tanggal",
                    "Produksi": "Total Produksi"
                }
            )

            fig.update_traces(
                mode="lines+markers+text",
                text=harian["Produksi"].apply(
                    lambda x: format_angka_id(x)
                ),
                textposition="top center",
                textfont=dict(size=10, color="black"),
                hovertemplate=(
                    "Tanggal: %{x}<br>"
                    "Total Produksi: %{y:,.0f}"
                    "<extra></extra>"
                )
            )

            # Pengaturan label angka khusus grafik garis
            fig.update_traces(
                mode="lines+markers+text",
                texttemplate="%{text}",
                textposition="top center",
                textfont=dict(size=9, color="black"),
                selector={"type": "scatter"}
            )

            fig = atur_tanggal_grafik_bulanan(
                fig, bulan_pilihan
            )

            fig.update_layout(
                xaxis_title="Tanggal",
                yaxis_title="Total Produksi",
                hovermode="x unified"
            )

            tampilkan_grafik_produksi(
                fig,
                use_container_width=True
            )

            # 10 Mesin Teratas diletakkan di bawah grafik tren
            st.subheader("10 Mesin Teratas")

            if "Loom No." in df.columns:
                mesin = df.groupby(
                    "Loom No."
                )["Produksi"].sum().nlargest(10).reset_index()

                fig = px.bar(
                    mesin,
                    x="Loom No.",
                    y="Produksi"
                )

                tampilkan_grafik_produksi(
                    fig,
                    use_container_width=True
                )

            st.subheader("Data Produksi Terbaru")

            data_terbaru = df.copy()

            if "Date" in data_terbaru.columns:
                data_terbaru["Date"] = pd.to_datetime(
                    data_terbaru["Date"], errors="coerce"
                )
                data_terbaru = data_terbaru.sort_values(
                    "Date", ascending=False
                )

            data_terbaru = data_terbaru.head(10).copy()
            # PATCH HAPUS KOLOM NO URUT DASHBOARD
            kolom_no_urut = [
                kolom for kolom in data_terbaru.columns
                if str(kolom).strip().lower().replace(".", "").replace("_", " ")
                in ["no urut", "nomor urut"]
            ]
            data_terbaru = data_terbaru.drop(
                columns=kolom_no_urut,
                errors="ignore"
            )


            kolom_identitas = [
                "Date", "Loom No.", "Shift No.", "Jenis mc",
                "Jenis MC", "Kode Produksi", "Grup Shift"
            ]

            kolom_hapus = []

            for kolom in data_terbaru.columns:
                if kolom in kolom_identitas:
                    continue

                nilai = data_terbaru[kolom].copy()
                teks = nilai.astype(str).str.strip().str.lower()

                kosong = (
                    nilai.isna()
                    | teks.isin(["", "-", "--", "nan", "none", "null", "nat"])
                )

                angka = pd.to_numeric(nilai, errors="coerce")
                nol = angka.eq(0)

                tidak_berisi = kosong | nol
                jumlah_berisi = (~tidak_berisi).sum()
                persentase_berisi = (
                    jumlah_berisi / len(data_terbaru)
                    if len(data_terbaru) > 0 else 0
                )

                if persentase_berisi <= 0.50:
                    kolom_hapus.append(kolom)

            kolom_hapus += [
                kolom for kolom in
                ["Produksi_cek", "No. Urut", "No Urut", "index"]
                if kolom in data_terbaru.columns
            ]

            data_terbaru = data_terbaru.drop(
                columns=list(set(kolom_hapus)),
                errors="ignore"
            )

            tampilkan_tabel_produksi(data_terbaru, hide_index=True)

        # 9. ARSIP BULANAN
        # ======================================

        elif menu == "Arsip Bulanan":

            st.title("Arsip Laporan Bulanan")

            daftar = []

            for bulan, data in arsip.items():
                daftar.append({
                    "Bulan": bulan,
                    "Total Produksi": data["Produksi"].sum(),
                    "Jumlah Mesin": (
                        data["Loom No."].nunique()
                        if "Loom No." in data.columns else 0
                    )
                })

            tampilkan_tabel_produksi(
                pd.DataFrame(daftar),
                use_container_width=True,
                hide_index=True
            )

            st.info(
                "Arsip tersimpan di Google Drive dan dapat "
                "dibuka kembali melalui pilihan periode."
            )

        # ======================================
        # 10. PERBANDINGAN BULANAN
        # ======================================

        elif menu == "Perbandingan Bulanan":

            import json
            import os

            st.title("Perbandingan Produksi Bulanan")

            # Baca target produksi langsung dari Google Drive
            file_target = drive_find_file("target_produksi.json")
            if file_target:
                try:
                    target_bulanan = json.loads(
                        drive_download_bytes(file_target["id"]).decode("utf-8")
                    )
                except Exception:
                    target_bulanan = {}
            else:
                target_bulanan = {}

            daftar_bulan = sorted(arsip.keys())

            if daftar_bulan:

                st.subheader("Input Target Produksi Bulanan")

                bulan_input = st.selectbox(
                    "Pilih Bulan",
                    daftar_bulan,
                    key="pilih_bulan_target"
                )

                target_lama = target_bulanan.get(
                    bulan_input, 0
                )

                target_input = st.number_input(
                    "Target Produksi",
                    min_value=0.0,
                    value=float(target_lama),
                    step=1000.0,
                    key="input_target_produksi"
                )

                if st.button("Simpan Target", key="simpan_target"):
                    target_bulanan[bulan_input] = target_input

                    drive_upload_bytes(
                        "target_produksi.json",
                        json.dumps(target_bulanan, indent=4).encode("utf-8"),
                        file_target["id"] if file_target else None
                    )
                    st.cache_data.clear()

                    st.success(
                        f"Target produksi {bulan_input} berhasil disimpan."
                    )
                    st.rerun()

                # Susun tabel perbandingan
                hasil = []

                for bulan, data in arsip.items():

                    target = target_bulanan.get(bulan)

                    total = data["Produksi"].sum()

                    if target is not None and target > 0:
                        persentase = total / target * 100
                    else:
                        persentase = None

                    hasil.append({
                        "Bulan": bulan,
                        "Target Produksi": target,
                        "Total Produksi": total,
                        "Persentase Keberhasilan": persentase
                    })

                perbandingan = pd.DataFrame(hasil)
                perbandingan = perbandingan.sort_values("Bulan")


                st.subheader("Rekap Perbandingan Produksi")

                tampilkan_tabel_produksi(
                    perbandingan,
                    use_container_width=True,
                    hide_index=True,
                    column_config={
                        "Target Produksi": st.column_config.NumberColumn(
                            format="localized"
                        ),
                        "Total Produksi": st.column_config.NumberColumn(
                            format="localized"
                        ),
                        "Persentase Keberhasilan": st.column_config.NumberColumn(
                            format="%.2f%%"
                        )
                    }
                )

                fig = px.line(
                    perbandingan,
                    x="Bulan",
                    y="Total Produksi",
                    markers=True,
                    title="Tren Produksi Antarbulan"
                )

                tampilkan_grafik_produksi(
                    fig,
                    use_container_width=True
                )

            else:
                st.warning("Belum ada arsip produksi bulanan.")

        # ======================================
        # 11. MONITORING MESIN
        # ======================================

        elif menu == "Monitoring Mesin":

            st.title("Monitoring Produktivitas Mesin")

            kolom_wajib = ["Loom No.", "Kode Produksi", "Produksi", "Date"]

            if not all(kolom in df.columns for kolom in kolom_wajib):
                st.error(
                    "Kolom yang dibutuhkan tidak lengkap. "
                    "Pastikan Loom No., Kode Produksi, Produksi, dan Date tersedia."
                )
            else:
                data_mesin = df.copy()

                data_mesin["Kode Produksi"] = (
                    data_mesin["Kode Produksi"]
                    .fillna("Tidak diketahui")
                    .astype(str)
                )

                mesin = data_mesin.groupby(
                    ["Loom No.", "Kode Produksi"],
                    dropna=False
                ).agg(
                    Total_Produksi=("Produksi", "sum"),
                    Hari_Aktif=(
                        "Date",
                        lambda x: x.dt.date.nunique()
                    )
                ).reset_index()

                mesin["Rata-rata Produksi per Hari"] = (
                    mesin["Total_Produksi"] /
                    mesin["Hari_Aktif"].replace(0, pd.NA)
                )

                mesin = mesin.sort_values(
                    "Total_Produksi",
                    ascending=False
                )

                tampilkan_tabel_produksi(
                    mesin,
                    use_container_width=True,
                    hide_index=True
                )

                mesin_grafik = mesin.head(15).copy()
                mesin_grafik["Mesin - Kode Produksi"] = (
                    mesin_grafik["Loom No."].astype(str)
                    + " - "
                    + mesin_grafik["Kode Produksi"].astype(str)
                )

                fig = px.bar(
                    mesin_grafik,
                    x="Mesin - Kode Produksi",
                    y="Total_Produksi",
                    title="15 Kombinasi Mesin dan Kode Produksi Tertinggi",
                    labels={
                        "Mesin - Kode Produksi": "Mesin - Kode Produksi",
                        "Total_Produksi": "Total Produksi"
                    }
                )

                tampilkan_grafik_produksi(
                    fig,
                    use_container_width=True
                )

        # 12. MONITORING SHIFT
        # ======================================

        elif menu == "Monitoring Shift":

            st.title("Monitoring Produksi per Grup Shift")

            kolom_wajib = ["Grup Shift", "Produksi", "Date"]

            if not all(kolom in df.columns for kolom in kolom_wajib):
                st.error(
                    "Kolom Grup Shift, Produksi, atau Date belum tersedia. "
                    "Periksa data dan pemetaan Grup Shift."
                )
            else:
                data_shift = df.copy()

                data_shift["Date"] = pd.to_datetime(
                    data_shift["Date"],
                    errors="coerce"
                )

                data_shift["Produksi"] = pd.to_numeric(
                    data_shift["Produksi"],
                    errors="coerce"
                )

                hasil = data_shift.groupby(
                    "Grup Shift",
                    dropna=False
                ).agg(
                    Produksi_Total=("Produksi", "sum"),
                    Hari_Aktif=(
                        "Date",
                        lambda x: x.dt.date.nunique()
                    )
                ).reset_index()

                hasil["Rata-rata Produksi per Hari"] = (
                    hasil["Produksi_Total"] /
                    hasil["Hari_Aktif"].replace(0, pd.NA)
                )

                urutan = {
                    "Grup Shift A": 1,
                    "Grup Shift B": 2,
                    "Grup Shift C": 3
                }

                hasil["_urutan"] = (
                    hasil["Grup Shift"].map(urutan).fillna(99)
                )

                hasil = (
                    hasil.sort_values("_urutan")
                    .drop(columns="_urutan")
                    .rename(columns={
                        "Produksi_Total": "Produksi Total",
                        "Hari_Aktif": "Hari Aktif"
                    })
                )

                tampilkan_tabel_produksi(
                    hasil,
                    use_container_width=True,
                    hide_index=True
                )

                fig = px.bar(
                    hasil,
                    x="Grup Shift",
                    y="Produksi Total",
                    title="Total Produksi per Grup Shift",
                    labels={
                        "Grup Shift": "Grup Shift",
                        "Produksi Total": "Produksi Total"
                    }
                )

                tampilkan_grafik_produksi(
                    fig,
                    use_container_width=True
                )

        elif menu == "Deteksi Masalah Produksi":

            st.title("Deteksi Masalah Produksi")
            st.caption(
                "Identifikasi indikasi gangguan berdasarkan data stop mesin."
            )

            kolom_wajib = [
                "Date", "Loom No.", "Produksi",
                "warp stop times", "warp stop minutes",
                "filling stop times", "filling stop minutes",
                "total stop times", "total stop minutes"
            ]

            kolom_hilang = [
                kolom for kolom in kolom_wajib
                if kolom not in df.columns
            ]

            if kolom_hilang:
                st.error(
                    "Kolom data tidak tersedia: "
                    + ", ".join(kolom_hilang)
                )
            else:
                diagnosis = deteksi_masalah_produksi(df)

                if diagnosis.empty:
                    st.success(
                        "Tidak ditemukan indikasi masalah pada periode ini."
                    )
                else:
                    diagnosis["Tanggal"] = pd.to_datetime(
                        diagnosis["Tanggal"], errors="coerce"
                    )

                    tanggal_min = diagnosis["Tanggal"].min().date()
                    tanggal_max = diagnosis["Tanggal"].max().date()

                    st.subheader("Filter Diagnosis")

                    rentang = st.date_input(
                        "Pilih rentang tanggal",
                        value=(tanggal_min, tanggal_max),
                        min_value=tanggal_min,
                        max_value=tanggal_max,
                        key="filter_tanggal_diagnosis"
                    )

                    pilihan_grup = [
                        "Semua Grup Shift",
                        "Grup Shift A",
                        "Grup Shift B",
                        "Grup Shift C"
                    ]

                    grup_pilihan = st.selectbox(
                        "Pilih Grup Shift",
                        pilihan_grup,
                        key="filter_grup_diagnosis"
                    )

                    if isinstance(rentang, (tuple, list)) and len(rentang) == 2:
                        awal, akhir = rentang

                        tampil = diagnosis[
                            diagnosis["Tanggal"].dt.date.between(
                                awal, akhir
                            )
                        ].copy()
                    else:
                        tampil = diagnosis.copy()

                    if grup_pilihan != "Semua Grup Shift":
                        tampil = tampil[
                            tampil["Grup Shift"] == grup_pilihan
                        ]

                    st.divider()

                    c1, c2, c3 = st.columns(3)

                    c1.metric(
                        "Catatan Terindikasi",
                        format_angka_id(len(tampil))
                    )

                    c2.metric(
                        "Mesin Unik",
                        format_angka_id(tampil["Mesin"].nunique())
                    )

                    c3.metric(
                        "Grup Shift",
                        grup_pilihan
                    )

                    st.subheader("Ringkasan Jenis Masalah")

                    jenis_masalah = [
                        "Indikasi gangguan lusi",
                        "Indikasi gangguan pakan",
                        "Total berhenti mesin tinggi",
                        "Perlu pemeriksaan data"
                    ]

                    for nama in jenis_masalah:
                        jumlah = tampil[
                            "Masalah Terdeteksi"
                        ].str.contains(
                            nama, regex=False, na=False
                        ).sum()

                        st.write(f"**{nama}:** {jumlah:,} catatan")

                    st.subheader("Daftar Mesin yang Perlu Diperiksa")

                    if tampil.empty:
                        st.info(
                            "Tidak ada indikasi pada filter yang dipilih."
                        )
                    else:
                        tampil = tampil.sort_values(
                            ["Tanggal", "Grup Shift", "Mesin"]
                        )

                        with st.container():
                            st.markdown(
                                """
                                <style>
                                [data-testid="stDataFrame"] {
                                    color: #172b4d !important;
                                }
                                [data-testid="stDataFrame"] * {
                                    color: #172b4d !important;
                                }
                                </style>
                                """,
                                unsafe_allow_html=True
                            )

                            # Kolom Status disembunyikan dari tampilan tabel saja
                            tampil_tabel = tampil.drop(
                                columns=["Status"],
                                errors="ignore"
                            )

                            tampilkan_tabel_produksi(
                                tampil_tabel,
                                use_container_width=True,
                                hide_index=True
                            )

                        csv = tampil.to_csv(
                            index=False
                        ).encode("utf-8-sig")

                        st.download_button(
                            "Unduh Hasil Diagnosis (CSV)",
                            data=csv,
                            file_name="hasil_diagnosis_produksi.csv",
                            mime="text/csv"
                        )

                    st.caption(
                        "Ambang deteksi menggunakan persentil 90 data "
                        "November 2026. Hasil merupakan indikasi awal, "
                        "bukan kepastian kerusakan. Konfirmasikan kepada operator."
                    )

        elif menu == "Analisis Produksi":

            st.title("Analisis Jenis Mesin dan Kode Produksi")

            kolom_wajib = [
                "Jenis mc", "Kode Produksi",
                "Loom No.", "Date", "Produksi"
            ]

            kolom_tidak_ada = [
                kolom for kolom in kolom_wajib
                if kolom not in df.columns
            ]

            if kolom_tidak_ada:
                st.error(
                    "Kolom berikut belum tersedia: "
                    + ", ".join(kolom_tidak_ada)
                )
            else:
                analisis = df.copy()

                # Sumber efisiensi: Efficiency of loom
                # Jika tidak tersedia, nilai dibiarkan kosong.
                if "Efficiency of loom" not in analisis.columns:
                    analisis["Efficiency of loom"] = float("nan")

                analisis["Efficiency of loom"] = pd.to_numeric(
                    analisis["Efficiency of loom"],
                    errors="coerce"
                )

                analisis["Date"] = pd.to_datetime(
                    analisis["Date"], errors="coerce"
                )
                analisis["Produksi"] = pd.to_numeric(
                    analisis["Produksi"], errors="coerce"
                )

                analisis = analisis.dropna(
                    subset=["Date", "Produksi"]
                ).copy()

                analisis["Tanggal"] = analisis["Date"].dt.normalize()

                analisis["Jenis mc"] = (
                    analisis["Jenis mc"]
                    .fillna("Tidak diketahui")
                    .astype(str)
                )
                analisis["Kode Produksi"] = (
                    analisis["Kode Produksi"]
                    .fillna("Tidak diketahui")
                    .astype(str)
                )

                # Pisahkan data valid untuk masing-masing rekap.
                # Kategori KOSONG tidak ditampilkan dalam analisis.
                analisis_jenis = analisis[
                    analisis["Jenis mc"].str.strip().str.upper() != "KOSONG"
                ].copy()

                analisis_kode = analisis[
                    analisis["Kode Produksi"].str.strip().str.upper() != "KOSONG"
                ].copy()

                # -------------------------------------------------
                # A. PRODUKSI BERDASARKAN JENIS MESIN
                # -------------------------------------------------
                st.subheader("Produksi Berdasarkan Jenis Mesin")

                if analisis_jenis.empty:
                    st.info("Belum ada data jenis mesin yang valid untuk dianalisis.")
                else:
                    jenis_rekap = analisis_jenis.groupby(
                        "Jenis mc", dropna=False
                    ).agg(
                        Hari_Aktif=("Tanggal", "nunique"),
                        Produksi_Total=("Produksi", "sum"),
                        Jumlah_Mesin=("Loom No.", "nunique"),
                        Efisiensi=("Efficiency of loom", "mean")
                    ).reset_index()

                    # Tampilkan hanya jenis mesin yang memiliki produksi.
                    jenis_rekap = jenis_rekap[
                        pd.to_numeric(
                            jenis_rekap["Produksi_Total"],
                            errors="coerce"
                        ).fillna(0) > 0
                    ].copy()

                    jenis_rekap["Produksi/Hari"] = (
                        jenis_rekap["Produksi_Total"]
                        / jenis_rekap["Hari_Aktif"].replace(0, 1)
                    )

                    penyebut = (
                        jenis_rekap["Hari_Aktif"]
                        * jenis_rekap["Jumlah_Mesin"]
                    ).replace(0, 1)

                    jenis_rekap["Rata-rata/Hari"] = (
                        jenis_rekap["Produksi_Total"] / penyebut
                    )

                    jenis_rekap = jenis_rekap.rename(columns={
                        "Hari_Aktif": "Hari Aktif",
                        "Produksi_Total": "Produksi Total",
                        "Jumlah_Mesin": "Jumlah Mesin"
                    })

                    kolom_jenis = [
                        "Jenis mc",
                        "Hari Aktif",
                        "Produksi Total",
                        "Produksi/Hari",
                        "Jumlah Mesin",
                        "Rata-rata/Hari",
                        "Efisiensi"
                    ]

                    jenis_tampil = jenis_rekap[kolom_jenis].copy()

                    kolom_bulat = [
                        "Hari Aktif",
                        "Produksi Total",
                        "Produksi/Hari",
                        "Jumlah Mesin",
                        "Rata-rata/Hari"
                    ]

                    for kolom in kolom_bulat:
                        jenis_tampil[kolom] = (
                            pd.to_numeric(
                                jenis_tampil[kolom], errors="coerce"
                            ).fillna(0).round(0).astype("int64")
                        )

                    jenis_tampil["Efisiensi"] = (
                        pd.to_numeric(
                            jenis_tampil["Efisiensi"],
                            errors="coerce"
                        ).map(
                            lambda x: f"{x:.2f}".replace(".", ",")
                            if pd.notna(x) else ""
                        )
                    )

                    jenis_tampil = jenis_tampil.sort_values(
                        "Produksi Total", ascending=False
                    )

                    tampilkan_tabel_produksi(
                        jenis_tampil,
                        use_container_width=True,
                        hide_index=True
                    )

                    fig_jenis = px.bar(
                        jenis_tampil,
                        x="Jenis mc",
                        y="Produksi Total",
                        text="Produksi Total",
                        title="Total Produksi Berdasarkan Jenis Mesin"
                    )

                    tampilkan_grafik_produksi(
                        fig_jenis,
                        use_container_width=True
                    )

                # -------------------------------------------------
                # B. PRODUKSI BERDASARKAN KODE PRODUKSI
                # -------------------------------------------------
                st.subheader("Produksi Berdasarkan Kode")

                if analisis_kode.empty:
                    st.info("Belum ada data kode produksi yang valid untuk dianalisis.")
                else:
                    kode_rekap = analisis_kode.groupby(
                        "Kode Produksi", dropna=False
                    ).agg(
                        Jumlah_Mesin=("Loom No.", "nunique"),
                        Jumlah_Hari_Aktif=("Tanggal", "nunique"),
                        Produksi_Total=("Produksi", "sum"),
                        Efisiensi=("Efficiency of loom", "mean")
                    ).reset_index()

                    kode_rekap["Produksi/Hari"] = (
                        kode_rekap["Produksi_Total"]
                        / kode_rekap["Jumlah_Hari_Aktif"].replace(0, 1)
                    )

                    kode_rekap = kode_rekap.rename(columns={
                        "Jumlah_Mesin": "Jumlah Mesin",
                        "Jumlah_Hari_Aktif": "Jumlah Hari Aktif",
                        "Produksi_Total": "Produksi Total"
                    })

                    kolom_kode = [
                        "Kode Produksi",
                        "Jumlah Mesin",
                        "Jumlah Hari Aktif",
                        "Produksi Total",
                        "Produksi/Hari",
                        "Efisiensi"
                    ]

                    kode_tampil = kode_rekap[kolom_kode].copy()

                    for kolom in [
                        "Jumlah Mesin",
                        "Jumlah Hari Aktif",
                        "Produksi Total",
                        "Produksi/Hari"
                    ]:
                        kode_tampil[kolom] = (
                            pd.to_numeric(
                                kode_tampil[kolom], errors="coerce"
                            ).fillna(0).round(0).astype("int64")
                        )

                    kode_tampil["Efisiensi"] = (
                        pd.to_numeric(
                            kode_tampil["Efisiensi"],
                            errors="coerce"
                        ).map(
                            lambda x: f"{x:.2f}".replace(".", ",")
                            if pd.notna(x) else ""
                        )
                    )

                    kode_tampil = kode_tampil.sort_values(
                        "Produksi Total", ascending=False
                    ).head(15)

                    tampilkan_tabel_produksi(
                        kode_tampil,
                        use_container_width=True,
                        hide_index=True
                    )

                    fig_kode = px.bar(
                        kode_tampil,
                        x="Kode Produksi",
                        y="Produksi Total",
                        text="Produksi Total",
                        title="Total Produksi Berdasarkan Kode Produksi"
                    )

                    tampilkan_grafik_produksi(
                        fig_kode,
                        use_container_width=True
                    )

        elif menu == "Produksi Harian":

            st.title("Laporan Produksi Harian")

            awal_bulan = pd.Timestamp(
                f"{bulan_pilihan}-01"
            )

            tanggal_lengkap = pd.date_range(
                start=awal_bulan,
                end=awal_bulan + pd.offsets.MonthEnd(0),
                freq="D"
            )

            data_harian = df.copy()

            if "Efficiency of loom" not in data_harian.columns:
                data_harian["Efficiency of loom"] = float("nan")

            data_harian["Efficiency of loom"] = pd.to_numeric(
                data_harian["Efficiency of loom"],
                errors="coerce"
            )

            harian = (
                data_harian.assign(
                    Tanggal=data_harian["Date"].dt.normalize()
                )
                .groupby("Tanggal")
                .agg(
                    Total_Produksi=("Produksi", "sum"),
                    Efisiensi_Harian=("Efficiency of loom", "mean")
                )
                .reindex(tanggal_lengkap)
                .reset_index()
            )

            harian.columns = [
                "Tanggal",
                "Total Produksi",
                "Efisiensi Harian"
            ]

            # Produksi pada tanggal tanpa data tetap 0.
            # Efisiensi tanpa sumber data tetap kosong.
            harian["Total Produksi"] = (
                harian["Total Produksi"].fillna(0)
            )

            harian["Efisiensi Harian"] = (
                pd.to_numeric(
                    harian["Efisiensi Harian"],
                    errors="coerce"
                ).map(
                    lambda x: f"{x:.2f}".replace(".", ",")
                    if pd.notna(x) else ""
                )
            )

            harian = harian.sort_values("Tanggal")

            harian["Akumulasi Produksi"] = (
                harian["Total Produksi"].cumsum()
            )

            # Susunan kolom tabel Produksi Harian
            harian = harian[
                [
                    "Tanggal",
                    "Total Produksi",
                    "Akumulasi Produksi",
                    "Efisiensi Harian"
                ]
            ]

            tampilkan_tabel_produksi(
                harian,
                use_container_width=True,
                hide_index=True
            )

            # Grafik produksi harian dan efisiensi harian
            import plotly.graph_objects as go

            fig = go.Figure()

            # Batang: total produksi
            fig.add_trace(
                go.Bar(
                    x=harian["Tanggal"],
                    y=harian["Total Produksi"],
                    name="Total Produksi",
                    text=harian["Total Produksi"],
                    texttemplate="%{y:,.0f}",
                    textposition="outside",
                    yaxis="y"
                )
            )

            # Garis: efisiensi harian
            efisiensi_grafik = pd.to_numeric(
                harian["Efisiensi Harian"].astype(str).str.replace(
                    ",", ".", regex=False
                ),
                errors="coerce"
            )

            fig.add_trace(
                go.Scatter(
                    x=harian["Tanggal"],
                    y=efisiensi_grafik,
                    name="Efisiensi Harian",
                    mode="lines+markers+text",
                    text=[
                        f"{nilai:.2f}%"
                        if pd.notna(nilai) else ""
                        for nilai in efisiensi_grafik
                    ],
                    textposition="top center",
                    textfont=dict(color="white", size=10),
                    cliponaxis=False,
                    yaxis="y2",
                    connectgaps=False
                )
            )

            fig.update_layout(
                title="Total Produksi dan Efisiensi Harian",
                xaxis_title="Tanggal",
                yaxis=dict(
                    title="Total Produksi",
                    separatethousands=True
                ),
                yaxis2=dict(
                    title="Efisiensi (%)",
                    overlaying="y",
                    side="right",
                    ticksuffix="%",
                    range=[0, 200]
                ),
                legend=dict(
                    orientation="h",
                    yanchor="bottom",
                    y=1.02,
                    xanchor="center",
                    x=0.5
                )
            )

            fig = atur_tanggal_grafik_bulanan(
                fig, bulan_pilihan
            )

            tampilkan_grafik_produksi(
                fig, use_container_width=True
            )

        # ======================================
        # 15. LAPORAN DAN EKSPOR
        # ======================================

        elif menu == "Laporan & Ekspor":

            st.title("Laporan dan Ekspor")

            st.write(
                f"Periode laporan: {bulan_pilihan}"
            )

            excel = buat_laporan_rekap_excel(df)

            st.download_button(
                "⬇️ Unduh Laporan Rekap Produksi Excel",
                data=excel,
                file_name=f"Laporan_Rekap_TLM_{bulan_pilihan}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
            )

            st.success(
                "Laporan rekap Excel dengan 6 sheet siap diunduh."
            )

        # ======================================
        # 16. DATA MENTAH
        # ======================================

        elif menu == "Data Mentah":

            st.title("Data Mentah Produksi")

            hasil = df.copy()

            if "Loom No." in hasil.columns:
                pilihan_mesin = st.selectbox(
                    "Filter Mesin",
                    ["Semua"] + sorted(
                        hasil["Loom No."].dropna()
                        .astype(str).unique().tolist()
                    )
                )

                if pilihan_mesin != "Semua":
                    hasil = hasil[
                        hasil["Loom No."].astype(str)
                        == pilihan_mesin
                    ]

            if "Grup Shift" in hasil.columns:
                pilihan_shift = st.selectbox(
                    "Filter Grup Shift",
                    [
                        "Semua Grup Shift",
                        "Grup Shift A",
                        "Grup Shift B",
                        "Grup Shift C"
                    ]
                )

                if pilihan_shift != "Semua Grup Shift":
                    hasil = hasil[
                        hasil["Grup Shift"] == pilihan_shift
                    ]

            # Kolom internal tidak ditampilkan pada Data Mentah
            kolom_hapus = [
                kolom for kolom in ["Shift No.", "No. Urut"]
                if kolom in hasil.columns
            ]

            if kolom_hapus:
                hasil = hasil.drop(columns=kolom_hapus)

            st.write("Jumlah data ditemukan:", len(hasil))

            tampilkan_tabel_produksi(
                hasil.reset_index(drop=True),
                use_container_width=True,
                hide_index=True
            )

            st.download_button(
                "Unduh Data Hasil Filter",
                data=buat_excel(hasil),
                file_name=f"Data_Filter_{bulan_pilihan}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
            )

st.sidebar.divider()
st.sidebar.caption("TLM Production Monitoring")
st.sidebar.caption("Internal Production Dashboard")
