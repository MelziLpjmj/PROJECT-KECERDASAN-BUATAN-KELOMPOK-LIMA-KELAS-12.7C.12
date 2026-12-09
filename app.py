import streamlit as st
import csv
import io
import math
from datetime import date, datetime
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill, Alignment

# =========================================================
# SISTEM PAKAR PERSEDIAAN PT. X
# Metode: Forward Chaining
# Input: Penjualan 6 bulan terakhir + stok saat ini
# Tidak menggunakan pandas.
# =========================================================

st.set_page_config(
    page_title="Sistem Pakar Persediaan PT. X",
    page_icon="🤖",
    layout="wide"
)

BULAN_ANALISIS = 6


# =========================================================
# 1. FUNGSI DASAR
# =========================================================

def teks(nilai):
    return str(nilai).strip() if nilai is not None else ""


def angka(nilai):
    if nilai is None or teks(nilai) == "":
        return 0.0
    if isinstance(nilai, (int, float)):
        return float(nilai)

    nilai = teks(nilai).replace(" ", "")
    if "," in nilai and "." in nilai:
        if nilai.rfind(",") > nilai.rfind("."):
            nilai = nilai.replace(".", "").replace(",", ".")
        else:
            nilai = nilai.replace(",", "")
    elif "," in nilai:
        nilai = nilai.replace(",", ".")
    return float(nilai)


def parse_tanggal(nilai):
    if isinstance(nilai, datetime):
        return nilai.date()
    if isinstance(nilai, date):
        return nilai

    nilai = teks(nilai)
    if not nilai:
        return None

    format_tanggal = [
        "%Y-%m-%d", "%d-%m-%Y", "%d/%m/%Y",
        "%Y/%m/%d", "%m/%d/%Y", "%d.%m.%Y"
    ]
    for fmt in format_tanggal:
        try:
            return datetime.strptime(nilai[:10], fmt).date()
        except ValueError:
            continue

    # Fallback untuk format tanggal lain yang umum.
    try:
        return datetime.fromisoformat(nilai[:10]).date()
    except ValueError:
        return None


def normalisasi_header(nilai):
    return teks(nilai).lower().replace("_", " ").strip()


def cari_kolom(header, pilihan, wajib=True):
    for nama in pilihan:
        if nama in header:
            return header.index(nama)
    if wajib:
        raise ValueError(
            "Kolom tidak ditemukan. Dibutuhkan salah satu dari: "
            + ", ".join(pilihan)
        )
    return None


def baca_file_excel_atau_csv(file):
    nama = file.name.lower()

    if nama.endswith(".xlsx"):
        workbook = load_workbook(file, data_only=True, read_only=True)
        sheet = workbook.active
        semua_baris = list(sheet.iter_rows(values_only=True))
        workbook.close()
        return semua_baris

    if nama.endswith(".csv"):
        isi = file.getvalue()
        try:
            teks_file = isi.decode("utf-8-sig")
        except UnicodeDecodeError:
            teks_file = isi.decode("latin-1")

        contoh = teks_file[:4096]
        try:
            dialek = csv.Sniffer().sniff(contoh, delimiters=",;|\t")
        except csv.Error:
            dialek = csv.excel

        return list(csv.reader(io.StringIO(teks_file), dialek))

    raise ValueError("Format file harus Excel (.xlsx) atau CSV (.csv).")


def cari_header(data, kolom_penanda):
    for nomor, baris in enumerate(data):
        header = [normalisasi_header(x) for x in baris]
        if all(k in header for k in kolom_penanda):
            return nomor, header
    raise ValueError(
        "Baris judul kolom tidak ditemukan. Pastikan nama kolom sesuai template."
    )


# =========================================================
# 2. TEMPLATE EXCEL
# =========================================================

def format_template(sheet):
    for cell in sheet[1]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill(
            start_color="1769AA",
            end_color="1769AA",
            fill_type="solid"
        )
        cell.alignment = Alignment(horizontal="center")

    for kolom in sheet.columns:
        sheet.column_dimensions[kolom[0].column_letter].width = 24


def buat_template_stok():
    wb = Workbook()
    ws = wb.active
    ws.title = "Data Stok"
    ws.append(["SKU", "Nama Barang", "Kategori", "Stok"])
    ws.append(["SKU001", "Contoh Produk", "Skincare", 100])
    format_template(ws)
    output = io.BytesIO()
    wb.save(output)
    output.seek(0)
    return output


def buat_template_penjualan():
    wb = Workbook()
    ws = wb.active
    ws.title = "Data Penjualan"
    ws.append(["Tanggal", "SKU", "Nama Barang", "Qty", "Total Retur"])
    ws.append([date.today(), "SKU001", "Contoh Produk", 20, 2])
    ws["A2"].number_format = "yyyy-mm-dd"
    format_template(ws)
    output = io.BytesIO()
    wb.save(output)
    output.seek(0)
    return output


# =========================================================
# 3. IMPORT DATA STOK SAAT INI
# =========================================================

def proses_data_stok(file):
    data = baca_file_excel_atau_csv(file)
    nomor_header, header = cari_header(data, ["sku"])

    idx_sku = cari_kolom(header, ["sku", "kode barang", "kode produk"])
    idx_nama = cari_kolom(
        header, ["nama barang", "nama produk", "nama item"], wajib=False
    )
    idx_kategori = cari_kolom(
        header, ["kategori", "category"], wajib=False
    )
    idx_stok = cari_kolom(
        header, ["stok", "stock", "stok saat ini", "qty stok", "qty"]
    )

    hasil = []
    sku_terpakai = set()

    for nomor, baris in enumerate(data[nomor_header + 1:], start=nomor_header + 2):
        def ambil(index):
            return baris[index] if index is not None and index < len(baris) else ""

        sku = teks(ambil(idx_sku)).upper()
        nama = teks(ambil(idx_nama)) if idx_nama is not None else sku
        kategori = teks(ambil(idx_kategori)) if idx_kategori is not None else ""

        if not sku and not nama and teks(ambil(idx_stok)) == "":
            continue
        if not sku:
            raise ValueError(f"SKU kosong pada baris {nomor} data stok.")
        if sku in sku_terpakai:
            raise ValueError(f"SKU {sku} tercatat lebih dari satu kali pada data stok.")
        if not nama:
            nama = sku

        stok_float = angka(ambil(idx_stok))
        if stok_float < 0:
            raise ValueError(f"Stok SKU {sku} tidak boleh negatif.")
        if not stok_float.is_integer():
            raise ValueError(f"Stok SKU {sku} harus berupa bilangan bulat.")

        sku_terpakai.add(sku)
        hasil.append({
            "SKU": sku,
            "Nama Barang": nama,
            "Kategori": kategori,
            "Stok Saat Ini": int(stok_float)
        })

    if not hasil:
        raise ValueError("Tidak ada data stok yang dapat dibaca.")

    return hasil


# =========================================================
# 4. IMPORT DATA PENJUALAN 6 BULAN TERAKHIR
# =========================================================

def proses_data_penjualan(file):
    data = baca_file_excel_atau_csv(file)
    nomor_header, header = cari_header(data, ["sku"])

    idx_tanggal = cari_kolom(header, ["tanggal", "tgl", "date"])
    idx_sku = cari_kolom(header, ["sku", "kode barang", "kode produk"])
    idx_qty_bersih = cari_kolom(
        header,
        ["total barang fin", "total barang bersih", "qty bersih", "penjualan bersih"],
        wajib=False
    )
    idx_qty = cari_kolom(
        header, ["qty", "jumlah", "jumlah terjual"], wajib=False
    )
    idx_retur = cari_kolom(
        header, ["total retur", "qty retur", "jumlah retur", "retur"],
        wajib=False
    )

    if idx_qty_bersih is None and idx_qty is None:
        raise ValueError(
            "Kolom Qty atau Total Barang Fin tidak ditemukan pada data penjualan."
        )

    hasil = []
    tanggal_valid = []

    for nomor, baris in enumerate(data[nomor_header + 1:], start=nomor_header + 2):
        def ambil(index):
            return baris[index] if index is not None and index < len(baris) else ""

        sku = teks(ambil(idx_sku)).upper()
        tanggal = parse_tanggal(ambil(idx_tanggal))

        if not sku and teks(ambil(idx_tanggal)) == "":
            continue
        if not sku:
            raise ValueError(f"SKU kosong pada baris {nomor} data penjualan.")
        if tanggal is None:
            raise ValueError(f"Tanggal tidak valid pada baris {nomor} data penjualan.")

        if idx_qty_bersih is not None:
            penjualan_bersih = angka(ambil(idx_qty_bersih))
        else:
            penjualan_bersih = angka(ambil(idx_qty))
            if idx_retur is not None:
                penjualan_bersih -= angka(ambil(idx_retur))

        if penjualan_bersih < 0:
            raise ValueError(
                f"Penjualan bersih SKU {sku} pada baris {nomor} bernilai negatif. "
                "Periksa Qty dan retur."
            )

        hasil.append({
            "Tanggal": tanggal,
            "SKU": sku,
            "Penjualan Bersih": penjualan_bersih
        })
        tanggal_valid.append(tanggal)

    if not hasil:
        raise ValueError("Tidak ada data penjualan valid.")

    return hasil, min(tanggal_valid), max(tanggal_valid)


# =========================================================
# 5. MESIN INFERENSI SISTEM PAKAR - FORWARD CHAINING
# =========================================================

def jalankan_forward_chaining(data_stok, data_penjualan):
    total_penjualan_per_sku = {}

    for transaksi in data_penjualan:
        sku = transaksi["SKU"]
        total_penjualan_per_sku[sku] = (
            total_penjualan_per_sku.get(sku, 0)
            + transaksi["Penjualan Bersih"]
        )

    hasil = []

    for produk in data_stok:
        sku = produk["SKU"]
        stok = produk["Stok Saat Ini"]
        total_bersih = total_penjualan_per_sku.get(sku, 0)
        rata_rata = total_bersih / BULAN_ANALISIS
        kebutuhan_dua_bulan = rata_rata * 2

        # Fakta awal yang diketahui sistem
        fakta = {
            "stok_saat_ini": stok,
            "penjualan_bersih_6_bulan": total_bersih,
            "rata_rata_penjualan_bulanan": rata_rata
        }

        # Aturan produksi Forward Chaining R0-R4
        if fakta["penjualan_bersih_6_bulan"] == 0:
            kode = "R0"
            status = "Belum Ada Penjualan"
            rekomendasi = "Evaluasi penjualan produk"
            keterangan = "Tidak terdapat penjualan bersih selama 6 bulan terakhir."

        elif fakta["stok_saat_ini"] < fakta["rata_rata_penjualan_bulanan"]:
            kode = "R1"
            status = "Persediaan Kritis"
            rekomendasi = "Segera lakukan pemesanan"
            keterangan = "Stok saat ini lebih kecil dari rata-rata kebutuhan 1 bulan."

        elif fakta["stok_saat_ini"] == fakta["rata_rata_penjualan_bulanan"]:
            kode = "R2"
            status = "Perlu Pemesanan"
            rekomendasi = "Lakukan pemesanan"
            keterangan = "Stok saat ini sama dengan rata-rata kebutuhan 1 bulan."

        elif fakta["stok_saat_ini"] < kebutuhan_dua_bulan:
            kode = "R3"
            status = "Perlu Pemantauan"
            rekomendasi = "Pantau stok dan siapkan pemesanan"
            keterangan = "Stok lebih dari kebutuhan 1 bulan, tetapi belum mencapai kebutuhan 2 bulan."

        else:
            kode = "R4"
            status = "Persediaan Aman"
            rekomendasi = "Stok masih mencukupi"
            keterangan = "Stok saat ini mencukupi minimal kebutuhan 2 bulan."

        hasil.append({
            "SKU": sku,
            "Nama Barang": produk["Nama Barang"],
            "Kategori": produk["Kategori"],
            "Stok Saat Ini": stok,
            "Penjualan Bersih 6 Bulan": round(total_bersih, 2),
            "Rata-rata Penjualan/Bulan": round(rata_rata, 2),
            "Kebutuhan 2 Bulan": round(kebutuhan_dua_bulan, 2),
            "Kode Aturan": kode,
            "Status Persediaan": status,
            "Rekomendasi Sistem": rekomendasi,
            "Keterangan": keterangan
        })

    return hasil


# =========================================================
# 6. EXPORT HASIL KE EXCEL
# =========================================================

def export_hasil_excel(data):
    output = io.BytesIO()
    wb = Workbook()
    ws = wb.active
    ws.title = "Hasil Sistem Pakar"

    if not data:
        ws.append(["Belum ada hasil analisis"])
    else:
        kolom = list(data[0].keys())
        ws.append(kolom)
        for item in data:
            ws.append([item.get(k, "") for k in kolom])

    format_template(ws)
    wb.save(output)
    output.seek(0)
    return output


# =========================================================
# 7. TAMPILAN APLIKASI
# =========================================================

if "halaman_aplikasi" not in st.session_state:
    st.session_state["halaman_aplikasi"] = "input"
if "tampilkan_popup_selesai" not in st.session_state:
    st.session_state["tampilkan_popup_selesai"] = False

@st.dialog("Analisis selesai")
def popup_analisis_selesai():
    st.success("Hasil rekomendasi berhasil dibuat.")
    st.write("Klik OK untuk melihat hasil analisis persediaan produk.")
    if st.button("OK", type="primary", use_container_width=True, key="ok_popup_analisis"):
        st.session_state["tampilkan_popup_selesai"] = False
        st.rerun()

st.markdown("""
<style>
    @import url('https://fonts.googleapis.com/css2?family=DM+Sans:wght@400;500;600;700;800&display=swap');
    html, body, [class*="css"] { font-family: 'DM Sans', sans-serif; }
    .stApp { background: #f5f7fb; }
    .block-container { max-width: 1440px; padding-top: 2rem; padding-bottom: 3rem; }
    [data-testid="stHeader"] { background: rgba(245,247,251,.85); }
    .hero {
        background: linear-gradient(115deg, #142b45 0%, #1b4960 62%, #167d7f 100%);
        padding: 30px 34px; border-radius: 20px; color: white; margin-bottom: 22px;
        box-shadow: 0 12px 30px rgba(20,43,69,.13);
    }
    .hero-kicker { color: #a8d9d4; font-size: 12px; font-weight: 700; letter-spacing: 2px; text-transform: uppercase; }
    .hero h1 { color: white; font-size: clamp(25px, 3vw, 36px); margin: 8px 0 7px; font-weight: 800; }
    .hero p { color: #d7e5ec; margin: 0; font-size: 14px; }
    .hero-pill { display:inline-block; margin-top:18px; background:rgba(255,255,255,.13); border:1px solid rgba(255,255,255,.2); padding:7px 12px; border-radius:30px; font-size:12px; color:#f4ffff; }
    .section-heading { color:#172f49; font-size:21px; font-weight:800; margin: 5px 0 4px; }
    .section-sub { color:#718096; font-size:13px; margin-bottom:16px; }
    .step-card { background:white; border:1px solid #e6ebf2; border-radius:14px; padding:15px 16px; min-height:100px; }
    .step-no { color:#16817e; font-weight:800; font-size:12px; letter-spacing:1px; }
    .step-title { color:#20364e; font-weight:700; margin:5px 0 3px; font-size:14px; }
    .step-desc { color:#718096; font-size:12px; line-height:1.5; }
    .upload-card { background:#fff; border:1px solid #e3eaf1; border-radius:16px; padding:18px; height:100%; }
    .upload-icon { width:38px; height:38px; display:flex; align-items:center; justify-content:center; border-radius:11px; background:#e7f4f2; color:#167d7f; font-size:20px; margin-bottom:10px; }
    .upload-title { color:#20364e; font-size:16px; font-weight:800; margin-bottom:4px; }
    .upload-desc { color:#718096; font-size:12px; min-height:36px; }
    .info-note { background:#edf5f8; border-left:4px solid #16817e; padding:12px 15px; border-radius:8px; color:#40566b; font-size:12px; }
    .metric-card { background:white; border:1px solid #e7ecf2; border-radius:15px; padding:16px 17px; box-shadow:0 3px 12px rgba(24,48,72,.035); }
    .metric-label { color:#718096; font-size:11px; font-weight:700; text-transform:uppercase; letter-spacing:.7px; }
    .metric-value { color:#1b344e; font-size:29px; line-height:1.25; font-weight:800; margin-top:5px; }
    .metric-dot { display:inline-block; width:8px; height:8px; border-radius:50%; margin-right:6px; vertical-align:middle; }
    .status-critical { background:#fff0f0; color:#b8323c; }
    .status-order { background:#fff5e7; color:#a65c0a; }
    .status-watch { background:#fffbe7; color:#8a7411; }
    .status-safe { background:#eaf7ef; color:#267346; }
    .status-none { background:#edf1f5; color:#526477; }
    .result-note { background:white; border:1px solid #e7ecf2; padding:14px 16px; border-radius:12px; color:#526477; font-size:13px; }
    div[data-testid="stFileUploader"] { background:#f8fafc; border:1px dashed #b8c7d4; border-radius:11px; padding:8px; }
    div.stButton > button[kind="primary"] {
        background:linear-gradient(90deg,#167d7f,#1c9a91) !important;
        color:#ffffff !important;
        border:0 !important;
        border-radius:10px;
        font-weight:800 !important;
        min-height:50px;
        font-size:16px !important;
        opacity:1 !important;
    }
    div.stButton > button[kind="primary"] p,
    div.stButton > button[kind="primary"] span,
    div.stButton > button[kind="primary"] div {
        color:#ffffff !important;
        opacity:1 !important;
    }
    div.stButton > button[kind="primary"]:disabled {
        background:#16817e !important;
        color:#ffffff !important;
        opacity:.72 !important;
    }
    div.stButton > button[kind="primary"]:hover { background:linear-gradient(90deg,#126b6d,#16847d) !important; border:0; }
    div[data-testid="stDownloadButton"] button { border-radius:9px; font-weight:600; }
    div[data-testid="stTabs"] button { font-weight:700; }
    footer { visibility:hidden; }
</style>
""", unsafe_allow_html=True)

st.markdown("""
<div class="hero">
  <div class="hero-kicker">PROJECT KECERDASAN BUATAN · KELOMPOK 5</div>
  <h1>Analisis Kondisi Persediaan Produk dan Rekomendasi Pemesanan menggunakan metode Forward Chaining</h1>
  <p>Sistem Pakar Persediaan PT. X · Kelompok 5</p>
  <span class="hero-pill">● Analisis berbasis data penjualan 6 bulan & stok terkini</span>
</div>
""", unsafe_allow_html=True)

if st.session_state["halaman_aplikasi"] == "input":
    st.markdown('<div class="section-heading">Alur penggunaan</div><div class="section-sub">Cukup siapkan dua file data, lalu jalankan analisis.</div>', unsafe_allow_html=True)
    langkah = st.columns(4)
    isi_langkah = [
        ("01", "Siapkan data", "Unduh template agar susunan kolom sesuai."),
        ("02", "Upload penjualan", "Masukkan data transaksi 6 bulan terakhir."),
        ("03", "Upload stok", "Masukkan jumlah stok yang tersedia saat ini."),
        ("04", "Jalankan analisis", "Sistem mencocokkan fakta dengan aturan R0–R4.")
    ]
    for col, (no, judul, deskripsi) in zip(langkah, isi_langkah):
        with col:
            st.markdown(f'<div class="step-card"><div class="step-no">LANGKAH {no}</div><div class="step-title">{judul}</div><div class="step-desc">{deskripsi}</div></div>', unsafe_allow_html=True)

    st.markdown("<br>", unsafe_allow_html=True)
    st.markdown('<div class="section-heading">Data masukan</div><div class="section-sub">Gunakan file Excel (.xlsx) atau CSV (.csv). Template tersedia jika diperlukan.</div>', unsafe_allow_html=True)

    kolom_upload1, kolom_upload2 = st.columns(2, gap="large")
    with kolom_upload1:
        with st.container(border=True):
            st.markdown('<div class="upload-icon">▤</div><div class="upload-title">Data Penjualan</div><div class="upload-desc">Riwayat penjualan bersih untuk periode enam bulan terakhir.</div>', unsafe_allow_html=True)
            st.download_button(
                "↓  Download Template Penjualan",
                data=buat_template_penjualan(),
                file_name="template_data_penjualan_6_bulan.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                use_container_width=True,
                key="template_penjualan"
            )
            file_penjualan = st.file_uploader(
                "Pilih file data penjualan", type=["xlsx", "csv"], key="upload_penjualan",
                help="Kolom wajib: Tanggal, SKU, dan Qty atau Total Barang Fin."
            )
            if file_penjualan is not None:
                st.success(f"File dipilih: {file_penjualan.name}")
            st.caption("Kolom utama: Tanggal · SKU · Qty / Total Barang Fin · Total Retur (opsional)")

    with kolom_upload2:
        with st.container(border=True):
            st.markdown('<div class="upload-icon">▦</div><div class="upload-title">Data Stok Saat Ini</div><div class="upload-desc">Jumlah persediaan produk yang benar-benar tersedia saat ini.</div>', unsafe_allow_html=True)
            st.download_button(
                "↓  Download Template Stok",
                data=buat_template_stok(),
                file_name="template_data_stok_saat_ini.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                use_container_width=True,
                key="template_stok"
            )
            file_stok = st.file_uploader(
                "Pilih file data stok", type=["xlsx", "csv"], key="upload_stok",
                help="Kolom wajib: SKU dan Stok. Nama Barang dan Kategori disarankan."
            )
            if file_stok is not None:
                st.success(f"File dipilih: {file_stok.name}")
            st.caption("Kolom utama: SKU · Stok · Nama Barang (disarankan) · Kategori (opsional)")

    with st.expander("Lihat ketentuan format data", expanded=False):
        fmt1, fmt2 = st.columns(2)
        with fmt1:
            st.markdown("**Data penjualan**")
            st.write("Wajib memiliki kolom `Tanggal`, `SKU`, serta `Qty` atau `Total Barang Fin`. Jika memakai `Qty`, kolom `Total Retur` dapat disertakan agar sistem menghitung penjualan bersih.")
        with fmt2:
            st.markdown("**Data stok**")
            st.write("Wajib memiliki kolom `SKU` dan `Stok`. Setiap SKU harus tercatat satu kali dan stok tidak boleh negatif.")

    st.markdown('<div class="info-note">ⓘ <b>Catatan periode:</b> Pastikan file penjualan yang diunggah memang berisi data enam bulan terakhir. Sistem menghitung rata-rata dengan membagi total penjualan bersih pada file dengan 6.</div>', unsafe_allow_html=True)
    st.markdown("<br>", unsafe_allow_html=True)

    siap_penjualan = file_penjualan is not None
    siap_stok = file_stok is not None
    status_upload = "2 dari 2 file siap" if siap_penjualan and siap_stok else ("1 dari 2 file siap" if siap_penjualan or siap_stok else "Belum ada file yang dipilih")
    st.caption(f"Status unggahan: **{status_upload}**")
    if st.button("Jalankan Sistem Pakar", type="primary", use_container_width=True, disabled=not (siap_penjualan and siap_stok)):
        try:
            with st.spinner("Membaca data dan menjalankan proses inferensi Forward Chaining..."):
                data_penjualan, tanggal_awal, tanggal_akhir = proses_data_penjualan(file_penjualan)
                data_stok = proses_data_stok(file_stok)
                hasil = jalankan_forward_chaining(data_stok, data_penjualan)
                sku_stok = {x["SKU"] for x in data_stok}
                sku_penjualan = {x["SKU"] for x in data_penjualan}
                sku_tidak_ada = sorted(sku_penjualan - sku_stok)
                st.session_state["hasil_sistem_pakar"] = hasil
                st.session_state["info_sistem_pakar"] = {
                    "tanggal_awal": tanggal_awal.strftime("%d-%m-%Y"),
                    "tanggal_akhir": tanggal_akhir.strftime("%d-%m-%Y"),
                    "jumlah_produk": len(data_stok),
                    "jumlah_transaksi": len(data_penjualan),
                    "sku_tidak_ada": sku_tidak_ada
                }
            st.session_state["halaman_aplikasi"] = "hasil"
            st.session_state["tampilkan_popup_selesai"] = True
            st.rerun()
        except Exception as e:
            st.error(f"Analisis tidak dapat dijalankan: {e}")

if st.session_state["halaman_aplikasi"] == "hasil":
    if st.session_state.get("tampilkan_popup_selesai", False):
        popup_analisis_selesai()
    tombol_kembali = st.columns([1, 5])
    with tombol_kembali[0]:
        if st.button("Kembali ke Upload Data", use_container_width=True, key="kembali_upload"):
            st.session_state["halaman_aplikasi"] = "input"
            st.rerun()
    hasil = st.session_state.get("hasil_sistem_pakar")
    info = st.session_state.get("info_sistem_pakar")

    if hasil is not None and info is not None:
        st.markdown("---")
        st.markdown('<div class="section-heading">Hasil analisis persediaan</div><div class="section-sub">Ringkasan keputusan sistem berdasarkan fakta stok dan penjualan.</div>', unsafe_allow_html=True)
        st.markdown(f'<div class="result-note">Periode data: <b>{info["tanggal_awal"]} – {info["tanggal_akhir"]}</b> &nbsp; · &nbsp; Produk dianalisis: <b>{info["jumlah_produk"]}</b> &nbsp; · &nbsp; Baris penjualan: <b>{info["jumlah_transaksi"]}</b></div>', unsafe_allow_html=True)

        if info["sku_tidak_ada"]:
            st.warning("SKU berikut ada pada data penjualan tetapi tidak ditemukan pada data stok, sehingga tidak ikut dianalisis: " + ", ".join(info["sku_tidak_ada"][:20]))

        jumlah_kritis = sum(1 for x in hasil if x["Status Persediaan"] == "Persediaan Kritis")
        jumlah_pesan = sum(1 for x in hasil if x["Status Persediaan"] == "Perlu Pemesanan")
        jumlah_pantau = sum(1 for x in hasil if x["Status Persediaan"] == "Perlu Pemantauan")
        jumlah_aman = sum(1 for x in hasil if x["Status Persediaan"] == "Persediaan Aman")
        jumlah_tanpa_jual = sum(1 for x in hasil if x["Status Persediaan"] == "Belum Ada Penjualan")

        st.markdown("<br>", unsafe_allow_html=True)
        metrik = [
            ("PERS. KRITIS", jumlah_kritis, "#c43e48"),
            ("PERLU PEMESANAN", jumlah_pesan, "#c17a22"),
            ("PERLU PEMANTAUAN", jumlah_pantau, "#a28a21"),
            ("PERS. AMAN", jumlah_aman, "#31845a"),
            ("TANPA PENJUALAN", jumlah_tanpa_jual, "#718096")
        ]
        cols = st.columns(5)
        for col, (label, nilai, warna) in zip(cols, metrik):
            with col:
                st.markdown(f'<div class="metric-card"><div class="metric-label"><span class="metric-dot" style="background:{warna}"></span>{label}</div><div class="metric-value">{nilai}</div></div>', unsafe_allow_html=True)

        tab_ringkasan, tab_detail, tab_aturan = st.tabs(["✦ Ringkasan", "▤ Detail produk", "⚙ Aturan sistem"])
        with tab_ringkasan:
            st.markdown("**Prioritas tindak lanjut**")
            prioritas = [x for x in hasil if x["Status Persediaan"] in ["Persediaan Kritis", "Perlu Pemesanan"]]
            prioritas.sort(key=lambda x: (0 if x["Status Persediaan"] == "Persediaan Kritis" else 1, x["Stok Saat Ini"]))
            if prioritas:
                st.dataframe([
                    {"SKU": x["SKU"], "Nama Barang": x["Nama Barang"], "Stok": x["Stok Saat Ini"], "Rata-rata/Bulan": x["Rata-rata Penjualan/Bulan"], "Status": x["Status Persediaan"], "Rekomendasi": x["Rekomendasi Sistem"]}
                    for x in prioritas
                ], use_container_width=True, hide_index=True)
            else:
                st.success("Tidak ada produk dalam kategori kritis atau perlu pemesanan berdasarkan aturan sistem.")
            st.caption("Ringkasan ini membantu melihat produk yang perlu ditindaklanjuti terlebih dahulu.")

        with tab_detail:
            st.markdown("**Telusuri hasil untuk setiap produk**")
            f1, f2 = st.columns([1, 1])
            with f1:
                kata_kunci = st.text_input("Cari SKU atau nama produk", placeholder="Ketik kode atau nama produk...", key="cari_hasil")
            with f2:
                pilihan_status = st.selectbox("Filter status persediaan", ["Semua Status", "Persediaan Kritis", "Perlu Pemesanan", "Perlu Pemantauan", "Persediaan Aman", "Belum Ada Penjualan"], key="filter_status")
            hasil_filter = hasil
            if kata_kunci.strip():
                q = kata_kunci.strip().lower()
                hasil_filter = [x for x in hasil_filter if q in x["SKU"].lower() or q in x["Nama Barang"].lower()]
            if pilihan_status != "Semua Status":
                hasil_filter = [x for x in hasil_filter if x["Status Persediaan"] == pilihan_status]
            st.caption(f"Menampilkan {len(hasil_filter)} dari {len(hasil)} produk.")
            st.dataframe(hasil_filter, use_container_width=True, hide_index=True)
            st.download_button(
                "↓  Export seluruh hasil ke Excel",
                data=export_hasil_excel(hasil),
                file_name="hasil_sistem_pakar_persediaan.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                use_container_width=True
            )

        with tab_aturan:
            st.markdown("**Basis pengetahuan — Forward Chaining**")
            aturan = [
                {"Kode": "R0", "Fakta / Kondisi": "Penjualan bersih 6 bulan = 0", "Kesimpulan": "Belum Ada Penjualan"},
                {"Kode": "R1", "Fakta / Kondisi": "Stok saat ini < rata-rata penjualan 1 bulan", "Kesimpulan": "Persediaan Kritis"},
                {"Kode": "R2", "Fakta / Kondisi": "Stok saat ini = rata-rata penjualan 1 bulan", "Kesimpulan": "Perlu Pemesanan"},
                {"Kode": "R3", "Fakta / Kondisi": "Stok > kebutuhan 1 bulan dan < kebutuhan 2 bulan", "Kesimpulan": "Perlu Pemantauan"},
                {"Kode": "R4", "Fakta / Kondisi": "Stok saat ini >= kebutuhan 2 bulan", "Kesimpulan": "Persediaan Aman"}
            ]
            st.dataframe(aturan, use_container_width=True, hide_index=True)

st.markdown("<br><hr>", unsafe_allow_html=True)
st.markdown('<div style="text-align:center;color:#8794a3;font-size:12px;padding:8px 0 2px;">Sistem Pakar Persediaan PT. X &nbsp; · &nbsp; Kelompok 5</div>', unsafe_allow_html=True)
