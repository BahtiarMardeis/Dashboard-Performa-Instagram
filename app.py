import os
import io
import base64
import copy
import tempfile
import zipfile
import shutil
from datetime import date, datetime
from pathlib import Path

import pandas as pd
import streamlit as st
import plotly.express as px
from openpyxl import load_workbook
from openpyxl.drawing.image import Image as XLImage
from openpyxl.worksheet.worksheet import Worksheet
from openpyxl.cell.cell import MergedCell
from openpyxl.utils import get_column_letter
from PIL import Image as PILImage

st.set_page_config(page_title="Instagram - Ros In Hotel", layout="wide")

TIPE = ["Selling", "Promotion", "Greeting", "Moment", "FUN CONTENT"]
RECYCLE = "RECYCLE_BIN"
CONFIG_SHEET = "_CONFIG_KOLOM"
DATA_START_ROW = 12
DYNAMIC_START_COL = 10  # J
FIXED_COLUMNS = ["No", "Tanggal", "Tipe_Konten", "Judul", "Konten", "Jangkauan", "Interaksi"]
DEFAULT_FILE = "FM-MKT-510 SOCIAL MEDIA POST DAN REPORT - JULI 2026.xlsx"


def safe_int(value):
    try:
        return int(float(value or 0))
    except (ValueError, TypeError):
        return 0


def excel_sheets(wb):
    return list(wb.sheetnames)


def column_letter(number):
    return get_column_letter(number)


def ensure_config_sheet(wb):
    if CONFIG_SHEET not in wb.sheetnames:
        cfg = wb.create_sheet(CONFIG_SHEET)
        cfg.append(["Nama_Kolom", "Tipe_Data", "Pilihan", "Aktif"])
        cfg.sheet_state = "veryHidden"
    return wb[CONFIG_SHEET]


def get_dynamic_columns(wb):
    cfg = ensure_config_sheet(wb)
    result = []
    for row in cfg.iter_rows(min_row=2, max_col=4, values_only=True):
        name, data_type, choices, active = (list(row) + [None] * 4)[:4]
        if name is None or not str(name).strip():
            continue
        active_text = str(active if active is not None else "Ya").strip().lower()
        result.append({
            "name": str(name).strip(),
            "type": str(data_type or "Teks").strip(),
            "choices": [x.strip() for x in str(choices or "").split("|") if x.strip()],
            "active": active_text not in ("tidak", "no", "false", "0")
        })
    return result


def active_dynamic_columns(wb):
    return [c for c in get_dynamic_columns(wb) if c["active"]]


def save_workbook(wb, path):
    """Simpan workbook secara atomik agar file lama tidak rusak bila proses terhenti.

    Workbook ditulis ke buffer, diverifikasi sebagai arsip XLSX/ZIP, lalu
    ditulis ke file sementara di folder yang sama. File tujuan baru diganti
    setelah file sementara berhasil dibuat dan diverifikasi.
    """
    path = os.path.abspath(path)
    folder = os.path.dirname(path) or "."
    os.makedirs(folder, exist_ok=True)

    buffer = io.BytesIO()
    wb.save(buffer)
    payload = buffer.getvalue()

    # Validasi hasil serialisasi sebelum menyentuh file tujuan.
    if not zipfile.is_zipfile(io.BytesIO(payload)):
        raise RuntimeError("Hasil penyimpanan bukan file XLSX yang valid. File lama tidak diubah.")
    with zipfile.ZipFile(io.BytesIO(payload), "r") as archive:
        bad_member = archive.testzip()
        if bad_member is not None:
            raise RuntimeError(f"File XLSX hasil penyimpanan rusak pada bagian: {bad_member}. File lama tidak diubah.")

    fd, temp_path = tempfile.mkstemp(prefix=".xlsx_save_", suffix=".xlsx", dir=folder)
    try:
        with os.fdopen(fd, "wb") as temp_file:
            temp_file.write(payload)
            temp_file.flush()
            os.fsync(temp_file.fileno())

        # Pastikan file sementara dapat dibuka lagi sebelum mengganti file tujuan.
        if not zipfile.is_zipfile(temp_path):
            raise RuntimeError("File sementara tidak valid sebagai XLSX. File lama tidak diubah.")

        # Buat satu cadangan dari versi valid sebelumnya.
        if os.path.isfile(path) and zipfile.is_zipfile(path):
            backup_path = path + ".bak"
            shutil.copy2(path, backup_path)

        os.replace(temp_path, path)
    finally:
        if os.path.exists(temp_path):
            try:
                os.remove(temp_path)
            except OSError:
                pass


def sync_dynamic_headers(wb):
    """Sinkronkan header kolom tambahan hanya pada worksheet biasa.

    Beberapa workbook dapat memuat objek sheet non-worksheet atau sel gabungan.
    Keduanya tidak boleh ditulisi langsung dengan ws.cell(...).value.
    """
    columns = get_dynamic_columns(wb)
    skipped = []
    for sheet_name in wb.sheetnames:
        if sheet_name in (RECYCLE, CONFIG_SHEET):
            continue

        ws = wb[sheet_name]

        # Lewati Chartsheet atau jenis sheet lain yang bukan Worksheet.
        if not isinstance(ws, Worksheet):
            skipped.append(sheet_name)
            continue

        for index, col in enumerate(columns):
            target_col = DYNAMIC_START_COL + index
            target = ws.cell(row=11, column=target_col)

            # Jangan menulis ke MergedCell karena nilainya read-only.
            if isinstance(target, MergedCell):
                skipped.append(f"{sheet_name}!{target.coordinate} (sel gabungan)")
                continue

            target.value = col["name"]

    return skipped


def add_dynamic_column(wb, name, data_type, choices=None):
    name = str(name).strip()
    if not name:
        raise ValueError("Nama kolom tidak boleh kosong.")
    if name.casefold() in {x.casefold() for x in FIXED_COLUMNS}:
        raise ValueError("Nama tersebut sudah digunakan oleh kolom bawaan.")
    cols = get_dynamic_columns(wb)
    if any(c["name"].casefold() == name.casefold() for c in cols):
        raise ValueError("Nama kolom sudah ada.")
    cfg = ensure_config_sheet(wb)
    cfg.append([name, data_type, "|".join(choices or []), "Ya"])
    sync_dynamic_headers(wb)


def set_dynamic_column_active(wb, name, active):
    cfg = ensure_config_sheet(wb)
    for row in range(2, cfg.max_row + 1):
        if str(cfg.cell(row, 1).value or "").strip().casefold() == name.casefold():
            cfg.cell(row, 4).value = "Ya" if active else "Tidak"
            return
    raise ValueError("Kolom tidak ditemukan.")


def delete_dynamic_column(wb, name):
    cols = get_dynamic_columns(wb)
    idx = next((i for i, c in enumerate(cols) if c["name"].casefold() == name.casefold()), None)
    if idx is None:
        raise ValueError(f"Kolom '{name}' tidak ditemukan.")
    data_col = DYNAMIC_START_COL + idx
    recycle_col = 8 + idx
    for sheet_name in wb.sheetnames:
        if sheet_name in (RECYCLE, CONFIG_SHEET):
            continue
        ws = wb[sheet_name]
        ws.delete_cols(data_col, 1)
    if RECYCLE in wb.sheetnames:
        wb[RECYCLE].delete_cols(recycle_col, 1)
    cfg = wb[CONFIG_SHEET]
    for row in range(2, cfg.max_row + 1):
        if str(cfg.cell(row, 1).value or "").strip().casefold() == name.casefold():
            cfg.delete_rows(row, 1)
            break
    sync_dynamic_headers(wb)


def get_images_from_sheet(ws):
    images = {}
    for img in getattr(ws, "_images", []):
        try:
            anchor = img.anchor
            row = anchor._from.row + 1
            col = anchor._from.col + 1
            if col == 6:
                raw = img._data()
                fmt = (getattr(img, "format", None) or "png").lower()
                if fmt == "jpg":
                    fmt = "jpeg"
                images[row] = f"data:image/{fmt};base64," + base64.b64encode(raw).decode("utf-8")
        except Exception:
            continue
    return images


def read_data(wb, sheet_name):
    ws = wb[sheet_name]
    dynamic = get_dynamic_columns(wb)
    images = get_images_from_sheet(ws)
    rows = []
    for r in range(DATA_START_ROW, ws.max_row + 1):
        no = ws.cell(r, 2).value
        tipe = str(ws.cell(r, 4).value or "").strip()
        if no is None or not tipe:
            continue
        try:
            no = int(no)
        except (ValueError, TypeError):
            continue
        item = {
            "No": no,
            "Tanggal": ws.cell(r, 3).value,
            "Tipe_Konten": tipe,
            "Judul": ws.cell(r, 5).value or "",
            "Konten": images.get(r),
            "Jangkauan": safe_int(ws.cell(r, 8).value),
            "Interaksi": safe_int(ws.cell(r, 9).value),
        }
        for i, col in enumerate(dynamic):
            item[col["name"]] = ws.cell(r, DYNAMIC_START_COL + i).value
        rows.append(item)
    return pd.DataFrame(rows, columns=FIXED_COLUMNS + [c["name"] for c in dynamic])


def find_row(ws, no):
    for r in range(DATA_START_ROW, ws.max_row + 1):
        value = ws.cell(r, 2).value
        try:
            if int(value) == int(no):
                return r
        except (ValueError, TypeError):
            continue
    return None


def empty_row(ws):
    for r in range(DATA_START_ROW, ws.max_row + 1):
        if ws.cell(r, 2).value is None:
            return r
    return max(DATA_START_ROW, ws.max_row + 1)


def remove_row_image(ws, row):
    kept = []
    for img in getattr(ws, "_images", []):
        try:
            if img.anchor._from.row + 1 == row and img.anchor._from.col + 1 == 6:
                continue
        except Exception:
            pass
        kept.append(img)
    ws._images = kept


def add_row_image(ws, row, image_bytes):
    remove_row_image(ws, row)
    if not image_bytes:
        return
    pil = PILImage.open(io.BytesIO(image_bytes)).convert("RGB")
    out = io.BytesIO()
    pil.save(out, format="PNG")
    out.seek(0)
    img = XLImage(out)
    max_w, max_h = 100, 120
    scale = min(max_w / img.width, max_h / img.height, 1)
    img.width = int(img.width * scale)
    img.height = int(img.height * scale)
    img.anchor = f"F{row}"
    ws.add_image(img)
    ws.row_dimensions[row].height = max(ws.row_dimensions[row].height or 15, 95)


def save_record(wb, path, sheet_name, data, no=None, image_bytes=None):
    ws = wb[sheet_name]
    dynamic = get_dynamic_columns(wb)
    if no is None:
        existing = [safe_int(ws.cell(r, 2).value) for r in range(DATA_START_ROW, ws.max_row + 1)]
        no = max(existing or [0]) + 1
        row = empty_row(ws)
    else:
        row = find_row(ws, no)
        if row is None:
            raise ValueError("Data yang akan diedit tidak ditemukan.")
    tanggal, tipe, judul, jangkauan, interaksi, extra = data
    ws.cell(row, 2).value = no
    ws.cell(row, 3).value = tanggal
    ws.cell(row, 4).value = tipe
    ws.cell(row, 5).value = judul
    ws.cell(row, 8).value = jangkauan
    ws.cell(row, 9).value = interaksi
    for i, col in enumerate(dynamic):
        ws.cell(row, DYNAMIC_START_COL + i).value = extra.get(col["name"])
    if image_bytes:
        add_row_image(ws, row, image_bytes)
    save_workbook(wb, path)
    return no


def ensure_recycle_sheet(wb):
    if RECYCLE not in wb.sheetnames:
        ws = wb.create_sheet(RECYCLE)
        ws.sheet_state = "visible"
    return wb[RECYCLE]


def delete_record(wb, path, sheet_name, no):
    ws = wb[sheet_name]
    row = find_row(ws, no)
    if row is None:
        raise ValueError("Data tidak ditemukan.")
    dynamic = get_dynamic_columns(wb)
    rb = ensure_recycle_sheet(wb)
    headers = ["Sheet_Asal", "No", "Tanggal", "Tipe_Konten", "Judul", "Jangkauan", "Interaksi"] + [c["name"] for c in dynamic]
    if rb.max_row == 1 and rb.cell(1, 1).value is None:
        for c, value in enumerate(headers, 1):
            rb.cell(1, c).value = value
    else:
        for c, value in enumerate(headers, 1):
            rb.cell(1, c).value = value
    values = [sheet_name, ws.cell(row, 2).value, ws.cell(row, 3).value,
              ws.cell(row, 4).value, ws.cell(row, 5).value,
              ws.cell(row, 8).value, ws.cell(row, 9).value]
    values += [ws.cell(row, DYNAMIC_START_COL + i).value for i in range(len(dynamic))]
    target = max(2, rb.max_row + 1)
    for c, value in enumerate(values, 1):
        rb.cell(target, c).value = value
    remove_row_image(ws, row)
    for c in [2, 3, 4, 5, 8, 9] + [DYNAMIC_START_COL + i for i in range(len(dynamic))]:
        ws.cell(row, c).value = None
    save_workbook(wb, path)


def read_recycle(wb):
    dynamic = get_dynamic_columns(wb)
    headers = ["Sheet_Asal", "No", "Tanggal", "Tipe_Konten", "Judul", "Jangkauan", "Interaksi"] + [c["name"] for c in dynamic]
    if RECYCLE not in wb.sheetnames or wb[RECYCLE].max_row < 2:
        return pd.DataFrame(columns=headers)
    ws = wb[RECYCLE]
    rows = []
    for r in range(2, ws.max_row + 1):
        vals = [ws.cell(r, c).value for c in range(1, len(headers) + 1)]
        if len(vals) > 1 and vals[1] is not None:
            rows.append(vals)
    return pd.DataFrame(rows, columns=headers)


def restore_record(wb, path, index):
    if RECYCLE not in wb.sheetnames:
        raise ValueError("Recycle Bin tidak ditemukan.")
    rb = wb[RECYCLE]
    dynamic = get_dynamic_columns(wb)
    row = index + 2
    headers_count = 7 + len(dynamic)
    values = [rb.cell(row, c).value for c in range(1, headers_count + 1)]
    if len(values) < 2 or values[1] is None:
        raise ValueError("Data recycle bin tidak ditemukan.")
    target_sheet = values[0] if values[0] in wb.sheetnames else next(s for s in wb.sheetnames if s not in (RECYCLE, CONFIG_SHEET))
    ws = wb[target_sheet]
    target = empty_row(ws)
    for col, value in zip([2, 3, 4, 5, 8, 9], values[1:7]):
        ws.cell(target, col).value = value
    for i in range(len(dynamic)):
        ws.cell(target, DYNAMIC_START_COL + i).value = values[7 + i] if len(values) > 7 + i else None
    rb.delete_rows(row, 1)
    save_workbook(wb, path)


def clone_sheet(wb, source_name, new_name):
    new_ws = wb.copy_worksheet(wb[source_name])
    new_ws.title = new_name
    # Copy embedded images separately; openpyxl's copy_worksheet does not copy them.
    for old_img in wb[source_name]._images:
        try:
            raw = old_img._data()
            cloned = XLImage(io.BytesIO(raw))
            cloned.width, cloned.height = old_img.width, old_img.height
            cloned.anchor = copy.copy(old_img.anchor)
            new_ws.add_image(cloned)
        except Exception:
            continue
    dynamic = get_dynamic_columns(wb)
    for r in range(DATA_START_ROW, new_ws.max_row + 1):
        for c in [2, 3, 4, 5, 8, 9] + [DYNAMIC_START_COL + i for i in range(len(dynamic))]:
            new_ws.cell(r, c).value = None
    new_ws._images = [img for img in new_ws._images if getattr(getattr(img, "anchor", None), "_from", None) is not None and img.anchor._from.row + 1 < DATA_START_ROW]
    return new_ws


def get_workbook(path):
    return load_workbook(path)


# ---------------------------------------------------------
# Pilih file: file Excel yang disertakan di repository atau upload.
# ---------------------------------------------------------
st.sidebar.title("PENGATURAN DATA")
available = [f for f in os.listdir(".") if f.lower().endswith(".xlsx") and not f.startswith("~$") and not f.startswith("._")]
if available:
    selected = st.sidebar.selectbox("Pilih File Excel", available)
    FILE = os.path.abspath(selected)
    wb = get_workbook(FILE)
else:
    uploaded = st.sidebar.file_uploader("Upload File Excel", type=["xlsx"])
    if uploaded is None:
        st.title("Dashboard Instagram - Ros In Hotel")
        st.info("Upload file Excel untuk mulai menggunakan dashboard.")
        st.stop()
    if "uploaded_excel_bytes" not in st.session_state or st.session_state.get("uploaded_excel_name") != uploaded.name:
        st.session_state["uploaded_excel_bytes"] = uploaded.getvalue()
        st.session_state["uploaded_excel_name"] = uploaded.name
    FILE = os.path.join("/tmp", uploaded.name)
    with open(FILE, "wb") as f:
        f.write(st.session_state["uploaded_excel_bytes"])
    wb = get_workbook(FILE)

ensure_config_sheet(wb)
skipped_header_cells = sync_dynamic_headers(wb)
if skipped_header_cells:
    st.sidebar.warning(
        "Sebagian header kolom tambahan dilewati karena berada pada sheet/sel "
        "yang tidak dapat diedit: " + ", ".join(skipped_header_cells)
    )
sheets = [
    s for s in wb.sheetnames
    if s not in (RECYCLE, CONFIG_SHEET) and isinstance(wb[s], Worksheet)
]
if not sheets:
    st.error("Tidak ada sheet data dalam workbook.")
    st.stop()
default_idx = sheets.index("JULI") if "JULI" in sheets else 0
SHEET = st.sidebar.selectbox("Pilih Sheet / Bulan", sheets, index=default_idx)

# Save any workbook normalization (e.g. initial config/header creation).
save_workbook(wb, FILE)
df = read_data(wb, SHEET)

# Menu
st.sidebar.markdown("---")
menu = st.sidebar.radio("MENU UTAMA", ["Dashboard", "Tambah", "Edit", "Hapus Data", "Pulihkan Data", "Kelola Sheet", "Kelola Kolom"])

# Download the current workbook as a backup. On Community Cloud, local server files are ephemeral.
with open(FILE, "rb") as f:
    st.sidebar.download_button("Unduh Backup Excel", f.read(), file_name=os.path.basename(FILE), mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", use_container_width=True)

if menu == "Dashboard":
    st.title(f"Dashboard Performa Instagram ({SHEET})")
    pilihan = st.sidebar.multiselect("Tipe Konten", TIPE, default=TIPE)
    data = df[df["Tipe_Konten"].astype(str).str.strip().isin(pilihan)].copy()
    c1, c2, c3 = st.columns(3)
    c1.metric("Total Posting", len(data))
    c2.metric("Total Jangkauan", f"{int(data['Jangkauan'].sum()):,}".replace(",", "."))
    c3.metric("Total Interaksi", f"{int(data['Interaksi'].sum()):,}".replace(",", "."))
    warna = {"Selling": "#FF99A8", "Promotion": "#FF1A1A", "Greeting": "#0066CC", "Moment": "#80C4FF", "FUN CONTENT": "#F4B942"}
    left, right = st.columns(2)
    with left:
        st.subheader("Jangkauan Berdasarkan Tipe Konten")
        grouped = data.groupby("Tipe_Konten", as_index=False)["Jangkauan"].sum()
        fig = px.bar(grouped, x="Tipe_Konten", y="Jangkauan", color="Tipe_Konten", color_discrete_map=warna)
        st.plotly_chart(fig, use_container_width=True)
    with right:
        st.subheader("Interaksi Berdasarkan Tipe Konten")
        grouped = data.groupby("Tipe_Konten", as_index=False)["Interaksi"].sum()
        fig = px.pie(grouped, names="Tipe_Konten", values="Interaksi", color="Tipe_Konten", color_discrete_map=warna, hole=0.4)
        st.plotly_chart(fig, use_container_width=True)
    st.divider()
    st.subheader("Daftar Konten Instagram")
    dynamic_active = [c["name"] for c in active_dynamic_columns(wb)]
    display_columns = ["No", "Tanggal", "Tipe_Konten", "Judul", "Konten",
                       "Jangkauan", "Interaksi"] + dynamic_active

    # Tampilkan daftar seperti tabel Excel, tetapi gambar dirender langsung
    # menggunakan st.image agar gambar tertanam di workbook benar-benar terlihat.
    header_labels = ["No", "Tanggal", "Tipe Konten", "Judul Konten", "Konten",
                     "Jangkauan", "Interaksi"] + dynamic_active
    widths = [0.45, 0.9, 1.0, 2.0, 1.25, 0.85, 0.85] + [1.0] * len(dynamic_active)
    header_cols = st.columns(widths)
    for col_ui, label in zip(header_cols, header_labels):
        col_ui.markdown(f"**{label}**")

    st.divider()
    for _, record in data[display_columns].iterrows():
        row_cols = st.columns(widths, vertical_alignment="center")
        row_cols[0].write(record["No"])
        tanggal_value = pd.to_datetime(record["Tanggal"], errors="coerce", dayfirst=True)
        row_cols[1].write(tanggal_value.strftime("%d-%m-%Y") if not pd.isna(tanggal_value) else "")
        row_cols[2].write(str(record["Tipe_Konten"] or ""))
        row_cols[3].write(str(record["Judul"] or ""))

        image_value = record["Konten"]
        if isinstance(image_value, str) and image_value.startswith("data:image/") and "," in image_value:
            try:
                image_bytes = base64.b64decode(image_value.split(",", 1)[1])
                row_cols[4].image(image_bytes, width=115)
            except Exception:
                row_cols[4].caption("Gambar tidak dapat dibaca")
        elif image_value:
            row_cols[4].image(image_value, width=115)
        else:
            row_cols[4].caption("Tidak ada gambar")

        row_cols[5].write(f"{safe_int(record['Jangkauan']):,}".replace(",", "."))
        row_cols[6].write(f"{safe_int(record['Interaksi']):,}".replace(",", "."))
        for idx, name in enumerate(dynamic_active, start=7):
            value = record.get(name)
            row_cols[idx].write("" if pd.isna(value) else str(value))
        st.divider()

elif menu == "Tambah":
    st.title(f"Tambah Data ({SHEET})")
    with st.form("form_tambah", clear_on_submit=True):
        tanggal = st.date_input("Tanggal", value=date.today())
        tipe = st.selectbox("Tipe Konten", TIPE)
        judul = st.text_input("Judul Konten")
        gambar = st.file_uploader("Upload Gambar Konten", type=["jpg", "jpeg", "png"])
        jangkauan = st.number_input("Jangkauan", min_value=0, step=1)
        interaksi = st.number_input("Interaksi", min_value=0, step=1)
        extra = {}
        for col in active_dynamic_columns(wb):
            key = "add_" + col["name"]
            if col["type"] == "Angka":
                extra[col["name"]] = st.number_input(col["name"], min_value=0.0, step=1.0, key=key)
            elif col["type"] == "Tanggal":
                extra[col["name"]] = st.date_input(col["name"], key=key)
            elif col["type"] == "Pilihan":
                opts = col["choices"] or ["-"]
                extra[col["name"]] = st.selectbox(col["name"], opts, key=key)
            else:
                extra[col["name"]] = st.text_input(col["name"], key=key)
        submit = st.form_submit_button("Simpan", use_container_width=True)
    if gambar:
        st.image(gambar, width=180)
    if submit:
        if not judul.strip():
            st.error("Judul konten wajib diisi.")
        else:
            try:
                no = save_record(wb, FILE, SHEET, [tanggal, tipe, judul.strip(), int(jangkauan), int(interaksi), extra], image_bytes=gambar.getvalue() if gambar else None)
                st.success(f"Data berhasil ditambahkan. Nomor: {no}")
                st.rerun()
            except Exception as e:
                st.error(f"Gagal menyimpan data: {e}")

elif menu == "Edit":
    st.title(f"Edit Data ({SHEET})")
    if df.empty:
        st.warning("Belum ada data.")
    else:
        no = st.selectbox("Pilih No.", df["No"].tolist())
        record = df[df["No"] == no].iloc[0]
        old_date = pd.to_datetime(record["Tanggal"], errors="coerce", dayfirst=True)
        if pd.isna(old_date):
            old_date = pd.Timestamp.today()
        old_type = str(record["Tipe_Konten"]).strip()
        if old_type not in TIPE:
            TIPE_EDIT = TIPE + [old_type]
        else:
            TIPE_EDIT = TIPE
        if record["Konten"]:
            st.image(record["Konten"], width=180)
        with st.form("form_edit"):
            tanggal = st.date_input("Tanggal", value=old_date.date())
            tipe = st.selectbox("Tipe Konten", TIPE_EDIT, index=TIPE_EDIT.index(old_type))
            judul = st.text_input("Judul Konten", value=str(record["Judul"] or ""))
            gambar = st.file_uploader("Ganti Gambar (opsional)", type=["jpg", "jpeg", "png"])
            jangkauan = st.number_input("Jangkauan", min_value=0, value=safe_int(record["Jangkauan"]), step=1)
            interaksi = st.number_input("Interaksi", min_value=0, value=safe_int(record["Interaksi"]), step=1)
            extra = {}
            for col in active_dynamic_columns(wb):
                current = record.get(col["name"])
                key = "edit_" + col["name"]
                if col["type"] == "Angka":
                    extra[col["name"]] = st.number_input(col["name"], min_value=0.0, value=float(current or 0), step=1.0, key=key)
                elif col["type"] == "Tanggal":
                    parsed = pd.to_datetime(current, errors="coerce")
                    extra[col["name"]] = st.date_input(col["name"], value=parsed.date() if not pd.isna(parsed) else date.today(), key=key)
                elif col["type"] == "Pilihan":
                    opts = col["choices"] or ["-"]
                    current = current if current in opts else opts[0]
                    extra[col["name"]] = st.selectbox(col["name"], opts, index=opts.index(current), key=key)
                else:
                    extra[col["name"]] = st.text_input(col["name"], value=str(current or ""), key=key)
            submit = st.form_submit_button("Update", use_container_width=True)
        if submit:
            if not judul.strip():
                st.error("Judul konten wajib diisi.")
            else:
                try:
                    save_record(wb, FILE, SHEET, [tanggal, tipe, judul.strip(), int(jangkauan), int(interaksi), extra], no=no, image_bytes=gambar.getvalue() if gambar else None)
                    st.success("Data berhasil diperbarui.")
                    st.rerun()
                except Exception as e:
                    st.error(f"Gagal mengubah data: {e}")

elif menu == "Hapus Data":
    st.title(f"Hapus Data ({SHEET})")
    if df.empty:
        st.warning("Belum ada data.")
    else:
        no = st.selectbox("Pilih No.", df["No"].tolist())
        record = df[df["No"] == no].iloc[0]
        st.write(f"**Judul:** {record['Judul']}")
        st.write(f"**Tipe:** {record['Tipe_Konten']}")
        if record["Konten"]:
            st.image(record["Konten"], width=180)
        confirm = st.checkbox("Saya yakin ingin menghapus data ini.")
        if st.button("Hapus Data", use_container_width=True):
            if not confirm:
                st.error("Centang konfirmasi terlebih dahulu.")
            else:
                try:
                    delete_record(wb, FILE, SHEET, no)
                    st.success("Data dipindahkan ke Recycle Bin.")
                    st.rerun()
                except Exception as e:
                    st.error(f"Gagal menghapus data: {e}")

elif menu == "Pulihkan Data":
    st.title("Pulihkan Data")
    recycle = read_recycle(wb)
    if recycle.empty:
        st.success("Recycle Bin kosong.")
    else:
        st.dataframe(recycle, use_container_width=True, hide_index=True)
        idx = st.selectbox("Pilih data yang akan dipulihkan", range(len(recycle)),
                           format_func=lambda i: f"No. {recycle.iloc[i]['No']} - {recycle.iloc[i]['Judul']}")
        if st.button("Pulihkan", use_container_width=True):
            try:
                restore_record(wb, FILE, idx)
                st.success("Data berhasil dipulihkan.")
                st.rerun()
            except Exception as e:
                st.error(f"Gagal memulihkan data: {e}")

elif menu == "Kelola Sheet":
    st.title("Kelola Sheet / Bulan")
    tab_add, tab_del = st.tabs(["Buat Sheet Baru", "Hapus Sheet"])
    with tab_add:
        with st.form("form_sheet_baru"):
            new_name = st.text_input("Nama Sheet Baru (contoh: SEPTEMBER)").strip().upper()
            submit = st.form_submit_button("Buat Sheet Baru", use_container_width=True)
        if submit:
            if not new_name:
                st.error("Nama sheet tidak boleh kosong.")
            elif len(new_name) > 31 or any(ch in new_name for ch in r'[]:*?/\\'):
                st.error("Nama sheet tidak valid (maksimal 31 karakter).")
            elif new_name in wb.sheetnames:
                st.warning("Nama sheet sudah digunakan.")
            else:
                try:
                    clone_sheet(wb, SHEET, new_name)
                    save_workbook(wb, FILE)
                    st.success(f"Sheet '{new_name}' berhasil dibuat.")
                    st.rerun()
                except Exception as e:
                    st.error(f"Gagal membuat sheet: {e}")
    with tab_del:
        valid = [s for s in wb.sheetnames if s not in (RECYCLE, CONFIG_SHEET)]
        if len(valid) <= 1:
            st.info("Minimal harus ada satu sheet data.")
        else:
            to_delete = st.selectbox("Pilih Sheet yang ingin dihapus", valid)
            confirm = st.checkbox(f"Saya yakin ingin menghapus sheet '{to_delete}'.")
            if st.button("Hapus Sheet", use_container_width=True):
                if not confirm:
                    st.error("Centang konfirmasi terlebih dahulu.")
                else:
                    del wb[to_delete]
                    save_workbook(wb, FILE)
                    st.success(f"Sheet '{to_delete}' berhasil dihapus.")
                    st.rerun()

elif menu == "Kelola Kolom":
    st.title("Kelola Kolom Tambahan")
    st.caption("Kolom tambahan dimulai dari kolom J. Kolom bawaan dan gambar di kolom F tetap dipertahankan.")
    tab_add, tab_manage = st.tabs(["Tambah Kolom", "Daftar Kolom"])
    with tab_add:
        with st.form("form_tambah_kolom"):
            name = st.text_input("Nama Kolom", placeholder="Contoh: Link Instagram")
            data_type = st.selectbox("Tipe Data", ["Teks", "Angka", "Tanggal", "Pilihan"])
            choices_text = st.text_input("Daftar Pilihan (pisahkan dengan |)", disabled=data_type != "Pilihan")
            submit = st.form_submit_button("Tambahkan Kolom", use_container_width=True)
        if submit:
            options = [x.strip() for x in choices_text.split("|") if x.strip()]
            if data_type == "Pilihan" and not options:
                st.error("Masukkan minimal satu pilihan.")
            else:
                try:
                    add_dynamic_column(wb, name, data_type, options)
                    save_workbook(wb, FILE)
                    st.success(f"Kolom '{name}' berhasil ditambahkan.")
                    st.rerun()
                except Exception as e:
                    st.error(f"Gagal menambahkan kolom: {e}")
    with tab_manage:
        cols = get_dynamic_columns(wb)
        if not cols:
            st.info("Belum ada kolom tambahan.")
        else:
            for col in cols:
                a, b, c = st.columns([3, 2, 2])
                a.write(f"**{col['name']}**")
                b.write(f"Tipe: {col['type']}")
                b.write("Aktif" if col["active"] else "Nonaktif")
                if col["active"]:
                    if c.button("Nonaktifkan", key="disable_" + col["name"]):
                        set_dynamic_column_active(wb, col["name"], False)
                        save_workbook(wb, FILE)
                        st.rerun()
                else:
                    if c.button("Aktifkan", key="enable_" + col["name"]):
                        set_dynamic_column_active(wb, col["name"], True)
                        save_workbook(wb, FILE)
                        st.rerun()
            st.divider()
            st.subheader("Hapus Kolom")
            st.warning("Penghapusan permanen akan menghapus isi kolom dari seluruh sheet data dan Recycle Bin.")
            delete_name = st.selectbox("Pilih kolom tambahan yang ingin dihapus", [c["name"] for c in cols])
            confirm = st.checkbox(f"Saya yakin ingin menghapus kolom '{delete_name}' beserta seluruh datanya.")
            if st.button("Hapus Kolom Permanen", type="primary", use_container_width=True):
                if not confirm:
                    st.error("Centang konfirmasi terlebih dahulu.")
                else:
                    try:
                        delete_dynamic_column(wb, delete_name)
                        save_workbook(wb, FILE)
                        st.success(f"Kolom '{delete_name}' berhasil dihapus dari seluruh sheet.")
                        st.rerun()
                    except Exception as e:
                        st.error(f"Gagal menghapus kolom: {e}")

# Ensure the latest in-memory workbook is downloadable after the page content.
with open(FILE, "rb") as f:
    st.sidebar.download_button(
        "Download Excel Terbaru",
        f.read(),
        file_name=os.path.basename(FILE),
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        key="download_latest",
        use_container_width=True
    )
