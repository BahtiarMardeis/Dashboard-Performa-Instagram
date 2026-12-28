import os
import io
import base64
import tempfile
import pandas as pd
import streamlit as st
import plotly.express as px
import xlwings as xw

from openpyxl import load_workbook
from PIL import Image


st.set_page_config(
    page_title="Instagram - Ros In Hotel",
    layout="wide"
)

TIPE = ["Selling", "Promotion", "Greeting", "Moment"]
RECYCLE = "RECYCLE_BIN"
DATA_START_ROW = 12
os.makedirs("media", exist_ok=True)


# =========================================================
# KONEKSI EXCEL (XLWINGS)
# =========================================================
def norm_path(path):
    return os.path.normcase(os.path.abspath(path))


def get_workbook(path):
    """
    Hubungkan ke workbook yang sudah terbuka di Excel.
    Jika belum terbuka, buka workbook melalui Excel desktop.
    """
    target = norm_path(path)

    for app in xw.apps:
        for book in app.books:
            try:
                if norm_path(book.fullname) == target:
                    return book
            except Exception:
                continue

    # Jika belum terbuka, buka menggunakan Excel desktop.
    app = xw.apps.active if len(xw.apps) else xw.App(
        visible=True,
        add_book=False
    )

    app.visible = True
    return app.books.open(os.path.abspath(path))


def save_workbook(wb):
    """Simpan melalui Excel, bukan openpyxl."""
    wb.save()


def excel_sheets(wb):
    return [sheet.name for sheet in wb.sheets]


def safe_int(value):
    if value is None or value == "":
        return 0
    try:
        return int(float(value))
    except (ValueError, TypeError):
        return 0


# =========================================================
# KOLOM DINAMIS
# =========================================================
CONFIG_SHEET = "_CONFIG_KOLOM"
DYNAMIC_START_COL = 10  # Kolom J; B-I tetap untuk struktur lama.
FIXED_COLUMNS = [
    "No", "Tanggal", "Tipe_Konten", "Judul",
    "Konten", "Jangkauan", "Interaksi"
]


def column_letter(number):
    """Konversi nomor kolom Excel menjadi huruf."""
    result = ""
    while number:
        number, remainder = divmod(number - 1, 26)
        result = chr(65 + remainder) + result
    return result


def ensure_config_sheet(wb):
    """Buat sheet konfigurasi tersembunyi jika belum tersedia."""
    names = excel_sheets(wb)
    if CONFIG_SHEET not in names:
        cfg = wb.sheets.add(CONFIG_SHEET, after=wb.sheets[-1])
        cfg.range("A1:D1").value = [[
            "Nama_Kolom", "Tipe_Data", "Pilihan", "Aktif"
        ]]
        cfg.api.Visible = 2  # xlSheetVeryHidden
        save_workbook(wb)
    return wb.sheets[CONFIG_SHEET]


def get_dynamic_columns(wb):
    """
    Ambil definisi kolom tambahan dari sheet konfigurasi.

    xlwings mengembalikan satu baris sebagai list biasa
    [kolom_A, kolom_B, kolom_C, kolom_D], bukan list berisi list.
    Untuk beberapa baris, hasilnya berupa list of lists.
    Normalisasi ini mencegah IndexError saat konfigurasi baru
    hanya memiliki satu kolom tambahan.
    """
    cfg = ensure_config_sheet(wb)

    last = cfg.range(f"A{cfg.cells.last_cell.row}").end("up").row
    if last < 2:
        return []

    # ndim=2 memastikan hasil selalu berbentuk list of lists.
    values = cfg.range(f"A2:D{last}").options(ndim=2).value or []

    columns = []
    for row in values:
        if not isinstance(row, (list, tuple)):
            row = [row]

        # Pastikan setiap baris memiliki empat elemen.
        row = list(row) + [None] * (4 - len(row))

        raw_name = row[0]
        if raw_name is None or not str(raw_name).strip():
            continue

        name = str(raw_name).strip()
        raw_type = row[1]
        raw_choices = row[2]
        raw_active = row[3]

        choices_text = (
            str(raw_choices).strip()
            if raw_choices is not None
            else ""
        )
        choices = [
            item.strip()
            for item in choices_text.split("|")
            if item.strip()
        ]

        active_text = (
            str(raw_active).strip().lower()
            if raw_active is not None
            else "ya"
        )

        columns.append({
            "name": name,
            "type": str(raw_type or "Teks").strip(),
            "choices": choices,
            "active": active_text not in ["tidak", "no", "false", "0"]
        })

    return columns


def active_dynamic_columns(wb):
    return [c for c in get_dynamic_columns(wb) if c["active"]]


def sync_dynamic_headers(wb):
    """Pastikan header kolom tambahan tersedia di seluruh sheet data."""
    columns = get_dynamic_columns(wb)
    data_sheets = [
        name for name in excel_sheets(wb)
        if name not in [RECYCLE, CONFIG_SHEET]
    ]
    for sheet_name in data_sheets:
        ws = wb.sheets[sheet_name]
        for index, col in enumerate(columns):
            letter = column_letter(DYNAMIC_START_COL + index)
            ws.range(f"{letter}11").value = col["name"]
    save_workbook(wb)


def add_dynamic_column(wb, name, data_type, choices=None):
    name = name.strip()
    if not name:
        raise ValueError("Nama kolom tidak boleh kosong.")
    if name.casefold() in {x.casefold() for x in FIXED_COLUMNS}:
        raise ValueError("Nama tersebut sudah digunakan oleh kolom bawaan.")

    existing = get_dynamic_columns(wb)
    if any(x["name"].casefold() == name.casefold() for x in existing):
        raise ValueError("Nama kolom sudah ada.")

    cfg = ensure_config_sheet(wb)
    row = max(2, cfg.range(f"A{cfg.cells.last_cell.row}").end("up").row + 1)
    cfg.range(f"A{row}:D{row}").value = [[
        name, data_type, "|".join(choices or []), "Ya"
    ]]
    sync_dynamic_headers(wb)


def set_dynamic_column_active(wb, name, active):
    cfg = ensure_config_sheet(wb)
    last = cfg.range(f"A{cfg.cells.last_cell.row}").end("up").row
    for row in range(2, last + 1):
        if str(cfg.range(f"A{row}").value or "").strip() == name:
            cfg.range(f"D{row}").value = "Ya" if active else "Tidak"
            save_workbook(wb)
            return
    raise ValueError("Kolom tidak ditemukan.")



def delete_dynamic_column(wb, name):
    """
    Hapus kolom tambahan secara permanen:
    - hapus kolom terkait pada seluruh sheet data (mulai J),
    - hapus kolom terkait pada Recycle Bin (mulai H),
    - hapus definisinya dari sheet konfigurasi.
    Kolom bawaan B-I tidak disentuh.
    """
    columns = get_dynamic_columns(wb)
    target_index = next(
        (
            index for index, column in enumerate(columns)
            if column["name"].casefold() == str(name).strip().casefold()
        ),
        None
    )

    if target_index is None:
        raise ValueError(f"Kolom '{name}' tidak ditemukan.")

    # Hapus kolom dinamis dari semua sheet data.
    data_sheets = [
        sheet_name for sheet_name in excel_sheets(wb)
        if sheet_name not in [RECYCLE, CONFIG_SHEET]
    ]

    data_column_letter = column_letter(DYNAMIC_START_COL + target_index)
    for sheet_name in data_sheets:
        ws = wb.sheets[sheet_name]
        ws.api.Columns(data_column_letter).Delete()

    # Recycle Bin memiliki 7 kolom tetap (A:G), lalu kolom dinamis mulai H.
    if RECYCLE in excel_sheets(wb):
        recycle_column_letter = column_letter(8 + target_index)
        wb.sheets[RECYCLE].api.Columns(recycle_column_letter).Delete()

    # Hapus definisi kolom dari sheet konfigurasi.
    cfg = ensure_config_sheet(wb)
    last = cfg.range(f"A{cfg.cells.last_cell.row}").end("up").row
    for row in range(2, last + 1):
        current_name = str(cfg.range(f"A{row}").value or "").strip()
        if current_name.casefold() == str(name).strip().casefold():
            cfg.api.Rows(row).Delete()
            save_workbook(wb)
            return

    raise ValueError(f"Definisi kolom '{name}' tidak ditemukan di konfigurasi.")


def dynamic_cell_value(value, data_type):
    if value is None:
        return None
    if data_type == "Angka":
        try:
            return float(value) if "." in str(value) else int(value)
        except (ValueError, TypeError):
            return 0
    if data_type == "Tanggal":
        return value
    return str(value)


# =========================================================
# PILIH FILE EXCEL
# =========================================================
st.sidebar.title("PENGATURAN DATA")

files_excel = [
    f for f in os.listdir(".")
    if f.lower().endswith(".xlsx")
    and not f.startswith("~$")
]

if not files_excel:
    uploaded_file = st.sidebar.file_uploader(
        "Upload File Excel",
        type=["xlsx"]
    )

    if uploaded_file is None:
        st.title("Dashboard Instagram - Ros In Hotel")
        st.info(
            "Letakkan file Excel di folder aplikasi atau upload "
            "melalui sidebar."
        )
        st.stop()

    FILE = os.path.abspath(uploaded_file.name)

    if not os.path.exists(FILE):
        with open(FILE, "wb") as f:
            f.write(uploaded_file.getvalue())
else:
    selected_file = st.sidebar.selectbox(
        "Pilih File Excel",
        files_excel
    )
    FILE = os.path.abspath(selected_file)


# Pastikan workbook bisa diakses melalui Excel.
try:
    wb = get_workbook(FILE)
    ensure_config_sheet(wb)
    sync_dynamic_headers(wb)
    daftar_sheet = [
        name for name in excel_sheets(wb)
        if name not in [RECYCLE, CONFIG_SHEET]
    ]

    if not daftar_sheet:
        st.sidebar.error("Tidak ada sheet data yang ditemukan.")
        st.stop()

    default_index = (
        daftar_sheet.index("JULI")
        if "JULI" in daftar_sheet
        else 0
    )

    SHEET = st.sidebar.selectbox(
        "Pilih Sheet / Bulan",
        daftar_sheet,
        index=default_index
    )
except Exception as e:
    st.error(
        "Tidak dapat membuka workbook melalui Microsoft Excel. "
        "Pastikan Excel desktop terpasang dan file dapat diakses."
    )
    st.exception(e)
    st.stop()


# =========================================================
# GAMBAR DARI WORKBOOK
# =========================================================
def get_images_from_disk(path, sheet_name, excel_workbook=None):
    """
    Membaca gambar dari salinan sementara workbook yang dibuat oleh Excel.

    Jangan membuka file asli dengan openpyxl karena file dapat sedang
    dikunci/dipegang Excel atau OneDrive. SaveCopyAs membuat snapshot lokal
    tanpa menutup workbook yang sedang digunakan.
    """
    images = {}
    snapshot_path = None
    read_wb = None

    try:
        if excel_workbook is not None:
            # Buat nama file sementara lokal, lalu hapus file kosongnya
            # agar Excel dapat membuat salinan melalui SaveCopyAs.
            fd, snapshot_path = tempfile.mkstemp(
                prefix="rosin_excel_snapshot_",
                suffix=".xlsx"
            )
            os.close(fd)
            os.remove(snapshot_path)

            excel_workbook.api.SaveCopyAs(os.path.abspath(snapshot_path))
            source_path = snapshot_path
        else:
            # Fallback hanya jika fungsi dipanggil tanpa workbook xlwings.
            source_path = path

        read_wb = load_workbook(source_path, data_only=True, read_only=False)

        if sheet_name not in read_wb.sheetnames:
            return images

        read_ws = read_wb[sheet_name]

        for picture in getattr(read_ws, "_images", []):
            anchor = getattr(picture, "anchor", None)
            position = getattr(anchor, "_from", None)

            if position is None:
                continue

            row_number = position.row + 1
            column_number = position.col + 1

            # Gambar konten berada di kolom F.
            if column_number != 6:
                continue

            try:
                raw = picture._data()
                image_format = (
                    getattr(picture, "format", None) or "png"
                ).lower()

                if image_format == "jpg":
                    image_format = "jpeg"

                encoded = base64.b64encode(raw).decode("utf-8")
                images[row_number] = (
                    f"data:image/{image_format};base64,{encoded}"
                )
            except Exception:
                continue

    except Exception as e:
        st.warning(
            "Gambar Excel belum dapat dibaca dari salinan sementara. "
            f"Detail: {e}"
        )

    finally:
        if read_wb is not None:
            try:
                read_wb.close()
            except Exception:
                pass

        if snapshot_path and os.path.exists(snapshot_path):
            try:
                os.remove(snapshot_path)
            except OSError:
                pass

    return images


# =========================================================
# MEMBACA DATA DARI WORKBOOK YANG SEDANG TERBUKA
# =========================================================
def baca_data(wb, sheet_name):
    ws = wb.sheets[sheet_name]
    all_dynamic = get_dynamic_columns(wb)
    last_row = max(ws.range(f"B{ws.cells.last_cell.row}").end("up").row, DATA_START_ROW)
    images = get_images_from_disk(FILE, sheet_name, wb)
    hasil = []
    for row in range(DATA_START_ROW, last_row + 1):
        no = ws.range(f"B{row}").value
        tipe = str(ws.range(f"D{row}").value or "").strip()
        if no is None or not tipe:
            continue
        try:
            no = int(no)
        except (ValueError, TypeError):
            continue
        item = {
            "No": no, "Tanggal": ws.range(f"C{row}").value,
            "Tipe_Konten": tipe, "Judul": ws.range(f"E{row}").value or "",
            "Konten": images.get(row), "Jangkauan": safe_int(ws.range(f"H{row}").value),
            "Interaksi": safe_int(ws.range(f"I{row}").value)
        }
        for i, col in enumerate(all_dynamic):
            item[col["name"]] = ws.range(f"{column_letter(DYNAMIC_START_COL+i)}{row}").value
        hasil.append(item)
    return pd.DataFrame(hasil, columns=FIXED_COLUMNS + [c["name"] for c in all_dynamic])


def cari_baris(ws, no):
    last_row = max(
        ws.range(f"B{ws.cells.last_cell.row}").end("up").row,
        DATA_START_ROW
    )

    for row in range(DATA_START_ROW, last_row + 1):
        value = ws.range(f"B{row}").value
        try:
            if int(value) == int(no):
                return row
        except (ValueError, TypeError):
            continue

    return None


def cari_baris_kosong(ws):
    last_row = max(
        ws.range(f"B{ws.cells.last_cell.row}").end("up").row,
        DATA_START_ROW
    )

    for row in range(DATA_START_ROW, last_row + 1):
        if ws.range(f"B{row}").value is None:
            return row

    return last_row + 1


# =========================================================
# MENGELOLA GAMBAR DI EXCEL
# =========================================================
def hapus_gambar_baris(ws, row):
    """Hapus gambar yang titik awalnya berada di kolom F pada baris itu."""
    try:
        shapes = ws.api.Shapes

        for index in range(shapes.Count, 0, -1):
            shape = shapes.Item(index)

            try:
                top_cell = shape.TopLeftCell
                if (
                    int(top_cell.Row) == int(row)
                    and int(top_cell.Column) == 6
                ):
                    shape.Delete()
            except Exception:
                continue
    except Exception as e:
        raise RuntimeError(f"Gagal menghapus gambar Excel: {e}")


def tambah_gambar(ws, row, image_bytes):
    """Tambahkan gambar ke kolom F pada baris data."""
    hapus_gambar_baris(ws, row)

    temp_path = None

    try:
        with tempfile.NamedTemporaryFile(
            delete=False,
            suffix=".png"
        ) as temp_file:
            temp_file.write(image_bytes)
            temp_path = temp_file.name

        cell = ws.range(f"F{row}")

        with Image.open(temp_path) as pil_image:
            width, height = pil_image.size

        max_width = 100
        max_height = 120
        scale = min(
            max_width / width,
            max_height / height,
            1
        )

        display_width = width * scale
        display_height = height * scale

        ws.pictures.add(
            temp_path,
            name=f"Konten_{row}",
            left=cell.left + 3,
            top=cell.top + 3,
            width=display_width,
            height=display_height
        )

        ws.range(f"{row}:{row}").row_height = max(
            ws.range(f"{row}:{row}").row_height,
            95
        )

    finally:
        if temp_path and os.path.exists(temp_path):
            os.remove(temp_path)


# =========================================================
# TAMBAH / EDIT DATA
# =========================================================
def simpan_data(wb, sheet_name, data, no=None, gambar=None):
    ws = wb.sheets[sheet_name]
    dynamic = get_dynamic_columns(wb)
    if no is None:
        last_no, last_row = 0, max(ws.range(f"B{ws.cells.last_cell.row}").end("up").row, DATA_START_ROW)
        for r in range(DATA_START_ROW, last_row + 1):
            try:
                last_no = max(last_no, int(ws.range(f"B{r}").value))
            except (ValueError, TypeError):
                pass
        no, row = last_no + 1, cari_baris_kosong(ws)
    else:
        row = cari_baris(ws, no)
        if row is None:
            return False
    tanggal, tipe, judul, jangkauan, interaksi, extra = data
    ws.range(f"B{row}:E{row}").value = [[no, tanggal, tipe, judul]]
    ws.range(f"H{row}:I{row}").value = [[jangkauan, interaksi]]
    for i, col in enumerate(dynamic):
        ws.range(f"{column_letter(DYNAMIC_START_COL+i)}{row}").value = extra.get(col["name"])
    if gambar:
        tambah_gambar(ws, row, gambar)
    save_workbook(wb)
    return no


# =========================================================
# HAPUS DAN RECYCLE BIN
# =========================================================
def hapus_data(wb, sheet_name, no):
    ws = wb.sheets[sheet_name]
    row = cari_baris(ws, no)
    if row is None:
        return False
    dynamic = get_dynamic_columns(wb)
    if RECYCLE not in excel_sheets(wb):
        rb = wb.sheets.add(RECYCLE, after=wb.sheets[-1])
    else:
        rb = wb.sheets[RECYCLE]
    headers = ["Sheet_Asal", "No", "Tanggal", "Tipe_Konten", "Judul", "Jangkauan", "Interaksi"] + [c["name"] for c in dynamic]
    rb.range(f"A1:{column_letter(len(headers))}1").value = [headers]
    last = rb.range(f"A{rb.cells.last_cell.row}").end("up").row
    target = max(2, last + 1)
    values = [sheet_name, ws.range(f"B{row}").value, ws.range(f"C{row}").value,
              ws.range(f"D{row}").value, ws.range(f"E{row}").value,
              ws.range(f"H{row}").value, ws.range(f"I{row}").value]
    for i in range(len(dynamic)):
        values.append(ws.range(f"{column_letter(DYNAMIC_START_COL+i)}{row}").value)
    rb.range(f"A{target}:{column_letter(len(headers))}{target}").value = [values]
    hapus_gambar_baris(ws, row)
    for col in ["B", "C", "D", "E", "H", "I"]:
        ws.range(f"{col}{row}").clear_contents()
    for i in range(len(dynamic)):
        ws.range(f"{column_letter(DYNAMIC_START_COL+i)}{row}").clear_contents()
    save_workbook(wb)
    return True


def baca_recycle(wb):
    dynamic = get_dynamic_columns(wb)
    headers = ["Sheet_Asal", "No", "Tanggal", "Tipe_Konten", "Judul", "Jangkauan", "Interaksi"] + [c["name"] for c in dynamic]
    if RECYCLE not in excel_sheets(wb):
        return pd.DataFrame(columns=headers)
    rb = wb.sheets[RECYCLE]
    last = rb.range(f"A{rb.cells.last_cell.row}").end("up").row
    if last < 2:
        return pd.DataFrame(columns=headers)
    end_col = column_letter(len(headers))
    values = rb.range(f"A2:{end_col}{last}").value
    if values and not isinstance(values[0], list):
        values = [values]
    return pd.DataFrame([r for r in (values or []) if r and r[1] is not None], columns=headers)


def pulihkan_data(wb, sheet_name, index):
    if RECYCLE not in excel_sheets(wb):
        raise ValueError("Recycle Bin tidak ditemukan.")
    rb = wb.sheets[RECYCLE]
    dynamic = get_dynamic_columns(wb)
    recycle_row = index + 2
    end_col = column_letter(7 + len(dynamic))
    data = rb.range(f"A{recycle_row}:{end_col}{recycle_row}").value
    if not data or data[1] is None:
        raise ValueError("Data recycle bin tidak ditemukan.")
    target_sheet = data[0] if data[0] in excel_sheets(wb) else sheet_name
    ws = wb.sheets[target_sheet]
    target = cari_baris_kosong(ws)
    ws.range(f"B{target}:E{target}").value = [[data[1], data[2], data[3], data[4]]]
    ws.range(f"H{target}:I{target}").value = [[data[5], data[6]]]
    for i in range(len(dynamic)):
        ws.range(f"{column_letter(DYNAMIC_START_COL+i)}{target}").value = data[7+i] if len(data) > 7+i else None
    rb.range(f"A{recycle_row}:{end_col}{recycle_row}").delete(shift="up")
    save_workbook(wb)


# =========================================================
# REFRESH DATA
# =========================================================
try:
    # Referensi workbook dapat tetap aktif selama sesi Streamlit.
    wb = get_workbook(FILE)
    df = baca_data(wb, SHEET)
except Exception as e:
    st.error("Gagal membaca workbook Excel.")
    st.exception(e)
    st.stop()


# =========================================================
# MENU SIDEBAR
# =========================================================
st.sidebar.markdown("---")
menu = st.sidebar.radio(
    "MENU UTAMA",
    [
        "Dashboard",
        "Tambah",
        "Edit",
        "Hapus Data",
        "Pulihkan Data",
        "Kelola Sheet",
        "Kelola Kolom"
    ]
)


# =========================================================
# DASHBOARD
# =========================================================
if menu == "Dashboard":
    st.title(f"Dashboard Performa Instagram ({SHEET})")

    pilihan = st.sidebar.multiselect(
        "Tipe Konten",
        TIPE,
        default=TIPE
    )

    data = df[df["Tipe_Konten"].isin(pilihan)].copy()

    c1, c2, c3 = st.columns(3)
    c1.metric("Total Posting", len(data))
    c2.metric(
        "Total Jangkauan",
        f"{int(data['Jangkauan'].sum()):,}".replace(",", ".")
    )
    c3.metric(
        "Total Interaksi",
        f"{int(data['Interaksi'].sum()):,}".replace(",", ".")
    )

    warna_tipe = {
        "Selling": "#FF99A8",
        "Promotion": "#FF1A1A",
        "Greeting": "#0066CC",
        "Moment": "#80C4FF"
    }

    kiri, kanan = st.columns(2)

    with kiri:
        st.subheader("Jangkauan Berdasarkan Tipe Konten")
        x_bar = data.groupby(
            "Tipe_Konten",
            as_index=False
        )["Jangkauan"].sum()

        fig_bar = px.bar(
            x_bar,
            x="Tipe_Konten",
            y="Jangkauan",
            color="Tipe_Konten",
            color_discrete_map=warna_tipe,
            category_orders={"Tipe_Konten": TIPE}
        )
        st.plotly_chart(fig_bar, use_container_width=True)

    with kanan:
        st.subheader("Interaksi Berdasarkan Tipe Konten")
        x_pie = data.groupby(
            "Tipe_Konten",
            as_index=False
        )["Interaksi"].sum()

        fig_pie = px.pie(
            x_pie,
            names="Tipe_Konten",
            values="Interaksi",
            color="Tipe_Konten",
            color_discrete_map=warna_tipe,
            category_orders={"Tipe_Konten": TIPE},
            hole=0.4
        )
        st.plotly_chart(fig_pie, use_container_width=True)

    st.divider()
    st.subheader("Daftar Konten Instagram")

    tampil = data.copy()
    tampil["Tanggal"] = pd.to_datetime(
        tampil["Tanggal"],
        errors="coerce",
        dayfirst=True
    ).dt.strftime("%d-%m-%Y")

    tampil = tampil[[
        "No", "Tanggal", "Tipe_Konten", "Judul", "Konten",
        "Jangkauan", "Interaksi"
    ] + [c["name"] for c in active_dynamic_columns(wb)]]

    tampil.columns = [
        "No", "Tanggal", "Tipe Konten", "Judul Konten",
        "Konten", "Jangkauan", "Interaksi"
    ] + [c["name"] for c in active_dynamic_columns(wb)]

    st.dataframe(
        tampil,
        use_container_width=True,
        hide_index=True,
        row_height=140,
        column_config={
            "No": st.column_config.NumberColumn(
                "No",
                width="small"
            ),
            "Tanggal": st.column_config.TextColumn(
                "Tanggal",
                width="medium"
            ),
            "Tipe Konten": st.column_config.TextColumn(
                "Tipe Konten",
                width="medium"
            ),
            "Judul Konten": st.column_config.TextColumn(
                "Judul Konten",
                width="large"
            ),
            "Konten": st.column_config.ImageColumn(
                "Konten",
                width="medium"
            ),
            "Jangkauan": st.column_config.NumberColumn(
                "Jangkauan",
                format="%d"
            ),
            "Interaksi": st.column_config.NumberColumn(
                "Interaksi",
                format="%d"
            )
        }
    )


# =========================================================
# TAMBAH
# =========================================================
elif menu == "Tambah":
    st.title(f"Tambah Data ({SHEET})")

    with st.form("form_tambah", clear_on_submit=True):
        tanggal = st.date_input("Tanggal")
        tipe = st.selectbox("Tipe Konten", TIPE)
        judul = st.text_input("Judul Konten")
        gambar = st.file_uploader(
            "Upload Gambar Konten",
            type=["jpg", "jpeg", "png"]
        )
        jangkauan = st.number_input(
            "Jangkauan",
            min_value=0,
            step=1
        )
        interaksi = st.number_input(
            "Interaksi",
            min_value=0,
            step=1
        )
        extra_values = {}
        for col in active_dynamic_columns(wb):
            key = f"add_{col['name']}"
            if col["type"] == "Angka":
                extra_values[col["name"]] = st.number_input(col["name"], min_value=0.0, step=1.0, key=key)
            elif col["type"] == "Tanggal":
                extra_values[col["name"]] = st.date_input(col["name"], key=key)
            elif col["type"] == "Pilihan":
                extra_values[col["name"]] = st.selectbox(col["name"], col["choices"] or ["-"], key=key)
            else:
                extra_values[col["name"]] = st.text_input(col["name"], key=key)

        submit = st.form_submit_button(
            "Simpan",
            use_container_width=True
        )

    if gambar:
        st.image(gambar, width=180)

    if submit:
        if not judul.strip():
            st.error("Judul konten wajib diisi.")
        else:
            try:
                nomor = simpan_data(
                    wb,
                    SHEET,
                    [
                        tanggal,
                        tipe,
                        judul.strip(),
                        int(jangkauan),
                        int(interaksi),
                        extra_values
                    ],
                    gambar=gambar.getvalue() if gambar else None
                )
                st.success(f"Data berhasil ditambahkan. Nomor: {nomor}")
                st.rerun()
            except Exception as e:
                st.error(f"Gagal menyimpan data: {e}")


# =========================================================
# EDIT
# =========================================================
elif menu == "Edit":
    st.title(f"Edit Data ({SHEET})")

    if df.empty:
        st.warning("Belum ada data.")
    else:
        no = st.selectbox("Pilih No.", df["No"].tolist())
        d = df[df["No"] == no].iloc[0]

        tipe_lama = (
            d["Tipe_Konten"]
            if d["Tipe_Konten"] in TIPE
            else TIPE[0]
        )

        tanggal_lama = pd.to_datetime(
            d["Tanggal"],
            errors="coerce",
            dayfirst=True
        )

        if pd.isna(tanggal_lama):
            tanggal_lama = pd.Timestamp.today()

        st.write(f"**Judul:** {d['Judul']}")

        if d["Konten"]:
            st.image(d["Konten"], width=180)

        with st.form("form_edit"):
            tanggal = st.date_input(
                "Tanggal",
                value=tanggal_lama.date()
            )
            tipe = st.selectbox(
                "Tipe Konten",
                TIPE,
                index=TIPE.index(tipe_lama)
            )
            judul = st.text_input(
                "Judul Konten",
                value=str(d["Judul"])
            )
            gambar = st.file_uploader(
                "Ganti Gambar (opsional)",
                type=["jpg", "jpeg", "png"]
            )
            jangkauan = st.number_input(
                "Jangkauan",
                min_value=0,
                value=int(d["Jangkauan"]),
                step=1
            )
            interaksi = st.number_input(
                "Interaksi",
                min_value=0,
                value=int(d["Interaksi"]),
                step=1
            )
            extra_values = {}
            for col in active_dynamic_columns(wb):
                current = d.get(col["name"])
                key = f"edit_{col['name']}"
                if col["type"] == "Angka":
                    extra_values[col["name"]] = st.number_input(col["name"], min_value=0.0, value=float(current or 0), step=1.0, key=key)
                elif col["type"] == "Tanggal":
                    parsed = pd.to_datetime(current, errors="coerce")
                    default_date = parsed.date() if not pd.isna(parsed) else pd.Timestamp.today().date()
                    extra_values[col["name"]] = st.date_input(col["name"], value=default_date, key=key)
                elif col["type"] == "Pilihan":
                    opts = col["choices"] or ["-"]
                    selected = current if current in opts else opts[0]
                    extra_values[col["name"]] = st.selectbox(col["name"], opts, index=opts.index(selected), key=key)
                else:
                    extra_values[col["name"]] = st.text_input(col["name"], value=str(current or ""), key=key)

            submit = st.form_submit_button(
                "Update",
                use_container_width=True
            )

        if submit:
            if not judul.strip():
                st.error("Judul konten wajib diisi.")
            else:
                try:
                    simpan_data(
                        wb,
                        SHEET,
                        [
                            tanggal,
                            tipe,
                            judul.strip(),
                            int(jangkauan),
                            int(interaksi),
                            extra_values
                        ],
                        no=no,
                        gambar=gambar.getvalue() if gambar else None
                    )
                    st.success("Data berhasil diperbarui.")
                    st.rerun()
                except Exception as e:
                    st.error(f"Gagal mengubah data: {e}")


# =========================================================
# HAPUS
# =========================================================
elif menu == "Hapus Data":
    st.title(f"Hapus Data ({SHEET})")

    if df.empty:
        st.warning("Belum ada data.")
    else:
        no = st.selectbox("Pilih No.", df["No"].tolist())
        d = df[df["No"] == no].iloc[0]

        st.write(f"**Judul:** {d['Judul']}")
        st.write(f"**Tipe:** {d['Tipe_Konten']}")

        if d["Konten"]:
            st.image(d["Konten"], width=180)

        yakin = st.checkbox("Saya yakin ingin menghapus data ini.")

        if st.button("Hapus Data", use_container_width=True):
            if not yakin:
                st.error("Centang konfirmasi terlebih dahulu.")
            else:
                try:
                    hapus_data(wb, SHEET, no)
                    st.success("Data dipindahkan ke Recycle Bin.")
                    st.rerun()
                except Exception as e:
                    st.error(f"Gagal menghapus data: {e}")


# =========================================================
# PULIHKAN
# =========================================================
elif menu == "Pulihkan Data":
    st.title("Pulihkan Data")

    rb = baca_recycle(wb)

    if rb.empty:
        st.success("Recycle Bin kosong.")
    else:
        tampil_rb = rb.copy()
        tampil_rb["Tanggal"] = pd.to_datetime(
            tampil_rb["Tanggal"],
            errors="coerce",
            dayfirst=True
        ).dt.strftime("%d-%m-%Y")

        tampil_rb.columns = [
            "Sheet Asal", "No", "Tanggal", "Tipe Konten",
            "Judul Konten", "Jangkauan", "Interaksi"
        ] + [c["name"] for c in get_dynamic_columns(wb)]

        st.dataframe(
            tampil_rb,
            use_container_width=True,
            hide_index=True
        )

        index_pulih = st.selectbox(
            "Pilih data yang akan dipulihkan",
            range(len(rb)),
            format_func=lambda i: (
                f"No. {rb.iloc[i]['No']} - {rb.iloc[i]['Judul']}"
            )
        )

        if st.button("Pulihkan", use_container_width=True):
            try:
                pulihkan_data(wb, SHEET, index_pulih)
                st.success("Data berhasil dipulihkan.")
                st.rerun()
            except Exception as e:
                st.error(f"Gagal memulihkan data: {e}")


# =========================================================
# KELOLA SHEET
# =========================================================
elif menu == "Kelola Sheet":
    st.title("Kelola Sheet / Bulan")

    tab_tambah, tab_hapus = st.tabs([
        "Buat Sheet Baru",
        "Hapus Sheet"
    ])

    with tab_tambah:
        st.subheader("Buat Sheet Bulan Baru")

        with st.form("form_sheet_baru"):
            nama_baru = st.text_input(
                "Nama Sheet Baru (contoh: AGUSTUS)"
            ).strip().upper()

            submit_buat = st.form_submit_button(
                "Buat Sheet Baru",
                use_container_width=True
            )

        if submit_buat:
            if not nama_baru:
                st.error("Nama sheet tidak boleh kosong.")
            elif len(nama_baru) > 31 or any(
                char in nama_baru for char in r'[]:*?/\\'
            ):
                st.error("Nama sheet tidak valid (maksimal 31 karakter).")
            elif nama_baru in excel_sheets(wb):
                st.warning("Nama sheet sudah digunakan.")
            else:
                try:
                    source = wb.sheets[SHEET]
                    source.api.Copy(After=wb.sheets[-1].api)
                    new_ws = wb.sheets.active
                    new_ws.name = nama_baru

                    last_row = max(
                        new_ws.range(
                            f"B{new_ws.cells.last_cell.row}"
                        ).end("up").row,
                        DATA_START_ROW
                    )

                    for row in range(DATA_START_ROW, last_row + 1):
                        for col in ["B", "C", "D", "E", "H", "I"]:
                            new_ws.range(f"{col}{row}").clear_contents()
                        for index, _col in enumerate(get_dynamic_columns(wb)):
                            new_ws.range(
                                f"{column_letter(DYNAMIC_START_COL + index)}{row}"
                            ).clear_contents()

                    # Hapus gambar konten yang ikut tersalin.
                    for index in range(new_ws.api.Shapes.Count, 0, -1):
                        shape = new_ws.api.Shapes.Item(index)
                        try:
                            if int(shape.TopLeftCell.Row) >= DATA_START_ROW:
                                shape.Delete()
                        except Exception:
                            continue

                    save_workbook(wb)
                    st.success(f"Sheet '{nama_baru}' berhasil dibuat.")
                    st.rerun()
                except Exception as e:
                    st.error(f"Gagal membuat sheet: {e}")

    with tab_hapus:
        st.subheader("Hapus Sheet")

        sheet_valid = [
            name for name in excel_sheets(wb)
            if name != RECYCLE
        ]

        if len(sheet_valid) <= 1:
            st.info("Minimal harus ada satu sheet data.")
        else:
            sheet_hapus = st.selectbox(
                "Pilih Sheet yang ingin dihapus",
                sheet_valid
            )
            konfirmasi = st.checkbox(
                f"Saya yakin ingin menghapus sheet '{sheet_hapus}'."
            )

            if st.button("Hapus Sheet", use_container_width=True):
                if not konfirmasi:
                    st.error("Centang konfirmasi terlebih dahulu.")
                else:
                    try:
                        wb.sheets[sheet_hapus].delete()
                        save_workbook(wb)
                        st.success(
                            f"Sheet '{sheet_hapus}' berhasil dihapus."
                        )
                        st.rerun()
                    except Exception as e:
                        st.error(f"Gagal menghapus sheet: {e}")


# =========================================================
# KELOLA KOLOM DINAMIS
# =========================================================
elif menu == "Kelola Kolom":
    st.title("Kelola Kolom Tambahan")
    st.caption("Kolom tambahan disimpan mulai kolom J pada setiap sheet. Kolom bawaan dan gambar di kolom F tetap dipertahankan.")
    tab_add, tab_manage = st.tabs(["Tambah Kolom", "Daftar Kolom"])
    with tab_add:
        with st.form("form_tambah_kolom"):
            nama = st.text_input("Nama Kolom", placeholder="Contoh: Link Instagram")
            tipe_data = st.selectbox("Tipe Data", ["Teks", "Angka", "Tanggal", "Pilihan"])
            pilihan = st.text_input("Daftar Pilihan (pisahkan dengan |)", disabled=tipe_data != "Pilihan")
            submit_col = st.form_submit_button("Tambahkan Kolom", use_container_width=True)
        if submit_col:
            try:
                opsi = [x.strip() for x in pilihan.split("|") if x.strip()]
                if tipe_data == "Pilihan" and not opsi:
                    st.error("Masukkan minimal satu pilihan.")
                else:
                    add_dynamic_column(wb, nama, tipe_data, opsi)
                    st.success(f"Kolom '{nama}' berhasil ditambahkan.")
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
                    if c.button("Nonaktifkan", key=f"disable_{col['name']}"):
                        set_dynamic_column_active(wb, col["name"], False)
                        st.rerun()
                else:
                    if c.button("Aktifkan", key=f"enable_{col['name']}"):
                        set_dynamic_column_active(wb, col["name"], True)
                        st.rerun()

            st.divider()
            st.subheader("Hapus Kolom")
            st.warning(
                "Penghapusan bersifat permanen. Isi kolom yang dipilih akan "
                "dihapus dari seluruh sheet data dan Recycle Bin."
            )
            pilihan_hapus = st.selectbox(
                "Pilih kolom tambahan yang ingin dihapus",
                [col["name"] for col in cols],
                key="pilih_kolom_hapus"
            )
            konfirmasi_hapus = st.checkbox(
                f"Saya yakin ingin menghapus kolom '{pilihan_hapus}' beserta seluruh datanya.",
                key="konfirmasi_hapus_kolom"
            )
            if st.button(
                "Hapus Kolom Permanen",
                type="primary",
                use_container_width=True
            ):
                if not konfirmasi_hapus:
                    st.error("Centang konfirmasi terlebih dahulu.")
                else:
                    try:
                        delete_dynamic_column(wb, pilihan_hapus)
                        st.success(
                            f"Kolom '{pilihan_hapus}' berhasil dihapus dari seluruh sheet."
                        )
                        st.rerun()
                    except Exception as e:
                        st.error(f"Gagal menghapus kolom: {e}")
