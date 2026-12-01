import sqlite3
from pathlib import Path
from datetime import date, datetime, timedelta

import pandas as pd
import streamlit as st


# =========================================================
# CONFIG
# =========================================================

st.set_page_config(
    page_title="PO Tracker & Supplier Reminder",
    page_icon="📦",
    layout="wide"
)

DB_PATH = Path(__file__).resolve().parent / "po_tracker.db"

STATUSES = [
    "Menunggu",
    "Sudah Datang",
    "Dibatalkan",
    "Done"
]


# =========================================================
# DATABASE
# =========================================================

def connect_db():
    conn = sqlite3.connect(DB_PATH, check_same_thread=False)
    conn.row_factory = sqlite3.Row
    return conn


def init_db():
    with connect_db() as conn:

        conn.execute("""
            CREATE TABLE IF NOT EXISTS purchase_orders (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                doc_num TEXT NOT NULL,
                doc_group TEXT DEFAULT '',
                bp TEXT DEFAULT '',
                status TEXT NOT NULL DEFAULT 'Menunggu',
                date TEXT NOT NULL,
                ref_num TEXT DEFAULT '',
                currency TEXT DEFAULT 'IDR',
                doc_total TEXT DEFAULT '',
                user TEXT DEFAULT '',
                created_date TEXT DEFAULT '',
                control TEXT DEFAULT '',
                eta_start TEXT DEFAULT '',
                eta_end TEXT DEFAULT '',
                reminder_date TEXT DEFAULT '',
                notes TEXT DEFAULT ''
            )
        """)

        # Kolom tambahan untuk detail item dari Excel baru
        new_columns = {
            "item_code": "TEXT DEFAULT ''",
            "item_name": "TEXT DEFAULT ''",
            "qty_po": "TEXT DEFAULT ''",
            "grpo": "TEXT DEFAULT ''",
            "open_qty": "TEXT DEFAULT ''",
            "uom": "TEXT DEFAULT ''",
            "custom_number": "TEXT DEFAULT ''",
            "row_key": "TEXT DEFAULT ''"
        }

        existing_columns = {
            row["name"].lower()
            for row in conn.execute(
                "PRAGMA table_info(purchase_orders)"
            ).fetchall()
        }

        for column, definition in new_columns.items():
            if column not in existing_columns:
                conn.execute(
                    f"ALTER TABLE purchase_orders "
                    f"ADD COLUMN {column} {definition}"
                )

        # Status Closed lama di database menjadi Done
        conn.execute("""
            UPDATE purchase_orders
            SET status = 'Done'
            WHERE LOWER(TRIM(status)) IN ('closed', 'done')
        """)

        conn.commit()


# =========================================================
# STATUS
# =========================================================

def clean_cell(value):
    if value is None or pd.isna(value):
        return ""

    return str(value).strip()


def normalize_status(value):
    status = clean_cell(value).lower()

    if status in [
        "closed",
        "done",
        "complete",
        "completed",
        "selesai"
    ]:
        return "Done"

    if status in [
        "sudah datang",
        "received",
        "delivered"
    ]:
        return "Sudah Datang"

    if status in [
        "dibatalkan",
        "cancelled",
        "canceled"
    ]:
        return "Dibatalkan"

    # Status Open atau kosong dianggap Menunggu
    return "Menunggu"


# =========================================================
# FETCH DATA
# =========================================================

def fetch_orders():

    with connect_db() as conn:
        rows = conn.execute("""
            SELECT *
            FROM purchase_orders
            ORDER BY date DESC, id DESC
        """).fetchall()

    df = pd.DataFrame([dict(row) for row in rows])

    if not df.empty:
        df["status"] = df["status"].apply(normalize_status)

    return df


# =========================================================
# ADD DATA
# =========================================================

def add_order(values):

    with connect_db() as conn:

        conn.execute("""
            INSERT INTO purchase_orders (
                doc_num,
                doc_group,
                bp,
                status,
                date,
                ref_num,
                currency,
                doc_total,
                user,
                created_date,
                control,
                eta_start,
                eta_end,
                reminder_date,
                notes,
                item_code,
                item_name,
                qty_po,
                grpo,
                open_qty,
                uom,
                custom_number,
                row_key
            )
            VALUES (
                ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?,
                ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?
            )
        """, values)

        conn.commit()


# =========================================================
# UPDATE / DELETE
# =========================================================

def update_status(order_id, status):

    with connect_db() as conn:

        conn.execute("""
            UPDATE purchase_orders
            SET status = ?
            WHERE id = ?
        """, (
            normalize_status(status),
            int(order_id)
        ))

        conn.commit()


def delete_order(order_id):

    with connect_db() as conn:

        conn.execute("""
            DELETE FROM purchase_orders
            WHERE id = ?
        """, (int(order_id),))

        conn.commit()


# =========================================================
# DATE
# =========================================================

def parse_date(value):

    if value is None or pd.isna(value):
        return None

    if not str(value).strip():
        return None

    try:
        return pd.to_datetime(value, errors="raise").date()

    except Exception:
        return None


def date_from_text(value):
    return parse_date(value)


# =========================================================
# REMINDER
# =========================================================

def get_alert(row, today):

    status = normalize_status(
        row.get("status", row.get("Status", ""))
    )

    # Status selesai tidak dihitung terlambat
    if status == "Done":
        return "Done"

    if status == "Dibatalkan":
        return "Dibatalkan"

    if status == "Sudah Datang":
        return "Sudah Datang"

    if status != "Menunggu":
        return "Status tidak diketahui"

    start = date_from_text(
        row.get("eta_start", row.get("Min Del. Date"))
    )

    end = date_from_text(
        row.get("eta_end", row.get("Max Del. Date"))
    )

    reminder = date_from_text(
        row.get("reminder_date", row.get("Tanggal Reminder"))
    )

    if start is None or end is None:
        return "Data tanggal tidak valid"

    if today > end:
        return "Terlambat — follow up segera"

    if start <= today <= end:
        return "Perkiraan datang — cek supplier"

    if reminder is not None and today >= reminder:
        return "Reminder supplier"

    return "Dalam proses"


# =========================================================
# EXCEL HEADER
# =========================================================

def normalize_header(value):

    text = str(value)

    text = text.replace("\xa0", " ")
    text = text.strip().lower()
    text = text.replace(".", "")

    return " ".join(text.split())


# =========================================================
# IMPORT EXCEL
# =========================================================

def import_excel(uploaded_file):

    df_excel = pd.read_excel(uploaded_file)

    # Normalisasi nama header
    df_excel.columns = [
        normalize_header(column)
        for column in df_excel.columns
    ]

    # Mapping kolom Excel baru
    column_map = {
        "user": "user",
        "bp name": "bp",
        "date po": "date",
        "min del date": "eta_start",
        "max del date": "eta_end",
        "item code": "item_code",
        "item name": "item_name",
        "qty po": "qty_po",
        "grpo": "grpo",
        "open qty": "open_qty",
        "status": "status",
        "uom": "uom",
        "doc num": "doc_num",
        "custom number": "custom_number",
        "key": "row_key"
    }

    chosen = {}

    for excel_header, internal_name in column_map.items():

        if excel_header in df_excel.columns:
            chosen[internal_name] = excel_header

    # Kolom wajib
    required_columns = [
        "doc_num",
        "bp",
        "date",
        "eta_start",
        "eta_end",
        "item_code",
        "item_name",
        "qty_po",
        "open_qty",
        "status"
    ]

    missing_columns = [
        column
        for column in required_columns
        if column not in chosen
    ]

    if missing_columns:

        raise ValueError(
            "Kolom Excel tidak ditemukan: "
            + ", ".join(missing_columns)
            + ". Periksa kembali header Excel."
        )

    # Ambil key yang sudah pernah diimport
    with connect_db() as conn:

        existing_keys = {
            clean_cell(row[0])
            for row in conn.execute("""
                SELECT row_key
                FROM purchase_orders
                WHERE TRIM(COALESCE(row_key, '')) <> ''
            """).fetchall()
        }

    success = 0
    skipped = 0
    errors = []

    for idx, row in df_excel.iterrows():

        try:

            def val(key):

                if key not in chosen:
                    return ""

                return clean_cell(row[chosen[key]])

            # Ambil data Excel
            po_number = val("doc_num")
            supplier = val("bp")

            po_date = parse_date(
                row[chosen["date"]]
            )

            min_date = parse_date(
                row[chosen["eta_start"]]
            )

            max_date = parse_date(
                row[chosen["eta_end"]]
            )

            # Validasi data
            if not po_number:
                raise ValueError("Doc. Num kosong")

            if not supplier:
                raise ValueError("BP Name kosong")

            if po_date is None:
                raise ValueError("Date po kosong atau tidak valid")

            if min_date is None:
                raise ValueError("Min Del. Date kosong atau tidak valid")

            if max_date is None:
                raise ValueError("Max Del. Date kosong atau tidak valid")

            if max_date < min_date:
                raise ValueError(
                    "Max Del. Date lebih awal dari Min Del. Date"
                )

            # Key untuk mencegah import ulang
            row_key = val("row_key")

            if row_key and row_key in existing_keys:
                skipped += 1
                continue

            # Normalisasi status
            status = normalize_status(
                val("status")
            )

            # Reminder 2 hari sebelum Min Del. Date
            reminder_date = min_date - timedelta(days=2)

            created_date = datetime.now().isoformat(
                timespec="seconds"
            )

            # Simpan ke database
            values = (
                po_number,
                "",
                supplier,
                status,
                po_date.isoformat(),
                val("custom_number"),
                "IDR",
                "",
                val("user"),
                created_date,
                "",
                min_date.isoformat(),
                max_date.isoformat(),
                reminder_date.isoformat(),
                "",
                val("item_code"),
                val("item_name"),
                val("qty_po"),
                val("grpo"),
                val("open_qty"),
                val("uom"),
                val("custom_number"),
                row_key
            )

            add_order(values)

            success += 1

            if row_key:
                existing_keys.add(row_key)

        except Exception as exc:

            errors.append(
                f"Baris Excel {idx + 2}: {exc}"
            )

    return success, skipped, errors


# =========================================================
# START APP
# =========================================================

init_db()

today = date.today()

st.title("📦 PO Tracker & Supplier Reminder")

st.caption(
    "Upload Excel PO, pantau tanggal pengiriman, "
    "dan follow up supplier."
)

df = fetch_orders()


# =========================================================
# METRICS
# =========================================================

if not df.empty:

    active = df[
        df["status"] == "Menunggu"
    ].copy()

    active_alerts = active.apply(
        lambda row: get_alert(row, today),
        axis=1
    )

    late_count = int(
        (
            active_alerts
            == "Terlambat — follow up segera"
        ).sum()
    )

    reminder_count = int(
        (
            active_alerts
            == "Reminder supplier"
        ).sum()
    )

    arrival_count = int(
        (
            active_alerts
            == "Perkiraan datang — cek supplier"
        ).sum()
    )

    done_count = int(
        (df["status"] == "Done").sum()
    )

else:

    active = pd.DataFrame()

    late_count = 0
    reminder_count = 0
    arrival_count = 0
    done_count = 0


result_container = st.empty()

c1, c2, c3, c4, c5 = st.columns(5)


if c1.button(f"PO Aktif\n{len(active)}"):

    result_container.dataframe(
        active,
        use_container_width=True
    )


if c2.button(f"Perlu Reminder\n{reminder_count}"):

    filtered = active[
        active.apply(
            lambda row: get_alert(row, today)
            == "Reminder supplier",
            axis=1
        )
    ]

    result_container.dataframe(
        filtered,
        use_container_width=True
    )


if c3.button(f"Dalam Rentang Kedatangan\n{arrival_count}"):

    filtered = active[
        active.apply(
            lambda row: get_alert(row, today)
            == "Perkiraan datang — cek supplier",
            axis=1
        )
    ]

    result_container.dataframe(
        filtered,
        use_container_width=True
    )


if c4.button(f"Terlambat\n{late_count}"):

    filtered = active[
        active.apply(
            lambda row: get_alert(row, today)
            == "Terlambat — follow up segera",
            axis=1
        )
    ]

    result_container.dataframe(
        filtered,
        use_container_width=True
    )


if c5.button(f"Selesai (Done)\n{done_count}"):

    filtered = df[
        df["status"] == "Done"
    ]

    result_container.dataframe(
        filtered,
        use_container_width=True
    )


# =========================================================
# TABS
# =========================================================

tab_add, tab_monitor, tab_manage = st.tabs([
    "➕ Input PO",
    "🔔 Monitoring & Reminder",
    "🗂️ Kelola PO"
])


# =========================================================
# TAB INPUT / UPLOAD EXCEL
# =========================================================

with tab_add:

    st.subheader("Upload Excel PO")

    st.write(
        "Excel menggunakan kolom: User, BP Name, Date po, "
        "Min Del. Date, Max Del. Date, Item Code, Item Name, "
        "Qty PO, GRPO, Open Qty, Status, UoM, Doc. Num, "
        "Custom Number, key."
    )

    uploaded_file = st.file_uploader(
        "Pilih file Excel PO",
        type=["xls", "xlsx"],
        key="po_excel_upload"
    )

    if uploaded_file is not None:

        if st.button(
            "Import Excel",
            key="import_po_button"
        ):

            try:

                count, skipped, errors = import_excel(
                    uploaded_file
                )

                if count:
                    st.success(
                        f"Berhasil mengimpor {count} baris PO/item."
                    )

                if skipped:
                    st.info(
                        f"{skipped} baris dilewati karena key "
                        "sudah pernah diimport."
                    )

                if errors:

                    st.warning(
                        "Ada baris Excel yang gagal diimport:"
                    )

                    for error in errors[:50]:
                        st.write("- " + error)

                    if len(errors) > 50:
                        st.caption(
                            f"Dan {len(errors) - 50} error lainnya."
                        )

                st.rerun()

            except Exception as exc:

                st.error(
                    f"Gagal membaca/import Excel: {exc}"
                )


# =========================================================
# TAB MONITORING
# =========================================================

with tab_monitor:

    st.subheader("Monitoring PO & Reminder")

    if df.empty:

        st.info("Belum ada data PO.")

    else:

        display = df.copy()

        display["Reminder"] = display.apply(
            lambda row: get_alert(row, today),
            axis=1
        )

        display = display.rename(columns={
            "doc_num": "Doc. Num",
            "bp": "BP Name",
            "date": "Date po",
            "eta_start": "Min Del. Date",
            "eta_end": "Max Del. Date",
            "item_code": "Item Code",
            "item_name": "Item Name",
            "qty_po": "Qty PO",
            "grpo": "GRPO",
            "open_qty": "Open Qty",
            "uom": "UoM",
            "custom_number": "Custom Number",
            "row_key": "key",
            "status": "Status"
        })

        columns_to_show = [
            "id",
            "Doc. Num",
            "BP Name",
            "Date po",
            "Item Code",
            "Item Name",
            "Qty PO",
            "GRPO",
            "Open Qty",
            "UoM",
            "Min Del. Date",
            "Max Del. Date",
            "Status",
            "Reminder",
            "Custom Number",
            "key"
        ]

        st.dataframe(
            display[
                [
                    column
                    for column in columns_to_show
                    if column in display.columns
                ]
            ],
            use_container_width=True
        )


# =========================================================
# TAB KELOLA PO
# =========================================================

with tab_manage:

    st.subheader("Kelola PO")

    if df.empty:

        st.info("Belum ada data PO untuk dikelola.")

    else:

        options = df["id"].tolist()

        selected_id = st.selectbox(
            "Pilih baris PO",
            options,
            format_func=lambda x: (
                f"ID {x} — "
                f"{df.loc[df['id'] == x, 'doc_num'].iloc[0]} | "
                f"{df.loc[df['id'] == x, 'item_code'].iloc[0]}"
            )
        )

        order = df[
            df["id"] == selected_id
        ].iloc[0]

        st.write(f"**Doc. Num:** {order['doc_num']}")
        st.write(f"**BP Name:** {order['bp']}")
        st.write(f"**Item Code:** {order['item_code']}")
        st.write(f"**Item Name:** {order['item_name']}")
        st.write(f"**Qty PO:** {order['qty_po']}")
        st.write(f"**GRPO:** {order['grpo']}")
        st.write(f"**Open Qty:** {order['open_qty']}")
        st.write(f"**UoM:** {order['uom']}")
        st.write(f"**Status:** {order['status']}")
        st.write(f"**Date po:** {order['date']}")
        st.write(f"**Min Del. Date:** {order['eta_start']}")
        st.write(f"**Max Del. Date:** {order['eta_end']}")
        st.write(f"**Custom Number:** {order['custom_number']}")
        st.write(f"**key:** {order['row_key']}")

        current_status = normalize_status(
            order["status"]
        )

        new_status = st.selectbox(
            "Update status PO",
            STATUSES,
            index=STATUSES.index(current_status)
        )

        if st.button(
            "Simpan perubahan status",
            key="update_status_button"
        ):

            update_status(
                selected_id,
                new_status
            )

            st.success(
                "Status berhasil diperbarui."
            )

            st.rerun()

        if st.button(
            "Hapus baris PO ini",
            key="delete_po_button"
        ):

            delete_order(selected_id)

            st.success(
                "Baris PO berhasil dihapus."
            )

            st.rerun()
