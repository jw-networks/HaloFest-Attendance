from __future__ import annotations

import os
import re
import sqlite3
import zipfile
from datetime import datetime
from io import BytesIO
from pathlib import Path
from typing import Optional

import pandas as pd
import streamlit as st
from openpyxl import Workbook
from openpyxl.drawing.image import Image as XLImage
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from PIL import Image, ImageOps

APP_TITLE = "HaloWC Attendance Registration"
BASE_DIR = Path(__file__).resolve().parent
DATA_DIR = BASE_DIR / "data"
PHOTO_DIR = DATA_DIR / "photos"
THUMB_DIR = DATA_DIR / "thumbs"
DB_PATH = DATA_DIR / "registrations.db"
THUMB_SIZE = 140

DATA_DIR.mkdir(exist_ok=True)
PHOTO_DIR.mkdir(parents=True, exist_ok=True)
THUMB_DIR.mkdir(parents=True, exist_ok=True)

YES_NO = ["Yes", "No"]


def get_admin_password() -> str:
    try:
        return st.secrets.get("ADMIN_PASSWORD", os.environ.get("HALOWC_ADMIN_PASSWORD", "changeme"))
    except Exception:
        return os.environ.get("HALOWC_ADMIN_PASSWORD", "changeme")


def connect_db() -> sqlite3.Connection:
    conn = sqlite3.connect(DB_PATH, check_same_thread=False)
    conn.row_factory = sqlite3.Row
    return conn


def init_db() -> None:
    with connect_db() as conn:
        conn.execute(
            """
            CREATE TABLE IF NOT EXISTS registrations (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                created_at TEXT NOT NULL,
                first_name TEXT NOT NULL,
                last_name TEXT NOT NULL,
                forum_username TEXT NOT NULL,
                email TEXT NOT NULL,
                purchased_ticket TEXT NOT NULL,
                handler TEXT NOT NULL,
                concert TEXT NOT NULL,
                cosplay_contest TEXT NOT NULL,
                makers_contest TEXT NOT NULL,
                social_media_handles TEXT,
                photo_filename TEXT NOT NULL,
                thumb_filename TEXT NOT NULL
            )
            """
        )
        conn.commit()


def safe_slug(value: str) -> str:
    value = value.strip().lower()
    value = re.sub(r"[^a-z0-9]+", "_", value)
    return value.strip("_") or "attendee"


def unique_filename(first: str, last: str, username: str, suffix: str = ".jpg") -> str:
    base = safe_slug(f"{last}_{first}_{username}")
    stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    return f"{base}_{stamp}{suffix}"


def process_photo(uploaded_file, first: str, last: str, username: str) -> tuple[str, str]:
    image = Image.open(uploaded_file).convert("RGB")
    filename = unique_filename(first, last, username)
    photo_path = PHOTO_DIR / filename
    thumb_path = THUMB_DIR / filename

    # Save a web-friendly original, capped to a reasonable max dimension.
    original = image.copy()
    original.thumbnail((1800, 1800), Image.LANCZOS)
    original.save(photo_path, format="JPEG", quality=90, optimize=True)

    # Crop/pad to a consistent square thumbnail.
    thumb = ImageOps.fit(image, (THUMB_SIZE, THUMB_SIZE), method=Image.LANCZOS, centering=(0.5, 0.5))
    thumb.save(thumb_path, format="JPEG", quality=90, optimize=True)
    return filename, filename


def insert_registration(data: dict) -> None:
    with connect_db() as conn:
        conn.execute(
            """
            INSERT INTO registrations (
                created_at, first_name, last_name, forum_username, email,
                purchased_ticket, handler, concert, cosplay_contest, makers_contest,
                social_media_handles, photo_filename, thumb_filename
            ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
            """,
            (
                datetime.now().isoformat(timespec="seconds"),
                data["first_name"], data["last_name"], data["forum_username"], data["email"],
                data["purchased_ticket"], data["handler"], data["concert"],
                data["cosplay_contest"], data["makers_contest"], data.get("social_media_handles", ""),
                data["photo_filename"], data["thumb_filename"],
            ),
        )
        conn.commit()


def load_registrations() -> pd.DataFrame:
    with connect_db() as conn:
        df = pd.read_sql_query("SELECT * FROM registrations ORDER BY created_at DESC", conn)
    return df


def delete_registration(row_id: int) -> None:
    with connect_db() as conn:
        row = conn.execute("SELECT photo_filename, thumb_filename FROM registrations WHERE id = ?", (row_id,)).fetchone()
        conn.execute("DELETE FROM registrations WHERE id = ?", (row_id,))
        conn.commit()
    if row:
        for folder, filename in [(PHOTO_DIR, row["photo_filename"]), (THUMB_DIR, row["thumb_filename"] )]:
            path = folder / filename
            if path.exists():
                path.unlink()


def filtered_df(df: pd.DataFrame) -> pd.DataFrame:
    if df.empty:
        return df

    search = st.text_input("Search", placeholder="Name, username, email, or social handle")
    col1, col2, col3, col4 = st.columns(4)
    with col1:
        ticket_filter = st.selectbox("Ticket", ["All"] + YES_NO)
    with col2:
        handler_filter = st.selectbox("Handler", ["All"] + YES_NO)
    with col3:
        cosplay_filter = st.selectbox("Cosplay Contest", ["All"] + YES_NO)
    with col4:
        makers_filter = st.selectbox("Makers Contest", ["All"] + YES_NO)

    out = df.copy()
    if search:
        mask = pd.Series(False, index=out.index)
        for col in ["first_name", "last_name", "forum_username", "email", "social_media_handles"]:
            mask |= out[col].fillna("").str.contains(search, case=False, na=False)
        out = out[mask]
    if ticket_filter != "All":
        out = out[out["purchased_ticket"] == ticket_filter]
    if handler_filter != "All":
        out = out[out["handler"] == handler_filter]
    if cosplay_filter != "All":
        out = out[out["cosplay_contest"] == cosplay_filter]
    if makers_filter != "All":
        out = out[out["makers_contest"] == makers_filter]
    return out


def make_excel(df: pd.DataFrame) -> BytesIO:
    wb = Workbook()
    ws = wb.active
    ws.title = "HaloWC Attendance"

    headers = [
        "First Name", "Last Name", "Forum Username", "Email", "Purchased Ticket?",
        "Handler?", "Concert?", "Cosplay Contest?", "Makers Contest?",
        "Social Media Handles", "Photo", "Photo Filename", "Submitted At"
    ]
    ws.append(headers)

    header_fill = PatternFill("solid", fgColor="000000")
    header_font = Font(color="FFFFFF", bold=True)
    thin = Side(style="thin", color="D9E1E2")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    teal_fill = PatternFill("solid", fgColor="DDEEEF")

    for cell in ws[1]:
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = border

    widths = [16, 16, 20, 28, 18, 14, 14, 20, 20, 34, 22, 32, 22]
    for idx, width in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(idx)].width = width

    for row_idx, (_, row) in enumerate(df.iterrows(), start=2):
        values = [
            row["first_name"], row["last_name"], row["forum_username"], row["email"],
            row["purchased_ticket"], row["handler"], row["concert"], row["cosplay_contest"],
            row["makers_contest"], row.get("social_media_handles", ""), "", row["photo_filename"], row["created_at"]
        ]
        ws.append(values)
        ws.row_dimensions[row_idx].height = 112
        if row_idx % 2 == 0:
            for c in range(1, len(headers) + 1):
                ws.cell(row_idx, c).fill = teal_fill
        for c in range(1, len(headers) + 1):
            ws.cell(row_idx, c).alignment = Alignment(vertical="center", wrap_text=True)
            ws.cell(row_idx, c).border = border

        thumb_path = THUMB_DIR / row["thumb_filename"]
        if thumb_path.exists():
            img = XLImage(str(thumb_path))
            img.width = 105
            img.height = 105
            ws.add_image(img, f"K{row_idx}")

    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions

    # Simple summary sheet
    dash = wb.create_sheet("Summary")
    dash["A1"] = "HaloWC Attendance Summary"
    dash["A1"].font = Font(size=18, bold=True, color="0D6F75")
    summary = [
        ("Total Registrations", len(df)),
        ("Purchased Tickets", int((df["purchased_ticket"] == "Yes").sum()) if not df.empty else 0),
        ("Handlers", int((df["handler"] == "Yes").sum()) if not df.empty else 0),
        ("Concert", int((df["concert"] == "Yes").sum()) if not df.empty else 0),
        ("Cosplay Contest", int((df["cosplay_contest"] == "Yes").sum()) if not df.empty else 0),
        ("Makers Contest", int((df["makers_contest"] == "Yes").sum()) if not df.empty else 0),
    ]
    for r, (label, value) in enumerate(summary, start=3):
        dash.cell(r, 1, label)
        dash.cell(r, 2, value)
        dash.cell(r, 1).font = Font(bold=True)
        dash.cell(r, 1).fill = teal_fill
        dash.cell(r, 1).border = border
        dash.cell(r, 2).border = border
    dash.column_dimensions["A"].width = 24
    dash.column_dimensions["B"].width = 16

    output = BytesIO()
    wb.save(output)
    output.seek(0)
    return output


def make_photo_zip(df: pd.DataFrame) -> BytesIO:
    output = BytesIO()
    with zipfile.ZipFile(output, "w", zipfile.ZIP_DEFLATED) as zf:
        for _, row in df.iterrows():
            path = PHOTO_DIR / row["photo_filename"]
            if path.exists():
                zf.write(path, arcname=row["photo_filename"])
    output.seek(0)
    return output


def registration_page() -> None:
    st.header("HaloWC Attendance Registration")
    st.caption("Submit your attendance details and upload an armor photo.")

    with st.form("registration_form", clear_on_submit=True):
        c1, c2 = st.columns(2)
        with c1:
            first_name = st.text_input("First Name *")
            forum_username = st.text_input("Forum Username *")
            email = st.text_input("Email *")
        with c2:
            last_name = st.text_input("Last Name *")
            purchased_ticket = st.radio("Purchased Ticket? *", YES_NO, horizontal=True)
            handler = st.radio("Are you a Handler? *", YES_NO, horizontal=True)

        c3, c4, c5 = st.columns(3)
        with c3:
            concert = st.radio("Concert? *", YES_NO, horizontal=True)
        with c4:
            cosplay_contest = st.radio("Cosplay Contest? *", YES_NO, horizontal=True)
        with c5:
            makers_contest = st.radio("Makers Contest? *", YES_NO, horizontal=True)

        social_media_handles = st.text_area("Social Media Handles", placeholder="Example: Instagram @name, TikTok @name, Facebook name")
        photo = st.file_uploader("Armor Photo *", type=["jpg", "jpeg", "png", "webp"])
        consent = st.checkbox("I understand this information will be used by 405th staff for HaloWC attendance coordination.")
        submitted = st.form_submit_button("Submit Registration", type="primary")

    if submitted:
        required = [first_name, last_name, forum_username, email]
        if not all(x.strip() for x in required):
            st.error("Please complete all required text fields.")
            return
        if photo is None:
            st.error("Please upload an armor photo.")
            return
        if not consent:
            st.error("Please confirm the consent checkbox.")
            return
        try:
            photo_filename, thumb_filename = process_photo(photo, first_name, last_name, forum_username)
            insert_registration({
                "first_name": first_name.strip(),
                "last_name": last_name.strip(),
                "forum_username": forum_username.strip(),
                "email": email.strip(),
                "purchased_ticket": purchased_ticket,
                "handler": handler,
                "concert": concert,
                "cosplay_contest": cosplay_contest,
                "makers_contest": makers_contest,
                "social_media_handles": social_media_handles.strip(),
                "photo_filename": photo_filename,
                "thumb_filename": thumb_filename,
            })
            st.success("Registration submitted. Thank you!")
        except Exception as exc:
            st.error(f"Could not save registration: {exc}")


def admin_page() -> None:
    st.header("Admin Dashboard")
    if "admin_ok" not in st.session_state:
        st.session_state.admin_ok = False

    if not st.session_state.admin_ok:
        password = st.text_input("Admin Password", type="password")
        if st.button("Log In", type="primary"):
            if password == get_admin_password():
                st.session_state.admin_ok = True
                st.rerun()
            else:
                st.error("Incorrect password.")
        return

    df = load_registrations()
    if df.empty:
        st.info("No registrations yet.")
        return

    c1, c2, c3, c4, c5, c6 = st.columns(6)
    c1.metric("Total", len(df))
    c2.metric("Tickets", int((df["purchased_ticket"] == "Yes").sum()))
    c3.metric("Handlers", int((df["handler"] == "Yes").sum()))
    c4.metric("Concert", int((df["concert"] == "Yes").sum()))
    c5.metric("Cosplay", int((df["cosplay_contest"] == "Yes").sum()))
    c6.metric("Makers", int((df["makers_contest"] == "Yes").sum()))

    view = filtered_df(df)

    st.subheader("Export")
    col_a, col_b = st.columns(2)
    with col_a:
        st.download_button(
            "Download Excel with Photos",
            data=make_excel(view),
            file_name=f"halowc_attendance_{datetime.now().strftime('%Y%m%d_%H%M')}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            type="primary",
        )
    with col_b:
        st.download_button(
            "Download Original Photos ZIP",
            data=make_photo_zip(view),
            file_name=f"halowc_photos_{datetime.now().strftime('%Y%m%d_%H%M')}.zip",
            mime="application/zip",
        )

    st.subheader(f"Registrations ({len(view)})")
    for _, row in view.iterrows():
        with st.container(border=True):
            left, right = st.columns([1, 3])
            with left:
                thumb_path = THUMB_DIR / row["thumb_filename"]
                if thumb_path.exists():
                    st.image(str(thumb_path), use_container_width=True)
            with right:
                st.markdown(f"### {row['first_name']} {row['last_name']} — `{row['forum_username']}`")
                st.write(f"**Email:** {row['email']}")
                st.write(
                    f"**Ticket:** {row['purchased_ticket']} | **Handler:** {row['handler']} | "
                    f"**Concert:** {row['concert']} | **Cosplay:** {row['cosplay_contest']} | **Makers:** {row['makers_contest']}"
                )
                if row.get("social_media_handles"):
                    st.write(f"**Socials:** {row['social_media_handles']}")
                st.caption(f"Submitted: {row['created_at']} | Photo: {row['photo_filename']}")
                if st.button("Delete Entry", key=f"delete_{row['id']}"):
                    delete_registration(int(row["id"]))
                    st.warning("Entry deleted.")
                    st.rerun()


def main() -> None:
    st.set_page_config(page_title=APP_TITLE, page_icon="🛡️", layout="wide")
    init_db()
    st.title(APP_TITLE)
    page = st.sidebar.radio("Navigation", ["Registration", "Admin Dashboard"])
    st.sidebar.caption("405th / HaloWC attendance collection")
    if page == "Registration":
        registration_page()
    else:
        admin_page()


if __name__ == "__main__":
    main()
