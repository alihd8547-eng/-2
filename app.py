import os
import sqlite3
import uuid
from io import BytesIO
from pathlib import Path
from typing import Optional

import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill, Border, Side
from fastapi import FastAPI, File, Form, HTTPException, UploadFile
from fastapi.responses import FileResponse, HTMLResponse, StreamingResponse
from fastapi.staticfiles import StaticFiles
from pydantic import BaseModel

BASE_DIR = Path(__file__).resolve().parent
DB_PATH = BASE_DIR / "faradaneh.db"
UPLOAD_DIR = BASE_DIR / "uploads"
STATIC_DIR = BASE_DIR / "static"

UPLOAD_DIR.mkdir(exist_ok=True)
STATIC_DIR.mkdir(exist_ok=True)

app = FastAPI(title="فرم مدیریت مشاوران و صورتجلسات گاوداری فرادانه")
app.mount("/static", StaticFiles(directory=str(STATIC_DIR)), name="static")


def get_db():
    conn = sqlite3.connect(DB_PATH)
    conn.row_factory = sqlite3.Row
    return conn


def init_db():
    conn = get_db()
    cur = conn.cursor()

    cur.execute(
        """
        CREATE TABLE IF NOT EXISTS consultants (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            full_name TEXT NOT NULL UNIQUE,
            specialty TEXT DEFAULT '',
            phone TEXT DEFAULT '',
            status TEXT DEFAULT 'فعال',
            notes TEXT DEFAULT '',
            created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
        )
        """
    )

    cur.execute(
        """
        CREATE TABLE IF NOT EXISTS meetings (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            visit_date TEXT NOT NULL,
            consultant_name TEXT NOT NULL,
            specialty TEXT DEFAULT '',
            subject TEXT NOT NULL,
            minutes_file TEXT DEFAULT '',
            minutes_url TEXT DEFAULT '',
            actions_file TEXT DEFAULT '',
            actions_url TEXT DEFAULT '',
            created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
        )
        """
    )

    # Seed initial consultants if empty
    cur.execute("SELECT COUNT(*) FROM consultants")
    if cur.fetchone()[0] == 0:
        initial_consultants = [
            ("خانم مهندس کاظمی", "فرآیند و ثبت اطلاعات", "", "فعال"),
            ("دکتر امیر کد خدایی", "تغذیه و جیره‌نویسی", "", "فعال"),
            ("خانم مهندس مرادمند", "آزمایشگاه", "", "فعال"),
            ("دکتر علی محرابی", "مامایی", "", "فعال"),
        ]
        cur.executemany(
            "INSERT INTO consultants (full_name, specialty, phone, status) VALUES (?, ?, ?, ?)",
            initial_consultants,
        )

    # Seed initial meetings if empty
    cur.execute("SELECT COUNT(*) FROM meetings")
    if cur.fetchone()[0] == 0:
        initial_meetings = [
            (
                "1405/08/30",
                "خانم مهندس کاظمی",
                "فرآیند و ثبت اطلاعات",
                "بررسی فرآیند ثبت اطلاعات",
                "_صورت جلسه 30آبان 1405 (1) خانم کاظمی.pdf",
                "",
                "",
                "",
            ),
            (
                "1405/09/02",
                "دکتر امیر کد خدایی",
                "تغذیه و جیره‌نویسی",
                "بازدید کلی گله",
                "صورت جلسه دکتر کدخدایی1405.09.02.pdf",
                "",
                "",
                "",
            ),
            (
                "1405/09/02",
                "خانم مهندس مرادمند",
                "آزمایشگاه",
                "راه اندازی تست توتال کانت در شیر و آغوز",
                "",
                "",
                "اقدامات خانم مرادمند 1405.09.02.pdf",
                "",
            ),
            (
                "1405/09/10",
                "دکتر علی محرابی",
                "مامایی",
                "تست مامایی",
                "گزارش 1405.09.10 دکر محرابی.xlsx",
                "",
                "",
                "",
            ),
        ]
        cur.executemany(
            """
            INSERT INTO meetings
            (visit_date, consultant_name, specialty, subject, minutes_file, minutes_url, actions_file, actions_url)
            VALUES (?, ?, ?, ?, ?, ?, ?, ?)
            """,
            initial_meetings,
        )

    conn.commit()
    conn.close()


init_db()


class ConsultantIn(BaseModel):
    full_name: str
    specialty: str = ""
    phone: str = ""
    status: str = "فعال"
    notes: str = ""


def save_upload(file: Optional[UploadFile]) -> tuple[str, str]:
    if not file or not file.filename:
        return "", ""
    ext = Path(file.filename).suffix
    unique_name = f"{uuid.uuid4().hex[:10]}_{file.filename}"
    dest = UPLOAD_DIR / unique_name
    with open(dest, "wb") as f:
        f.write(file.file.read())
    return file.filename, f"/uploads/{unique_name}"


@app.get("/", response_class=HTMLResponse)
def home():
    index_file = STATIC_DIR / "index.html"
    return index_file.read_text(encoding="utf-8")


@app.get("/uploads/{filename}")
def download_upload(filename: str):
    file_path = UPLOAD_DIR / filename
    if not file_path.exists():
        raise HTTPException(status_code=404, detail="فایل یافت نشد")
    return FileResponse(path=str(file_path), filename=filename.split("_", 1)[-1])


# --- Consultants API ---
@app.get("/api/consultants")
def list_consultants(status: Optional[str] = None):
    conn = get_db()
    if status and status != "همه":
        rows = conn.execute(
            "SELECT * FROM consultants WHERE status = ? ORDER BY id DESC", (status,)
        ).fetchall()
    else:
        rows = conn.execute("SELECT * FROM consultants ORDER BY id DESC").fetchall()
    conn.close()
    return [dict(r) for r in rows]


@app.post("/api/consultants")
def create_consultant(data: ConsultantIn):
    conn = get_db()
    try:
        cur = conn.execute(
            "INSERT INTO consultants (full_name, specialty, phone, status, notes) VALUES (?, ?, ?, ?, ?)",
            (data.full_name.strip(), data.specialty.strip(), data.phone.strip(), data.status, data.notes.strip()),
        )
        conn.commit()
        new_id = cur.lastrowid
    except sqlite3.IntegrityError:
        conn.close()
        raise HTTPException(status_code=400, detail="مشاوری با این نام قبلاً ثبت شده است")
    conn.close()
    return {"id": new_id, "message": "مشاور با موفقیت اضافه شد"}


@app.put("/api/consultants/{consultant_id}")
def update_consultant(consultant_id: int, data: ConsultantIn):
    conn = get_db()
    cur = conn.execute(
        """
        UPDATE consultants
        SET full_name = ?, specialty = ?, phone = ?, status = ?, notes = ?
        WHERE id = ?
        """,
        (data.full_name.strip(), data.specialty.strip(), data.phone.strip(), data.status, data.notes.strip(), consultant_id),
    )
    conn.commit()
    if cur.rowcount == 0:
        conn.close()
        raise HTTPException(status_code=404, detail="مشاور یافت نشد")
    conn.close()
    return {"message": "اطلاعات مشاور بروزرسانی شد"}


@app.delete("/api/consultants/{consultant_id}")
def delete_consultant(consultant_id: int):
    conn = get_db()
    cur = conn.execute("DELETE FROM consultants WHERE id = ?", (consultant_id,))
    conn.commit()
    if cur.rowcount == 0:
        conn.close()
        raise HTTPException(status_code=404, detail="مشاور یافت نشد")
    conn.close()
    return {"message": "مشاور حذف شد"}


# --- Meetings API ---
@app.get("/api/meetings")
def list_meetings(q: Optional[str] = None, consultant: Optional[str] = None):
    conn = get_db()
    query = "SELECT * FROM meetings WHERE 1=1"
    params = []
    if consultant and consultant != "همه":
        query += " AND consultant_name = ?"
        params.append(consultant)
    if q:
        query += " AND (consultant_name LIKE ? OR specialty LIKE ? OR subject LIKE ? OR visit_date LIKE ?)"
        like_q = f"%{q}%"
        params.extend([like_q, like_q, like_q, like_q])
    query += " ORDER BY id ASC"
    rows = conn.execute(query, params).fetchall()
    conn.close()
    return [dict(r) for r in rows]


@app.post("/api/meetings")
def create_meeting(
    visit_date: str = Form(...),
    consultant_name: str = Form(...),
    specialty: str = Form(""),
    subject: str = Form(...),
    minutes_link: str = Form(""),
    actions_link: str = Form(""),
    minutes_file: Optional[UploadFile] = File(None),
    actions_file: Optional[UploadFile] = File(None),
):
    m_name, m_url = save_upload(minutes_file)
    if not m_name and minutes_link.strip():
        m_name = minutes_link.strip()
        m_url = minutes_link.strip() if minutes_link.strip().startswith("http") else ""

    a_name, a_url = save_upload(actions_file)
    if not a_name and actions_link.strip():
        a_name = actions_link.strip()
        a_url = actions_link.strip() if actions_link.strip().startswith("http") else ""

    conn = get_db()
    cur = conn.execute(
        """
        INSERT INTO meetings
        (visit_date, consultant_name, specialty, subject, minutes_file, minutes_url, actions_file, actions_url)
        VALUES (?, ?, ?, ?, ?, ?, ?, ?)
        """,
        (visit_date.strip(), consultant_name.strip(), specialty.strip(), subject.strip(), m_name, m_url, a_name, a_url),
    )
    conn.commit()
    new_id = cur.lastrowid
    conn.close()
    return {"id": new_id, "message": "صورتجلسه با موفقیت ثبت شد"}


@app.delete("/api/meetings/{meeting_id}")
def delete_meeting(meeting_id: int):
    conn = get_db()
    cur = conn.execute("DELETE FROM meetings WHERE id = ?", (meeting_id,))
    conn.commit()
    if cur.rowcount == 0:
        conn.close()
        raise HTTPException(status_code=404, detail="صورتجلسه یافت نشد")
    conn.close()
    return {"message": "صورتجلسه حذف شد"}


# --- Export to Excel ---
@app.get("/api/export")
def export_excel():
    conn = get_db()
    meetings = conn.execute("SELECT * FROM meetings ORDER BY id ASC").fetchall()
    consultants = conn.execute("SELECT * FROM consultants ORDER BY id ASC").fetchall()
    conn.close()

    wb = openpyxl.Workbook()

    # Sheet 1: ثبت صورتجلسات مشاوران
    ws1 = wb.active
    ws1.title = "ثبت صورتجلسات مشاوران"
    ws1.views.sheetView[0].rightToLeft = True

    ws1.merge_cells("C1:G1")
    ws1["C1"] = "فرم ثبت بازدیدها و آرشیو صورتجلسات مشاوران شیر و گوشت فرادانه"
    ws1["C1"].font = Font(name="Tahoma", size=13, bold=True, color="1E3A5F")
    ws1["C1"].alignment = Alignment(horizontal="center", vertical="center")

    ws1.merge_cells("C2:G2")
    ws1["C2"] = "ثبت سوابق حضور دامپزشکان، متخصصین تغذیه و مشاوران"
    ws1["C2"].font = Font(name="Tahoma", size=10, color="4B5563")
    ws1["C2"].alignment = Alignment(horizontal="center", vertical="center")

    headers1 = [
        "ردیف",
        "تاریخ بازدید",
        "نام و نام خانوادگی مشاور",
        "حوزه تخصصی",
        "موضوع جلسه",
        "لینک فایل صورتجلسه",
        "لینک فایل اقدامات",
    ]
    header_fill = PatternFill(start_color="1E3A5F", end_color="1E3A5F", fill_type="solid")
    header_font = Font(name="Tahoma", size=10, bold=True, color="FFFFFF")
    thin_border = Border(
        left=Side(style="thin", color="D1D5DB"),
        right=Side(style="thin", color="D1D5DB"),
        top=Side(style="thin", color="D1D5DB"),
        bottom=Side(style="thin", color="D1D5DB"),
    )

    for col_idx, h in enumerate(headers1, start=1):
        cell = ws1.cell(row=4, column=col_idx, value=h)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = thin_border

    for idx, m in enumerate(meetings, start=1):
        r = idx + 4
        vals = [
            idx,
            m["visit_date"],
            m["consultant_name"],
            m["specialty"],
            m["subject"],
            m["minutes_file"] or "",
            m["actions_file"] or "",
        ]
        for col_idx, v in enumerate(vals, start=1):
            cell = ws1.cell(row=r, column=col_idx, value=v)
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            cell.border = thin_border

    col_widths1 = [8, 15, 25, 22, 35, 32, 32]
    for i, w in enumerate(col_widths1, start=1):
        ws1.column_dimensions[openpyxl.utils.get_column_letter(i)].width = w

    # Sheet 2: لیست مشاوران
    ws2 = wb.create_sheet("لیست مشاوران")
    ws2.views.sheetView[0].rightToLeft = True
    ws2.merge_cells("A1:D1")
    ws2["A1"] = "اطلاعات مشاوران گاوداری"
    ws2["A1"].font = Font(name="Tahoma", size=13, bold=True, color="1E3A5F")
    ws2["A1"].alignment = Alignment(horizontal="center", vertical="center")

    headers2 = ["نام و نام خانوادگی مشاور", "حوزه تخصصی", "شماره تماس", "وضعیت همکاری"]
    for col_idx, h in enumerate(headers2, start=1):
        cell = ws2.cell(row=3, column=col_idx, value=h)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = thin_border

    for idx, c in enumerate(consultants, start=1):
        r = idx + 3
        vals = [c["full_name"], c["specialty"], c["phone"], c["status"]]
        for col_idx, v in enumerate(vals, start=1):
            cell = ws2.cell(row=r, column=col_idx, value=v)
            cell.alignment = Alignment(horizontal="center", vertical="center")
            cell.border = thin_border

    for i, w in enumerate([28, 25, 18, 16], start=1):
        ws2.column_dimensions[openpyxl.utils.get_column_letter(i)].width = w

    buf = BytesIO()
    wb.save(buf)
    buf.seek(0)
    return StreamingResponse(
        buf,
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        headers={"Content-Disposition": "attachment; filename=faradaneh_consultants_meetings.xlsx"},
    )
