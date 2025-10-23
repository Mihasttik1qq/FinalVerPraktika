from fastapi import FastAPI, Request, Form, Depends, HTTPException, UploadFile, File
from fastapi.responses import HTMLResponse, RedirectResponse, StreamingResponse
from fastapi.staticfiles import StaticFiles
from fastapi.templating import Jinja2Templates
from starlette.middleware.sessions import SessionMiddleware
from sqlalchemy import create_engine, Column, Integer, String, ForeignKey, DateTime
from sqlalchemy.orm import sessionmaker, declarative_base, relationship, Session
from datetime import datetime
from collections import Counter
from io import BytesIO
import os
import tempfile

# ==== PDF (reportlab) ====
from reportlab.lib.pagesizes import A4
from reportlab.pdfgen import canvas
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.lib.units import mm

# ==== DOCX (python-docx) ====
from docx import Document
from docx.shared import Pt
from docx.oxml.ns import qn

# ==== Excel (openpyxl) ====
from openpyxl import Workbook, load_workbook
from openpyxl.utils import get_column_letter
from openpyxl.styles import Font, PatternFill, Border, Side, Alignment


# ==================== DB CONFIG ====================
DATABASE_URL = "postgresql+psycopg2://postgres:1234@localhost:5432/medclinic"

engine = create_engine(DATABASE_URL)
SessionLocal = sessionmaker(autocommit=False, autoflush=False, bind=engine)
Base = declarative_base()


# ==================== MODELS ====================
class User(Base):
    __tablename__ = "users"
    id = Column(Integer, primary_key=True, index=True)
    email = Column(String, unique=True, index=True, nullable=False)
    password = Column(String, nullable=False)


class Doctor(Base):
    __tablename__ = "doctors"
    id = Column(Integer, primary_key=True, index=True)
    full_name = Column(String, nullable=False)
    specialization = Column(String, nullable=False)
    phone = Column(String)
    email = Column(String)            # оставил nullable (в БД у тебя может быть NOT NULL — см. импорт)
    experience = Column(Integer)      # оставил nullable — на импорте подставим 0
    status = Column(String, default="Активен")
    office_number = Column(String, nullable=True)  # просто строка

    appointments = relationship("Appointment", back_populates="doctor", cascade="all,delete")


class Patient(Base):
    __tablename__ = "patients"
    id = Column(Integer, primary_key=True, index=True)
    full_name = Column(String, nullable=False)
    age = Column(Integer)             # nullable — на импорте подставим 0
    phone = Column(String)
    email = Column(String)
    condition = Column(String)
    priority = Column(String, default="Обычный")

    appointments = relationship("Appointment", back_populates="patient", cascade="all,delete")


class Appointment(Base):
    __tablename__ = "appointments"
    id = Column(Integer, primary_key=True, index=True)
    doctor_id = Column(Integer, ForeignKey("doctors.id", ondelete="CASCADE"))
    patient_id = Column(Integer, ForeignKey("patients.id", ondelete="CASCADE"))
    date = Column(DateTime, default=datetime.utcnow)
    status = Column(String, default="Запланировано")

    doctor = relationship("Doctor", back_populates="appointments")
    patient = relationship("Patient", back_populates="appointments")


Base.metadata.create_all(bind=engine)


# ==================== APP CONFIG ====================
app = FastAPI()
app.add_middleware(SessionMiddleware, secret_key="supersecret")

app.mount("/static", StaticFiles(directory="static"), name="static")
templates = Jinja2Templates(directory="templates")

# ------- PDF: шрифт с кириллицей -------
FONT_PATH = os.path.join("static", "fonts", "dejavu-sans.book.ttf")
FONT_NAME = "DejaVuSans"
if os.path.exists(FONT_PATH):
    try:
        pdfmetrics.registerFont(TTFont(FONT_NAME, FONT_PATH))
    except Exception:
        FONT_NAME = "Helvetica"
else:
    FONT_NAME = "Helvetica"


# ==================== DEPENDENCY ====================
def get_db():
    db = SessionLocal()
    try:
        yield db
    finally:
        db.close()


# ==================== HELPERS (импорт/экспорт) ====================
def _placeholder_email_from_fio(fio: str) -> str:
    # Чтобы не падало на NOT NULL email — генерим плейсхолдер
    safe = " ".join(fio.split())  # убрать двойные пробелы
    safe = safe.lower().replace(" ", ".")
    return f"{safe}@clinic.local"

def _to_int_or_zero(val):
    try:
        if val is None or str(val).strip() == "":
            return 0
        return int(float(str(val).replace(",", ".")))
    except Exception:
        return 0

def _find_header_row(rows, aliases: dict) -> int | None:
    """
    Умно находим строку шапки. Берём первую строку, где встретились
    хотя бы 2 известных названия колонок (с учётом оформления).
    """
    expected = set(n.lower() for lst in aliases.values() for n in lst)
    for i, r in enumerate(rows):
        vals = [str(x).strip().lower() if x is not None else "" for x in r]
        if not any(vals):
            continue
        hit = sum(1 for v in vals if v in expected)
        if hit >= 2:
            return i
    return None

def _make_index(header_cells, aliases: dict) -> dict:
    header = [str(h or "").strip().lower() for h in header_cells]
    idx = {k: None for k in aliases.keys()}
    for key, names in aliases.items():
        for name in names:
            n = name.strip().lower()
            if n in header:
                idx[key] = header.index(n)
                break
    return idx

def _excel_beautify(ws, title, headers):
    # Верхний титул + дата
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(headers))
    ws.cell(row=1, column=1, value=title).font = Font(name="Arial", size=14, bold=True)
    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=len(headers))
    ws.cell(row=2, column=1, value=f"Сформировано: {datetime.now().strftime('%d.%m.%Y %H:%M')}")\
        .font = Font(name="Arial", size=10, italic=True)

    # Шапка
    head_fill = PatternFill("solid", fgColor="2F5597")
    head_font = Font(name="Arial", bold=True, color="FFFFFF")
    thin = Side(style="thin", color="CCCCCC")
    border_all = Border(left=thin, right=thin, top=thin, bottom=thin)
    zebra_fill = PatternFill("solid", fgColor="F2F6FF")

    for j in range(1, len(headers) + 1):
        c = ws.cell(row=3, column=j)
        c.fill = head_fill
        c.font = head_font
        c.alignment = Alignment(horizontal="center", vertical="center")
        c.border = border_all

    # Тело
    max_row = ws.max_row
    for i in range(4, max_row + 1):
        for j in range(1, len(headers) + 1):
            cell = ws.cell(row=i, column=j)
            cell.font = Font(name="Arial", size=10)
            cell.alignment = Alignment(vertical="center")
            cell.border = border_all
            if i % 2 == 0:
                cell.fill = zebra_fill

    # ширина колонок/фильтр/заморозка
    for col in ws.columns:
        max_len = 12
        col_letter = get_column_letter(col[0].column)
        for cell in col:
            val = "" if cell.value is None else str(cell.value)
            max_len = max(max_len, len(val) + 2)
        ws.column_dimensions[col_letter].width = min(max_len, 50)

    ws.auto_filter.ref = ws.dimensions
    ws.freeze_panes = "A4"


# ==================== AUTH (минимум) ====================
@app.get("/login", response_class=HTMLResponse)
def login_page(request: Request):
    return templates.TemplateResponse("login.html", {"request": request})

@app.post("/login")
def login(request: Request, email: str = Form(...), password: str = Form(...), db: Session = Depends(get_db)):
    user = db.query(User).filter(User.email == email, User.password == password).first()
    if not user:
        return templates.TemplateResponse("login.html", {"request": request, "error": "Неверный логин или пароль"})
    request.session["user"] = user.email
    return RedirectResponse(url="/dashboard", status_code=303)

@app.get("/register", response_class=HTMLResponse)
def register_page(request: Request):
    return templates.TemplateResponse("register.html", {"request": request})

@app.post("/register")
def register(email: str = Form(...), password: str = Form(...), db: Session = Depends(get_db)):
    user = User(email=email, password=password)
    db.add(user)
    db.commit()
    return RedirectResponse(url="/login", status_code=303)

@app.get("/logout")
def logout(request: Request):
    request.session.clear()
    return RedirectResponse(url="/login", status_code=303)


# ==================== DASHBOARD ====================
@app.get("/", response_class=HTMLResponse)
def root():
    return RedirectResponse(url="/dashboard", status_code=303)

@app.get("/dashboard", response_class=HTMLResponse)
def dashboard(request: Request, db: Session = Depends(get_db)):
    doctors = db.query(Doctor).all()
    patients = db.query(Patient).all()
    appointments = db.query(Appointment).all()

    day_labels, day_counts = [], []
    if appointments:
        counts = Counter([ap.date.date() for ap in appointments])
        day_labels = list(map(str, counts.keys()))
        day_counts = list(counts.values())

    priority_labels, priority_counts = [], []
    if patients:
        counts = Counter([p.priority for p in patients])
        priority_labels = list(counts.keys())
        priority_counts = list(counts.values())

    specialization_labels, specialization_values = [], []
    if doctors:
        counts = Counter([d.specialization for d in doctors])
        specialization_labels = list(counts.keys())
        specialization_values = list(counts.values())

    return templates.TemplateResponse("dashboard.html", {
        "request": request,
        "doctors": doctors,
        "patients": patients,
        "appointments": appointments,
        "now": datetime.now(),
        "day_labels": day_labels,
        "day_counts": day_counts,
        "priority_labels": priority_labels,
        "priority_counts": priority_counts,
        "specialization_labels": specialization_labels,
        "specialization_values": specialization_values,
        "title": "Главная"
    })


# ==================== DOCTORS (list + crud) ====================
@app.get("/doctors", response_class=HTMLResponse)
def list_doctors(request: Request, db: Session = Depends(get_db)):
    doctors = db.query(Doctor).all()
    for d in doctors:
        d.patients_count = (
            db.query(Appointment.patient_id)
            .filter(Appointment.doctor_id == d.id)
            .distinct()
            .count()
        )
    return templates.TemplateResponse("doctors.html", {
        "request": request,
        "doctors": doctors,
        "current": "doctors",
        "title": "Врачи"
    })

@app.get("/doctors/create", response_class=HTMLResponse)
def create_doctor_page(request: Request):
    return templates.TemplateResponse("create_doctor.html", {
        "request": request,
        "title": "Добавить врача",
    })

@app.post("/doctors/create")
def create_doctor(
    full_name: str = Form(...),
    specialization: str = Form(...),
    phone: str = Form(None),
    email: str = Form(None),
    experience: int = Form(None),
    status: str = Form("Активен"),
    office_number: str = Form(None),
    db: Session = Depends(get_db),
):
    doctor = Doctor(
        full_name=full_name,
        specialization=specialization,
        phone=phone,
        email=email,
        experience=experience,
        status=status,
        office_number=office_number,
    )
    db.add(doctor)
    db.commit()
    return RedirectResponse(url="/doctors", status_code=303)

@app.get("/doctors/edit/{doctor_id}", response_class=HTMLResponse)
def edit_doctor_page(request: Request, doctor_id: int, db: Session = Depends(get_db)):
    doctor = db.query(Doctor).filter(Doctor.id == doctor_id).first()
    if not doctor:
        raise HTTPException(status_code=404, detail="Врач не найден")
    return templates.TemplateResponse("edit_doctor.html", {
        "request": request,
        "doctor": doctor,
        "current": "doctors",
        "title": "Редактировать врача"
    })

@app.post("/doctors/edit/{doctor_id}")
def update_doctor(
    doctor_id: int,
    full_name: str = Form(...),
    specialization: str = Form(...),
    phone: str = Form(None),
    email: str = Form(None),
    experience: int = Form(None),
    status: str = Form("Активен"),
    office_number: str = Form(None),
    db: Session = Depends(get_db)
):
    doctor = db.query(Doctor).filter(Doctor.id == doctor_id).first()
    if not doctor:
        raise HTTPException(status_code=404, detail="Врач не найден")
    doctor.full_name = full_name
    doctor.specialization = specialization
    doctor.phone = phone
    doctor.email = email
    doctor.experience = experience
    doctor.status = status
    doctor.office_number = office_number
    db.commit()
    return RedirectResponse(url="/doctors", status_code=303)

@app.get("/doctors/delete/{doctor_id}")
def delete_doctor(doctor_id: int, db: Session = Depends(get_db)):
    doctor = db.query(Doctor).filter(Doctor.id == doctor_id).first()
    if doctor:
        db.delete(doctor)
        db.commit()
    return RedirectResponse(url="/doctors", status_code=303)


# ======== EXPORT: DOCTORS =========
@app.get("/export/doctors/pdf")
def export_doctors_pdf(db: Session = Depends(get_db)):
    doctors = db.query(Doctor).order_by(Doctor.full_name).all()
    counts_map = {
        d.id: db.query(Appointment.patient_id).filter(Appointment.doctor_id == d.id).distinct().count()
        for d in doctors
    }

    buf = BytesIO()
    c = canvas.Canvas(buf, pagesize=A4)
    width, height = A4
    left = 20 * mm
    top = height - 20 * mm
    y = top

    c.setFont(FONT_NAME, 14)
    c.drawString(left, y, "Государственное учреждение «Медклиника»")
    y -= 8 * mm

    c.setFont(FONT_NAME, 18)
    c.drawString(left, y, "Справка по составу врачей")
    y -= 6 * mm

    c.setFont(FONT_NAME, 12)
    c.drawString(left, y, f"Дата формирования: {datetime.now().strftime('%d.%m.%Y %H:%M')}")
    y -= 4 * mm

    c.setLineWidth(0.5)
    c.line(left, y, width - left, y)
    y -= 8 * mm

    c.setFont(FONT_NAME, 12)
    c.drawString(left, y, "ФИО врача")
    c.drawString(left + 70*mm, y, "Специализация")
    c.drawString(left + 120*mm, y, "Каб.")
    c.drawString(left + 140*mm, y, "Пациентов")
    y -= 6 * mm
    c.line(left, y, width - left, y)
    y -= 6 * mm

    c.setFont(FONT_NAME, 11)
    for d in doctors:
        if y < 20*mm:
            c.showPage()
            y = top
            c.setFont(FONT_NAME, 11)
        c.drawString(left, y, d.full_name or "—")
        c.drawString(left + 70*mm, y, d.specialization or "—")
        c.drawString(left + 120*mm, y, d.office_number or "—")
        c.drawString(left + 140*mm, y, str(counts_map.get(d.id, 0)))
        y -= 6 * mm

    y -= 10 * mm
    if y < 35*mm:
        c.showPage()
        y = top
    c.setFont(FONT_NAME, 12)
    c.drawString(left, y, "Руководитель учреждения: __________________ /______________/")
    y -= 8 * mm
    c.drawString(left, y, "Главный врач:            __________________ /______________/")
    y -= 8 * mm
    c.drawString(left, y, "М.П.")

    c.showPage()
    c.save()
    buf.seek(0)

    filename = f"spravka_vrachi_{datetime.now().strftime('%Y%m%d_%H%M')}.pdf"
    return StreamingResponse(buf, media_type="application/pdf",
                             headers={"Content-Disposition": f'attachment; filename=\"{filename}\"'})

@app.get("/export/doctors/docx")
def export_doctors_docx(db: Session = Depends(get_db)):
    doctors = db.query(Doctor).order_by(Doctor.full_name).all()
    doc = Document()

    style = doc.styles['Normal']
    style.font.name = 'Times New Roman'
    style._element.rPr.rFonts.set(qn('w:eastAsia'), 'Times New Roman')
    style.font.size = Pt(12)

    doc.add_paragraph("Государственное учреждение «Медклиника»")
    p = doc.add_paragraph()
    run = p.add_run("Справка по составу врачей")
    run.bold = True
    run.font.size = Pt(16)

    doc.add_paragraph(f"Дата формирования: {datetime.now().strftime('%d.%m.%Y %H:%M')}")

    table = doc.add_table(rows=1, cols=5)
    table.style = 'Table Grid'
    hdr = table.rows[0].cells
    hdr[0].text = "ФИО"
    hdr[1].text = "Специализация"
    hdr[2].text = "Телефон"
    hdr[3].text = "Кабинет"
    hdr[4].text = "Статус"

    for d in doctors:
        row = table.add_row().cells
        row[0].text = d.full_name or ""
        row[1].text = d.specialization or ""
        row[2].text = d.phone or ""
        row[3].text = d.office_number or ""
        row[4].text = d.status or ""

    doc.add_paragraph()
    doc.add_paragraph("Руководитель учреждения: __________________ /______________/")
    doc.add_paragraph("Главный врач:            __________________ /______________/")
    doc.add_paragraph("М.П.")

    bio = BytesIO()
    doc.save(bio)
    bio.seek(0)
    filename = f"vrachi_{datetime.now().strftime('%Y%m%d_%H%M')}.docx"
    return StreamingResponse(bio, media_type="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                             headers={"Content-Disposition": f'attachment; filename=\"{filename}\"'})

@app.get("/export/doctors/excel")
def export_doctors_excel(db: Session = Depends(get_db)):
    doctors = db.query(Doctor).order_by(Doctor.full_name).all()
    wb = Workbook()
    ws = wb.active
    ws.title = "Врачи"

    headers = ["ФИО", "Специализация", "Телефон", "Email", "Опыт (лет)", "Статус", "Кабинет"]
    ws.append([])  # 1
    ws.append([])  # 2
    ws.append(headers)  # 3

    for d in doctors:
        ws.append([
            d.full_name or "",
            d.specialization or "",
            d.phone or "",
            d.email or "",
            d.experience if d.experience is not None else 0,
            d.status or "",
            d.office_number or ""
        ])

    _excel_beautify(ws, "Список врачей", headers)

    bio = BytesIO()
    wb.save(bio)
    bio.seek(0)
    filename = f"vrachi_{datetime.now().strftime('%Y%m%d_%H%M')}.xlsx"
    return StreamingResponse(bio, media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                             headers={"Content-Disposition": f'attachment; filename=\"{filename}\"'})


# ======== IMPORT: DOCTORS (Excel & DOCX) =========
@app.post("/import/doctors/excel")
async def import_doctors_excel(file: UploadFile = File(...), db: Session = Depends(get_db)):
    # принимаем и .xlsx, и .xls
    if not file.filename.lower().endswith((".xlsx", ".xlsm", ".xltx", ".xltm", ".xls")):
        return RedirectResponse(url="/doctors?error=Формат+не+поддерживается", status_code=303)

    # сохраним во временный файл
    with tempfile.NamedTemporaryFile(delete=False, suffix=os.path.splitext(file.filename)[1]) as tmp:
        tmp.write(await file.read())
        tmp_path = tmp.name

    try:
        wb = load_workbook(tmp_path, data_only=True)
        ws = wb.active
        rows = list(ws.iter_rows(values_only=True))
        if not rows:
            return RedirectResponse(url="/doctors?error=Пустой+файл", status_code=303)

        # алиасы заголовков
        aliases = {
            "fio":   ["фио","фамилия имя отчество","full name","ф.и.о."],
            "spec":  ["специализация","specialty"],
            "phone": ["телефон","phone"],
            "email": ["email","e-mail","почта","эл.почта","электронная почта"],
            "exp":   ["опыт (лет)","опыт","стаж","experience"],
            "status":["статус","status"],
            "office":["кабинет","office","каб.","каб"]
        }

        # находим строку шапки, потом индексы колонок
        header_row = _find_header_row(rows, aliases)
        if header_row is None:
            return RedirectResponse(url="/doctors?error=Не+найдена+строка+заголовков", status_code=303)

        header = rows[header_row]
        idx = _make_index(header, aliases)
        if idx["fio"] is None:
            found = ", ".join([str(x or "") for x in header])
            return RedirectResponse(url=f"/doctors?error=Не+найдена+колонка+«ФИО».+Найдено:+{found}", status_code=303)

        imported = updated = 0

        for r in rows[header_row + 1:]:
            if not r or all((c is None or str(c).strip() == "") for c in r):
                continue

            fio = str(r[idx["fio"]] or "").strip()
            if not fio:
                continue

            spec_val   = r[idx["spec"]]  if idx["spec"]  is not None else None
            phone_val  = r[idx["phone"]] if idx["phone"] is not None else None
            raw_email  = r[idx["email"]] if idx["email"] is not None else None
            raw_email  = str(raw_email).strip().lower() if raw_email else None
            exp_val    = _to_int_or_zero(r[idx["exp"]] if idx["exp"] is not None else None)
            status_val = r[idx["status"]] if idx["status"] is not None else None
            office_val = r[idx["office"]] if idx["office"] is not None else None

            # ищем врача: по email, если есть; иначе по ФИО
            q = db.query(Doctor)
            d = q.filter(Doctor.email == raw_email).first() if raw_email else q.filter(Doctor.full_name == fio).first()

            # никого не оставляем с NULL email -> берём из файла, или существующий, или плейсхолдер
            email_final = raw_email or (d.email if d and d.email else None) or _placeholder_email_from_fio(fio)

            payload = {
                "full_name": fio,
                "specialization": (str(spec_val).strip() if spec_val else ""),
                "phone": (str(phone_val).strip() if phone_val else None),
                "email": email_final,
                "experience": exp_val,
                "status": (str(status_val).strip() if status_val else "Активен"),
                "office_number": (str(office_val).strip() if office_val else None),
            }

            if d:
                for k, v in payload.items():
                    setattr(d, k, v)
                updated += 1
            else:
                db.add(Doctor(**payload))
                imported += 1

        db.commit()
        return RedirectResponse(
            url=f"/doctors?import_ok=1&imported={imported}&updated={updated}",
            status_code=303
        )
    finally:
        try:
            os.remove(tmp_path)
        except Exception:
            pass

@app.post("/import/doctors/docx")
async def import_doctors_docx(file: UploadFile = File(...), db: Session = Depends(get_db)):
    if not file.filename.lower().endswith(".docx"):
        return RedirectResponse(url="/doctors?error=Ожидается+.docx", status_code=303)

    with tempfile.NamedTemporaryFile(delete=False, suffix=".docx") as tmp:
        tmp.write(await file.read())
        tmp_path = tmp.name

    try:
        doc = Document(tmp_path)
        if not doc.tables:
            return RedirectResponse(url="/doctors?error=Нет+таблиц", status_code=303)

        tbl = doc.tables[0]
        header = [cell.text.strip().lower() for cell in tbl.rows[0].cells]

        aliases = {
            "fio":   ["фио","фамилия имя отчество","full name","ф.и.о."],
            "spec":  ["специализация","specialty"],
            "phone": ["телефон","phone"],
            "email": ["email","e-mail","почта"],
            "exp":   ["опыт (лет)","опыт","стаж","experience"],
            "status":["статус","status"],
            "office":["кабинет","office","каб."],
        }
        idx = _make_index(header, aliases)
        if idx["fio"] is None:
            found = ", ".join(header)
            return RedirectResponse(url=f"/doctors?error=Не+найдена+колонка+«ФИО».+Найдено:+{found}", status_code=303)

        imported = updated = 0
        for row in tbl.rows[1:]:
            vals = [cell.text.strip() for cell in row.cells]
            fio = vals[idx["fio"]] if idx["fio"] is not None else ""
            if not fio:
                continue

            spec = vals[idx["spec"]] if idx["spec"] is not None else None
            phone = vals[idx["phone"]] if idx["phone"] is not None else None
            email = vals[idx["email"]].lower() if (idx["email"] is not None and vals[idx["email"]]) else None
            exp = _to_int_or_zero(vals[idx["exp"]] if idx["exp"] is not None else None)
            status = vals[idx["status"]] if idx["status"] is not None else None
            office = vals[idx["office"]] if idx["office"] is not None else None

            email_final = email or _placeholder_email_from_fio(fio)

            q = db.query(Doctor)
            d = q.filter(Doctor.email == email_final).first()

            payload = {
                "full_name": fio,
                "specialization": (spec or "").strip(),
                "phone": (phone or "").strip() or None,
                "email": email_final,
                "experience": exp,
                "status": (status or "Активен").strip(),
                "office_number": (office or "").strip() or None
            }

            if d:
                for k, v in payload.items():
                    setattr(d, k, v)
                updated += 1
            else:
                db.add(Doctor(**payload))
                imported += 1

        db.commit()
        return RedirectResponse(url=f"/doctors?import_ok=1&imported={imported}&updated={updated}", status_code=303)

    finally:
        os.remove(tmp_path)


# ==================== PATIENTS (list + crud) ====================
@app.get("/patients", response_class=HTMLResponse)
def list_patients(request: Request, db: Session = Depends(get_db)):
    patients = db.query(Patient).all()
    return templates.TemplateResponse("patients.html", {
        "request": request,
        "patients": patients,
        "current": "patients",
        "title": "Пациенты"
    })

@app.get("/patients/create", response_class=HTMLResponse)
def create_patient_page(request: Request):
    return templates.TemplateResponse("create_patient.html", {
        "request": request,
        "current": "patients",
        "title": "Добавить пациента"
    })

@app.post("/patients/create")
def create_patient(
    full_name: str = Form(...),
    age: int = Form(None),
    phone: str = Form(None),
    email: str = Form(None),
    condition: str = Form(None),
    priority: str = Form("Обычный"),
    db: Session = Depends(get_db)
):
    p = Patient(
        full_name=full_name,
        age=age,
        phone=phone,
        email=email,
        condition=condition,
        priority=priority
    )
    db.add(p)
    db.commit()
    return RedirectResponse(url="/patients", status_code=303)

@app.get("/patients/edit/{patient_id}", response_class=HTMLResponse)
def edit_patient_page(request: Request, patient_id: int, db: Session = Depends(get_db)):
    p = db.query(Patient).filter(Patient.id == patient_id).first()
    if not p:
        raise HTTPException(status_code=404, detail="Пациент не найден")
    return templates.TemplateResponse("edit_patient.html", {
        "request": request,
        "patient": p,
        "current": "patients",
        "title": "Редактировать пациента"
    })

@app.post("/patients/edit/{patient_id}")
def update_patient(
    patient_id: int,
    full_name: str = Form(...),
    age: int = Form(None),
    phone: str = Form(None),
    email: str = Form(None),
    condition: str = Form(None),
    priority: str = Form("Обычный"),
    db: Session = Depends(get_db)
):
    p = db.query(Patient).filter(Patient.id == patient_id).first()
    if not p:
        raise HTTPException(status_code=404, detail="Пациент не найден")
    p.full_name = full_name
    p.age = age
    p.phone = phone
    p.email = email
    p.condition = condition
    p.priority = priority
    db.commit()
    return RedirectResponse(url="/patients", status_code=303)

@app.get("/patients/delete/{patient_id}")
def delete_patient(patient_id: int, db: Session = Depends(get_db)):
    p = db.query(Patient).filter(Patient.id == patient_id).first()
    if p:
        db.delete(p)
        db.commit()
    return RedirectResponse(url="/patients", status_code=303)


# ======== EXPORT: PATIENTS =========
@app.get("/export/patients/pdf")
def export_patients_pdf(db: Session = Depends(get_db)):
    patients = db.query(Patient).order_by(Patient.full_name).all()

    buf = BytesIO()
    c = canvas.Canvas(buf, pagesize=A4)
    width, height = A4
    left = 20 * mm
    top = height - 20 * mm
    y = top

    c.setFont(FONT_NAME, 14)
    c.drawString(left, y, "Государственное учреждение «Медклиника»")
    y -= 8 * mm

    c.setFont(FONT_NAME, 18)
    c.drawString(left, y, "Справка по пациентам")
    y -= 6 * mm

    c.setFont(FONT_NAME, 12)
    c.drawString(left, y, f"Дата формирования: {datetime.now().strftime('%d.%m.%Y %H:%M')}")
    y -= 4 * mm

    c.setLineWidth(0.5)
    c.line(left, y, width - left, y)
    y -= 8 * mm

    c.setFont(FONT_NAME, 12)
    c.drawString(left, y, "ФИО")
    c.drawString(left + 80*mm, y, "Возраст")
    c.drawString(left + 100*mm, y, "Приоритет")
    c.drawString(left + 130*mm, y, "Телефон")
    y -= 6 * mm
    c.line(left, y, width - left, y)
    y -= 6 * mm

    c.setFont(FONT_NAME, 11)
    for p in patients:
        if y < 20*mm:
            c.showPage()
            y = top
            c.setFont(FONT_NAME, 11)
        c.drawString(left, y, p.full_name or "—")
        c.drawString(left + 80*mm, y, str(p.age) if p.age is not None else "—")
        c.drawString(left + 100*mm, y, p.priority or "—")
        c.drawString(left + 130*mm, y, p.phone or "—")
        y -= 6 * mm

    y -= 10 * mm
    if y < 35*mm:
        c.showPage()
        y = top
    c.setFont(FONT_NAME, 12)
    c.drawString(left, y, "Зав. регистратурой: __________________ /______________/")
    y -= 8 * mm
    c.drawString(left, y, "М.П.")

    c.showPage()
    c.save()
    buf.seek(0)

    filename = f"spravka_pacienty_{datetime.now().strftime('%Y%m%d_%H%M')}.pdf"
    return StreamingResponse(buf, media_type="application/pdf",
                             headers={"Content-Disposition": f'attachment; filename=\"{filename}\"'})

@app.get("/export/patients/docx")
def export_patients_docx(db: Session = Depends(get_db)):
    patients = db.query(Patient).order_by(Patient.full_name).all()
    doc = Document()

    style = doc.styles['Normal']
    style.font.name = 'Times New Roman'
    style._element.rPr.rFonts.set(qn('w:eastAsia'), 'Times New Roman')
    style.font.size = Pt(12)

    doc.add_paragraph("Государственное учреждение «Медклиника»")
    p = doc.add_paragraph()
    run = p.add_run("Справка по пациентам")
    run.bold = True
    run.font.size = Pt(16)

    doc.add_paragraph(f"Дата формирования: {datetime.now().strftime('%d.%m.%Y %H:%M')}")

    table = doc.add_table(rows=1, cols=5)
    table.style = 'Table Grid'
    hdr = table.rows[0].cells
    hdr[0].text = "ФИО"
    hdr[1].text = "Возраст"
    hdr[2].text = "Приоритет"
    hdr[3].text = "Телефон"
    hdr[4].text = "Состояние"

    for ptn in patients:
        row = table.add_row().cells
        row[0].text = ptn.full_name or ""
        row[1].text = str(ptn.age) if ptn.age is not None else "0"
        row[2].text = ptn.priority or ""
        row[3].text = ptn.phone or ""
        row[4].text = ptn.condition or ""

    doc.add_paragraph()
    doc.add_paragraph("Зав. регистратурой: __________________ /______________/")
    doc.add_paragraph("М.П.")

    bio = BytesIO()
    doc.save(bio)
    bio.seek(0)
    filename = f"pacienty_{datetime.now().strftime('%Y%m%d_%H%M')}.docx"
    return StreamingResponse(bio, media_type="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                             headers={"Content-Disposition": f'attachment; filename=\"{filename}\"'})

@app.get("/export/patients/excel")
def export_patients_excel(db: Session = Depends(get_db)):
    patients = db.query(Patient).order_by(Patient.full_name).all()
    wb = Workbook()
    ws = wb.active
    ws.title = "Пациенты"

    headers = ["ФИО", "Возраст", "Телефон", "Email", "Состояние", "Приоритет"]
    ws.append([])  # 1
    ws.append([])  # 2
    ws.append(headers)  # 3

    for p in patients:
        ws.append([
            p.full_name or "",
            p.age if p.age is not None else 0,
            p.phone or "",
            p.email or "",
            p.condition or "",
            p.priority or ""
        ])

    _excel_beautify(ws, "Список пациентов", headers)

    bio = BytesIO()
    wb.save(bio)
    bio.seek(0)
    filename = f"pacienty_{datetime.now().strftime('%Y%m%d_%H%M')}.xlsx"
    return StreamingResponse(bio, media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                             headers={"Content-Disposition": f'attachment; filename=\"{filename}\"'})


# ======== IMPORT: PATIENTS (Excel & DOCX) =========
@app.post("/import/patients/excel")
async def import_patients_excel(file: UploadFile = File(...), db: Session = Depends(get_db)):
    # принимаем .xlsx, .xlsm, .xltx, .xltm и .xls
    if not file.filename.lower().endswith((".xlsx", ".xlsm", ".xltx", ".xltm", ".xls")):
        return RedirectResponse(url="/patients?error=Формат+не+поддерживается", status_code=303)

    # сохраняем на диск
    with tempfile.NamedTemporaryFile(delete=False, suffix=os.path.splitext(file.filename)[1]) as tmp:
        tmp.write(await file.read())
        tmp_path = tmp.name

    try:
        wb = load_workbook(tmp_path, data_only=True)
        ws = wb.active
        rows = list(ws.iter_rows(values_only=True))
        if not rows:
            return RedirectResponse(url="/patients?error=Пустой+файл", status_code=303)

        # алиасы заголовков
        aliases = {
            "fio":  ["фио","фамилия имя отчество","full name","ф.и.о."],
            "age":  ["возраст","age"],
            "phone":["телефон","phone"],
            "email":["email","e-mail","почта","эл.почта","электронная почта"],
            "cond": ["состояние","diagnosis","примечание","состояние/диагноз"],
            "prio": ["приоритет","priority"]
        }

        # ищем строку шапки (с учётом оформления)
        header_row = _find_header_row(rows, aliases)
        if header_row is None:
            return RedirectResponse(url="/patients?error=Не+найдена+строка+заголовков", status_code=303)

        header = rows[header_row]
        idx = _make_index(header, aliases)
        if idx["fio"] is None:
            found = ", ".join([str(x or "") for x in header])
            return RedirectResponse(url=f"/patients?error=Не+найдена+колонка+«ФИО».+Найдено:+{found}", status_code=303)

        imported = updated = 0

        # построчная обработка данных
        for r in rows[header_row + 1:]:
            if not r or all((c is None or str(c).strip() == "") for c in r):
                continue

            fio = str(r[idx["fio"]] or "").strip()
            if not fio:
                continue

            # читаем поля безопасно
            age_val   = _to_int_or_zero(r[idx["age"]]   if idx["age"]   is not None else None)
            phone_val = r[idx["phone"]] if idx["phone"] is not None else None
            raw_email = r[idx["email"]] if idx["email"] is not None else None
            raw_email = str(raw_email).strip().lower() if raw_email else None
            cond_val  = r[idx["cond"]]  if idx["cond"]  is not None else None
            prio_val  = r[idx["prio"]]  if idx["prio"]  is not None else None

            # ищем запись: сначала по email (если он есть), иначе по ФИО
            q = db.query(Patient)
            p = q.filter(Patient.email == raw_email).first() if raw_email else q.filter(Patient.full_name == fio).first()

            # NНE допускаем NULL в email: берём из файла, иначе оставляем старый, иначе плейсхолдер
            email_final = raw_email or (p.email if p and p.email else None) or _placeholder_email_from_fio(fio)

            payload = {
                "full_name": fio,
                "age": age_val,
                "phone": (str(phone_val).strip() if phone_val else None),
                "email": email_final,
                "condition": (str(cond_val).strip() if cond_val else None),
                "priority": (str(prio_val).strip() if prio_val else None)
            }

            if p:
                # апдейтим все поля, email — уже гарантированно не None
                for k, v in payload.items():
                    setattr(p, k, v)
                updated += 1
            else:
                db.add(Patient(**payload))
                imported += 1

        db.commit()
        return RedirectResponse(
            url=f"/patients?import_ok=1&imported={imported}&updated={updated}",
            status_code=303
        )
    finally:
        try:
            os.remove(tmp_path)
        except Exception:
            pass

@app.post("/import/patients/docx")
async def import_patients_docx(file: UploadFile = File(...), db: Session = Depends(get_db)):
    if not file.filename.lower().endswith(".docx"):
        return RedirectResponse(url="/patients?error=Ожидается+.docx", status_code=303)

    with tempfile.NamedTemporaryFile(delete=False, suffix=".docx") as tmp:
        tmp.write(await file.read())
        tmp_path = tmp.name

    try:
        doc = Document(tmp_path)
        if not doc.tables:
            return RedirectResponse(url="/patients?error=Нет+таблиц+в+документе", status_code=303)

        tbl = doc.tables[0]

        aliases = {
            "fio":  ["фио", "фамилия имя отчество", "full name", "ф.и.о.", "ф и о"],
            "age":  ["возраст", "age"],
            "phone":["телефон", "phone", "тел."],
            "email":["email", "e-mail", "почта"],
            "cond": ["состояние", "diagnosis", "примечание", "описание"],
            "prio": ["приоритет", "priority"]
        }

        def _find_docx_header_row(tbl, aliases: dict, max_probe: int = 5) -> int | None:
            """
            Возвращает индекс строки шапки в docx-таблице.
            Сканируем первые `max_probe` строк и ищем ту, где встречается >=2 известных заголовка.
            """
            expected = set(n.lower() for lst in aliases.values() for n in lst)
            probe = min(max_probe, len(tbl.rows))
            for i in range(probe):
                vals = [cell.text.strip().lower() for cell in tbl.rows[i].cells]
                if not any(vals):
                    continue
                hits = sum(1 for v in vals if v in expected)
                if hits >= 2:
                    return i
            return None

        # ищем строку шапки не только в нулевой строке
        header_row = _find_docx_header_row(tbl, aliases)
        if header_row is None:
            # для подсказки покажем, что там вообще за текст в первых строках
            preview = []
            for i in range(min(3, len(tbl.rows))):
                preview.append(" | ".join(cell.text.strip() for cell in tbl.rows[i].cells))
            hint = " || ".join(preview)
            return RedirectResponse(
                url=f"/patients?error=Не+найдена+строка+заголовков+в+DOCX.+Первые+строки:+{hint}",
                status_code=303
            )

        header = [cell.text.strip().lower() for cell in tbl.rows[header_row].cells]

        def _placeholder_email_from_fio(fio: str) -> str:
            safe = " ".join(fio.split()).lower().replace(" ", ".")
            return f"{safe}@clinic.local"

        # строим индекс колонок
        idx = _make_index(header, aliases)
        if idx["fio"] is None:
            found = ", ".join(header)
            return RedirectResponse(url=f"/patients?error=Не+найдена+колонка+«ФИО».+Найдено:+{found}", status_code=303)

        imported = updated = 0
        for row in tbl.rows[header_row + 1:]:
            cells = [c.text.strip() for c in row.cells]
            if not any(cells):
                continue

            fio = cells[idx["fio"]] if idx["fio"] is not None else ""
            if not fio:
                continue

            age = _to_int_or_zero(cells[idx["age"]] if idx["age"] is not None else None)
            phone = cells[idx["phone"]] if idx["phone"] is not None else None
            raw_email = cells[idx["email"]].lower() if (idx["email"] is not None and cells[idx["email"]]) else None
            cond = cells[idx["cond"]] if idx["cond"] is not None else None
            prio = cells[idx["prio"]] if idx["prio"] is not None else None

            # пытаемся найти по email (если он есть), иначе по ФИО
            q = db.query(Patient)
            p = q.filter(Patient.email == raw_email).first() if raw_email else q.filter(
                Patient.full_name == fio).first()

            # НИКОГДА не допускаем NULL в email
            email_final = raw_email or (p.email if p and p.email else None) or _placeholder_email_from_fio(fio)

            payload = {
                "full_name": fio,
                "age": age,
                "phone": (phone or "").strip() or None,
                "email": email_final,
                "condition": (cond or "").strip() or None,
                "priority": (prio or "").strip() or None
            }

            if p:
                for k, v in payload.items():
                    setattr(p, k, v)
                updated += 1
            else:
                db.add(Patient(**payload))
                imported += 1

        db.commit()
        return RedirectResponse(
            url=f"/patients?import_ok=1&imported={imported}&updated={updated}",
            status_code=303
        )
    finally:
        os.remove(tmp_path)

# ==================== APPOINTMENTS ====================
@app.get("/appointments", response_class=HTMLResponse)
def list_appointments(request: Request, db: Session = Depends(get_db)):
    appointments = db.query(Appointment).all()
    return templates.TemplateResponse("appointments.html", {
        "request": request,
        "appointments": appointments,
        "current": "appointments",
        "title": "Записи"
    })

@app.get("/appointments/create", response_class=HTMLResponse)
def create_appointment_page(request: Request, db: Session = Depends(get_db)):
    doctors = db.query(Doctor).all()
    patients = db.query(Patient).all()
    return templates.TemplateResponse("create_appointments.html", {
        "request": request,
        "doctors": doctors,
        "patients": patients,
        "current": "appointments",
        "title": "Создать запись"
    })

@app.post("/appointments/create")
def create_appointment(
    doctor_id: int = Form(...),
    patient_id: int = Form(...),
    date: str = Form(...),
    status: str = Form("Запланировано"),
    db: Session = Depends(get_db)
):
    try:
        parsed_date = datetime.strptime(date, "%Y-%m-%dT%H:%M")
    except ValueError:
        raise HTTPException(status_code=400, detail="Неверный формат даты (ожидается YYYY-MM-DDTHH:MM)")
    ap = Appointment(
        doctor_id=doctor_id,
        patient_id=patient_id,
        date=parsed_date,
        status=status
    )
    db.add(ap)
    db.commit()
    return RedirectResponse(url="/appointments", status_code=303)

@app.get("/appointments/edit/{appointment_id}", response_class=HTMLResponse)
def edit_appointment_page(request: Request, appointment_id: int, db: Session = Depends(get_db)):
    ap = db.query(Appointment).filter(Appointment.id == appointment_id).first()
    if not ap:
        raise HTTPException(status_code=404, detail="Запись не найдена")
    doctors = db.query(Doctor).all()
    patients = db.query(Patient).all()
    return templates.TemplateResponse("edit_appointment.html", {
        "request": request,
        "appointment": ap,
        "doctors": doctors,
        "patients": patients,
        "current": "appointments",
        "title": "Редактировать запись"
    })

@app.post("/appointments/edit/{appointment_id}")
def update_appointment(
    appointment_id: int,
    doctor_id: int = Form(...),
    patient_id: int = Form(...),
    date: str = Form(...),
    status: str = Form("Запланировано"),
    db: Session = Depends(get_db)
):
    ap = db.query(Appointment).filter(Appointment.id == appointment_id).first()
    if not ap:
        raise HTTPException(status_code=404, detail="Запись не найдена")
    try:
        parsed_date = datetime.strptime(date, "%Y-%m-%dT%H:%M")
    except ValueError:
        raise HTTPException(status_code=400, detail="Неверный формат даты (ожидается YYYY-MM-DDTHH:MM)")
    ap.doctor_id = doctor_id
    ap.patient_id = patient_id
    ap.date = parsed_date
    ap.status = status
    db.commit()
    return RedirectResponse(url="/appointments", status_code=303)

@app.get("/appointments/delete/{appointment_id}")
def delete_appointment(appointment_id: int, db: Session = Depends(get_db)):
    ap = db.query(Appointment).filter(Appointment.id == appointment_id).first()
    if ap:
        db.delete(ap)
        db.commit()
    return RedirectResponse(url="/appointments", status_code=303)
