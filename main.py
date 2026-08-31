from fastapi import FastAPI, UploadFile, File, Form, Depends, HTTPException, Response
from fastapi.middleware.cors import CORSMiddleware
from sqlalchemy import create_engine, Column, Integer, String, DateTime
from sqlalchemy.ext.declarative import declarative_base
from sqlalchemy.orm import sessionmaker, Session
import datetime
import os
import io
import base64
from typing import Optional
from openpyxl import Workbook
from openpyxl.drawing.image import Image as OpenPyXLImage
from openpyxl.styles import Alignment, Font, PatternFill
from PIL import Image as PILImage

# 1. DATABASE CONFIG
DATABASE_URL = os.getenv("DATABASE_URL", "sqlite:///./assets.db")
if DATABASE_URL.startswith("postgres://"):
    DATABASE_URL = DATABASE_URL.replace("postgres://", "postgresql://", 1)

engine = create_engine(DATABASE_URL, connect_args={"check_same_thread": False} if "sqlite" in DATABASE_URL else {})
SessionLocal = sessionmaker(autocommit=False, autoflush=False, bind=engine)
Base = declarative_base()

# Models
class User(Base):
    __tablename__ = "users"
    id = Column(Integer, primary_key=True, index=True)
    email = Column(String, unique=True, index=True)
    password = Column(String)
    full_name = Column(String, default="User")

class AssetRecord(Base):
    __tablename__ = "asset_records"
    id = Column(Integer, primary_key=True, index=True)
    asset_code = Column(String, index=True)
    description = Column(String, nullable=True)
    location = Column(String, nullable=True)
    scanned_by = Column(String, default="Anonymous")
    scanned_at = Column(DateTime, default=datetime.datetime.utcnow)
    photo_data = Column(String, nullable=True)

Base.metadata.create_all(bind=engine)

def get_db():
    db = SessionLocal()
    try:
        yield db
    finally:
        db.close()

# 2. FASTAPI APP
app = FastAPI(title="Nancy Asset Tagging Backend")

app.add_middleware(
    CORSMiddleware,
    allow_origins=["*"],
    allow_credentials=True,
    allow_methods=["*"],
    allow_headers=["*"],
)

@app.get("/")
def home():
    return {"status": "online", "system": "Nancy Asset Management"}

# Auth Endpoints
@app.post("/api/auth/register")
def register(email: str = Form(...), password: str = Form(...), full_name: str = Form("User"), db: Session = Depends(get_db)):
    email_clean = email.strip().lower()
    existing = db.query(User).filter(User.email == email_clean).first()
    if existing:
        raise HTTPException(status_code=400, detail="Yeh Email ID pehle se registered hai.")
    user = User(email=email_clean, password=password, full_name=full_name.strip())
    db.add(user)
    db.commit()
    return {"status": "success", "message": "Account ban gaya! Ab Login karein."}

@app.post("/api/auth/login")
def login(email: str = Form(...), password: str = Form(...), db: Session = Depends(get_db)):
    email_clean = email.strip().lower()
    user = db.query(User).filter(User.email == email_clean, User.password == password).first()
    if not user:
        raise HTTPException(status_code=400, detail="Galat Email ya Password!")
    return {"status": "success", "user": {"email": user.email, "full_name": user.full_name}}

@app.post("/api/auth/forgot-password")
def forgot_password(email: str = Form(...), new_password: str = Form(...), db: Session = Depends(get_db)):
    email_clean = email.strip().lower()
    user = db.query(User).filter(User.email == email_clean).first()
    if not user:
        raise HTTPException(status_code=404, detail="Yeh Email registered nahi mila.")
    user.password = new_password
    db.commit()
    return {"status": "success", "message": "Password successfully update ho gaya!"}

# Asset Endpoints
@app.post("/api/scan-submit")
async def scan_submit(
    asset_code: str = Form(...),
    description: Optional[str] = Form(""),
    location: Optional[str] = Form(""),
    scanned_by: Optional[str] = Form("Anonymous"),
    photo_b64: Optional[str] = Form(None),
    db: Session = Depends(get_db)
):
    try:
        record = AssetRecord(
            asset_code=asset_code.strip(),
            description=description.strip() if description else "",
            location=location.strip() if location else "",
            scanned_by=scanned_by.strip() if scanned_by else "Anonymous",
            scanned_at=datetime.datetime.now(),
            photo_data=photo_b64
        )
        db.add(record)
        db.commit()
        db.refresh(record)
        return {"status": "success", "message": f"Asset {record.asset_code} saved!", "id": record.id}
    except Exception as e:
        db.rollback()
        raise HTTPException(status_code=500, detail=str(e))

@app.get("/api/assets")
def get_assets(db: Session = Depends(get_db)):
    records = db.query(AssetRecord).order_by(AssetRecord.id.desc()).all()
    result = []
    for r in records:
        result.append({
            "id": r.id,
            "asset_code": r.asset_code,
            "description": r.description,
            "location": r.location,
            "scanned_by": r.scanned_by or "Anonymous",
            "scanned_at": r.scanned_at.strftime("%d/%m/%Y %H:%M:%S") if r.scanned_at else "",
            "photo_data": r.photo_data
        })
    return result

@app.post("/api/clear-records")
def clear_records(db: Session = Depends(get_db)):
    try:
        db.query(AssetRecord).delete()
        db.commit()
        return {"status": "success", "message": "All records cleared"}
    except Exception as e:
        db.rollback()
        raise HTTPException(status_code=500, detail=str(e))

@app.get("/api/export-excel")
def export_excel(db: Session = Depends(get_db)):
    try:
        records = db.query(AssetRecord).order_by(AssetRecord.id.asc()).all()
        wb = Workbook()
        ws = wb.active
        ws.title = "Asset Tagging Report"

        headers = ["Sr No", "Asset Photo", "Asset Code", "Description", "Location", "Scanned By", "Date & Time"]
        ws.append(headers)

        header_fill = PatternFill(start_color="FF9800", end_color="FF9800", fill_type="solid")
        header_font = Font(bold=True, color="FFFFFF", size=11)

        for col_idx in range(1, 8):
            cell = ws.cell(row=1, column=col_idx)
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = Alignment(horizontal="center", vertical="center")

        ws.column_dimensions['A'].width = 8
        ws.column_dimensions['B'].width = 18
        ws.column_dimensions['C'].width = 25
        ws.column_dimensions['D'].width = 35
        ws.column_dimensions['E'].width = 25
        ws.column_dimensions['F'].width = 25
        ws.column_dimensions['G'].width = 22

        row_num = 2
        for idx, r in enumerate(records, 1):
            ws.row_dimensions[row_num].height = 70

            ws.cell(row=row_num, column=1, value=idx).alignment = Alignment(horizontal="center", vertical="center")
            ws.cell(row=row_num, column=3, value=r.asset_code).alignment = Alignment(horizontal="center", vertical="center")
            ws.cell(row=row_num, column=4, value=r.description or "-").alignment = Alignment(vertical="center")
            ws.cell(row=row_num, column=5, value=r.location or "-").alignment = Alignment(vertical="center")
            ws.cell(row=row_num, column=6, value=r.scanned_by or "-").alignment = Alignment(horizontal="center", vertical="center")
            time_str = r.scanned_at.strftime("%d/%m/%Y %H:%M:%S") if r.scanned_at else "-"
            ws.cell(row=row_num, column=7, value=time_str).alignment = Alignment(horizontal="center", vertical="center")

            if r.photo_data and "base64," in r.photo_data:
                try:
                    img_str = r.photo_data.split("base64,")[1]
                    img_bytes = base64.b64decode(img_str)
                    
                    with PILImage.open(io.BytesIO(img_bytes)) as pil_img:
                        pil_img.thumbnail((110, 85))
                        img_io = io.BytesIO()
                        pil_img.convert("RGB").save(img_io, format="JPEG", quality=80)
                        img_io.seek(0)

                        xl_img = OpenPyXLImage(img_io)
                        xl_img.width = 100
                        xl_img.height = 80
                        ws.add_image(xl_img, f"B{row_num}")
                except Exception:
                    ws.cell(row=row_num, column=2, value="No Image").alignment = Alignment(horizontal="center", vertical="center")
            else:
                ws.cell(row=row_num, column=2, value="No Image").alignment = Alignment(horizontal="center", vertical="center")

            row_num += 1

        output = io.BytesIO()
        wb.save(output)
        output.seek(0)

        headers_resp = {
            'Content-Disposition': 'attachment; filename="Nancy_Asset_Tagging_Report.xlsx"'
        }
        return Response(
            content=output.getvalue(),
            media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            headers=headers_resp
        )
    except Exception as e:
        raise HTTPException(status_code=500, detail=f"Excel generation error: {str(e)}")
