import os
import io
import shutil
import json
from datetime import datetime
from typing import Optional
from fastapi import FastAPI, Depends, HTTPException, UploadFile, File, Form
from fastapi.middleware.cors import CORSMiddleware
from fastapi.staticfiles import StaticFiles
from fastapi.responses import StreamingResponse
from sqlalchemy.orm import Session
import pandas as pd
import qrcode

from database import engine, Base, get_db
import models

# 1. Database tables initialize
Base.metadata.create_all(bind=engine)

# 2. Uploads folder setup
UPLOAD_DIR = "uploads"
os.makedirs(UPLOAD_DIR, exist_ok=True)

app = FastAPI(title="Asset Tagging & QR Verification API")

# 3. CORS Middleware
app.add_middleware(
    CORSMiddleware,
    allow_origins=["*"],
    allow_credentials=True,
    allow_methods=["*"],
    allow_headers=["*"],
)

# 4. Static Images Folder Mount
app.mount("/uploads", StaticFiles(directory=UPLOAD_DIR), name="uploads")


# HOME ROUTE
@app.get("/")
def home():
    return {"status": "running", "message": "Asset Tagging System Ready"}


# 1 & 5. GET ASSET BY CODE (Auto-Fetch Details on Scan or Manual Enter)
@app.get("/api/assets/{asset_code}")
def get_asset_by_code(asset_code: str, db: Session = Depends(get_db)):
    asset = db.query(models.Asset).filter(models.Asset.asset_code == asset_code).first()
    if asset:
        return {
            "found": True,
            "asset_code": asset.asset_code,
            "description": asset.description or "",
            "location": asset.location or "",
            "photo_path": asset.photo_path or "",
            "scanned_at": asset.scanned_at.strftime("%d-%m-%Y %H:%M:%S") if asset.scanned_at else ""
        }
    return {
        "found": False,
        "asset_code": asset_code,
        "description": "",
        "location": "",
        "photo_path": "",
        "scanned_at": ""
    }


# 2. GET ALL SAVED ASSETS
@app.get("/api/assets")
def get_all_assets(db: Session = Depends(get_db)):
    return db.query(models.Asset).order_by(models.Asset.id.desc()).all()


# 6. LIVE QR CODE GENERATOR (Combines Asset Code & Description)
@app.get("/api/generate-qr")
def generate_combined_qr(asset_code: str, description: Optional[str] = ""):
    qr_payload = f"Code: {asset_code} | Desc: {description}"
    qr_img = qrcode.make(qr_payload)
    img_buf = io.BytesIO()
    qr_img.save(img_buf, format="PNG")
    img_buf.seek(0)
    return StreamingResponse(img_buf, media_type="image/png")


# 3 & 4. SAVE / UPDATE SCANNED ASSET (With Photo, Auto Date-Time & QR data)
@app.post("/api/scan-submit")
async def submit_asset_scan(
    asset_code: str = Form(...),
    description: str = Form(""),
    location: str = Form(...),
    photo: Optional[UploadFile] = File(None),
    db: Session = Depends(get_db)
):
    asset_code = asset_code.strip()
    if not asset_code:
        raise HTTPException(status_code=400, detail="Asset Code zaroori hai")

    asset = db.query(models.Asset).filter(models.Asset.asset_code == asset_code).first()
    
    saved_filename = None
    if photo and photo.filename:
        ext = os.path.splitext(photo.filename)[1] or ".jpg"
        saved_filename = f"{asset_code}_{int(datetime.now().timestamp())}{ext}"
        file_path = os.path.join(UPLOAD_DIR, saved_filename)
        with open(file_path, "wb") as buffer:
            shutil.copyfileobj(photo.file, buffer)

    current_time = datetime.now()
    qr_info_payload = f"Code: {asset_code} | Desc: {description}"

    if asset:
        asset.description = description or asset.description
        asset.location = location
        asset.scanned_at = current_time
        asset.qr_data = qr_info_payload
        if saved_filename:
            asset.photo_path = saved_filename
    else:
        asset = models.Asset(
            asset_code=asset_code,
            description=description,
            location=location,
            photo_path=saved_filename,
            qr_data=qr_info_payload,
            scanned_at=current_time
        )
        db.add(asset)

    db.commit()
    db.refresh(asset)
    return {
        "message": "Asset successfully save/update ho gaya!",
        "asset_code": asset.asset_code,
        "scanned_at": asset.scanned_at.strftime("%d-%m-%Y %H:%M:%S")
    }


# 7. AUTO-GENERATE EXCEL REPORT (Row-wise all points)
@app.get("/api/export-excel")
def export_verification_excel(db: Session = Depends(get_db)):
    assets = db.query(models.Asset).order_by(models.Asset.id.asc()).all()
    records = []

    for idx, item in enumerate(assets, 1):
        records.append({
            "Sl No": idx,
            "Asset Code": item.asset_code,
            "Asset Description": item.description or "",
            "Asset Location": item.location or "",
            "Date & Time": item.scanned_at.strftime("%d-%m-%Y %H:%M:%S") if item.scanned_at else "N/A",
            "Photo Uploaded": "Yes" if item.photo_path else "No",
            "Photo Filename": item.photo_path or "-",
            "QR Data Payload": item.qr_data or f"Code: {item.asset_code} | Desc: {item.description or ''}"
        })

    df = pd.DataFrame(records)
    output = io.BytesIO()

    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        df.to_excel(writer, index=False, sheet_name="Asset_Report")

    output.seek(0)
    headers = {"Content-Disposition": "attachment; filename=Asset_Full_Report.xlsx"}
    return StreamingResponse(
        output,
        headers=headers,
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    )
