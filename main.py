import io
import os
from fastapi import FastAPI, Depends, Response
from sqlalchemy.orm import Session
from openpyxl import Workbook
from openpyxl.drawing.image import Image as OpenPyXLImage
from openpyxl.styles import Alignment, Font, PatternFill, Border, Side
from PIL import Image as PILImage
import models
from database import get_db, engine

app = FastAPI()

@app.get("/api/export-excel")
def export_excel_with_images(db: Session = Depends(get_db)):
    assets = db.query(models.Asset).all()
    
    wb = Workbook()
    ws = wb.active
    ws.title = "Nancy Asset Records"
    
    # Header Styling
    headers = ["Sr No", "Asset Photo", "Asset Code", "Description", "Location", "Date & Time"]
    ws.append(headers)
    
    header_fill = PatternFill(start_color="FF9800", end_color="FF9800", fill_type="solid")
    header_font = Font(bold=True, color="FFFFFF", size=11)
    
    for col_num in range(1, 7):
        cell = ws.cell(row=1, column=col_num)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center")
        
    # Column Widths Setup
    ws.column_dimensions['A'].width = 8
    ws.column_dimensions['B'].width = 18   # Photo Column
    ws.column_dimensions['C'].width = 25   # Asset Code
    ws.column_dimensions['D'].width = 35   # Description
    ws.column_dimensions['E'].width = 25   # Location
    ws.column_dimensions['F'].width = 22   # Time

    row_idx = 2
    for idx, item in enumerate(assets, 1):
        ws.row_dimensions[row_idx].height = 70  # Row height for image
        
        # Text values
        ws.cell(row=row_idx, column=1, value=idx).alignment = Alignment(horizontal="center", vertical="center")
        ws.cell(row=row_idx, column=3, value=item.asset_code).alignment = Alignment(horizontal="center", vertical="center")
        ws.cell(row=row_idx, column=4, value=item.description or "-").alignment = Alignment(vertical="center")
        ws.cell(row=row_idx, column=5, value=item.location or "-").alignment = Alignment(vertical="center")
        date_str = item.scanned_at.strftime("%d/%m/%Y %H:%M:%S") if item.scanned_at else "-"
        ws.cell(row=row_idx, column=6, value=date_str).alignment = Alignment(horizontal="center", vertical="center")

        # Embed Physical Photo in Cell B
        if item.photo_url:
            photo_path = item.photo_url.lstrip("/")  # Local storage path
            if os.path.exists(photo_path):
                try:
                    # Resize with PIL
                    with PILImage.open(photo_path) as pil_img:
                        pil_img.thumbnail((110, 85))
                        temp_img_io = io.BytesIO()
                        pil_img.convert("RGB").save(temp_img_io, format="JPEG")
                        temp_img_io.seek(0)
                        
                        img = OpenPyXLImage(temp_img_io)
                        img.width = 100
                        img.height = 80
                        
                        # Pin Image to Column B
                        ws.add_image(img, f"B{row_idx}")
                except Exception as e:
                    ws.cell(row=row_idx, column=2, value="Error").alignment = Alignment(horizontal="center", vertical="center")
            else:
                ws.cell(row=row_idx, column=2, value="No Image").alignment = Alignment(horizontal="center", vertical="center")
        else:
            ws.cell(row=row_idx, column=2, value="No Image").alignment = Alignment(horizontal="center", vertical="center")

        row_idx += 1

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
