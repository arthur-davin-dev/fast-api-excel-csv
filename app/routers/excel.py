from fastapi import APIRouter, File, HTTPException, UploadFile, status
from fastapi.responses import StreamingResponse

from app.schemas.sale import ImportResult
from app.services import excel_service
from app.services.store import sales_db

router = APIRouter(prefix="/excel", tags=["Excel"])

XLSX_MIME = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"


@router.post("/import", response_model=ImportResult, status_code=status.HTTP_201_CREATED)
async def import_excel(file: UploadFile = File(...)):
    if not (file.filename or "").lower().endswith(".xlsx"):
        raise HTTPException(status.HTTP_415_UNSUPPORTED_MEDIA_TYPE, "Only .xlsx files are accepted")

    content = await file.read()
    if not content:
        raise HTTPException(status.HTTP_400_BAD_REQUEST, "Uploaded file is empty")

    try:
        valid, errors, total = excel_service.parse_excel(content)
    except ValueError as e:
        raise HTTPException(status.HTTP_422_UNPROCESSABLE_ENTITY, str(e))

    sales_db.extend(valid)
    return ImportResult(total_rows=total, imported=len(valid), failed=len(errors), errors=errors)


@router.get("/report")
def download_report():
    if not sales_db:
        raise HTTPException(status.HTTP_404_NOT_FOUND, "No data imported yet. Call POST /excel/import first.")
    buf = excel_service.build_report(sales_db)
    return StreamingResponse(
        buf,
        media_type=XLSX_MIME,
        headers={"Content-Disposition": 'attachment; filename="sales_report.xlsx"'},
    )