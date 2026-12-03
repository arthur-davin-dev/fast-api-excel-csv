import pandas as pd
from fastapi import APIRouter, HTTPException, status
from fastapi.responses import Response

from app.services.store import sales_db

router = APIRouter(prefix="/csv", tags=["CSV"])


@router.get("/export")
def export_csv():
    if not sales_db:
        raise HTTPException(status.HTTP_404_NOT_FOUND, "No data imported yet.")
    df = pd.DataFrame([s.model_dump() for s in sales_db])
    return Response(
        content=df.to_csv(index=False),
        media_type="text/csv",
        headers={"Content-Disposition": 'attachment; filename="sales.csv"'},
    )