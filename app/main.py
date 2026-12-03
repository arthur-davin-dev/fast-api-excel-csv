from fastapi import FastAPI

from app.routers import csv_export, excel

app = FastAPI(
    title="Excel & CSV API",
    description="Import, report and export sales data.",
    version="1.0.0",
)

app.include_router(excel.router)
app.include_router(csv_export.router)


@app.get("/", tags=["Health"])
def health():
    return {"status": "ok"}