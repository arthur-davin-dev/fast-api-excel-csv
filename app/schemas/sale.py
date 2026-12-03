from datetime import date
from pydantic import BaseModel, Field


class SaleRow(BaseModel):
    product: str = Field(min_length=1)
    category: str = Field(min_length=1)
    quantity: int = Field(gt=0)
    unit_price: float = Field(ge=0)
    sale_date: date


class RowError(BaseModel):
    row: int
    errors: list[str]


class ImportResult(BaseModel):
    total_rows: int
    imported: int
    failed: int
    errors: list[RowError]