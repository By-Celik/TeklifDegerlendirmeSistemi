from dataclasses import dataclass
from typing import Optional


@dataclass
class Malzeme:
    """Teklif istenecek her bir ürün veya kalemi temsil eder."""
    ihale_id: int
    sira_no: int
    stok_kodu: str
    aciklama: str
    miktar: float
    birim: str = "AD"
    id: Optional[int] = None