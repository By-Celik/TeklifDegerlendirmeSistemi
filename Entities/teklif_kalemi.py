from dataclasses import dataclass
from typing import Optional


@dataclass
class TeklifKalemi:
    """Bir firmanın ilgili malzemeye verdiği birim fiyat bilgisini tutar."""
    ihale_id: int
    malzeme_id: int
    firma_id: int
    birim_fiyat: Optional[float] = None  # Teklif verilmediyse None
    para_birimi: str = "EUR"
    malzeme_durumu: str = "Malzemeli"  # "Malzemeli" veya "Malzemesiz"
    id: Optional[int] = None