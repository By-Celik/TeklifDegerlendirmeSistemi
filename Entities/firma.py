from dataclasses import dataclass
from typing import Optional


@dataclass
class Firma:
    """Teklif alınan tedarikçi firmayı ve ticari koşullarını temsil eder."""
    ihale_id: int
    firma_adi: str
    referans_mi: bool = False
    teslim_suresi: str = ""
    teslim_gun: int = 7         # Skorlama hesabı için sayısal gün karşılığı
    odeme_vadesi: str = ""
    vade_gun: int = 0           # 0 = Peşin, 30 = 30 gün vadeli vb.
    marka_mensei: str = ""
    notlar: str = ""
    id: Optional[int] = None