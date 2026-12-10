from dataclasses import dataclass
from typing import Optional


@dataclass
class Ihale:
    """Teklif değerlendirme oturumunun genel parametrelerini temsil eder."""
    ihale_adi: str
    baz_para_birimi: str = "EUR"
    eur_kuru: float = 55.73
    usd_kuru: float = 51.20
    kdv_orani: float = 0.20
    aylik_vade_maliyeti: float = 0.035  # %3.5 aylık finansman maliyeti (vade avantajı hesabı için)
    agirlik_fiyat: float = 0.60         # Skorlama ağırlığı: Fiyat (%60)
    agirlik_termin: float = 0.25        # Skorlama ağırlığı: Teslim Süresi (%25)
    agirlik_vade: float = 0.15          # Skorlama ağırlığı: Ödeme Vadesi (%15)
    olusturma_tarihi: str = ""
    durum: str = "AKTIF"                # AKTIF | TAMAMLANDI
    tamamlanma_tarihi: str = ""
    kazanan_firma: str = ""
    karar_notu: str = ""
    tasarruf_tutari: float = 0.0
    tasarruf_orani: float = 0.0
    id: Optional[int] = None