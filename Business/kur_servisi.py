import json
import urllib.error
import urllib.request
import xml.etree.ElementTree as ET
from datetime import datetime
from typing import Dict


class KurServisi:
    """TCMB resmi XML servisinden (ve erişilemezse Frankfurter API'den) güncel EUR/USD kurlarını çeker."""

    TCMB_HTTPS_URL = "https://www.tcmb.gov.tr/kurlar/today.xml"
    TCMB_HTTP_URL = "http://www.tcmb.gov.tr/kurlar/today.xml"
    FRANKFURTER_URL = "https://api.frankfurter.app/latest?from=TRY&to=EUR,USD"
    USER_AGENT = "Mozilla/5.0 (Windows NT 10.0; Win64; x64)"

    KUR_TIPLERI: Dict[str, str] = {
        "Döviz Satış": "ForexSelling",
        "Döviz Alış": "ForexBuying",
        "Efektif Satış": "BanknoteSelling",
    }

    def guncel_kurlari_getir(self, kur_tipi: str = "ForexSelling", timeout: int = 10) -> dict:
        """
        Güncel EUR ve USD kurlarını döndürür.
        Dönüş: {'EUR': float, 'USD': float, 'tarih': str, 'kaynak': str}
        """
        hatalar = []
        for url in (self.TCMB_HTTPS_URL, self.TCMB_HTTP_URL):
            try:
                return self._tcmb_den_cek(url=url, kur_tipi=kur_tipi, timeout=timeout)
            except Exception as exc:
                hatalar.append(f"TCMB ({url.split(':')[0].upper()}): {exc}")

        try:
            return self._frankfurter_dan_cek(timeout=timeout)
        except Exception as yedek_hata:
            hatalar.append(f"Frankfurter: {yedek_hata}")
            raise RuntimeError("Kur bilgisi alınamadı.\n" + "\n".join(hatalar)) from yedek_hata

    def _tcmb_den_cek(self, url: str, kur_tipi: str, timeout: int) -> dict:
        istek = urllib.request.Request(url, headers={"User-Agent": self.USER_AGENT})
        with urllib.request.urlopen(istek, timeout=timeout) as yanit:
            icerik = yanit.read()

        kok = ET.fromstring(icerik)
        tarih = kok.attrib.get("Tarih") or kok.attrib.get("Date") or datetime.now().strftime("%d.%m.%Y")

        kurlar: Dict[str, float] = {}
        for kod in ("USD", "EUR"):
            eleman = kok.find(f".//Currency[@CurrencyCode='{kod}']/{kur_tipi}")
            if eleman is None or not (eleman.text and eleman.text.strip()):
                raise ValueError(f"TCMB XML içinde {kod} ({kur_tipi}) bulunamadı.")
            kurlar[kod] = round(float(eleman.text.strip().replace(",", ".")), 4)

        etiket = next((k for k, v in self.KUR_TIPLERI.items() if v == kur_tipi), kur_tipi)
        return {
            "EUR": kurlar["EUR"],
            "USD": kurlar["USD"],
            "tarih": tarih,
            "kaynak": f"TCMB ({etiket})",
        }

    def _frankfurter_dan_cek(self, timeout: int) -> dict:
        istek = urllib.request.Request(self.FRANKFURTER_URL, headers={"User-Agent": self.USER_AGENT})
        with urllib.request.urlopen(istek, timeout=timeout) as yanit:
            veri = json.loads(yanit.read().decode("utf-8"))

        oranlar = veri.get("rates", {})
        eur_oran = float(oranlar["EUR"])
        usd_oran = float(oranlar["USD"])
        if eur_oran <= 0 or usd_oran <= 0:
            raise ValueError("Frankfurter API geçersiz kur oranı döndürdü.")

        return {
            "EUR": round(1.0 / eur_oran, 4),
            "USD": round(1.0 / usd_oran, 4),
            "tarih": veri.get("date") or datetime.now().strftime("%Y-%m-%d"),
            "kaynak": "Frankfurter API (ECB)",
        }
