from typing import Dict, List, Optional, Tuple
from Entities.ihale import Ihale
from Entities.malzeme import Malzeme
from Entities.firma import Firma
from Entities.teklif_kalemi import TeklifKalemi


class HesaplamaServisi:
    """Çoklu döviz dönüşümü, en iyi fiyat analizi ve kısmi teklif kontrollerini yürütür."""

    @staticmethod
    def sayi_ayristir(deger) -> float:
        """TR (1.250,50) ve EN (1,250.50) formatındaki sayısal metinleri float'a çevirir."""
        if isinstance(deger, (int, float)):
            return float(deger)
        metin = str(deger or "").strip().replace(" ", "")
        if not metin:
            raise ValueError("Boş sayısal değer")
        if "," in metin and "." in metin:
            if metin.rfind(",") > metin.rfind("."):
                metin = metin.replace(".", "").replace(",", ".")
            else:
                metin = metin.replace(",", "")
        elif "," in metin:
            metin = metin.replace(",", ".")
        return float(metin)

    @staticmethod
    def guvenli_dosya_adi(metin: str, varsayilan: str = "Teklif_Karsilastirma") -> str:
        """Windows/macOS/Linux dosya sistemleri için geçersiz karakterleri temizler."""
        gecersiz = '<>:"/\\|?*'
        temiz = "".join("_" if ch in gecersiz else ch for ch in str(metin or "")).strip()
        return temiz or varsayilan

    @staticmethod
    def baz_birime_cevir(tutar: Optional[float], kaynak_pb: str, ihale: Ihale) -> Optional[float]:
        """Verilen tutarı ihalede seçili baz para birimine (EUR, USD veya TRY) çevirir."""
        if tutar is None:
            return None

        kaynak = kaynak_pb.upper().strip()
        hedef = ihale.baz_para_birimi.upper().strip()

        if kaynak == hedef:
            return round(tutar, 4)

        # Önce TL'ye çevir
        if kaynak == "EUR":
            tl_tutar = tutar * ihale.eur_kuru
        elif kaynak == "USD":
            tl_tutar = tutar * ihale.usd_kuru
        else:
            tl_tutar = tutar

        # TL'den hedef para birimine çevir
        if hedef == "EUR":
            return round(tl_tutar / ihale.eur_kuru, 4) if ihale.eur_kuru else 0.0
        elif hedef == "USD":
            return round(tl_tutar / ihale.usd_kuru, 4) if ihale.usd_kuru else 0.0
        return round(tl_tutar, 4)

    def analiz_olustur(
        self,
        ihale: Ihale,
        malzemeler: List[Malzeme],
        firmalar: List[Firma],
        teklifler: Dict[Tuple[int, int], TeklifKalemi],
    ) -> dict:
        """
        Tüm tablo hesaplamalarını tek bir yapılandırılmış sözlükte toplar.
        UI önizlemesi ve Excel rapor üreticisi bu çıktıyı ortak kullanır.
        """
        referans_firma = next((f for f in firmalar if f.referans_mi), firmalar[0] if firmalar else None)

        satir_analizleri = []
        firma_toplamlari = {f.id: 0.0 for f in firmalar}
        firma_teklif_sayisi = {f.id: 0 for f in firmalar}
        karma_en_iyi_toplam = 0.0

        for m in malzemeler:
            firma_fiyatlari = {}
            gecerli_birimler = []

            for f in firmalar:
                tk = teklifler.get((m.id, f.id))
                if tk and tk.birim_fiyat is not None and tk.birim_fiyat > 0:
                    baz_birim = self.baz_birime_cevir(tk.birim_fiyat, tk.para_birimi, ihale)
                    toplam = round(baz_birim * m.miktar, 2)
                    firma_fiyatlari[f.id] = {
                        "orijinal_fiyat": tk.birim_fiyat,
                        "orijinal_pb": tk.para_birimi,
                        "baz_birim": baz_birim,
                        "toplam": toplam,
                    }
                    gecerli_birimler.append((baz_birim, f.firma_adi))
                    firma_toplamlari[f.id] += toplam
                    firma_teklif_sayisi[f.id] += 1
                else:
                    firma_fiyatlari[f.id] = None

            if gecerli_birimler:
                en_dusuk_birim, en_uygun_firma = min(gecerli_birimler, key=lambda x: x[0])
                karma_en_iyi_toplam += round(en_dusuk_birim * m.miktar, 2)
            else:
                en_dusuk_birim, en_uygun_firma = 0.0, "-"

            # Referans firmaya göre fark (%) hesabı
            fark_yuzde = 0.0
            if referans_firma and firma_fiyatlari.get(referans_firma.id) and en_dusuk_birim > 0:
                ref_birim = firma_fiyatlari[referans_firma.id]["baz_birim"]
                if ref_birim > 0:
                    fark_yuzde = (en_dusuk_birim - ref_birim) / ref_birim

            satir_analizleri.append(
                {
                    "malzeme": m,
                    "firma_fiyatlari": firma_fiyatlari,
                    "en_dusuk_birim": en_dusuk_birim,
                    "en_uygun_firma": en_uygun_firma,
                    "fark_yuzde": fark_yuzde,
                }
            )

        # Kısmi teklif tespiti (Tüm kalemlere fiyat vermeyen firmalar)
        toplam_kalem = len(malzemeler)
        kismi_firmalar = {
            f.id: (firma_teklif_sayisi[f.id] < toplam_kalem) for f in firmalar
        }

        # Referans firma genel toplam farkı
        ref_genel_fark = 0.0
        if referans_firma and firma_toplamlari.get(referans_firma.id, 0) > 0:
            ref_top = firma_toplamlari[referans_firma.id]
            ref_genel_fark = (karma_en_iyi_toplam - ref_top) / ref_top

        return {
            "referans_firma": referans_firma,
            "satirlar": satir_analizleri,
            "firma_toplamlari": firma_toplamlari,
            "firma_teklif_sayisi": firma_teklif_sayisi,
            "kismi_firmalar": kismi_firmalar,
            "karma_en_iyi_toplam": round(karma_en_iyi_toplam, 2),
            "ref_genel_fark": ref_genel_fark,
        }