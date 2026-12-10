from typing import Dict, List
from Entities.ihale import Ihale
from Entities.firma import Firma


class SkorlamaServisi:
    """
    Tedarikçilerin teklif toplamlarını ödeme vadesi (finansman avantajı) ile normalize eder (TCO)
    ve Fiyat + Teslim Süresi + Ödeme Vadesi kriterlerine göre 100 üzerinden puanlar.
    """

    def tedarikci_skorlari_hesapla(self, ihale: Ihale, firmalar: List[Firma], analiz: dict) -> List[dict]:
        sonuclar = []
        gecerli_tco_listesi = []
        teslim_gunleri = [max(1, f.teslim_gun) for f in firmalar]
        vade_gunleri = [max(0, f.vade_gun) for f in firmalar]

        en_hizli_teslim = min(teslim_gunleri) if teslim_gunleri else 1
        en_uzun_vade = max(vade_gunleri) if vade_gunleri else 0

        # 1. Adım: Her firma için Vade Düzeltmeli Efektif Toplam (TCO) hesapla
        ham_veriler = []
        for f in firmalar:
            nominal_toplam = analiz["firma_toplamlari"].get(f.id, 0.0)
            kismi_mi = analiz["kismi_firmalar"].get(f.id, False)

            # Vade avantajı indirimi (bugünkü değer yaklaşımı; negatif değer üretmez)
            vade_iskonto_orani = (max(0, f.vade_gun) / 30.0) * max(0.0, ihale.aylik_vade_maliyeti)
            efektif_toplam = round(nominal_toplam / (1.0 + vade_iskonto_orani), 2)

            if nominal_toplam > 0 and not kismi_mi:
                gecerli_tco_listesi.append(efektif_toplam)

            ham_veriler.append(
                {
                    "firma": f,
                    "nominal_toplam": nominal_toplam,
                    "efektif_toplam": efektif_toplam,
                    "kismi_mi": kismi_mi,
                }
            )

        en_dusuk_tco = min(gecerli_tco_listesi) if gecerli_tco_listesi else (
            min([h["efektif_toplam"] for h in ham_veriler if h["efektif_toplam"] > 0], default=0.0)
        )

        # 2. Adım: 100 Üzerinden Ağırlıklı Puanlama
        for veri in ham_veriler:
            f: Firma = veri["firma"]
            efektif = veri["efektif_toplam"]

            # Fiyat Puanı (Tam teklif varken kısmi teklife yanıltıcı 100 puan verilmez)
            if veri["kismi_mi"] and gecerli_tco_listesi:
                fiyat_puani = 0.0
            elif efektif > 0 and en_dusuk_tco > 0:
                fiyat_puani = min(100.0, (en_dusuk_tco / efektif) * 100.0)
            else:
                fiyat_puani = 0.0

            # Teslim Süresi Puanı (En hızlı teslimata oranı)
            termin_puani = min(100.0, (en_hizli_teslim / max(1, f.teslim_gun)) * 100.0)

            # Ödeme Vadesi Puanı (En uzun vadeye oranı)
            if en_uzun_vade > 0:
                vade_puani = min(100.0, (max(0, f.vade_gun) / en_uzun_vade) * 100.0)
            else:
                vade_puani = 100.0  # Tüm firmalar peşinse eşit tam puan

            toplam_skor = round(
                (fiyat_puani * ihale.agirlik_fiyat)
                + (termin_puani * ihale.agirlik_termin)
                + (vade_puani * ihale.agirlik_vade),
                1,
            )

            sonuclar.append(
                {
                    "firma_id": f.id,
                    "firma_adi": f.firma_adi,
                    "kismi_mi": veri["kismi_mi"],
                    "nominal_toplam": veri["nominal_toplam"],
                    "efektif_toplam": efektif,
                    "teslim_gun": f.teslim_gun,
                    "vade_gun": f.vade_gun,
                    "fiyat_puani": round(fiyat_puani, 1),
                    "termin_puani": round(termin_puani, 1),
                    "vade_puani": round(vade_puani, 1),
                    "toplam_skor": toplam_skor,
                }
            )

        # Tam teklif verenleri öne alarak puana göre sırala
        sonuclar.sort(key=lambda x: (not x["kismi_mi"], x["toplam_skor"]), reverse=True)
        return sonuclar