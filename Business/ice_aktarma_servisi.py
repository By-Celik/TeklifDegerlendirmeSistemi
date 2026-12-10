import pandas as pd
from DataAccess.ihale_deposu import IhaleDeposu
from Entities.malzeme import Malzeme
from Business.hesaplama_servisi import HesaplamaServisi


class IceAktarmaServisi:
    """Dışarıdan verilen Excel veya CSV dosyalarından malzeme listesini içeri aktarır."""

    def __init__(self, depo: IhaleDeposu):
        self.depo = depo

    def dosyadan_malzeme_aktar(self, ihale_id: int, dosya_yolu: str) -> int:
        """
        Excel/CSV içindeki sütun adlarını esnek eşleştirerek veritabanına ekler.
        Dönüş: Eklenen malzeme sayısı.
        """
        if dosya_yolu.lower().endswith(".csv"):
            df = pd.read_csv(dosya_yolu)
        else:
            df = pd.read_excel(dosya_yolu)

        df = df.dropna(how="all")
        sutun_map = self._sutunlari_eslestir(list(df.columns))

        mevcutlar = self.depo.malzemeleri_getir(ihale_id)
        baslangic_sira = len(mevcutlar) + 1
        eklenen = 0

        for idx, satir in df.iterrows():
            kod = str(satir.get(sutun_map.get("stok_kodu", ""), "")).strip()
            aciklama = str(satir.get(sutun_map.get("aciklama", ""), "")).strip()

            if (not kod or kod == "nan") and (not aciklama or aciklama == "nan"):
                continue

            if kod == "nan":
                kod = f"KLM-{baslangic_sira + eklenen:03d}"
            if aciklama == "nan":
                aciklama = ""

            miktar = 1.0
            if "miktar" in sutun_map:
                try:
                    ham_miktar = satir.get(sutun_map["miktar"], 1)
                    if not pd.isna(ham_miktar):
                        aday = HesaplamaServisi.sayi_ayristir(ham_miktar)
                        if aday > 0:
                            miktar = aday
                except (ValueError, TypeError):
                    miktar = 1.0

            birim = "AD"
            if "birim" in sutun_map:
                ham_birim = str(satir.get(sutun_map["birim"], "AD")).strip()
                if ham_birim and ham_birim.lower() != "nan":
                    birim = ham_birim

            malzeme = Malzeme(
                ihale_id=ihale_id,
                sira_no=baslangic_sira + eklenen,
                stok_kodu=kod,
                aciklama=aciklama,
                miktar=miktar,
                birim=birim.upper(),
            )
            self.depo.malzeme_ekle(malzeme)
            eklenen += 1

        return eklenen

    @staticmethod
    def _sutunlari_eslestir(sutunlar: list) -> dict:
        eslesme = {}
        for s in sutunlar:
            temiz = str(s).lower().strip()
            kelimeler = temiz.replace("_", " ").replace("-", " ").split()
            if any(k in temiz for k in ["birim", "unit", "ölçü birimi", "olcu birimi"]):
                eslesme.setdefault("birim", s)
            elif any(k in temiz for k in ["miktar", "adet", "qty", "quantity"]):
                eslesme.setdefault("miktar", s)
            elif any(k in temiz for k in ["kod", "code", "stok", "parça", "parca"]) or "ölçü" in kelimeler:
                eslesme.setdefault("stok_kodu", s)
            elif any(k in temiz for k in ["açıklama", "aciklama", "tanım", "tanim", "isim", "malzeme"]) or any(
                k in kelimeler for k in ["ad", "adı", "adi"]
            ):
                eslesme.setdefault("aciklama", s)
        return eslesme