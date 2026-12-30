from datetime import datetime
from typing import Dict, List, Optional, Tuple
from DataAccess.veritabani_baglantisi import VeritabaniBaglantisi
from Entities.ihale import Ihale
from Entities.malzeme import Malzeme
from Entities.firma import Firma
from Entities.teklif_kalemi import TeklifKalemi


class IhaleDeposu:
    """İhale, malzeme, firma ve teklif kalemleri için veritabanı CRUD ve geçmiş fiyat sorgularını yürütür."""

    def __init__(self, db: VeritabaniBaglantisi):
        self.db = db

    # --- İHALE İŞLEMLERİ ---
    def ihale_olustur(self, ihale: Ihale) -> int:
        tarih = ihale.olusturma_tarihi or datetime.now().strftime("%Y-%m-%d %H:%M")
        with self.db.baglanti_yonet() as conn:
            cur = conn.execute(
                """
                INSERT INTO ihaleler (
                    ihale_adi, baz_para_birimi, eur_kuru, usd_kuru, kdv_orani,
                    aylik_vade_maliyeti, agirlik_fiyat, agirlik_termin, agirlik_vade, olusturma_tarihi, durum
                )
                VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                """,
                (
                    ihale.ihale_adi,
                    ihale.baz_para_birimi,
                    ihale.eur_kuru,
                    ihale.usd_kuru,
                    ihale.kdv_orani,
                    ihale.aylik_vade_maliyeti,
                    ihale.agirlik_fiyat,
                    ihale.agirlik_termin,
                    ihale.agirlik_vade,
                    tarih,
                    ihale.durum or "AKTIF",
                ),
            )
            return int(cur.lastrowid or 0)

    def ihale_guncelle(self, ihale: Ihale) -> None:
        with self.db.baglanti_yonet() as conn:
            conn.execute(
                """
                UPDATE ihaleler
                SET ihale_adi = ?, baz_para_birimi = ?, eur_kuru = ?, usd_kuru = ?, kdv_orani = ?,
                    aylik_vade_maliyeti = ?, agirlik_fiyat = ?, agirlik_termin = ?, agirlik_vade = ?
                WHERE id = ?
                """,
                (
                    ihale.ihale_adi,
                    ihale.baz_para_birimi,
                    ihale.eur_kuru,
                    ihale.usd_kuru,
                    ihale.kdv_orani,
                    ihale.aylik_vade_maliyeti,
                    ihale.agirlik_fiyat,
                    ihale.agirlik_termin,
                    ihale.agirlik_vade,
                    ihale.id,
                ),
            )

    def tum_ihaleleri_getir(self, durum: Optional[str] = None) -> List[Ihale]:
        with self.db.baglanti_yonet() as conn:
            if durum:
                satirlar = conn.execute(
                    "SELECT * FROM ihaleler WHERE durum = ? ORDER BY id DESC", (durum,)
                ).fetchall()
            else:
                satirlar = conn.execute("SELECT * FROM ihaleler ORDER BY id DESC").fetchall()
            return [Ihale(**dict(s)) for s in satirlar]

    def ihale_tamamla(
        self,
        ihale_id: int,
        kazanan_firma: str,
        karar_notu: str = "",
        tasarruf_tutari: float = 0.0,
        tasarruf_orani: float = 0.0,
    ) -> None:
        tarih = datetime.now().strftime("%Y-%m-%d %H:%M")
        with self.db.baglanti_yonet() as conn:
            conn.execute(
                """
                UPDATE ihaleler
                SET durum = 'TAMAMLANDI',
                    tamamlanma_tarihi = ?,
                    kazanan_firma = ?,
                    karar_notu = ?,
                    tasarruf_tutari = ?,
                    tasarruf_orani = ?
                WHERE id = ?
                """,
                (tarih, kazanan_firma, karar_notu, tasarruf_tutari, tasarruf_orani, ihale_id),
            )

    def ihale_yeniden_ac(self, ihale_id: int) -> None:
        with self.db.baglanti_yonet() as conn:
            conn.execute(
                "UPDATE ihaleler SET durum = 'AKTIF', tamamlanma_tarihi = '' WHERE id = ?",
                (ihale_id,),
            )

    def arsiv_ihaleleri_ara(self, sorgu: str = "") -> List[Ihale]:
        temiz = sorgu.strip()
        if not temiz:
            return self.tum_ihaleleri_getir(durum="TAMAMLANDI")
        like = f"%{temiz}%"
        with self.db.baglanti_yonet() as conn:
            satirlar = conn.execute(
                """
                SELECT DISTINCT i.*
                FROM ihaleler i
                LEFT JOIN malzemeler m ON m.ihale_id = i.id
                WHERE i.durum = 'TAMAMLANDI'
                  AND (
                      i.ihale_adi LIKE ?
                      OR i.kazanan_firma LIKE ?
                      OR i.karar_notu LIKE ?
                      OR m.stok_kodu LIKE ?
                  )
                ORDER BY i.id DESC
                """,
                (like, like, like, like),
            ).fetchall()
            return [Ihale(**dict(s)) for s in satirlar]

    def ihale_sil(self, ihale_id: int) -> None:
        with self.db.baglanti_yonet() as conn:
            conn.execute("DELETE FROM ihaleler WHERE id = ?", (ihale_id,))

    # --- MALZEME İŞLEMLERİ ---
    def malzeme_ekle(self, malzeme: Malzeme) -> int:
        with self.db.baglanti_yonet() as conn:
            cur = conn.execute(
                """
                INSERT INTO malzemeler (ihale_id, sira_no, stok_kodu, aciklama, miktar, birim)
                VALUES (?, ?, ?, ?, ?, ?)
                """,
                (malzeme.ihale_id, malzeme.sira_no, malzeme.stok_kodu, malzeme.aciklama, malzeme.miktar, malzeme.birim),
            )
            return int(cur.lastrowid or 0)

    def malzemeleri_getir(self, ihale_id: int) -> List[Malzeme]:
        with self.db.baglanti_yonet() as conn:
            satirlar = conn.execute(
                "SELECT * FROM malzemeler WHERE ihale_id = ? ORDER BY sira_no ASC, id ASC", (ihale_id,)
            ).fetchall()
            return [Malzeme(**dict(s)) for s in satirlar]

    def malzeme_sil(self, malzeme_id: int) -> None:
        with self.db.baglanti_yonet() as conn:
            conn.execute("DELETE FROM malzemeler WHERE id = ?", (malzeme_id,))

    def malzeme_guncelle(self, malzeme: Malzeme) -> None:
        with self.db.baglanti_yonet() as conn:
            conn.execute(
                """
                UPDATE malzemeler
                SET stok_kodu = ?, aciklama = ?, miktar = ?, birim = ?
                WHERE id = ?
                """,
                (malzeme.stok_kodu, malzeme.aciklama, malzeme.miktar, malzeme.birim, malzeme.id),
            )

    # --- FİRMA İŞLEMLERİ ---
    def firma_ekle(self, firma: Firma) -> int:
        with self.db.baglanti_yonet() as conn:
            if firma.referans_mi:
                conn.execute("UPDATE firmalar SET referans_mi = 0 WHERE ihale_id = ?", (firma.ihale_id,))
            cur = conn.execute(
                """
                INSERT INTO firmalar (
                    ihale_id, firma_adi, referans_mi, teslim_suresi, teslim_gun,
                    odeme_vadesi, vade_gun, marka_mensei, notlar
                )
                VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)
                """,
                (
                    firma.ihale_id,
                    firma.firma_adi,
                    1 if firma.referans_mi else 0,
                    firma.teslim_suresi,
                    firma.teslim_gun,
                    firma.odeme_vadesi,
                    firma.vade_gun,
                    firma.marka_mensei,
                    firma.notlar,
                ),
            )
            return int(cur.lastrowid or 0)

    def firmalari_getir(self, ihale_id: int) -> List[Firma]:
        with self.db.baglanti_yonet() as conn:
            satirlar = conn.execute(
                "SELECT * FROM firmalar WHERE ihale_id = ? ORDER BY referans_mi DESC, id ASC", (ihale_id,)
            ).fetchall()
            sonuc = []
            for s in satirlar:
                veri = dict(s)
                veri["referans_mi"] = bool(veri["referans_mi"])
                sonuc.append(Firma(**veri))
            return sonuc

    def firma_guncelle(self, firma: Firma) -> None:
        with self.db.baglanti_yonet() as conn:
            if firma.referans_mi:
                conn.execute("UPDATE firmalar SET referans_mi = 0 WHERE ihale_id = ?", (firma.ihale_id,))
            conn.execute(
                """
                UPDATE firmalar
                SET firma_adi = ?, referans_mi = ?, teslim_suresi = ?, teslim_gun = ?,
                    odeme_vadesi = ?, vade_gun = ?, marka_mensei = ?, notlar = ?
                WHERE id = ?
                """,
                (
                    firma.firma_adi,
                    1 if firma.referans_mi else 0,
                    firma.teslim_suresi,
                    firma.teslim_gun,
                    firma.odeme_vadesi,
                    firma.vade_gun,
                    firma.marka_mensei,
                    firma.notlar,
                    firma.id,
                ),
            )

    def firma_sil(self, firma_id: int) -> None:
        with self.db.baglanti_yonet() as conn:
            conn.execute("DELETE FROM firmalar WHERE id = ?", (firma_id,))

    # --- TEKLİF KALEMİ & TARİHSEL FİYAT İŞLEMLERİ ---
    def teklif_kaydet(self, teklif: TeklifKalemi) -> None:
        with self.db.baglanti_yonet() as conn:
            conn.execute(
                """
                INSERT INTO teklif_kalemleri (ihale_id, malzeme_id, firma_id, birim_fiyat, para_birimi, malzeme_durumu)
                VALUES (?, ?, ?, ?, ?, ?)
                ON CONFLICT(malzeme_id, firma_id) DO UPDATE SET
                    birim_fiyat = excluded.birim_fiyat,
                    para_birimi = excluded.para_birimi,
                    malzeme_durumu = excluded.malzeme_durumu
                """,
                (
                    teklif.ihale_id,
                    teklif.malzeme_id,
                    teklif.firma_id,
                    teklif.birim_fiyat,
                    teklif.para_birimi,
                    teklif.malzeme_durumu or "Malzemeli",
                ),
            )

    def teklifleri_getir(self, ihale_id: int) -> Dict[Tuple[int, int], TeklifKalemi]:
        with self.db.baglanti_yonet() as conn:
            satirlar = conn.execute("SELECT * FROM teklif_kalemleri WHERE ihale_id = ?", (ihale_id,)).fetchall()
            return {(s["malzeme_id"], s["firma_id"]): TeklifKalemi(**dict(s)) for s in satirlar}

    def gecmis_fiyat_ozeti_getir(self, aktif_ihale_id: int, stok_kodu: str) -> Optional[dict]:
        """Aynı stok koduna önceki ihalelerde verilmiş en düşük ve ortalama fiyatları (kur bazlı kıyasla) getirir."""
        with self.db.baglanti_yonet() as conn:
            satirlar = conn.execute(
                """
                SELECT
                    tk.birim_fiyat AS birim_fiyat,
                    tk.para_birimi AS para_birimi,
                    i.ihale_adi AS ihale_adi,
                    i.eur_kuru AS eur_kuru,
                    i.usd_kuru AS usd_kuru
                FROM teklif_kalemleri tk
                JOIN malzemeler m ON tk.malzeme_id = m.id
                JOIN ihaleler i ON tk.ihale_id = i.id
                WHERE m.stok_kodu = ?
                  AND tk.ihale_id != ?
                  AND tk.birim_fiyat IS NOT NULL
                  AND tk.birim_fiyat > 0
                """,
                (stok_kodu, aktif_ihale_id),
            ).fetchall()

            if not satirlar:
                return None

            def _tl_karsiligi(r) -> float:
                pb = str(r["para_birimi"] or "TRY").upper().strip()
                fiyat = float(r["birim_fiyat"])
                if pb == "EUR":
                    return fiyat * float(r["eur_kuru"] or 1.0)
                if pb == "USD":
                    return fiyat * float(r["usd_kuru"] or 1.0)
                return fiyat

            en_dusuk_satir = min(satirlar, key=_tl_karsiligi)
            en_dusuk_pb = str(en_dusuk_satir["para_birimi"] or "TRY").upper().strip()
            ayni_pb_fiyatlar = [
                float(r["birim_fiyat"])
                for r in satirlar
                if str(r["para_birimi"] or "TRY").upper().strip() == en_dusuk_pb
            ]

            return {
                "teklif_sayisi": len(satirlar),
                "min_fiyat": float(en_dusuk_satir["birim_fiyat"]),
                "ort_fiyat": sum(ayni_pb_fiyatlar) / len(ayni_pb_fiyatlar) if ayni_pb_fiyatlar else float(en_dusuk_satir["birim_fiyat"]),
                "para_birimi": en_dusuk_pb,
                "son_ihale": en_dusuk_satir["ihale_adi"],
            }