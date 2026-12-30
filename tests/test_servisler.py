import os
import tempfile
import unittest
from unittest.mock import MagicMock, patch

import openpyxl

from Business.excel_rapor_servisi import ExcelRaporServisi
from Business.hesaplama_servisi import HesaplamaServisi
from Business.ice_aktarma_servisi import IceAktarmaServisi
from Business.kur_servisi import KurServisi
from Business.rfq_servisi import RfqServisi
from Business.skorlama_servisi import SkorlamaServisi
from DataAccess.ihale_deposu import IhaleDeposu
from DataAccess.veritabani_baglantisi import VeritabaniBaglantisi
from Entities.firma import Firma
from Entities.ihale import Ihale
from Entities.malzeme import Malzeme
from Entities.teklif_kalemi import TeklifKalemi


class TestTeklifSistemi(unittest.TestCase):
    def setUp(self) -> None:
        self.tmp_dir = tempfile.TemporaryDirectory()
        self.db_yolu = os.path.join(self.tmp_dir.name, "test.db")
        self.db = VeritabaniBaglantisi(self.db_yolu)
        self.depo = IhaleDeposu(self.db)

    def tearDown(self) -> None:
        self.tmp_dir.cleanup()

    def test_dizinsiz_veritabani_yolu_hata_vermez(self) -> None:
        eski_cwd = os.getcwd()
        try:
            os.chdir(self.tmp_dir.name)
            db = VeritabaniBaglantisi("yerel.db")
            self.assertTrue(os.path.exists(os.path.join(self.tmp_dir.name, "yerel.db")))
            self.assertIsNotNone(db)
        finally:
            os.chdir(eski_cwd)

    def test_sayi_ayristir_tr_ve_en_format(self) -> None:
        self.assertAlmostEqual(HesaplamaServisi.sayi_ayristir("1.250,50"), 1250.50)
        self.assertAlmostEqual(HesaplamaServisi.sayi_ayristir("1,250.50"), 1250.50)
        self.assertAlmostEqual(HesaplamaServisi.sayi_ayristir("12,3456"), 12.3456)
        self.assertAlmostEqual(HesaplamaServisi.sayi_ayristir(42.5), 42.5)

    def test_sutun_eslestirme_olcu_birimi_ve_adet(self) -> None:
        sutunlar = ["Stok Kodu", "Ürün Adı", "Adet", "Ölçü Birimi"]
        eslesme = IceAktarmaServisi._sutunlari_eslestir(sutunlar)
        self.assertEqual(eslesme["stok_kodu"], "Stok Kodu")
        self.assertEqual(eslesme["aciklama"], "Ürün Adı")
        self.assertEqual(eslesme["miktar"], "Adet")
        self.assertEqual(eslesme["birim"], "Ölçü Birimi")

    def test_gecmis_fiyat_kur_bazli_dogru_min(self) -> None:
        ihale1_id = self.depo.ihale_olustur(Ihale(ihale_adi="Eski1", eur_kuru=50.0, usd_kuru=45.0))
        ihale2_id = self.depo.ihale_olustur(Ihale(ihale_adi="Eski2", eur_kuru=50.0, usd_kuru=45.0))
        aktif_id = self.depo.ihale_olustur(Ihale(ihale_adi="Aktif"))

        m1 = self.depo.malzeme_ekle(Malzeme(ihale_id=ihale1_id, sira_no=1, stok_kodu="SMN-10", aciklama="Somun", miktar=10))
        m2 = self.depo.malzeme_ekle(Malzeme(ihale_id=ihale2_id, sira_no=1, stok_kodu="SMN-10", aciklama="Somun", miktar=10))
        f1 = self.depo.firma_ekle(Firma(ihale_id=ihale1_id, firma_adi="A"))
        f2 = self.depo.firma_ekle(Firma(ihale_id=ihale2_id, firma_adi="B"))

        # 10 EUR = 500 TRY, 300 TRY = 300 TRY -> Gercek min 300 TRY (Eski2)
        self.depo.teklif_kaydet(TeklifKalemi(ihale_id=ihale1_id, malzeme_id=m1, firma_id=f1, birim_fiyat=10.0, para_birimi="EUR"))
        self.depo.teklif_kaydet(TeklifKalemi(ihale_id=ihale2_id, malzeme_id=m2, firma_id=f2, birim_fiyat=300.0, para_birimi="TRY"))

        ozet = self.depo.gecmis_fiyat_ozeti_getir(aktif_id, "SMN-10")
        self.assertIsNotNone(ozet)
        self.assertEqual(ozet["min_fiyat"], 300.0)
        self.assertEqual(ozet["para_birimi"], "TRY")
        self.assertEqual(ozet["son_ihale"], "Eski2")

    def test_skorlama_uzun_vade_negatif_olmaz_ve_kismi_teklif_fiyat_puani(self) -> None:
        ihale = Ihale(ihale_adi="Test", aylik_vade_maliyeti=0.10)
        f_tam = Firma(id=1, ihale_id=1, firma_adi="Tam", teslim_gun=7, vade_gun=360)
        f_kismi = Firma(id=2, ihale_id=1, firma_adi="Kismi", teslim_gun=7, vade_gun=0)

        analiz = {
            "firma_toplamlari": {1: 1000.0, 2: 100.0},
            "kismi_firmalar": {1: False, 2: True},
        }
        skorlar = SkorlamaServisi().tedarikci_skorlari_hesapla(ihale, [f_tam, f_kismi], analiz)
        tam_skor = next(s for s in skorlar if s["firma_id"] == 1)
        kismi_skor = next(s for s in skorlar if s["firma_id"] == 2)

        self.assertGreater(tam_skor["efektif_toplam"], 0.0)
        self.assertEqual(kismi_skor["fiyat_puani"], 0.0)

    def test_rfq_guvenli_dosya_adi_ve_firma_guncelleme(self) -> None:
        ihale_id = self.depo.ihale_olustur(Ihale(ihale_adi="2026/01: Somun*?"))
        ihale = self.depo.tum_ihaleleri_getir()[0]
        m_id = self.depo.malzeme_ekle(Malzeme(ihale_id=ihale_id, sira_no=1, stok_kodu="M8", aciklama="Somun", miktar=100))
        malzemeler = self.depo.malzemeleri_getir(ihale_id)

        rfq = RfqServisi(self.depo)
        yol = rfq.rfq_sablonu_olustur(ihale, malzemeler, cikti_klasoru=self.tmp_dir.name)
        self.assertTrue(os.path.exists(yol))

        wb = openpyxl.load_workbook(yol)
        ws = wb.active
        ws["C4"] = "ABC Civata"
        ws["C5"] = 14
        ws["C6"] = 60
        ws["F11"] = "1.250,50"
        wb.save(yol)

        ad, adet = rfq.rfq_dosyasi_ice_aktar(ihale, yol)
        self.assertEqual(ad, "ABC Civata")
        self.assertEqual(adet, 1)

        # Guncellenmis RFQ tekrar yuklendiginde ticari kosullar guncellenmeli
        ws["C5"] = 5
        ws["C6"] = 90
        wb.save(yol)
        rfq.rfq_dosyasi_ice_aktar(ihale, yol)
        firmalar = self.depo.firmalari_getir(ihale_id)
        self.assertEqual(len(firmalar), 1)
        self.assertEqual(firmalar[0].teslim_gun, 5)
        self.assertEqual(firmalar[0].vade_gun, 90)
        self.assertIsNotNone(self.depo.teklifleri_getir(ihale_id).get((m_id, firmalar[0].id)))

    def test_excel_rapor_uretimi(self) -> None:
        ihale_id = self.depo.ihale_olustur(Ihale(ihale_adi="Rapor/Test"))
        ihale = self.depo.tum_ihaleleri_getir()[0]
        m_id = self.depo.malzeme_ekle(Malzeme(ihale_id=ihale_id, sira_no=1, stok_kodu="K1", aciklama="Kalem", miktar=5))
        f1 = self.depo.firma_ekle(Firma(ihale_id=ihale_id, firma_adi="Firma 1", referans_mi=False))
        f2 = self.depo.firma_ekle(Firma(ihale_id=ihale_id, firma_adi="Firma 2", referans_mi=True))
        self.depo.teklif_kaydet(TeklifKalemi(ihale_id=ihale_id, malzeme_id=m_id, firma_id=f1, birim_fiyat=10.0, para_birimi="EUR"))
        self.depo.teklif_kaydet(TeklifKalemi(ihale_id=ihale_id, malzeme_id=m_id, firma_id=f2, birim_fiyat=12.0, para_birimi="EUR"))

        yol = ExcelRaporServisi().rapor_olustur(
            ihale,
            self.depo.malzemeleri_getir(ihale_id),
            self.depo.firmalari_getir(ihale_id),
            self.depo.teklifleri_getir(ihale_id),
            cikti_klasoru=self.tmp_dir.name,
        )
        self.assertTrue(os.path.exists(yol))

    def test_kur_servisi_tcmb_xml_ve_yedek_api(self) -> None:
        ornek_xml = b"""<?xml version="1.0" encoding="UTF-8"?>
        <Tarih_Date Tarih="01.12.2026">
            <Currency CurrencyCode="USD">
                <ForexBuying>34.5000</ForexBuying>
                <ForexSelling>34.6200</ForexSelling>
            </Currency>
            <Currency CurrencyCode="EUR">
                <ForexBuying>36.4000</ForexBuying>
                <ForexSelling>36.5500</ForexSelling>
            </Currency>
        </Tarih_Date>"""

        yanit_mock = MagicMock()
        yanit_mock.read.return_value = ornek_xml
        yanit_mock.__enter__.return_value = yanit_mock

        with patch("Business.kur_servisi.urllib.request.urlopen", return_value=yanit_mock):
            sonuc = KurServisi().guncel_kurlari_getir(kur_tipi="ForexSelling")
            self.assertEqual(sonuc["USD"], 34.62)
            self.assertEqual(sonuc["EUR"], 36.55)
            self.assertEqual(sonuc["tarih"], "01.12.2026")
            self.assertIn("TCMB", sonuc["kaynak"])

        yedek_json = b'{"date": "2026-11-30", "rates": {"USD": 0.025, "EUR": 0.02}}'
        yedek_mock = MagicMock()
        yedek_mock.read.return_value = yedek_json
        yedek_mock.__enter__.return_value = yedek_mock

        with patch(
            "Business.kur_servisi.urllib.request.urlopen",
            side_effect=[OSError("TCMB HTTPS kapalı"), OSError("TCMB HTTP kapalı"), yedek_mock],
        ):
            sonuc_yedek = KurServisi().guncel_kurlari_getir()
            self.assertEqual(sonuc_yedek["USD"], 40.0)
            self.assertEqual(sonuc_yedek["EUR"], 50.0)
            self.assertEqual(sonuc_yedek["tarih"], "2026-11-30")
            self.assertEqual(sonuc_yedek["kaynak"], "Frankfurter API (ECB)")

    def test_ihale_tamamla_arsiv_ve_yeniden_ac(self) -> None:
        ihale_id = self.depo.ihale_olustur(Ihale(ihale_adi="Civata Alımı"))
        m_id = self.depo.malzeme_ekle(Malzeme(ihale_id=ihale_id, sira_no=1, stok_kodu="CVT-12", aciklama="Civata", miktar=100))
        f_id = self.depo.firma_ekle(Firma(ihale_id=ihale_id, firma_adi="Yıldız Vida"))
        self.depo.teklif_kaydet(TeklifKalemi(ihale_id=ihale_id, malzeme_id=m_id, firma_id=f_id, birim_fiyat=2.5, para_birimi="EUR"))

        self.assertEqual(len(self.depo.tum_ihaleleri_getir(durum="AKTIF")), 1)
        self.assertEqual(len(self.depo.tum_ihaleleri_getir(durum="TAMAMLANDI")), 0)

        self.depo.ihale_tamamla(
            ihale_id=ihale_id,
            kazanan_firma="Yıldız Vida",
            karar_notu="En uygun fiyat ve termin",
            tasarruf_tutari=150.0,
            tasarruf_orani=12.5,
        )

        self.assertEqual(len(self.depo.tum_ihaleleri_getir(durum="AKTIF")), 0)
        arsiv = self.depo.tum_ihaleleri_getir(durum="TAMAMLANDI")
        self.assertEqual(len(arsiv), 1)
        self.assertEqual(arsiv[0].kazanan_firma, "Yıldız Vida")
        self.assertEqual(arsiv[0].tasarruf_tutari, 150.0)

        # Stok kodu ve firma adiyla arsiv aramasi
        self.assertEqual(len(self.depo.arsiv_ihaleleri_ara("CVT-12")), 1)
        self.assertEqual(len(self.depo.arsiv_ihaleleri_ara("Yıldız")), 1)
        self.assertEqual(len(self.depo.arsiv_ihaleleri_ara("Olmayan")), 0)

        # Yeni ihalede gecmis fiyat hafizasi tamamlanan ihaleyi gormeye devam etmeli
        yeni_id = self.depo.ihale_olustur(Ihale(ihale_adi="Yeni Civata"))
        ozet = self.depo.gecmis_fiyat_ozeti_getir(yeni_id, "CVT-12")
        self.assertIsNotNone(ozet)
        self.assertEqual(ozet["min_fiyat"], 2.5)

        # Yeniden aktife alma
        self.depo.ihale_yeniden_ac(ihale_id)
        self.assertEqual(len(self.depo.tum_ihaleleri_getir(durum="AKTIF")), 2)
        self.assertEqual(len(self.depo.tum_ihaleleri_getir(durum="TAMAMLANDI")), 0)

    def test_malzeme_ve_firma_guncelleme(self) -> None:
        ihale_id = self.depo.ihale_olustur(Ihale(ihale_adi="Düzenleme Testi"))
        m_id = self.depo.malzeme_ekle(
            Malzeme(ihale_id=ihale_id, sira_no=1, stok_kodu="21 inc", aciklama="Eski", miktar=10, birim="AD")
        )
        f_id = self.depo.firma_ekle(Firma(ihale_id=ihale_id, firma_adi="Eski Firma", teslim_gun=7, vade_gun=0))

        self.depo.malzeme_guncelle(
            Malzeme(id=m_id, ihale_id=ihale_id, sira_no=1, stok_kodu="21 inc", aciklama="Yeni Açıklama", miktar=25, birim="TAKIM")
        )
        self.depo.firma_guncelle(
            Firma(id=f_id, ihale_id=ihale_id, firma_adi="Yeni Firma A.Ş.", referans_mi=True, teslim_gun=5, vade_gun=30)
        )

        malzeme = self.depo.malzemeleri_getir(ihale_id)[0]
        firma = self.depo.firmalari_getir(ihale_id)[0]
        self.assertEqual(malzeme.aciklama, "Yeni Açıklama")
        self.assertEqual(malzeme.miktar, 25)
        self.assertEqual(malzeme.birim, "TAKIM")
        self.assertEqual(firma.firma_adi, "Yeni Firma A.Ş.")
        self.assertTrue(firma.referans_mi)
        self.assertEqual(firma.vade_gun, 30)

    def test_teklif_malzeme_durumu_kayit(self) -> None:
        ihale_id = self.depo.ihale_olustur(Ihale(ihale_adi="Malzeme Durumu Testi"))
        m_id = self.depo.malzeme_ekle(
            Malzeme(ihale_id=ihale_id, sira_no=1, stok_kodu="MLZ-1", aciklama="Test Malzeme", miktar=5)
        )
        f_id = self.depo.firma_ekle(Firma(ihale_id=ihale_id, firma_adi="Tedarikçi X"))

        self.depo.teklif_kaydet(
            TeklifKalemi(
                ihale_id=ihale_id,
                malzeme_id=m_id,
                firma_id=f_id,
                birim_fiyat=120.0,
                para_birimi="EUR",
                malzeme_durumu="Malzemesiz",
            )
        )
        teklifler = self.depo.teklifleri_getir(ihale_id)
        self.assertEqual(teklifler[(m_id, f_id)].malzeme_durumu, "Malzemesiz")

        self.depo.teklif_kaydet(
            TeklifKalemi(
                ihale_id=ihale_id,
                malzeme_id=m_id,
                firma_id=f_id,
                birim_fiyat=150.0,
                para_birimi="EUR",
                malzeme_durumu="Malzemeli",
            )
        )
        teklifler = self.depo.teklifleri_getir(ihale_id)
        self.assertEqual(teklifler[(m_id, f_id)].malzeme_durumu, "Malzemeli")
        self.assertEqual(teklifler[(m_id, f_id)].birim_fiyat, 150.0)


if __name__ == "__main__":
    unittest.main()
