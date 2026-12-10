import os
from datetime import datetime
from typing import Dict, List, Optional, Tuple
import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.chart import BarChart, Reference
from openpyxl.formatting.rule import ColorScaleRule

from Entities.ihale import Ihale
from Entities.malzeme import Malzeme
from Entities.firma import Firma
from Entities.teklif_kalemi import TeklifKalemi
from Business.hesaplama_servisi import HesaplamaServisi
from Business.skorlama_servisi import SkorlamaServisi


class ExcelRaporServisi:
    """
    Dinamik formüllü, koşullu biçimlendirmeli, grafikli ve 3 çalışma sayfalı
    (1. Teklif Karşılaştırma, 2. Özet & Grafikler, 3. Skorlama & Vade Analizi)
    Excel raporu üretir.
    """

    def __init__(self):
        self.hesaplayici = HesaplamaServisi()
        self.skorlayici = SkorlamaServisi()

    def rapor_olustur(
        self,
        ihale: Ihale,
        malzemeler: List[Malzeme],
        firmalar: List[Firma],
        teklifler: Dict[Tuple[int, int], TeklifKalemi],
        gecmis_fiyatlar: Optional[Dict[str, dict]] = None,
        cikti_klasoru: str = "cikti",
    ) -> str:
        """
        Tüm analizleri hesaplar ve 3 sayfalı Excel raporunu diske kaydeder.
        gecmis_fiyatlar: {stok_kodu: {'min_fiyat': ..., 'ort_fiyat': ..., 'para_birimi': ...}}
        """
        os.makedirs(cikti_klasoru, exist_ok=True)
        dosya_adi = f"{HesaplamaServisi.guvenli_dosya_adi(ihale.ihale_adi)}_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"
        tam_yol = os.path.join(cikti_klasoru, dosya_adi)

        wb = openpyxl.Workbook()
        ws_ana = wb.active
        ws_ana.title = "Teklif Karşılaştırma"
        ws_ozet = wb.create_sheet(title="Özet & Grafikler")
        ws_skor = wb.create_sheet(title="Skorlama & Vade Analizi")

        analiz = self.hesaplayici.analiz_olustur(ihale, malzemeler, firmalar, teklifler)
        skor_listesi = self.skorlayici.tedarikci_skorlari_hesapla(ihale, firmalar, analiz)

        self._ana_sayfa_olustur(ws_ana, ihale, malzemeler, firmalar, analiz, gecmis_fiyatlar or {})
        self._ozet_sayfa_olustur(ws_ozet, ihale, malzemeler, firmalar, analiz)
        self._skor_sayfasi_olustur(ws_skor, ihale, skor_listesi)

        wb.save(tam_yol)
        return tam_yol

    # =========================================================================
    # SAYFA 1: TEKLİF KARŞILAŞTIRMA TABLOSU (DİNAMİK FORMÜLLÜ & ISI HARİTALI)
    # =========================================================================
    def _ana_sayfa_olustur(
        self,
        ws,
        ihale: Ihale,
        malzemeler: List[Malzeme],
        firmalar: List[Firma],
        analiz: dict,
        gecmis_fiyatlar: Dict[str, dict],
    ) -> None:
        pb = ihale.baz_para_birimi
        sembol = {"EUR": "€", "USD": "$", "TRY": "₺"}.get(pb, pb)
        para_formati = f"#,##0.00\\ \"{sembol}\""

        # Stiller
        font_baslik = Font(name="Calibri", size=14, bold=True, color="FFFFFF")
        font_alt_baslik = Font(name="Calibri", size=10, italic=True, color="333333")
        font_grup = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
        font_tablo_baslik = Font(name="Calibri", size=10, bold=True, color="1F4E78")
        font_kalin = Font(name="Calibri", size=10, bold=True)
        font_normal = Font(name="Calibri", size=10)

        dolgu_lacivert = PatternFill("solid", fgColor="1F4E78")
        dolgu_mavi = PatternFill("solid", fgColor="2E75B6")
        dolgu_analiz = PatternFill("solid", fgColor="375623")
        dolgu_alt_baslik = PatternFill("solid", fgColor="D9E1F2")
        dolgu_toplam = PatternFill("solid", fgColor="F2F2F2")
        dolgu_uyari = PatternFill("solid", fgColor="FFF2CC")

        ince_kenar = Side(border_style="thin", color="BFBFBF")
        kenarlik = Border(left=ince_kenar, right=ince_kenar, top=ince_kenar, bottom=ince_kenar)

        # Sütun yerleşimi:
        # A..D (1..4): Ürün & Talep Bilgileri
        # E..  (5.. ): Her firma için 2 sütun (Birim Fiyat, Toplam)
        # Son 4 sütun: En Düşük Birim, En Uygun Firma, Referans Fark (%), Geçmiş Min. Fiyat
        firma_baslangic_sutun = 5
        analiz_baslangic_sutun = firma_baslangic_sutun + (len(firmalar) * 2)
        son_sutun = analiz_baslangic_sutun + 3

        # Üst Başlık
        ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=son_sutun)
        ws.cell(1, 1, f"{ihale.ihale_adi.upper()} — TEKLİF KARŞILAŞTIRMA TABLOSU").font = font_baslik
        ws.cell(1, 1).fill = dolgu_lacivert
        ws.cell(1, 1).alignment = Alignment(horizontal="left", vertical="center", indent=1)
        ws.row_dimensions[1].height = 28

        ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=son_sutun)
        kur_bilgi = (
            f"Baz Para Birimi: {pb} ({sembol}) — KDV Hariç | "
            f"EUR: {ihale.eur_kuru:.2f} ₺ | USD: {ihale.usd_kuru:.2f} ₺ | "
            f"Aylık Vade Maliyeti: %{ihale.aylik_vade_maliyeti * 100:.1f}"
        )
        ws.cell(2, 1, kur_bilgi).font = font_alt_baslik
        ws.row_dimensions[2].height = 20

        # 4. Satır: Grup Başlıkları
        ws.merge_cells("A4:D4")
        ws.cell(4, 1, "ÜRÜN & TALEP BİLGİLERİ").font = font_grup
        ws.cell(4, 1).fill = dolgu_lacivert
        ws.cell(4, 1).alignment = Alignment(horizontal="center", vertical="center")

        for idx, firma in enumerate(firmalar):
            c1 = firma_baslangic_sutun + idx * 2
            c2 = c1 + 1
            ws.merge_cells(start_row=4, start_column=c1, end_row=4, end_column=c2)
            etiket = f"{idx + 1}. {firma.firma_adi}"
            if firma.referans_mi:
                etiket += " (Mevcut/Ref)"
            elif analiz["kismi_firmalar"].get(firma.id):
                etiket += " [Kısmi]"
            hucre = ws.cell(4, c1, etiket)
            hucre.font = font_grup
            hucre.fill = dolgu_mavi
            hucre.alignment = Alignment(horizontal="center", vertical="center")

        ws.merge_cells(start_row=4, start_column=analiz_baslangic_sutun, end_row=4, end_column=son_sutun)
        ws.cell(4, analiz_baslangic_sutun, "KARŞILAŞTIRMA ANALİZİ").font = font_grup
        ws.cell(4, analiz_baslangic_sutun).fill = dolgu_analiz
        ws.cell(4, analiz_baslangic_sutun).alignment = Alignment(horizontal="center", vertical="center")
        ws.row_dimensions[4].height = 24

        # 5. Satır: Alt Sütun Başlıkları
        urun_basliklari = ["Sıra", "Ürün Kodu / Ölçü", "Açıklama", "Miktar & Birim"]
        for i, b in enumerate(urun_basliklari, start=1):
            c = ws.cell(5, i, b)
            c.font = font_tablo_baslik
            c.fill = dolgu_alt_baslik
            c.alignment = Alignment(horizontal="center", vertical="center")
            c.border = kenarlik

        birim_sutun_harfleri = []
        for idx, _ in enumerate(firmalar):
            c1 = firma_baslangic_sutun + idx * 2
            c2 = c1 + 1
            birim_sutun_harfleri.append(get_column_letter(c1))
            for col_i, txt in [(c1, f"Birim Fiyat ({sembol})"), (c2, f"Toplam ({sembol})")]:
                c = ws.cell(5, col_i, txt)
                c.font = font_tablo_baslik
                c.fill = dolgu_alt_baslik
                c.alignment = Alignment(horizontal="center", vertical="center")
                c.border = kenarlik

        ref_adi = analiz["referans_firma"].firma_adi if analiz["referans_firma"] else "Ref"
        analiz_basliklari = [
            f"En Düşük Birim ({sembol})",
            "En Uygun Firma",
            f"{ref_adi} Fark (%)",
            "Geçmiş Min. Fiyat",
        ]
        for i, b in enumerate(analiz_basliklari):
            c = ws.cell(5, analiz_baslangic_sutun + i, b)
            c.font = font_tablo_baslik
            c.fill = dolgu_alt_baslik
            c.alignment = Alignment(horizontal="center", vertical="center")
            c.border = kenarlik
        ws.row_dimensions[5].height = 22

        # 6. Satırdan İtibaren Kalem Satırları
        veri_baslangic_satir = 6
        for r_idx, satir_bilgi in enumerate(analiz["satirlar"]):
            row_num = veri_baslangic_satir + r_idx
            m: Malzeme = satir_bilgi["malzeme"]

            ws.cell(row_num, 1, m.sira_no).alignment = Alignment(horizontal="center")
            ws.cell(row_num, 2, m.stok_kodu).font = font_kalin
            ws.cell(row_num, 3, m.aciklama)
            c_miktar = ws.cell(row_num, 4, m.miktar)
            c_miktar.number_format = f'#,##0 "{m.birim}"'
            c_miktar.alignment = Alignment(horizontal="right")

            for f_idx, firma in enumerate(firmalar):
                c1 = firma_baslangic_sutun + f_idx * 2
                c2 = c1 + 1
                fiyat_verisi = satir_bilgi["firma_fiyatlari"].get(firma.id)

                hucre_birim = ws.cell(row_num, c1)
                hucre_toplam = ws.cell(row_num, c2)

                if fiyat_verisi:
                    hucre_birim.value = fiyat_verisi["baz_birim"]
                    hucre_birim.number_format = para_formati
                    col_birim_harf = get_column_letter(c1)
                    hucre_toplam.value = f"=D{row_num}*{col_birim_harf}{row_num}"
                    hucre_toplam.number_format = para_formati
                else:
                    hucre_birim.value = None
                    hucre_toplam.value = 0
                    hucre_toplam.number_format = para_formati

            en_dusuk_col = analiz_baslangic_sutun
            en_uygun_col = analiz_baslangic_sutun + 1
            fark_col = analiz_baslangic_sutun + 2
            gecmis_col = analiz_baslangic_sutun + 3

            # En Düşük Birim (=MIN)
            hucre_min = ws.cell(row_num, en_dusuk_col)
            if birim_sutun_harfleri:
                min_argumanlar = ",".join([f"{h}{row_num}" for h in birim_sutun_harfleri])
                hucre_min.value = f"=IFERROR(MIN({min_argumanlar}), 0)"
            else:
                hucre_min.value = 0
            hucre_min.number_format = para_formati
            hucre_min.font = font_kalin

            # En Uygun Firma
            hucre_firma = ws.cell(row_num, en_uygun_col, satir_bilgi["en_uygun_firma"])
            hucre_firma.alignment = Alignment(horizontal="center")
            hucre_firma.font = font_kalin

            # Referans Fark (%)
            hucre_fark = ws.cell(row_num, fark_col)
            ref_firma = analiz.get("referans_firma")
            if firmalar and birim_sutun_harfleri and ref_firma in firmalar:
                ref_idx = firmalar.index(ref_firma)
                min_harf = get_column_letter(en_dusuk_col)
                ref_harf = birim_sutun_harfleri[ref_idx]
                hucre_fark.value = f"=IFERROR(({min_harf}{row_num}-{ref_harf}{row_num})/{ref_harf}{row_num}, 0)"
            else:
                hucre_fark.value = 0
            hucre_fark.number_format = "0.0%"

            # Geçmiş Min. Fiyat Bilgisi (SQLite Hafızasından)
            gecmis = gecmis_fiyatlar.get(m.stok_kodu)
            hucre_gecmis = ws.cell(row_num, gecmis_col)
            if gecmis:
                hucre_gecmis.value = f"{gecmis['min_fiyat']:,.2f} {gecmis['para_birimi']}"
            else:
                hucre_gecmis.value = "-"
            hucre_gecmis.alignment = Alignment(horizontal="center")

            for col_i in range(1, son_sutun + 1):
                ws.cell(row_num, col_i).border = kenarlik
                if col_i not in (2, en_dusuk_col, en_uygun_col):
                    ws.cell(row_num, col_i).font = font_normal

            # Satır Bazlı Isı Haritası
            if len(firmalar) > 1:
                ilk_b = birim_sutun_harfleri[0]
                son_b = birim_sutun_harfleri[-1]
                kural = ColorScaleRule(
                    start_type="min", start_color="C6EFCE",
                    mid_type="percentile", mid_value=50, mid_color="FFEB9C",
                    end_type="max", end_color="FFC7CE",
                )
                ws.conditional_formatting.add(f"{ilk_b}{row_num}:{son_b}{row_num}", kural)

        veri_bitis_satir = max(veri_baslangic_satir, veri_baslangic_satir + len(malzemeler) - 1)

        # GENEL TOPLAM, KDV VE KDV DAHİL SATIRLARI
        top_satir = veri_bitis_satir + 1
        kdv_satir = top_satir + 1
        genel_satir = top_satir + 2

        ws.merge_cells(start_row=top_satir, start_column=1, end_row=top_satir, end_column=3)
        ws.cell(top_satir, 1, "GENEL TOPLAM (KDV HARİÇ)").font = font_kalin
        ws.cell(top_satir, 4, f"=SUM(D{veri_baslangic_satir}:D{veri_bitis_satir})").font = font_kalin
        ws.cell(top_satir, 4).number_format = "#,##0"

        ws.merge_cells(start_row=kdv_satir, start_column=1, end_row=kdv_satir, end_column=3)
        ws.cell(kdv_satir, 1, f"KDV (%{int(ihale.kdv_orani * 100)})").font = font_normal

        ws.merge_cells(start_row=genel_satir, start_column=1, end_row=genel_satir, end_column=3)
        ws.cell(genel_satir, 1, "KDV DAHİL GENEL TOPLAM").font = font_kalin

        for idx, _ in enumerate(firmalar):
            c2 = firma_baslangic_sutun + idx * 2 + 1
            col_harf = get_column_letter(c2)

            c_t = ws.cell(top_satir, c2, f"=SUM({col_harf}{veri_baslangic_satir}:{col_harf}{veri_bitis_satir})")
            c_t.font = font_kalin
            c_t.number_format = para_formati

            c_k = ws.cell(kdv_satir, c2, f"={col_harf}{top_satir}*{ihale.kdv_orani}")
            c_k.number_format = para_formati

            c_g = ws.cell(genel_satir, c2, f"={col_harf}{top_satir}+{col_harf}{kdv_satir}")
            c_g.font = font_kalin
            c_g.number_format = para_formati

        # Karma En İyi Toplam
        en_dusuk_harf = get_column_letter(analiz_baslangic_sutun)
        c_karma = ws.cell(
            top_satir,
            analiz_baslangic_sutun,
            f"=SUMPRODUCT(D{veri_baslangic_satir}:D{veri_bitis_satir},{en_dusuk_harf}{veri_baslangic_satir}:{en_dusuk_harf}{veri_bitis_satir})",
        )
        c_karma.font = font_kalin
        c_karma.number_format = para_formati
        ws.cell(top_satir, analiz_baslangic_sutun + 1, "Karma En İyi").font = font_kalin

        c_karma_kdv = ws.cell(kdv_satir, analiz_baslangic_sutun, f"={en_dusuk_harf}{top_satir}*{ihale.kdv_orani}")
        c_karma_kdv.number_format = para_formati

        c_karma_genel = ws.cell(
            genel_satir, analiz_baslangic_sutun, f"={en_dusuk_harf}{top_satir}+{en_dusuk_harf}{kdv_satir}"
        )
        c_karma_genel.font = font_kalin
        c_karma_genel.number_format = para_formati

        for r in (top_satir, kdv_satir, genel_satir):
            for c in range(1, son_sutun + 1):
                ws.cell(r, c).fill = dolgu_toplam
                ws.cell(r, c).border = kenarlik

        # TİCARİ KOŞULLAR VE TESLİMAT BİLGİLERİ BLOĞU
        kosul_baslangic = genel_satir + 2
        ws.merge_cells(start_row=kosul_baslangic, start_column=1, end_row=kosul_baslangic, end_column=son_sutun)
        ws.cell(kosul_baslangic, 1, "TİCARİ KOŞULLAR VE TESLİMAT BİLGİLERİ").font = font_grup
        ws.cell(kosul_baslangic, 1).fill = dolgu_lacivert

        kosul_alanlari = [
            ("Teklif Durumu", lambda f: "KISMİ TEKLİF (Eksik Kalem Var)" if analiz["kismi_firmalar"].get(f.id) else "Tam Teklif"),
            ("Teslim Süresi", lambda f: f.teslim_suresi or f"{f.teslim_gun} Gün"),
            ("Ödeme Vadesi", lambda f: f.odeme_vadesi or ("Peşin" if f.vade_gun == 0 else f"{f.vade_gun} Gün Vadeli")),
            ("Marka / Menşei", lambda f: f.marka_mensei or "-"),
            ("Notlar / Geçerlilik", lambda f: f.notlar or "-"),
        ]

        for k_idx, (etiket, deger_fn) in enumerate(kosul_alanlari, start=1):
            r = kosul_baslangic + k_idx
            ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=4)
            ws.cell(r, 1, etiket).font = font_kalin
            for f_idx, firma in enumerate(firmalar):
                c1 = firma_baslangic_sutun + f_idx * 2
                c2 = c1 + 1
                ws.merge_cells(start_row=r, start_column=c1, end_row=r, end_column=c2)
                val = deger_fn(firma)
                hc = ws.cell(r, c1, val)
                hc.alignment = Alignment(horizontal="center")
                if "KISMİ TEKLİF" in val:
                    hc.fill = dolgu_uyari
                    hc.font = font_kalin
            for c in range(1, son_sutun + 1):
                ws.cell(r, c).border = kenarlik

        # Sütun Genişlikleri
        ws.column_dimensions["A"].width = 7
        ws.column_dimensions["B"].width = 20
        ws.column_dimensions["C"].width = 28
        ws.column_dimensions["D"].width = 15
        for c in range(5, son_sutun + 1):
            ws.column_dimensions[get_column_letter(c)].width = 17

    # =========================================================================
    # SAYFA 2: ÖZET TABLO VE GRAFİKLER
    # =========================================================================
    def _ozet_sayfa_olustur(self, ws_ozet, ihale: Ihale, malzemeler: List[Malzeme], firmalar: List[Firma], analiz: dict) -> None:
        pb = ihale.baz_para_birimi
        sembol = {"EUR": "€", "USD": "$", "TRY": "₺"}.get(pb, pb)
        para_formati = f"#,##0.00\\ \"{sembol}\""

        font_baslik = Font(name="Calibri", size=13, bold=True, color="FFFFFF")
        font_kalin = Font(name="Calibri", size=10, bold=True)
        dolgu_lacivert = PatternFill("solid", fgColor="1F4E78")
        dolgu_alt = PatternFill("solid", fgColor="D9E1F2")
        ince = Side(border_style="thin", color="BFBFBF")
        kenarlik = Border(left=ince, right=ince, top=ince, bottom=ince)

        toplam_sutun = len(malzemeler) + 4
        ws_ozet.merge_cells(start_row=1, start_column=1, end_row=1, end_column=max(toplam_sutun, 6))
        ws_ozet.cell(1, 1, f"FİRMA BAZLI FİYAT ÖZET TABLOSU VE GRAFİKLER ({pb})").font = font_baslik
        ws_ozet.cell(1, 1).fill = dolgu_lacivert
        ws_ozet.row_dimensions[1].height = 26

        basliklar = ["Firma Adı", "Teklif Durumu"] + [m.stok_kodu for m in malzemeler] + [
            "Toplam (KDV Hariç)",
            "KDV Dahil Toplam",
        ]
        for idx, b in enumerate(basliklar, start=1):
            c = ws_ozet.cell(3, idx, b)
            c.font = font_kalin
            c.fill = dolgu_alt
            c.alignment = Alignment(horizontal="center")
            c.border = kenarlik

        for f_idx, firma in enumerate(firmalar):
            r = 4 + f_idx
            durum = "Kısmi Teklif" if analiz["kismi_firmalar"].get(firma.id) else "Tam Teklif"
            ws_ozet.cell(r, 1, firma.firma_adi).font = font_kalin
            ws_ozet.cell(r, 2, durum).alignment = Alignment(horizontal="center")

            for m_idx, satir in enumerate(analiz["satirlar"]):
                f_veri = satir["firma_fiyatlari"].get(firma.id)
                tutar = f_veri["toplam"] if f_veri else 0.0
                hc = ws_ozet.cell(r, 3 + m_idx, tutar)
                hc.number_format = para_formati

            top_kdv_haric = analiz["firma_toplamlari"].get(firma.id, 0.0)
            c_top = ws_ozet.cell(r, 3 + len(malzemeler), top_kdv_haric)
            c_top.font = font_kalin
            c_top.number_format = para_formati

            c_kdv_dahil = ws_ozet.cell(r, 4 + len(malzemeler), round(top_kdv_haric * (1 + ihale.kdv_orani), 2))
            c_kdv_dahil.font = font_kalin
            c_kdv_dahil.number_format = para_formati

            for c in range(1, len(basliklar) + 1):
                ws_ozet.cell(r, c).border = kenarlik

        # Karma En İyi Kıyaslama Satırı
        karma_satir = 4 + len(firmalar)
        ws_ozet.cell(karma_satir, 1, "KARMA EN İYİ (Split Order)").font = font_kalin
        ws_ozet.cell(karma_satir, 2, "Optimum").alignment = Alignment(horizontal="center")
        for m_idx, satir in enumerate(analiz["satirlar"]):
            en_iyi_kalem_top = round(satir["en_dusuk_birim"] * satir["malzeme"].miktar, 2)
            hc = ws_ozet.cell(karma_satir, 3 + m_idx, en_iyi_kalem_top)
            hc.number_format = para_formati

        c_k_top = ws_ozet.cell(karma_satir, 3 + len(malzemeler), analiz["karma_en_iyi_toplam"])
        c_k_top.font = font_kalin
        c_k_top.number_format = para_formati

        c_k_dahil = ws_ozet.cell(
            karma_satir, 4 + len(malzemeler), round(analiz["karma_en_iyi_toplam"] * (1 + ihale.kdv_orani), 2)
        )
        c_k_dahil.font = font_kalin
        c_k_dahil.number_format = para_formati

        for c in range(1, len(basliklar) + 1):
            ws_ozet.cell(karma_satir, c).border = kenarlik
            ws_ozet.cell(karma_satir, c).fill = PatternFill("solid", fgColor="E2EFDA")

        # GRAFİK 1: Firma Bazlı Genel Toplam Karşılaştırması
        if firmalar:
            chart1 = BarChart()
            chart1.type = "col"
            chart1.style = 10
            chart1.title = f"Firma Bazlı Genel Toplam Karşılaştırması ({pb})"
            chart1.y_axis.title = f"Tutar ({pb})"
            chart1.x_axis.title = "Tedarikçiler"
            chart1.width = 18
            chart1.height = 10

            top_sutun_idx = 3 + len(malzemeler)
            veri_ref = Reference(ws_ozet, min_col=top_sutun_idx, min_row=3, max_row=karma_satir)
            kategori_ref = Reference(ws_ozet, min_col=1, min_row=4, max_row=karma_satir)
            chart1.add_data(veri_ref, titles_from_data=True)
            chart1.set_categories(kategori_ref)
            chart1.legend = None
            ws_ozet.add_chart(chart1, f"A{karma_satir + 3}")

        # GRAFİK 2: Kalem Bazlı Firma Dağılımı
        if firmalar and malzemeler:
            chart2 = BarChart()
            chart2.type = "col"
            chart2.grouping = "clustered"
            chart2.style = 11
            chart2.title = f"Ürün Kalemi Bazında Tedarikçi Fiyatları ({pb})"
            chart2.y_axis.title = f"Toplam Tutar ({pb})"
            chart2.width = 20
            chart2.height = 10

            veri_ref2 = Reference(ws_ozet, min_col=3, max_col=2 + len(malzemeler), min_row=3, max_row=3 + len(firmalar))
            kategori_ref2 = Reference(ws_ozet, min_col=1, min_row=4, max_row=3 + len(firmalar))
            chart2.add_data(veri_ref2, titles_from_data=True)
            chart2.set_categories(kategori_ref2)
            ws_ozet.add_chart(chart2, f"H{karma_satir + 3}")

        for c in range(1, len(basliklar) + 1):
            ws_ozet.column_dimensions[get_column_letter(c)].width = 18

    # =========================================================================
    # SAYFA 3: TEDARİKÇİ SKORLAMA & VADE MALİYETİ (TCO) ANALİZİ
    # =========================================================================
    def _skor_sayfasi_olustur(self, ws_skor, ihale: Ihale, skor_listesi: list) -> None:
        pb = ihale.baz_para_birimi
        sembol = {"EUR": "€", "USD": "$", "TRY": "₺"}.get(pb, pb)
        para_formati = f"#,##0.00\\ \"{sembol}\""

        font_baslik = Font(name="Calibri", size=13, bold=True, color="FFFFFF")
        font_kalin = Font(name="Calibri", size=10, bold=True)
        dolgu_lacivert = PatternFill("solid", fgColor="1F4E78")
        dolgu_alt = PatternFill("solid", fgColor="D9E1F2")
        dolgu_kazanan = PatternFill("solid", fgColor="E2EFDA")
        ince = Side(border_style="thin", color="BFBFBF")
        kenar = Border(left=ince, right=ince, top=ince, bottom=ince)

        ws_skor.merge_cells("A1:K1")
        ws_skor["A1"] = (
            f"TEDARİKÇİ PERFORMANS SKORLAMASI & VADE MALİYETİ ANALİZİ "
            f"(Fiyat %{int(ihale.agirlik_fiyat * 100)} | Termin %{int(ihale.agirlik_termin * 100)} | Vade %{int(ihale.agirlik_vade * 100)})"
        )
        ws_skor["A1"].font = font_baslik
        ws_skor["A1"].fill = dolgu_lacivert
        ws_skor.row_dimensions[1].height = 26

        basliklar = [
            "Sıra",
            "Firma Adı",
            "Teklif Kapsamı",
            f"Nominal Toplam ({sembol})",
            f"Vade Düzeltmeli Efektif TCO ({sembol})",
            "Teslim (Gün)",
            "Vade (Gün)",
            "Fiyat Puanı",
            "Termin Puanı",
            "Vade Puanı",
            "GENEL SKOR (100)",
        ]
        for idx, b in enumerate(basliklar, start=1):
            c = ws_skor.cell(3, idx, b)
            c.font = font_kalin
            c.fill = dolgu_alt
            c.alignment = Alignment(horizontal="center", wrap_text=True)
            c.border = kenar
        ws_skor.row_dimensions[3].height = 28

        for idx, s in enumerate(skor_listesi, start=1):
            r = 3 + idx
            ws_skor.cell(r, 1, idx).alignment = Alignment(horizontal="center")
            ws_skor.cell(r, 2, s["firma_adi"]).font = font_kalin
            ws_skor.cell(r, 3, "Kısmi Teklif" if s["kismi_mi"] else "Tam Teklif").alignment = Alignment(horizontal="center")

            c_nom = ws_skor.cell(r, 4, s["nominal_toplam"])
            c_nom.number_format = para_formati

            c_ef = ws_skor.cell(r, 5, s["efektif_toplam"])
            c_ef.number_format = para_formati
            c_ef.font = font_kalin

            ws_skor.cell(r, 6, s["teslim_gun"]).alignment = Alignment(horizontal="center")
            ws_skor.cell(r, 7, s["vade_gun"]).alignment = Alignment(horizontal="center")
            ws_skor.cell(r, 8, s["fiyat_puani"]).alignment = Alignment(horizontal="right")
            ws_skor.cell(r, 9, s["termin_puani"]).alignment = Alignment(horizontal="right")
            ws_skor.cell(r, 10, s["vade_puani"]).alignment = Alignment(horizontal="right")

            c_skor = ws_skor.cell(r, 11, s["toplam_skor"])
            c_skor.font = font_kalin
            c_skor.alignment = Alignment(horizontal="right")

            for c in range(1, 12):
                ws_skor.cell(r, c).border = kenar
                if idx == 1 and not s["kismi_mi"]:
                    ws_skor.cell(r, c).fill = dolgu_kazanan

        # Skor Karşılaştırma Grafiği
        if skor_listesi:
            chart_skor = BarChart()
            chart_skor.type = "bar"
            chart_skor.style = 10
            chart_skor.title = "Tedarikçi Genel Performans Skorları (100 Üzerinden)"
            chart_skor.x_axis.title = "Genel Skor"
            chart_skor.y_axis.title = "Tedarikçi"
            chart_skor.width = 18
            chart_skor.height = 9

            veri_ref = Reference(ws_skor, min_col=11, min_row=3, max_row=3 + len(skor_listesi))
            kat_ref = Reference(ws_skor, min_col=2, min_row=4, max_row=3 + len(skor_listesi))
            chart_skor.add_data(veri_ref, titles_from_data=True)
            chart_skor.set_categories(kat_ref)
            chart_skor.legend = None
            ws_skor.add_chart(chart_skor, f"B{5 + len(skor_listesi)}")

        for i in range(1, 12):
            ws_skor.column_dimensions[get_column_letter(i)].width = 18