import os
from typing import List, Tuple
import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Protection, Side

from DataAccess.ihale_deposu import IhaleDeposu
from Entities.ihale import Ihale
from Entities.malzeme import Malzeme
from Entities.firma import Firma
from Entities.teklif_kalemi import TeklifKalemi
from Business.hesaplama_servisi import HesaplamaServisi


class RfqServisi:
    """
    Tedarikçilere gönderilecek standart Teklif İstek Formu (RFQ) Excel'i üretir
    ve doldurulup geri gelen RFQ dosyalarını okuyarak veritabanına aktarır.
    """

    def __init__(self, depo: IhaleDeposu):
        self.depo = depo

    def rfq_sablonu_olustur(self, ihale: Ihale, malzemeler: List[Malzeme], cikti_klasoru: str = "cikti") -> str:
        os.makedirs(cikti_klasoru, exist_ok=True)
        guvenli_ad = HesaplamaServisi.guvenli_dosya_adi(ihale.ihale_adi.replace(" ", "_"), "RFQ")
        dosya_adi = f"RFQ_Teklif_Formu_{guvenli_ad}.xlsx"
        tam_yol = os.path.join(cikti_klasoru, dosya_adi)

        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Teklif Formu"

        dolgu_baslik = PatternFill("solid", fgColor="1F4E78")
        dolgu_giris = PatternFill("solid", fgColor="FFF2CC")  # Tedarikçinin dolduracağı sarı hücreler
        dolgu_kilitli = PatternFill("solid", fgColor="F2F2F2")
        ince = Side(border_style="thin", color="BFBFBF")
        kenar = Border(left=ince, right=ince, top=ince, bottom=ince)

        ws.merge_cells("A1:G1")
        ws["A1"] = f"TEKLİF İSTEK FORMU (RFQ) — {ihale.ihale_adi.upper()}"
        ws["A1"].font = Font(name="Calibri", size=13, bold=True, color="FFFFFF")
        ws["A1"].fill = dolgu_baslik
        ws.row_dimensions[1].height = 26

        ws["A2"] = "Lütfen yalnızca sarı renkli alanları doldurunuz. Ürün kodları ve miktarları değiştirmeyiniz."
        ws["A2"].font = Font(italic=True, size=9, color="333333")

        # Tedarikçi Bilgi Bloğu (Satır 4-8)
        bilgi_alanlari = [
            ("Tedarikçi Firma Adı:", ""),
            ("Teslim Süresi (Gün - Sayısal):", 7),
            ("Ödeme Vadesi (Gün - 0=Peşin):", 30),
            ("Marka / Menşei:", ""),
            ("Teklif Notu / Geçerlilik:", ""),
        ]
        for idx, (etiket, varsayilan) in enumerate(bilgi_alanlari, start=4):
            ws.cell(idx, 1, etiket).font = Font(bold=True)
            ws.merge_cells(start_row=idx, start_column=1, end_row=idx, end_column=2)
            giris_hucre = ws.cell(idx, 3, varsayilan)
            giris_hucre.fill = dolgu_giris
            giris_hucre.border = kenar
            giris_hucre.protection = Protection(locked=False)

        # Malzeme Tablosu Başlığı (Satır 10)
        basliklar = ["Sıra", "Ürün Kodu / Ölçü", "Açıklama", "Miktar", "Birim", "Birim Fiyat", "Para Birimi (EUR/USD/TRY)"]
        for c_idx, b in enumerate(basliklar, start=1):
            hc = ws.cell(10, c_idx, b)
            hc.font = Font(bold=True, color="FFFFFF")
            hc.fill = dolgu_baslik
            hc.alignment = Alignment(horizontal="center")
            hc.border = kenar

        for idx, m in enumerate(malzemeler, start=11):
            ws.cell(idx, 1, m.sira_no).alignment = Alignment(horizontal="center")
            ws.cell(idx, 2, m.stok_kodu).font = Font(bold=True)
            ws.cell(idx, 3, m.aciklama)
            ws.cell(idx, 4, m.miktar)
            ws.cell(idx, 5, m.birim).alignment = Alignment(horizontal="center")

            for c in range(1, 6):
                ws.cell(idx, c).fill = dolgu_kilitli
                ws.cell(idx, c).border = kenar

            # Sarı giriş alanları (Birim Fiyat & Para Birimi)
            hc_fiyat = ws.cell(idx, 6, None)
            hc_fiyat.fill = dolgu_giris
            hc_fiyat.border = kenar
            hc_fiyat.number_format = "#,##0.00"
            hc_fiyat.protection = Protection(locked=False)

            hc_pb = ws.cell(idx, 7, ihale.baz_para_birimi)
            hc_pb.fill = dolgu_giris
            hc_pb.border = kenar
            hc_pb.alignment = Alignment(horizontal="center")
            hc_pb.protection = Protection(locked=False)

        # Sayfa koruması (sadece sarı hücreler düzenlenebilir)
        ws.protection.sheet = True

        genislikler = [8, 22, 34, 12, 10, 16, 24]
        for i, w in enumerate(genislikler, start=1):
            ws.column_dimensions[openpyxl.utils.get_column_letter(i)].width = w

        wb.save(tam_yol)
        return tam_yol

    def rfq_dosyasi_ice_aktar(self, ihale: Ihale, dosya_yolu: str) -> Tuple[str, int]:
        """
        Tedarikçiden dönen RFQ Excel dosyasını okur; firmayı ve tüm kalem fiyatlarını kaydeder.
        Dönüş: (Firma Adı, Kaydedilen Fiyat Sayısı)
        """
        wb = openpyxl.load_workbook(dosya_yolu, data_only=True)
        ws = wb.active

        firma_adi = str(ws["C4"].value or "").strip()
        if not firma_adi:
            firma_adi = os.path.splitext(os.path.basename(dosya_yolu))[0]

        try:
            teslim_gun = int(float(ws["C5"].value or 7))
        except (ValueError, TypeError):
            teslim_gun = 7

        try:
            vade_gun = int(float(ws["C6"].value or 0))
        except (ValueError, TypeError):
            vade_gun = 0

        marka = str(ws["C7"].value or "").strip()
        notlar = str(ws["C8"].value or "").strip()

        # Mevcut firma varsa ticari koşullarını güncelle, yoksa oluştur
        mevcut_firmalar = self.depo.firmalari_getir(ihale.id)
        eslesen_firma = next((f for f in mevcut_firmalar if f.firma_adi.lower() == firma_adi.lower()), None)

        if eslesen_firma:
            eslesen_firma.teslim_suresi = f"{teslim_gun} Gün"
            eslesen_firma.teslim_gun = max(1, teslim_gun)
            eslesen_firma.odeme_vadesi = "Peşin" if vade_gun == 0 else f"{vade_gun} Gün Vadeli"
            eslesen_firma.vade_gun = max(0, vade_gun)
            if marka:
                eslesen_firma.marka_mensei = marka
            if notlar:
                eslesen_firma.notlar = notlar
            self.depo.firma_guncelle(eslesen_firma)
            firma_id = eslesen_firma.id
        else:
            yeni_firma = Firma(
                ihale_id=ihale.id,
                firma_adi=firma_adi,
                teslim_suresi=f"{teslim_gun} Gün",
                teslim_gun=max(1, teslim_gun),
                odeme_vadesi="Peşin" if vade_gun == 0 else f"{vade_gun} Gün Vadeli",
                vade_gun=max(0, vade_gun),
                marka_mensei=marka,
                notlar=notlar,
            )
            firma_id = self.depo.firma_ekle(yeni_firma)

        malzemeler = self.depo.malzemeleri_getir(ihale.id)
        kod_map = {m.stok_kodu.strip().lower(): m for m in malzemeler}

        kaydedilen = 0
        for r in range(11, ws.max_row + 1):
            kod_val = str(ws.cell(r, 2).value or "").strip().lower()
            fiyat_val = ws.cell(r, 6).value
            pb_val = str(ws.cell(r, 7).value or ihale.baz_para_birimi).strip().upper()

            if kod_val in kod_map and fiyat_val is not None:
                try:
                    fiyat = HesaplamaServisi.sayi_ayristir(fiyat_val)
                    if fiyat > 0:
                        tk = TeklifKalemi(
                            ihale_id=ihale.id,
                            malzeme_id=kod_map[kod_val].id,
                            firma_id=firma_id,
                            birim_fiyat=fiyat,
                            para_birimi=pb_val if pb_val in ("EUR", "USD", "TRY") else ihale.baz_para_birimi,
                        )
                        self.depo.teklif_kaydet(tk)
                        kaydedilen += 1
                except ValueError:
                    continue

        return firma_adi, kaydedilen