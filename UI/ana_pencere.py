import os
import subprocess
import sys
import threading
import tkinter as tk
from tkinter import ttk, messagebox, filedialog
from typing import Optional

from DataAccess.ihale_deposu import IhaleDeposu
from Business.hesaplama_servisi import HesaplamaServisi
from Business.ice_aktarma_servisi import IceAktarmaServisi
from Business.rfq_servisi import RfqServisi
from Business.skorlama_servisi import SkorlamaServisi
from Business.excel_rapor_servisi import ExcelRaporServisi
from Business.kur_servisi import KurServisi
from Entities.ihale import Ihale
from Entities.malzeme import Malzeme
from Entities.firma import Firma
from Entities.teklif_kalemi import TeklifKalemi


class AnaPencere(tk.Tk):
    """Teklif Değerlendirme Sistemi masaüstü ana arayüzü (SonarQube uyumlu tam sürüm)."""

    # Stil ve Yazı Tipi Sabitleri
    FONT_AILE = "Segoe UI"
    STIL_KART_FRAME = "Kart.TFrame"
    STIL_KART_LABEL = "Kart.TLabel"
    STIL_BASLIK_LABEL = "Baslik.TLabel"
    STIL_ALTBASLIK_LABEL = "AltBaslik.TLabel"
    STIL_BTN_BIRINCIL = "Birincil.TButton"
    STIL_BTN_YESIL = "Yesil.TButton"
    STIL_BTN_TURUNCU = "Turuncu.TButton"
    STIL_BTN_TEHLIKE = "Tehlike.TButton"

    # Olay ve Mesaj Sabitleri
    OLAY_TABLO_SECIM = "<<TreeviewSelect>>"
    BASLIK_UYARI = "Uyarı"
    BASLIK_EKSIK_BILGI = "Eksik Bilgi"
    MESAJ_IHALE_SECIN = "Önce bir ihale seçin."

    def __init__(self, depo: IhaleDeposu):
        super().__init__()
        self.depo = depo
        self.hesaplayici = HesaplamaServisi()
        self.ice_aktarici = IceAktarmaServisi(depo)
        self.rfq_servisi = RfqServisi(depo)
        self.skorlayici = SkorlamaServisi()
        self.rapor_servisi = ExcelRaporServisi()
        self.kur_servisi = KurServisi()

        self.aktif_ihale: Optional[Ihale] = None
        self._fiyat_ham_haritasi: dict = {}

        self.title("Teklif Değerlendirme, Skorlama & Karşılaştırma Sistemi")
        self.geometry("1260x780")
        self.minsize(1100, 680)
        self.configure(bg="#F0F3F8")

        self._stil_ayarla()
        self._arayuz_olustur()
        self._ihaleleri_yukle()

    def _stil_ayarla(self) -> None:
        stil = ttk.Style(self)
        stil.theme_use("clam")

        stil.configure("TFrame", background="#F0F3F8")
        stil.configure(self.STIL_KART_FRAME, background="#FFFFFF", relief="flat")
        stil.configure("TLabel", background="#F0F3F8", foreground="#1E293B", font=(self.FONT_AILE, 10))
        stil.configure(self.STIL_KART_LABEL, background="#FFFFFF", foreground="#1E293B", font=(self.FONT_AILE, 10))
        stil.configure(self.STIL_BASLIK_LABEL, background="#1F4E78", foreground="#FFFFFF", font=(self.FONT_AILE, 12, "bold"))
        stil.configure(self.STIL_ALTBASLIK_LABEL, background="#FFFFFF", foreground="#1F4E78", font=(self.FONT_AILE, 11, "bold"))

        stil.configure("TNotebook", background="#F0F3F8", borderwidth=0)
        stil.configure("TNotebook.Tab", font=(self.FONT_AILE, 10, "bold"), padding=[14, 8])
        stil.map("TNotebook.Tab", background=[("selected", "#1F4E78")], foreground=[("selected", "#FFFFFF")])

        stil.configure(self.STIL_BTN_BIRINCIL, font=(self.FONT_AILE, 10, "bold"), background="#1F4E78", foreground="#FFFFFF", padding=[12, 6])
        stil.map(self.STIL_BTN_BIRINCIL, background=[("active", "#2E75B6")])

        stil.configure(self.STIL_BTN_YESIL, font=(self.FONT_AILE, 10, "bold"), background="#2E7D32", foreground="#FFFFFF", padding=[12, 6])
        stil.map(self.STIL_BTN_YESIL, background=[("active", "#388E3C")])

        stil.configure(self.STIL_BTN_TURUNCU, font=(self.FONT_AILE, 10, "bold"), background="#D97706", foreground="#FFFFFF", padding=[12, 6])
        stil.map(self.STIL_BTN_TURUNCU, background=[("active", "#B45309")])

        stil.configure(self.STIL_BTN_TEHLIKE, font=(self.FONT_AILE, 9, "bold"), background="#C62828", foreground="#FFFFFF", padding=[8, 4])
        stil.map(self.STIL_BTN_TEHLIKE, background=[("active", "#E53935")])

        stil.configure("Treeview", font=(self.FONT_AILE, 9), rowheight=25, background="#FFFFFF", fieldbackground="#FFFFFF")
        stil.configure("Treeview.Heading", font=(self.FONT_AILE, 9, "bold"), background="#D9E1F2", foreground="#1F4E78")

    def _arayuz_olustur(self) -> None:
        ust_bar = tk.Frame(self, bg="#1F4E78", height=48)
        ust_bar.pack(fill="x")
        ust_bar.pack_propagate(False)

        ttk.Label(
            ust_bar,
            text="  TEKLİF DEĞERLENDİRME, SKORLAMA VE KARŞILAŞTIRMA SİSTEMİ",
            style=self.STIL_BASLIK_LABEL,
        ).pack(side="left", pady=10)

        self.lbl_aktif_ihale = tk.Label(
            ust_bar,
            text="Aktif İhale: Seçilmedi  ",
            bg="#1F4E78",
            fg="#E2E8F0",
            font=(self.FONT_AILE, 10, "bold"),
        )
        self.lbl_aktif_ihale.pack(side="right", pady=10)

        self.notebook = ttk.Notebook(self)
        self.notebook.pack(fill="both", expand=True, padx=12, pady=10)

        self.sekme_ihale = ttk.Frame(self.notebook)
        self.sekme_malzeme = ttk.Frame(self.notebook)
        self.sekme_teklif = ttk.Frame(self.notebook)
        self.sekme_rapor = ttk.Frame(self.notebook)
        self.sekme_arsiv = ttk.Frame(self.notebook)

        self.notebook.add(self.sekme_ihale, text="1. İhale, Kur & Skor Ayarları")
        self.notebook.add(self.sekme_malzeme, text="2. Malzeme Listesi & RFQ")
        self.notebook.add(self.sekme_teklif, text="3. Firmalar & Teklif Girişi")
        self.notebook.add(self.sekme_rapor, text="4. Canlı Analiz, Skor & Excel")
        self.notebook.add(self.sekme_arsiv, text="5. Eski Teklifler (Arşiv)")

        self.notebook.bind("<<NotebookTabChanged>>", self._sekme_degisti)

        self._sekme_ihale_kur()
        self._sekme_malzeme_kur()
        self._sekme_teklif_kur()
        self._sekme_rapor_kur()
        self._sekme_arsiv_kur()

    # =========================================================================
    # SEKME 1: İHALE, KUR VE SKORLAMA AĞIRLIKLARI
    # =========================================================================
    def _sekme_ihale_kur(self) -> None:
        sol = ttk.Frame(self.sekme_ihale, style=self.STIL_KART_FRAME, padding=16)
        sol.pack(side="left", fill="both", expand=True, padx=(0, 8), pady=6)

        ttk.Label(sol, text="Kayıtlı İhaleler / Talepler", style=self.STIL_ALTBASLIK_LABEL).pack(anchor="w", pady=(0, 8))

        kolonlar = ("id", "ihale_adi", "pb", "eur", "usd", "tarih")
        self.tree_ihaleler = ttk.Treeview(sol, columns=kolonlar, show="headings", height=18)
        self.tree_ihaleler.heading("id", text="ID")
        self.tree_ihaleler.heading("ihale_adi", text="İhale / Talep Adı")
        self.tree_ihaleler.heading("pb", text="Baz PB")
        self.tree_ihaleler.heading("eur", text="EUR Kuru")
        self.tree_ihaleler.heading("usd", text="USD Kuru")
        self.tree_ihaleler.heading("tarih", text="Tarih")

        self.tree_ihaleler.column("id", width=40, anchor="center")
        self.tree_ihaleler.column("ihale_adi", width=240)
        self.tree_ihaleler.column("pb", width=65, anchor="center")
        self.tree_ihaleler.column("eur", width=75, anchor="e")
        self.tree_ihaleler.column("usd", width=75, anchor="e")
        self.tree_ihaleler.column("tarih", width=115, anchor="center")
        self.tree_ihaleler.pack(fill="both", expand=True)
        self.tree_ihaleler.bind(self.OLAY_TABLO_SECIM, self._ihale_secildi)

        btn_frame = ttk.Frame(sol, style=self.STIL_KART_FRAME)
        btn_frame.pack(fill="x", pady=(10, 0))
        ttk.Button(btn_frame, text="Seçili İhaleyi Sil", style=self.STIL_BTN_TEHLIKE, command=self._ihale_sil).pack(side="right")

        sag = ttk.Frame(self.sekme_ihale, style=self.STIL_KART_FRAME, padding=16)
        sag.pack(side="right", fill="both", expand=True, padx=(8, 0), pady=6)

        ttk.Label(sag, text="Yeni İhale Oluştur / Seçiliyi Düzenle", style=self.STIL_ALTBASLIK_LABEL).pack(anchor="w", pady=(0, 10))

        form = ttk.Frame(sag, style=self.STIL_KART_FRAME)
        form.pack(fill="x")

        ttk.Label(form, text="İhale / İş Başlığı:", style=self.STIL_KART_LABEL).grid(row=0, column=0, sticky="w", pady=5)
        self.ent_ihale_adi = ttk.Entry(form, width=36)
        self.ent_ihale_adi.grid(row=0, column=1, sticky="ew", pady=5, padx=8)

        ttk.Label(form, text="Baz Para Birimi:", style=self.STIL_KART_LABEL).grid(row=1, column=0, sticky="w", pady=5)
        self.cmb_baz_pb = ttk.Combobox(form, values=["EUR", "USD", "TRY"], state="readonly", width=15)
        self.cmb_baz_pb.set("EUR")
        self.cmb_baz_pb.grid(row=1, column=1, sticky="w", pady=5, padx=8)

        ttk.Label(form, text="EUR / TL Kuru:", style=self.STIL_KART_LABEL).grid(row=2, column=0, sticky="w", pady=5)
        self.ent_eur_kuru = ttk.Entry(form, width=18)
        self.ent_eur_kuru.insert(0, "55.73")
        self.ent_eur_kuru.grid(row=2, column=1, sticky="w", pady=5, padx=8)

        self.cmb_kur_tipi = ttk.Combobox(
            form,
            values=list(KurServisi.KUR_TIPLERI.keys()),
            state="readonly",
            width=14,
        )
        self.cmb_kur_tipi.set("Döviz Satış")
        self.cmb_kur_tipi.grid(row=2, column=2, sticky="w", pady=5, padx=(4, 0))

        ttk.Label(form, text="USD / TL Kuru:", style=self.STIL_KART_LABEL).grid(row=3, column=0, sticky="w", pady=5)
        self.ent_usd_kuru = ttk.Entry(form, width=18)
        self.ent_usd_kuru.insert(0, "51.20")
        self.ent_usd_kuru.grid(row=3, column=1, sticky="w", pady=5, padx=8)

        self.btn_kur_cek = ttk.Button(
            form,
            text="TCMB'den Kurları Çek",
            style=self.STIL_BTN_YESIL,
            command=self._kurlari_otomatik_cek,
        )
        self.btn_kur_cek.grid(row=3, column=2, sticky="w", pady=5, padx=(4, 0))

        self.lbl_kur_durum = ttk.Label(form, text="", style=self.STIL_KART_LABEL)
        self.lbl_kur_durum.grid(row=4, column=2, sticky="w", padx=(4, 0))

        ttk.Label(form, text="KDV Oranı (%):", style=self.STIL_KART_LABEL).grid(row=4, column=0, sticky="w", pady=5)
        self.ent_kdv = ttk.Entry(form, width=18)
        self.ent_kdv.insert(0, "20")
        self.ent_kdv.grid(row=4, column=1, sticky="w", pady=5, padx=8)

        ttk.Separator(sag, orient="horizontal").pack(fill="x", pady=10)
        ttk.Label(sag, text="Finansman & Skorlama Parametreleri (2. Faz)", style=self.STIL_ALTBASLIK_LABEL).pack(anchor="w", pady=(0, 6))

        skor_form = ttk.Frame(sag, style=self.STIL_KART_FRAME)
        skor_form.pack(fill="x")

        ttk.Label(skor_form, text="Aylık Vade Maliyeti (%):", style=self.STIL_KART_LABEL).grid(row=0, column=0, sticky="w", pady=4)
        self.ent_vade_maliyeti = ttk.Entry(skor_form, width=12)
        self.ent_vade_maliyeti.insert(0, "3.5")
        self.ent_vade_maliyeti.grid(row=0, column=1, sticky="w", padx=8, pady=4)

        ttk.Label(skor_form, text="Fiyat Ağırlığı (%):", style=self.STIL_KART_LABEL).grid(row=1, column=0, sticky="w", pady=4)
        self.ent_agirlik_fiyat = ttk.Entry(skor_form, width=12)
        self.ent_agirlik_fiyat.insert(0, "60")
        self.ent_agirlik_fiyat.grid(row=1, column=1, sticky="w", padx=8, pady=4)

        ttk.Label(skor_form, text="Teslim Süresi Ağırlığı (%):", style=self.STIL_KART_LABEL).grid(row=2, column=0, sticky="w", pady=4)
        self.ent_agirlik_termin = ttk.Entry(skor_form, width=12)
        self.ent_agirlik_termin.insert(0, "25")
        self.ent_agirlik_termin.grid(row=2, column=1, sticky="w", padx=8, pady=4)

        ttk.Label(skor_form, text="Ödeme Vadesi Ağırlığı (%):", style=self.STIL_KART_LABEL).grid(row=3, column=0, sticky="w", pady=4)
        self.ent_agirlik_vade = ttk.Entry(skor_form, width=12)
        self.ent_agirlik_vade.insert(0, "15")
        self.ent_agirlik_vade.grid(row=3, column=1, sticky="w", padx=8, pady=4)

        butonlar = ttk.Frame(sag, style=self.STIL_KART_FRAME)
        butonlar.pack(fill="x", pady=16)
        ttk.Button(butonlar, text="Yeni İhale Olarak Kaydet", style=self.STIL_BTN_BIRINCIL, command=self._yeni_ihale_kaydet).pack(side="left", padx=(0, 8))
        ttk.Button(butonlar, text="Seçili İhaleyi Güncelle", command=self._secili_ihale_guncelle).pack(side="left")

    # =========================================================================
    # SEKME 2: MALZEME LİSTESİ & TEDARİKÇİ RFQ ŞABLONU ÜRETME
    # =========================================================================
    def _sekme_malzeme_kur(self) -> None:
        ust_kart = ttk.Frame(self.sekme_malzeme, style=self.STIL_KART_FRAME, padding=12)
        ust_kart.pack(fill="x", pady=(6, 8))

        baslik_satir = ttk.Frame(ust_kart, style=self.STIL_KART_FRAME)
        baslik_satir.grid(row=0, column=0, columnspan=7, sticky="ew", pady=(0, 8))
        ttk.Label(baslik_satir, text="Malzeme / Kalem Ekle & Düzenle", style=self.STIL_ALTBASLIK_LABEL).pack(side="left")
        ttk.Button(
            baslik_satir,
            text="Tedarikçiye Gönderilecek RFQ Formu Üret (.xlsx)",
            style=self.STIL_BTN_TURUNCU,
            command=self._rfq_sablonu_uret,
        ).pack(side="right")

        ttk.Label(ust_kart, text="Ürün Kodu / Ölçü:", style=self.STIL_KART_LABEL).grid(row=1, column=0, sticky="w")
        self.ent_stok_kodu = ttk.Entry(ust_kart, width=22)
        self.ent_stok_kodu.grid(row=2, column=0, padx=(0, 8), pady=4)

        ttk.Label(ust_kart, text="Açıklama:", style=self.STIL_KART_LABEL).grid(row=1, column=1, sticky="w")
        self.ent_aciklama = ttk.Entry(ust_kart, width=32)
        self.ent_aciklama.grid(row=2, column=1, padx=(0, 8), pady=4)

        ttk.Label(ust_kart, text="Miktar:", style=self.STIL_KART_LABEL).grid(row=1, column=2, sticky="w")
        self.ent_miktar = ttk.Entry(ust_kart, width=11)
        self.ent_miktar.grid(row=2, column=2, padx=(0, 8), pady=4)

        ttk.Label(ust_kart, text="Birim:", style=self.STIL_KART_LABEL).grid(row=1, column=3, sticky="w")
        self.cmb_birim = ttk.Combobox(ust_kart, values=["AD", "TAKIM", "KG", "MT", "LT", "PKT"], width=9)
        self.cmb_birim.set("AD")
        self.cmb_birim.grid(row=2, column=3, padx=(0, 10), pady=4)

        ttk.Button(ust_kart, text="+ Listeye Ekle", style=self.STIL_BTN_BIRINCIL, command=self._malzeme_ekle).grid(row=2, column=4, padx=3)
        ttk.Button(ust_kart, text="Seçiliyi Güncelle", command=self._malzeme_guncelle).grid(row=2, column=5, padx=3)
        ttk.Button(ust_kart, text="Excel / CSV'den İçe Aktar", style=self.STIL_BTN_YESIL, command=self._malzeme_import).grid(row=2, column=6, padx=3)

        alt_kart = ttk.Frame(self.sekme_malzeme, style=self.STIL_KART_FRAME, padding=12)
        alt_kart.pack(fill="both", expand=True)

        kolonlar = ("id", "sira", "kod", "aciklama", "miktar", "birim")
        self.tree_malzemeler = ttk.Treeview(alt_kart, columns=kolonlar, show="headings")
        self.tree_malzemeler.heading("id", text="ID")
        self.tree_malzemeler.heading("sira", text="Sıra")
        self.tree_malzemeler.heading("kod", text="Ürün Kodu / Ölçü")
        self.tree_malzemeler.heading("aciklama", text="Açıklama")
        self.tree_malzemeler.heading("miktar", text="Miktar")
        self.tree_malzemeler.heading("birim", text="Birim")

        self.tree_malzemeler.column("id", width=45, anchor="center")
        self.tree_malzemeler.column("sira", width=55, anchor="center")
        self.tree_malzemeler.column("kod", width=200)
        self.tree_malzemeler.column("aciklama", width=360)
        self.tree_malzemeler.column("miktar", width=100, anchor="e")
        self.tree_malzemeler.column("birim", width=80, anchor="center")
        self.tree_malzemeler.pack(fill="both", expand=True)
        self.tree_malzemeler.bind(self.OLAY_TABLO_SECIM, self._malzeme_secildi)

        ttk.Button(alt_kart, text="Seçili Malzemeyi Sil", style=self.STIL_BTN_TEHLIKE, command=self._malzeme_sil).pack(anchor="e", pady=(8, 0))

    # =========================================================================
    # SEKME 3: FİRMALAR & TEKLİF GİRİŞİ (ELLE + DOLU RFQ İMPORT)
    # =========================================================================
    def _sekme_teklif_kur(self) -> None:
        sol = ttk.Frame(self.sekme_teklif, style=self.STIL_KART_FRAME, padding=12)
        sol.pack(side="left", fill="both", expand=True, padx=(0, 6), pady=6)

        ust_firma_bar = ttk.Frame(sol, style=self.STIL_KART_FRAME)
        ust_firma_bar.pack(fill="x", pady=(0, 6))
        ttk.Label(ust_firma_bar, text="Tedarikçi Firmalar", style=self.STIL_ALTBASLIK_LABEL).pack(side="left")
        ttk.Button(
            ust_firma_bar,
            text="Dolu RFQ Dosyasından Aktar",
            style=self.STIL_BTN_TURUNCU,
            command=self._rfq_dosyasi_yukle,
        ).pack(side="right")

        f_form = ttk.Frame(sol, style=self.STIL_KART_FRAME)
        f_form.pack(fill="x", pady=(0, 8))

        ttk.Label(f_form, text="Firma Adı:", style=self.STIL_KART_LABEL).grid(row=0, column=0, sticky="w", pady=3)
        self.ent_firma_adi = ttk.Entry(f_form, width=26)
        self.ent_firma_adi.grid(row=0, column=1, columnspan=3, sticky="ew", padx=6, pady=3)

        self.var_referans = tk.BooleanVar(value=False)
        ttk.Checkbutton(f_form, text="Referans / Mevcut Firma (Fark % için baz alınır)", variable=self.var_referans).grid(
            row=1, column=0, columnspan=4, sticky="w", pady=3
        )

        ttk.Label(f_form, text="Teslim (Gün):", style=self.STIL_KART_LABEL).grid(row=2, column=0, sticky="w", pady=3)
        self.ent_teslim_gun = ttk.Entry(f_form, width=8)
        self.ent_teslim_gun.insert(0, "7")
        self.ent_teslim_gun.grid(row=2, column=1, sticky="w", padx=6, pady=3)

        ttk.Label(f_form, text="Teslim Notu:", style=self.STIL_KART_LABEL).grid(row=2, column=2, sticky="w", pady=3)
        self.ent_teslim = ttk.Entry(f_form, width=16)
        self.ent_teslim.grid(row=2, column=3, sticky="ew", padx=6, pady=3)

        ttk.Label(f_form, text="Vade (Gün):", style=self.STIL_KART_LABEL).grid(row=3, column=0, sticky="w", pady=3)
        self.ent_vade_gun = ttk.Entry(f_form, width=8)
        self.ent_vade_gun.insert(0, "0")
        self.ent_vade_gun.grid(row=3, column=1, sticky="w", padx=6, pady=3)

        ttk.Label(f_form, text="Vade Notu:", style=self.STIL_KART_LABEL).grid(row=3, column=2, sticky="w", pady=3)
        self.ent_vade = ttk.Entry(f_form, width=16)
        self.ent_vade.grid(row=3, column=3, sticky="ew", padx=6, pady=3)

        ttk.Label(f_form, text="Marka / Menşei:", style=self.STIL_KART_LABEL).grid(row=4, column=0, sticky="w", pady=3)
        self.ent_marka = ttk.Entry(f_form, width=26)
        self.ent_marka.grid(row=4, column=1, columnspan=3, sticky="ew", padx=6, pady=3)

        firma_btn_bar = ttk.Frame(f_form, style=self.STIL_KART_FRAME)
        firma_btn_bar.grid(row=5, column=0, columnspan=4, sticky="ew", pady=(8, 2))
        ttk.Button(firma_btn_bar, text="+ Firmayı Ekle", style=self.STIL_BTN_BIRINCIL, command=self._firma_ekle).pack(
            side="left", fill="x", expand=True, padx=(0, 4)
        )
        ttk.Button(firma_btn_bar, text="Seçili Firmayı Güncelle", command=self._firma_guncelle).pack(
            side="left", fill="x", expand=True, padx=(4, 0)
        )

        self.tree_firmalar = ttk.Treeview(sol, columns=("id", "ad", "ref", "teslim", "vade"), show="headings", height=9)
        self.tree_firmalar.heading("id", text="ID")
        self.tree_firmalar.heading("ad", text="Firma Adı")
        self.tree_firmalar.heading("ref", text="Ref")
        self.tree_firmalar.heading("teslim", text="Teslim")
        self.tree_firmalar.heading("vade", text="Vade")
        self.tree_firmalar.column("id", width=35, anchor="center")
        self.tree_firmalar.column("ad", width=130)
        self.tree_firmalar.column("ref", width=45, anchor="center")
        self.tree_firmalar.column("teslim", width=85, anchor="center")
        self.tree_firmalar.column("vade", width=85, anchor="center")
        self.tree_firmalar.pack(fill="both", expand=True, pady=(6, 0))
        self.tree_firmalar.bind(self.OLAY_TABLO_SECIM, self._firma_secildi_fiyat_yukle)

        ttk.Button(sol, text="Seçili Firmayı Sil", style=self.STIL_BTN_TEHLIKE, command=self._firma_sil).pack(anchor="e", pady=(6, 0))

        sag = ttk.Frame(self.sekme_teklif, style=self.STIL_KART_FRAME, padding=12)
        sag.pack(side="right", fill="both", expand=True, padx=(6, 0), pady=6)

        self.lbl_secili_firma_fiyat = ttk.Label(
            sag, text="Soldan bir firma seçerek kalem fiyatlarını girin", style=self.STIL_ALTBASLIK_LABEL
        )
        self.lbl_secili_firma_fiyat.pack(anchor="w", pady=(0, 8))

        giris_bar = ttk.Frame(sag, style=self.STIL_KART_FRAME)
        giris_bar.pack(fill="x", pady=(0, 8))

        ttk.Label(giris_bar, text="Birim Fiyat:", style=self.STIL_KART_LABEL).pack(side="left")
        self.ent_birim_fiyat = ttk.Entry(giris_bar, width=14)
        self.ent_birim_fiyat.pack(side="left", padx=6)

        ttk.Label(giris_bar, text="Para Birimi:", style=self.STIL_KART_LABEL).pack(side="left")
        self.cmb_teklif_pb = ttk.Combobox(giris_bar, values=["EUR", "USD", "TRY"], state="readonly", width=8)
        self.cmb_teklif_pb.set("EUR")
        self.cmb_teklif_pb.pack(side="left", padx=6)

        ttk.Label(giris_bar, text="Durum:", style=self.STIL_KART_LABEL).pack(side="left")
        self.cmb_malzeme_durumu = ttk.Combobox(
            giris_bar, values=["Malzemeli", "Malzemesiz"], state="readonly", width=12
        )
        self.cmb_malzeme_durumu.set("Malzemeli")
        self.cmb_malzeme_durumu.pack(side="left", padx=6)

        ttk.Button(giris_bar, text="Fiyatı Kaydet", style=self.STIL_BTN_YESIL, command=self._teklif_fiyati_kaydet).pack(side="left", padx=6)
        ttk.Button(giris_bar, text="Temizle (Teklif Yok)", command=self._teklif_fiyati_temizle).pack(side="left")

        self.tree_fiyat_giris = ttk.Treeview(
            sag,
            columns=("malzeme_id", "kod", "aciklama", "miktar", "fiyat", "pb", "malzeme_durumu", "baz_toplam"),
            show="headings",
            height=16,
        )
        self.tree_fiyat_giris.heading("malzeme_id", text="ID")
        self.tree_fiyat_giris.heading("kod", text="Ürün Kodu")
        self.tree_fiyat_giris.heading("aciklama", text="Açıklama")
        self.tree_fiyat_giris.heading("miktar", text="Miktar")
        self.tree_fiyat_giris.heading("fiyat", text="Teklif Birim")
        self.tree_fiyat_giris.heading("pb", text="PB")
        self.tree_fiyat_giris.heading("malzeme_durumu", text="Durum")
        self.tree_fiyat_giris.heading("baz_toplam", text="Baz PB Toplam")

        self.tree_fiyat_giris.column("malzeme_id", width=40, anchor="center")
        self.tree_fiyat_giris.column("kod", width=120)
        self.tree_fiyat_giris.column("aciklama", width=175)
        self.tree_fiyat_giris.column("miktar", width=75, anchor="e")
        self.tree_fiyat_giris.column("fiyat", width=90, anchor="e")
        self.tree_fiyat_giris.column("pb", width=45, anchor="center")
        self.tree_fiyat_giris.column("malzeme_durumu", width=95, anchor="center")
        self.tree_fiyat_giris.column("baz_toplam", width=110, anchor="e")
        self.tree_fiyat_giris.pack(fill="both", expand=True)
        self.tree_fiyat_giris.bind(self.OLAY_TABLO_SECIM, self._fiyat_satiri_secildi)

    # =========================================================================
    # SEKME 4: CANLI ÖNİZLEME, TEDARİKÇİ SKORLAMASI & EXCEL RAPORU ÜRETME
    # =========================================================================
    def _sekme_rapor_kur(self) -> None:
        ust = ttk.Frame(self.sekme_rapor, style=self.STIL_KART_FRAME, padding=12)
        ust.pack(fill="x", pady=(6, 6))

        self.lbl_ozet_bilgi = ttk.Label(ust, text="Analiz özeti burada görünecektir.", style=self.STIL_ALTBASLIK_LABEL)
        self.lbl_ozet_bilgi.pack(side="left")

        ttk.Button(
            ust,
            text="İhaleyi Tamamla & Arşivle",
            style=self.STIL_BTN_BIRINCIL,
            command=self._ihale_tamamla_penceresi,
        ).pack(side="right", padx=(8, 0))

        ttk.Button(
            ust,
            text="3 Sayfalı Grafikli Excel Raporu Üret (.xlsx)",
            style=self.STIL_BTN_YESIL,
            command=self._excel_raporu_uret,
        ).pack(side="right")

        tablo_kart = ttk.Frame(self.sekme_rapor, style=self.STIL_KART_FRAME, padding=10)
        tablo_kart.pack(fill="both", expand=True, pady=(0, 6))

        ttk.Label(
            tablo_kart,
            text="Kalem Bazlı Birim Fiyat Karşılaştırması & Tarihsel Fiyat Hafızası",
            style=self.STIL_ALTBASLIK_LABEL,
        ).pack(anchor="w", pady=(0, 4))
        self.tree_analiz = ttk.Treeview(tablo_kart, show="headings", height=9)
        self.tree_analiz.pack(fill="both", expand=True)

        skor_kart = ttk.Frame(self.sekme_rapor, style=self.STIL_KART_FRAME, padding=10)
        skor_kart.pack(fill="both", expand=True)

        ttk.Label(
            skor_kart,
            text="Tedarikçi Performans Skorlaması & Vade Düzeltmeli Efektif TCO Sıralaması",
            style=self.STIL_ALTBASLIK_LABEL,
        ).pack(anchor="w", pady=(0, 4))
        skor_kolonlar = ("sira", "firma", "kapsam", "nominal", "efektif", "teslim", "vade", "fiyat_p", "termin_p", "vade_p", "skor")
        self.tree_skor = ttk.Treeview(skor_kart, columns=skor_kolonlar, show="headings", height=6)
        baslik_map = {
            "sira": "Sıra",
            "firma": "Firma Adı",
            "kapsam": "Teklif Kapsamı",
            "nominal": "Nominal Toplam",
            "efektif": "Efektif TCO (Vade Düz.)",
            "teslim": "Teslim (Gün)",
            "vade": "Vade (Gün)",
            "fiyat_p": "Fiyat P.",
            "termin_p": "Termin P.",
            "vade_p": "Vade P.",
            "skor": "GENEL SKOR",
        }
        genislik_map = {
            "sira": 45, "firma": 160, "kapsam": 105, "nominal": 120, "efektif": 135,
            "teslim": 85, "vade": 80, "fiyat_p": 75, "termin_p": 75, "vade_p": 75, "skor": 95,
        }
        for k, baslik in baslik_map.items():
            self.tree_skor.heading(k, text=baslik)
            self.tree_skor.column(k, width=genislik_map[k], anchor="center" if k in ("sira", "kapsam", "teslim", "vade") else "e")
        self.tree_skor.column("firma", anchor="w")
        self.tree_skor.pack(fill="both", expand=True)

    # =========================================================================
    # SEKME 5: ESKİ TEKLİFLER (ARŞİV)
    # =========================================================================
    def _sekme_arsiv_kur(self) -> None:
        ust = ttk.Frame(self.sekme_arsiv, style=self.STIL_KART_FRAME, padding=12)
        ust.pack(fill="x", pady=(6, 6))

        ttk.Label(ust, text="Arşivde Ara (İhale / Firma / Stok Kodu):", style=self.STIL_KART_LABEL).pack(side="left")
        self.ent_arsiv_ara = ttk.Entry(ust, width=30)
        self.ent_arsiv_ara.pack(side="left", padx=8)
        self.ent_arsiv_ara.bind("<Return>", lambda _e: self._arsiv_yukle())

        ttk.Button(ust, text="Ara", style=self.STIL_BTN_BIRINCIL, command=self._arsiv_yukle).pack(side="left", padx=(0, 4))
        ttk.Button(ust, text="Temizle", command=self._arsiv_arama_temizle).pack(side="left")

        self.lbl_arsiv_ozet = ttk.Label(ust, text="Tamamlanan İhale: 0", style=self.STIL_ALTBASLIK_LABEL)
        self.lbl_arsiv_ozet.pack(side="right")

        liste_kart = ttk.Frame(self.sekme_arsiv, style=self.STIL_KART_FRAME, padding=10)
        liste_kart.pack(fill="both", expand=True, pady=(0, 6))

        kolonlar = ("id", "ihale_adi", "kazanan", "tasarruf", "pb", "tamamlanma", "not")
        self.tree_arsiv = ttk.Treeview(liste_kart, columns=kolonlar, show="headings", height=8)
        basliklar = {
            "id": "ID",
            "ihale_adi": "İhale / Talep Adı",
            "kazanan": "Kazanan Firma",
            "tasarruf": "Sağlanan Tasarruf",
            "pb": "Baz PB",
            "tamamlanma": "Tamamlanma Tarihi",
            "not": "Karar Notu",
        }
        genislikler = {"id": 45, "ihale_adi": 230, "kazanan": 170, "tasarruf": 150, "pb": 65, "tamamlanma": 135, "not": 240}
        for k, b in basliklar.items():
            self.tree_arsiv.heading(k, text=b)
            self.tree_arsiv.column(k, width=genislikler[k], anchor="center" if k in ("id", "pb", "tamamlanma") else "w")
        self.tree_arsiv.column("tasarruf", anchor="e")
        self.tree_arsiv.pack(fill="both", expand=True)
        self.tree_arsiv.bind(self.OLAY_TABLO_SECIM, self._arsiv_secildi)

        btn_bar = ttk.Frame(liste_kart, style=self.STIL_KART_FRAME)
        btn_bar.pack(fill="x", pady=(8, 0))
        ttk.Button(btn_bar, text="Seçili Arşiv Excel Raporunu Üret", style=self.STIL_BTN_YESIL, command=self._arsiv_excel_uret).pack(side="left")
        ttk.Button(btn_bar, text="Yeniden Aktife Al", style=self.STIL_BTN_TURUNCU, command=self._arsiv_yeniden_ac).pack(side="left", padx=8)
        ttk.Button(btn_bar, text="Arşivden Sil", style=self.STIL_BTN_TEHLIKE, command=self._arsiv_sil).pack(side="right")

        detay_kart = ttk.Frame(self.sekme_arsiv, style=self.STIL_KART_FRAME, padding=10)
        detay_kart.pack(fill="both", expand=True)

        ttk.Label(
            detay_kart,
            text="Seçili Eski İhale Kalem Özeti (Salt-Okunur)",
            style=self.STIL_ALTBASLIK_LABEL,
        ).pack(anchor="w", pady=(0, 4))
        detay_kolonlar = ("kod", "aciklama", "miktar", "en_dusuk", "en_uygun", "fark")
        self.tree_arsiv_detay = ttk.Treeview(detay_kart, columns=detay_kolonlar, show="headings", height=7)
        for k, b, w in [
            ("kod", "Ürün Kodu", 160),
            ("aciklama", "Açıklama", 280),
            ("miktar", "Miktar", 100),
            ("en_dusuk", "En Düşük Birim", 130),
            ("en_uygun", "En Uygun Firma", 180),
            ("fark", "Ref. Fark (%)", 100),
        ]:
            self.tree_arsiv_detay.heading(k, text=b)
            self.tree_arsiv_detay.column(k, width=w, anchor="e" if k in ("miktar", "en_dusuk", "fark") else "w")
        self.tree_arsiv_detay.pack(fill="both", expand=True)

    # =========================================================================
    # OLAY YÖNETİCİLERİ VE VERİ İŞLEMLERİ
    # =========================================================================
    def _ihaleleri_yukle(self, secili_ihale_id: Optional[int] = None) -> None:
        for item in self.tree_ihaleler.get_children():
            self.tree_ihaleler.delete(item)

        ihaleler = self.depo.tum_ihaleleri_getir(durum="AKTIF")
        hedef_item = None
        for ih in ihaleler:
            item_id = self.tree_ihaleler.insert(
                "",
                "end",
                values=(ih.id, ih.ihale_adi, ih.baz_para_birimi, f"{ih.eur_kuru:.2f}", f"{ih.usd_kuru:.2f}", ih.olusturma_tarihi),
            )
            if secili_ihale_id is not None and ih.id == secili_ihale_id:
                hedef_item = item_id

        if ihaleler:
            if hedef_item:
                self.tree_ihaleler.selection_set(hedef_item)
                self._ihale_secildi()
            elif not self.aktif_ihale:
                ilk_satir = self.tree_ihaleler.get_children()[0]
                self.tree_ihaleler.selection_set(ilk_satir)
                self._ihale_secildi()
        else:
            self._bos_duruma_sifirla()

    def _bos_duruma_sifirla(self) -> None:
        self.aktif_ihale = None
        self._fiyat_ham_haritasi.clear()
        self.lbl_aktif_ihale.config(text="Aktif İhale: Seçilmedi  ")
        self.lbl_secili_firma_fiyat.config(text="Soldan bir firma seçerek kalem fiyatlarını girin")
        self.lbl_ozet_bilgi.config(text="Analiz özeti burada görünecektir.")
        self.ent_ihale_adi.delete(0, "end")
        self.ent_birim_fiyat.delete(0, "end")
        for tree in (self.tree_malzemeler, self.tree_firmalar, self.tree_fiyat_giris, self.tree_analiz, self.tree_skor):
            tree.delete(*tree.get_children())

    def _ihale_secildi(self, event=None) -> None:
        secim = self.tree_ihaleler.selection()
        if not secim:
            return
        ihale_id = int(self.tree_ihaleler.item(secim[0])["values"][0])
        ihaleler = self.depo.tum_ihaleleri_getir()
        self.aktif_ihale = next((i for i in ihaleler if i.id == ihale_id), None)

        if self.aktif_ihale:
            self.lbl_aktif_ihale.config(
                text=f"Aktif İhale: {self.aktif_ihale.ihale_adi} ({self.aktif_ihale.baz_para_birimi})  "
            )
            self.ent_ihale_adi.delete(0, "end")
            self.ent_ihale_adi.insert(0, self.aktif_ihale.ihale_adi)
            self.cmb_baz_pb.set(self.aktif_ihale.baz_para_birimi)
            self.ent_eur_kuru.delete(0, "end")
            self.ent_eur_kuru.insert(0, str(self.aktif_ihale.eur_kuru))
            self.ent_usd_kuru.delete(0, "end")
            self.ent_usd_kuru.insert(0, str(self.aktif_ihale.usd_kuru))
            self.ent_kdv.delete(0, "end")
            self.ent_kdv.insert(0, str(int(self.aktif_ihale.kdv_orani * 100)))

            self.ent_vade_maliyeti.delete(0, "end")
            self.ent_vade_maliyeti.insert(0, f"{self.aktif_ihale.aylik_vade_maliyeti * 100:.1f}")
            self.ent_agirlik_fiyat.delete(0, "end")
            self.ent_agirlik_fiyat.insert(0, str(int(self.aktif_ihale.agirlik_fiyat * 100)))
            self.ent_agirlik_termin.delete(0, "end")
            self.ent_agirlik_termin.insert(0, str(int(self.aktif_ihale.agirlik_termin * 100)))
            self.ent_agirlik_vade.delete(0, "end")
            self.ent_agirlik_vade.insert(0, str(int(self.aktif_ihale.agirlik_vade * 100)))

            self.cmb_teklif_pb.set(self.aktif_ihale.baz_para_birimi)
            self.lbl_kur_durum.config(text="")

            self._malzemeleri_yukle()
            self._firmalari_yukle()
            self._canli_analiz_guncelle()

    def _formdan_ihale_oku(self) -> Optional[dict]:
        ad = self.ent_ihale_adi.get().strip()
        if not ad:
            messagebox.showwarning(self.BASLIK_EKSIK_BILGI, "Lütfen bir ihale / talep başlığı girin.")
            return None
        try:
            eur = HesaplamaServisi.sayi_ayristir(self.ent_eur_kuru.get())
            usd = HesaplamaServisi.sayi_ayristir(self.ent_usd_kuru.get())
            kdv = HesaplamaServisi.sayi_ayristir(self.ent_kdv.get()) / 100.0
            vade_mal = HesaplamaServisi.sayi_ayristir(self.ent_vade_maliyeti.get()) / 100.0
            a_fiyat = HesaplamaServisi.sayi_ayristir(self.ent_agirlik_fiyat.get()) / 100.0
            a_termin = HesaplamaServisi.sayi_ayristir(self.ent_agirlik_termin.get()) / 100.0
            a_vade = HesaplamaServisi.sayi_ayristir(self.ent_agirlik_vade.get()) / 100.0
        except ValueError:
            messagebox.showerror("Hatalı Değer", "Kur, KDV ve ağırlık alanları sayısal olmalıdır.")
            return None

        if eur <= 0 or usd <= 0:
            messagebox.showwarning("Geçersiz Kur", "EUR ve USD kurları 0'dan büyük olmalıdır.")
            return None
        if kdv < 0 or vade_mal < 0:
            messagebox.showwarning("Geçersiz Oran", "KDV ve vade maliyeti oranları negatif olamaz.")
            return None
        if min(a_fiyat, a_termin, a_vade) < 0:
            messagebox.showwarning("Geçersiz Ağırlık", "Skorlama ağırlıkları negatif olamaz.")
            return None
        if abs((a_fiyat + a_termin + a_vade) - 1.0) > 0.01:
            messagebox.showwarning("Ağırlık Uyarısı", "Fiyat, Termin ve Vade ağırlıklarının toplamı %100 olmalıdır.")
            return None

        return {
            "ihale_adi": ad,
            "baz_para_birimi": self.cmb_baz_pb.get(),
            "eur_kuru": eur,
            "usd_kuru": usd,
            "kdv_orani": kdv,
            "aylik_vade_maliyeti": vade_mal,
            "agirlik_fiyat": a_fiyat,
            "agirlik_termin": a_termin,
            "agirlik_vade": a_vade,
        }

    def _yeni_ihale_kaydet(self) -> None:
        veri = self._formdan_ihale_oku()
        if not veri:
            return
        yeni = Ihale(**veri)
        self.depo.ihale_olustur(yeni)
        self.aktif_ihale = None
        self._ihaleleri_yukle()
        messagebox.showinfo("Başarılı", f"'{veri['ihale_adi']}' ihalesi oluşturuldu.")

    def _secili_ihale_guncelle(self) -> None:
        if not self.aktif_ihale:
            return
        veri = self._formdan_ihale_oku()
        if not veri:
            return
        for k, v in veri.items():
            setattr(self.aktif_ihale, k, v)
        self.depo.ihale_guncelle(self.aktif_ihale)
        self._ihaleleri_yukle(secili_ihale_id=self.aktif_ihale.id)
        messagebox.showinfo("Güncellendi", "İhale, kur ve skorlama parametreleri güncellendi.")

    def _kurlari_otomatik_cek(self) -> None:
        kur_tipi_etiket = self.cmb_kur_tipi.get()
        kur_tipi_kodu = KurServisi.KUR_TIPLERI.get(kur_tipi_etiket, "ForexSelling")
        self.btn_kur_cek.config(state="disabled")
        self.lbl_kur_durum.config(text="Kurlar çekiliyor...", foreground="#1F4E78")

        def _arkaplan() -> None:
            try:
                sonuc = self.kur_servisi.guncel_kurlari_getir(kur_tipi=kur_tipi_kodu)
                self.after(0, lambda: self._kur_sonucu_uygula(sonuc, None))
            except Exception as exc:
                self.after(0, lambda err=exc: self._kur_sonucu_uygula(None, err))

        threading.Thread(target=_arkaplan, daemon=True).start()

    def _kur_sonucu_uygula(self, sonuc: Optional[dict], hata: Optional[Exception]) -> None:
        self.btn_kur_cek.config(state="normal")
        if hata or not sonuc:
            self.lbl_kur_durum.config(text="Kur alınamadı", foreground="#C62828")
            messagebox.showwarning(
                "Kur Çekilemedi",
                f"Güncel kur bilgisi alınamadı, manuel değerle devam edebilirsiniz.\n\nDetay: {hata}",
            )
            return

        self.ent_eur_kuru.delete(0, "end")
        self.ent_eur_kuru.insert(0, f"{sonuc['EUR']:.4f}")
        self.ent_usd_kuru.delete(0, "end")
        self.ent_usd_kuru.insert(0, f"{sonuc['USD']:.4f}")
        self.lbl_kur_durum.config(
            text=f"{sonuc['kaynak']} • {sonuc['tarih']}",
            foreground="#2E7D32",
        )

    def _ihale_sil(self) -> None:
        if not self.aktif_ihale:
            return
        if messagebox.askyesno("Onay", f"'{self.aktif_ihale.ihale_adi}' ve tüm teklifleri silinecek. Emin misiniz?"):
            self.depo.ihale_sil(self.aktif_ihale.id)
            self.aktif_ihale = None
            self._ihaleleri_yukle()

    # --- Malzeme & RFQ İşlemleri ---
    def _malzemeleri_yukle(self) -> None:
        for i in self.tree_malzemeler.get_children():
            self.tree_malzemeler.delete(i)
        if not self.aktif_ihale:
            return
        for m in self.depo.malzemeleri_getir(self.aktif_ihale.id):
            self.tree_malzemeler.insert("", "end", values=(m.id, m.sira_no, m.stok_kodu, m.aciklama, m.miktar, m.birim))

    def _malzeme_formunu_oku(self) -> Optional[dict]:
        kod = self.ent_stok_kodu.get().strip()
        if not kod:
            messagebox.showwarning(self.BASLIK_EKSIK_BILGI, "Ürün kodu / ölçü boş bırakılamaz.")
            return None
        try:
            miktar = HesaplamaServisi.sayi_ayristir(self.ent_miktar.get())
        except ValueError:
            messagebox.showerror("Hata", "Miktar sayısal olmalıdır.")
            return None
        if miktar <= 0:
            messagebox.showwarning("Geçersiz Miktar", "Miktar 0'dan büyük olmalıdır.")
            return None
        return {
            "stok_kodu": kod,
            "aciklama": self.ent_aciklama.get().strip(),
            "miktar": miktar,
            "birim": self.cmb_birim.get().strip().upper() or "AD",
        }

    def _malzeme_secildi(self, event=None) -> None:
        secim = self.tree_malzemeler.selection()
        if not secim:
            return
        degerler = self.tree_malzemeler.item(secim[0])["values"]
        self.ent_stok_kodu.delete(0, "end")
        self.ent_stok_kodu.insert(0, str(degerler[2]))
        self.ent_aciklama.delete(0, "end")
        self.ent_aciklama.insert(0, str(degerler[3]))
        self.ent_miktar.delete(0, "end")
        self.ent_miktar.insert(0, str(degerler[4]))
        self.cmb_birim.set(str(degerler[5]))

    def _malzeme_ekle(self) -> None:
        if not self.aktif_ihale:
            messagebox.showwarning(self.BASLIK_UYARI, self.MESAJ_IHALE_SECIN)
            return
        veri = self._malzeme_formunu_oku()
        if not veri:
            return

        mevcut = self.depo.malzemeleri_getir(self.aktif_ihale.id)
        yeni_sira = max((item.sira_no for item in mevcut), default=0) + 1
        m = Malzeme(
            ihale_id=self.aktif_ihale.id,
            sira_no=yeni_sira,
            **veri,
        )
        self.depo.malzeme_ekle(m)
        self.ent_stok_kodu.delete(0, "end")
        self.ent_aciklama.delete(0, "end")
        self.ent_miktar.delete(0, "end")
        self._malzemeleri_yukle()
        self._firma_secildi_fiyat_yukle()

    def _malzeme_guncelle(self) -> None:
        if not self.aktif_ihale:
            messagebox.showwarning(self.BASLIK_UYARI, self.MESAJ_IHALE_SECIN)
            return
        secim = self.tree_malzemeler.selection()
        if not secim:
            messagebox.showwarning("Seçim Eksik", "Güncellemek için listeden bir malzeme seçin.")
            return
        veri = self._malzeme_formunu_oku()
        if not veri:
            return

        degerler = self.tree_malzemeler.item(secim[0])["values"]
        m_id, sira_no = int(degerler[0]), int(degerler[1])
        m = Malzeme(id=m_id, ihale_id=self.aktif_ihale.id, sira_no=sira_no, **veri)
        self.depo.malzeme_guncelle(m)
        self._malzemeleri_yukle()
        self._firma_secildi_fiyat_yukle()
        messagebox.showinfo("Güncellendi", "Malzeme bilgileri güncellendi.")

    def _malzeme_import(self) -> None:
        if not self.aktif_ihale:
            messagebox.showwarning(self.BASLIK_UYARI, self.MESAJ_IHALE_SECIN)
            return
        yol = filedialog.askopenfilename(
            title="Malzeme Listesi Seç",
            filetypes=[("Excel ve CSV Dosyaları", "*.xlsx *.xls *.csv")],
        )
        if not yol:
            return
        try:
            adet = self.ice_aktarici.dosyadan_malzeme_aktar(self.aktif_ihale.id, yol)
            self._malzemeleri_yukle()
            messagebox.showinfo("İçe Aktarma Tamamlandı", f"{adet} kalem malzeme başarıyla eklendi.")
        except Exception as hata:
            messagebox.showerror("İçe Aktarma Hatası", f"Dosya okunurken hata oluştu:\n{hata}")

    def _rfq_sablonu_uret(self) -> None:
        if not self.aktif_ihale:
            messagebox.showwarning(self.BASLIK_UYARI, self.MESAJ_IHALE_SECIN)
            return
        malzemeler = self.depo.malzemeleri_getir(self.aktif_ihale.id)
        if not malzemeler:
            messagebox.showwarning("Eksik Liste", "RFQ formu üretmek için önce malzeme ekleyin.")
            return
        try:
            yol = self.rfq_servisi.rfq_sablonu_olustur(self.aktif_ihale, malzemeler)
        except Exception as hata:
            messagebox.showerror("RFQ Oluşturma Hatası", f"RFQ şablonu oluşturulamadı:\n{hata}")
            return
        if messagebox.askyesno("RFQ Formu Hazır", f"Tedarikçi teklif formu oluşturuldu:\n{yol}\n\nDosyayı şimdi açmak ister misiniz?"):
            self._dosyayi_ac(yol)

    def _malzeme_sil(self) -> None:
        secim = self.tree_malzemeler.selection()
        if not secim:
            return
        degerler = self.tree_malzemeler.item(secim[0])["values"]
        m_id, stok_kodu = int(degerler[0]), degerler[2]
        if not messagebox.askyesno("Onay", f"'{stok_kodu}' malzemesi ve buna ait tüm teklifler silinecek. Emin misiniz?"):
            return
        self.depo.malzeme_sil(m_id)
        self._malzemeleri_yukle()
        self._firma_secildi_fiyat_yukle()

    # --- Firma & Teklif İşlemleri ---
    def _firmalari_yukle(self, secili_firma_id: Optional[int] = None) -> None:
        for i in self.tree_firmalar.get_children():
            self.tree_firmalar.delete(i)
        if not self.aktif_ihale:
            return
        hedef_item = None
        for f in self.depo.firmalari_getir(self.aktif_ihale.id):
            teslim_txt = f"{f.teslim_gun} Gün" + (f" ({f.teslim_suresi})" if f.teslim_suresi else "")
            vade_txt = "Peşin" if f.vade_gun == 0 else f"{f.vade_gun} Gün"
            item_id = self.tree_firmalar.insert(
                "",
                "end",
                values=(f.id, f.firma_adi, "Evet" if f.referans_mi else "-", teslim_txt, vade_txt),
            )
            if secili_firma_id is not None and f.id == secili_firma_id:
                hedef_item = item_id
        if hedef_item:
            self.tree_firmalar.selection_set(hedef_item)

    def _firma_formunu_oku(self) -> Optional[dict]:
        ad = self.ent_firma_adi.get().strip()
        if not ad:
            messagebox.showwarning(self.BASLIK_EKSIK_BILGI, "Firma adı giriniz.")
            return None
        try:
            teslim_gun = int(self.ent_teslim_gun.get().strip() or 7)
            vade_gun = int(self.ent_vade_gun.get().strip() or 0)
        except ValueError:
            messagebox.showerror("Hata", "Teslim (Gün) ve Vade (Gün) sayısal olmalıdır.")
            return None
        if teslim_gun < 1 or vade_gun < 0:
            messagebox.showwarning("Geçersiz Değer", "Teslim süresi en az 1 gün, vade günü 0 veya üzeri olmalıdır.")
            return None
        return {
            "firma_adi": ad,
            "referans_mi": self.var_referans.get(),
            "teslim_suresi": self.ent_teslim.get().strip() or f"{teslim_gun} Gün",
            "teslim_gun": teslim_gun,
            "odeme_vadesi": self.ent_vade.get().strip() or ("Peşin" if vade_gun == 0 else f"{vade_gun} Gün Vadeli"),
            "vade_gun": vade_gun,
            "marka_mensei": self.ent_marka.get().strip(),
        }

    def _firma_ekle(self) -> None:
        if not self.aktif_ihale:
            messagebox.showwarning(self.BASLIK_UYARI, self.MESAJ_IHALE_SECIN)
            return
        veri = self._firma_formunu_oku()
        if not veri:
            return
        firma = Firma(ihale_id=self.aktif_ihale.id, **veri)
        self.depo.firma_ekle(firma)
        self.ent_firma_adi.delete(0, "end")
        self.ent_teslim.delete(0, "end")
        self.ent_vade.delete(0, "end")
        self.ent_marka.delete(0, "end")
        self.var_referans.set(False)
        self._firmalari_yukle()

    def _firma_guncelle(self) -> None:
        if not self.aktif_ihale:
            messagebox.showwarning(self.BASLIK_UYARI, self.MESAJ_IHALE_SECIN)
            return
        secim = self.tree_firmalar.selection()
        if not secim:
            messagebox.showwarning("Seçim Eksik", "Güncellemek için listeden bir firma seçin.")
            return
        veri = self._firma_formunu_oku()
        if not veri:
            return

        firma_id = int(self.tree_firmalar.item(secim[0])["values"][0])
        mevcut = next((f for f in self.depo.firmalari_getir(self.aktif_ihale.id) if f.id == firma_id), None)
        notlar = mevcut.notlar if mevcut else ""
        firma = Firma(id=firma_id, ihale_id=self.aktif_ihale.id, notlar=notlar, **veri)
        self.depo.firma_guncelle(firma)
        self._firmalari_yukle(secili_firma_id=firma_id)
        self._firma_secildi_fiyat_yukle()
        messagebox.showinfo("Güncellendi", "Firma bilgileri güncellendi.")

    def _rfq_dosyasi_yukle(self) -> None:
        if not self.aktif_ihale:
            messagebox.showwarning(self.BASLIK_UYARI, self.MESAJ_IHALE_SECIN)
            return
        yol = filedialog.askopenfilename(
            title="Tedarikçiden Gelen Dolu RFQ Dosyasını Seç",
            filetypes=[("Excel Dosyaları", "*.xlsx")],
        )
        if not yol:
            return
        try:
            firma_adi, adet = self.rfq_servisi.rfq_dosyasi_ice_aktar(self.aktif_ihale, yol)
            self._firmalari_yukle()
            messagebox.showinfo("RFQ İçe Aktarıldı", f"'{firma_adi}' firması için {adet} kalem fiyat başarıyla yüklendi.")
        except Exception as hata:
            messagebox.showerror("RFQ Okuma Hatası", f"Dosya işlenirken hata oluştu:\n{hata}")

    def _firma_sil(self) -> None:
        secim = self.tree_firmalar.selection()
        if not secim:
            return
        degerler = self.tree_firmalar.item(secim[0])["values"]
        f_id, f_ad = int(degerler[0]), degerler[1]
        if not messagebox.askyesno("Onay", f"'{f_ad}' firması ve tüm teklifleri silinecek. Emin misiniz?"):
            return
        self.depo.firma_sil(f_id)
        self._firmalari_yukle()
        self.tree_fiyat_giris.delete(*self.tree_fiyat_giris.get_children())
        self._fiyat_ham_haritasi.clear()
        self.lbl_secili_firma_fiyat.config(text="Soldan bir firma seçerek kalem fiyatlarını girin")

    def _firma_secildi_fiyat_yukle(self, event=None) -> None:
        for i in self.tree_fiyat_giris.get_children():
            self.tree_fiyat_giris.delete(i)
        self._fiyat_ham_haritasi.clear()
        if not self.aktif_ihale:
            return
        secim = self.tree_firmalar.selection()
        if not secim:
            return

        firma_id = int(self.tree_firmalar.item(secim[0])["values"][0])
        firma_adi = self.tree_firmalar.item(secim[0])["values"][1]
        self.lbl_secili_firma_fiyat.config(text=f"Seçili Firma: {firma_adi} — Fiyat Giriş Tablosu")

        secili_firma = next((f for f in self.depo.firmalari_getir(self.aktif_ihale.id) if f.id == firma_id), None)
        if secili_firma:
            self.ent_firma_adi.delete(0, "end")
            self.ent_firma_adi.insert(0, secili_firma.firma_adi)
            self.var_referans.set(secili_firma.referans_mi)
            self.ent_teslim_gun.delete(0, "end")
            self.ent_teslim_gun.insert(0, str(secili_firma.teslim_gun))
            self.ent_teslim.delete(0, "end")
            self.ent_teslim.insert(0, secili_firma.teslim_suresi)
            self.ent_vade_gun.delete(0, "end")
            self.ent_vade_gun.insert(0, str(secili_firma.vade_gun))
            self.ent_vade.delete(0, "end")
            self.ent_vade.insert(0, secili_firma.odeme_vadesi)
            self.ent_marka.delete(0, "end")
            self.ent_marka.insert(0, secili_firma.marka_mensei)

        malzemeler = self.depo.malzemeleri_getir(self.aktif_ihale.id)
        teklifler = self.depo.teklifleri_getir(self.aktif_ihale.id)

        for m in malzemeler:
            tk_kayit = teklifler.get((m.id, firma_id))
            if tk_kayit and tk_kayit.birim_fiyat is not None and tk_kayit.birim_fiyat > 0:
                self._fiyat_ham_haritasi[m.id] = tk_kayit.birim_fiyat
                baz_birim = self.hesaplayici.baz_birime_cevir(tk_kayit.birim_fiyat, tk_kayit.para_birimi, self.aktif_ihale)
                baz_top = round(baz_birim * m.miktar, 2)
                fiyat_str = f"{tk_kayit.birim_fiyat:,.4f}".rstrip("0").rstrip(".")
                pb_str = tk_kayit.para_birimi
                durum_str = tk_kayit.malzeme_durumu or "Malzemeli"
                top_str = f"{baz_top:,.2f} {self.aktif_ihale.baz_para_birimi}"
            else:
                fiyat_str, pb_str, durum_str, top_str = "-", "-", "-", "-"

            self.tree_fiyat_giris.insert(
                "",
                "end",
                values=(m.id, m.stok_kodu, m.aciklama, f"{m.miktar} {m.birim}", fiyat_str, pb_str, durum_str, top_str),
            )

    def _fiyat_satiri_secildi(self, event=None) -> None:
        secim = self.tree_fiyat_giris.selection()
        if not secim:
            return
        degerler = self.tree_fiyat_giris.item(secim[0])["values"]
        m_id = int(degerler[0])
        self.ent_birim_fiyat.delete(0, "end")
        if degerler[4] != "-":
            ham_fiyat = self._fiyat_ham_haritasi.get(m_id)
            self.ent_birim_fiyat.insert(0, str(ham_fiyat) if ham_fiyat is not None else str(degerler[4]).replace(",", ""))
            self.cmb_teklif_pb.set(degerler[5])
            if degerler[6] in ("Malzemeli", "Malzemesiz"):
                self.cmb_malzeme_durumu.set(degerler[6])

    def _teklif_fiyati_kaydet(self) -> None:
        if not self.aktif_ihale:
            return
        f_secim = self.tree_firmalar.selection()
        m_secim = self.tree_fiyat_giris.selection()
        if not f_secim or not m_secim:
            messagebox.showwarning("Seçim Eksik", "Lütfen hem bir firma hem de bir malzeme satırı seçin.")
            return

        try:
            fiyat = HesaplamaServisi.sayi_ayristir(self.ent_birim_fiyat.get())
        except ValueError:
            messagebox.showerror("Hata", "Geçerli bir birim fiyat giriniz.")
            return
        if fiyat <= 0:
            messagebox.showwarning("Geçersiz Fiyat", "Birim fiyat 0'dan büyük olmalıdır. Teklifi silmek için 'Temizle' butonunu kullanın.")
            return

        firma_id = int(self.tree_firmalar.item(f_secim[0])["values"][0])
        malzeme_id = int(self.tree_fiyat_giris.item(m_secim[0])["values"][0])

        tk_nesne = TeklifKalemi(
            ihale_id=self.aktif_ihale.id,
            malzeme_id=malzeme_id,
            firma_id=firma_id,
            birim_fiyat=fiyat,
            para_birimi=self.cmb_teklif_pb.get(),
            malzeme_durumu=self.cmb_malzeme_durumu.get(),
        )
        self.depo.teklif_kaydet(tk_nesne)
        self._firma_secildi_fiyat_yukle()

    def _teklif_fiyati_temizle(self) -> None:
        if not self.aktif_ihale:
            return
        f_secim = self.tree_firmalar.selection()
        m_secim = self.tree_fiyat_giris.selection()
        if not f_secim or not m_secim:
            return

        firma_id = int(self.tree_firmalar.item(f_secim[0])["values"][0])
        malzeme_id = int(self.tree_fiyat_giris.item(m_secim[0])["values"][0])

        tk_nesne = TeklifKalemi(
            ihale_id=self.aktif_ihale.id,
            malzeme_id=malzeme_id,
            firma_id=firma_id,
            birim_fiyat=None,
            para_birimi=self.aktif_ihale.baz_para_birimi,
            malzeme_durumu="Malzemeli",
        )
        self.depo.teklif_kaydet(tk_nesne)
        self._firma_secildi_fiyat_yukle()

    # --- Canlı Analiz, Skorlama & Excel Üretimi ---
    def _sekme_degisti(self, event=None) -> None:
        secili_idx = self.notebook.index(self.notebook.select())
        if secili_idx == 3:
            self._canli_analiz_guncelle()
        elif secili_idx == 4:
            self._arsiv_yukle()

    def _canli_analiz_guncelle(self) -> None:
        if not self.aktif_ihale:
            return

        malzemeler = self.depo.malzemeleri_getir(self.aktif_ihale.id)
        firmalar = self.depo.firmalari_getir(self.aktif_ihale.id)
        teklifler = self.depo.teklifleri_getir(self.aktif_ihale.id)

        analiz = self.hesaplayici.analiz_olustur(self.aktif_ihale, malzemeler, firmalar, teklifler)
        skorlar = self.skorlayici.tedarikci_skorlari_hesapla(self.aktif_ihale, firmalar, analiz)

        pb = self.aktif_ihale.baz_para_birimi
        lider_txt = f"  |  1. Skor Lideri: {skorlar[0]['firma_adi']} ({skorlar[0]['toplam_skor']} Puan)" if skorlar else ""
        self.lbl_ozet_bilgi.config(
            text=f"Karma En İyi Toplam: {analiz['karma_en_iyi_toplam']:,.2f} {pb}  |  "
            f"Ref. Farkı: {analiz['ref_genel_fark'] * 100:.1f}%{lider_txt}"
        )

        self._analiz_tablosunu_doldur(firmalar, analiz, pb)
        self._skor_tablosunu_doldur(skorlar, pb)

    def _analiz_tablosunu_doldur(self, firmalar: list, analiz: dict, pb: str) -> None:
        firma_kolonlari = [f"f_{f.id}" for f in firmalar]
        tum_kolonlar = ["kod", "miktar"] + firma_kolonlari + ["en_dusuk", "en_uygun", "fark", "gecmis_min"]

        self.tree_analiz.delete(*self.tree_analiz.get_children())
        self.tree_analiz["columns"] = tum_kolonlar

        self.tree_analiz.heading("kod", text="Ürün Kodu")
        self.tree_analiz.heading("miktar", text="Miktar")
        self.tree_analiz.column("kod", width=140)
        self.tree_analiz.column("miktar", width=85, anchor="e")

        for f in firmalar:
            k_adi = f"f_{f.id}"
            baslik = f"{f.firma_adi} ({pb})" + (" [Kısmi]" if analiz["kismi_firmalar"].get(f.id) else "")
            self.tree_analiz.heading(k_adi, text=baslik)
            self.tree_analiz.column(k_adi, width=115, anchor="e")

        self.tree_analiz.heading("en_dusuk", text=f"En Düşük ({pb})")
        self.tree_analiz.heading("en_uygun", text="En Uygun Firma")
        self.tree_analiz.heading("fark", text="Fark (%)")
        self.tree_analiz.heading("gecmis_min", text="Geçmiş Min.")
        self.tree_analiz.column("en_dusuk", width=105, anchor="e")
        self.tree_analiz.column("en_uygun", width=130, anchor="center")
        self.tree_analiz.column("fark", width=75, anchor="e")
        self.tree_analiz.column("gecmis_min", width=100, anchor="center")

        for satir in analiz["satirlar"]:
            m = satir["malzeme"]
            gecmis = self.depo.gecmis_fiyat_ozeti_getir(self.aktif_ihale.id, m.stok_kodu)
            gecmis_txt = f"{gecmis['min_fiyat']:,.2f} {gecmis['para_birimi']}" if gecmis else "-"

            satir_degerleri = [m.stok_kodu, f"{m.miktar} {m.birim}"]
            for f in firmalar:
                fv = satir["firma_fiyatlari"].get(f.id)
                satir_degerleri.append(f"{fv['baz_birim']:,.2f}" if fv else "-")
            satir_degerleri.extend(
                [
                    f"{satir['en_dusuk_birim']:,.2f}",
                    satir["en_uygun_firma"],
                    f"{satir['fark_yuzde'] * 100:.1f}%",
                    gecmis_txt,
                ]
            )
            self.tree_analiz.insert("", "end", values=satir_degerleri)

    def _skor_tablosunu_doldur(self, skorlar: list, pb: str) -> None:
        self.tree_skor.delete(*self.tree_skor.get_children())
        for idx, s in enumerate(skorlar, start=1):
            self.tree_skor.insert(
                "",
                "end",
                values=(
                    idx,
                    s["firma_adi"],
                    "Kısmi Teklif" if s["kismi_mi"] else "Tam Teklif",
                    f"{s['nominal_toplam']:,.2f} {pb}",
                    f"{s['efektif_toplam']:,.2f} {pb}",
                    s["teslim_gun"],
                    s["vade_gun"],
                    f"{s['fiyat_puani']:.1f}",
                    f"{s['termin_puani']:.1f}",
                    f"{s['vade_puani']:.1f}",
                    f"{s['toplam_skor']:.1f}",
                ),
            )

    def _excel_raporu_uret(self) -> None:
        if not self.aktif_ihale:
            messagebox.showwarning(self.BASLIK_UYARI, self.MESAJ_IHALE_SECIN)
            return
        self._ihale_icin_rapor_uret(self.aktif_ihale)

    def _ihale_icin_rapor_uret(self, ihale: Ihale) -> None:
        malzemeler = self.depo.malzemeleri_getir(ihale.id)
        firmalar = self.depo.firmalari_getir(ihale.id)
        if not malzemeler or not firmalar:
            messagebox.showwarning("Eksik Veri", "Rapor üretmek için en az 1 malzeme ve 1 firma eklemelisiniz.")
            return

        teklifler = self.depo.teklifleri_getir(ihale.id)
        gecmis_fiyatlar = {}
        for m in malzemeler:
            ozet = self.depo.gecmis_fiyat_ozeti_getir(ihale.id, m.stok_kodu)
            if ozet:
                gecmis_fiyatlar[m.stok_kodu] = ozet

        try:
            dosya_yolu = self.rapor_servisi.rapor_olustur(
                ihale, malzemeler, firmalar, teklifler, gecmis_fiyatlar=gecmis_fiyatlar
            )
        except Exception as hata:
            messagebox.showerror("Rapor Hatası", f"Excel raporu oluşturulamadı:\n{hata}")
            return

        if messagebox.askyesno("Rapor Hazır", f"3 sayfalı grafikli Excel raporu oluşturuldu:\n{dosya_yolu}\n\nDosyayı şimdi açmak ister misiniz?"):
            self._dosyayi_ac(dosya_yolu)

    # --- İhale Tamamlama & Eski Teklifler (Arşiv) ---
    def _ihale_tamamla_penceresi(self) -> None:
        if not self.aktif_ihale:
            messagebox.showwarning(self.BASLIK_UYARI, self.MESAJ_IHALE_SECIN)
            return

        ihale = self.aktif_ihale
        malzemeler = self.depo.malzemeleri_getir(ihale.id)
        firmalar = self.depo.firmalari_getir(ihale.id)
        if not malzemeler or not firmalar:
            messagebox.showwarning("Eksik Veri", "İhaleyi tamamlamak için en az 1 malzeme ve 1 firma olmalıdır.")
            return

        teklifler = self.depo.teklifleri_getir(ihale.id)
        analiz = self.hesaplayici.analiz_olustur(ihale, malzemeler, firmalar, teklifler)
        skorlar = self.skorlayici.tedarikci_skorlari_hesapla(ihale, firmalar, analiz)

        ref_firma = analiz.get("referans_firma")
        ref_toplam = analiz["firma_toplamlari"].get(ref_firma.id, 0.0) if ref_firma else 0.0
        karma_toplam = analiz["karma_en_iyi_toplam"]
        tasarruf_tutari = round(ref_toplam - karma_toplam, 2) if ref_toplam > 0 else 0.0
        tasarruf_orani = abs(analiz["ref_genel_fark"]) * 100.0 if analiz["ref_genel_fark"] < 0 else 0.0

        secenekler = [f.firma_adi for f in firmalar] + ["Karma En İyi (Split Order)"]
        varsayilan_kazanan = skorlar[0]["firma_adi"] if skorlar else secenekler[0]

        pencere = tk.Toplevel(self)
        pencere.title("İhaleyi Tamamla & Arşivle")
        pencere.geometry("460x290")
        pencere.resizable(False, False)
        pencere.transient(self)
        pencere.grab_set()

        icerik = ttk.Frame(pencere, padding=16)
        icerik.pack(fill="both", expand=True)

        ttk.Label(icerik, text=f"İhale: {ihale.ihale_adi}", font=(self.FONT_AILE, 11, "bold")).pack(anchor="w", pady=(0, 6))
        ttk.Label(
            icerik,
            text=f"Karma En İyi Toplam: {karma_toplam:,.2f} {ihale.baz_para_birimi}  |  "
            f"Referans Tasarruf: {tasarruf_tutari:,.2f} {ihale.baz_para_birimi} (%{tasarruf_orani:.1f})",
        ).pack(anchor="w", pady=(0, 12))

        ttk.Label(icerik, text="Kazanan / Seçilen Tedarikçi:").pack(anchor="w")
        cmb_kazanan = ttk.Combobox(icerik, values=secenekler, state="readonly", width=44)
        cmb_kazanan.set(varsayilan_kazanan)
        cmb_kazanan.pack(fill="x", pady=(4, 10))

        ttk.Label(icerik, text="Karar Notu (İsteğe Bağlı):").pack(anchor="w")
        ent_not = ttk.Entry(icerik, width=48)
        ent_not.pack(fill="x", pady=(4, 16))

        def _onayla() -> None:
            kazanan = cmb_kazanan.get().strip() or varsayilan_kazanan
            notu = ent_not.get().strip()
            self.depo.ihale_tamamla(
                ihale_id=ihale.id,
                kazanan_firma=kazanan,
                karar_notu=notu,
                tasarruf_tutari=tasarruf_tutari,
                tasarruf_orani=round(tasarruf_orani, 2),
            )
            pencere.destroy()
            self.aktif_ihale = None
            self._bos_duruma_sifirla()
            self._ihaleleri_yukle()
            self._arsiv_yukle()
            self.notebook.select(4)
            messagebox.showinfo(
                "İhale Tamamlandı",
                f"'{ihale.ihale_adi}' arşive taşındı ve aktif çalışma ekranları temizlendi.",
            )

        btn_frame = ttk.Frame(icerik)
        btn_frame.pack(fill="x")
        ttk.Button(btn_frame, text="İptal", command=pencere.destroy).pack(side="right", padx=(8, 0))
        ttk.Button(btn_frame, text="Tamamla ve Arşive Taşı", style=self.STIL_BTN_YESIL, command=_onayla).pack(side="right")

    def _arsiv_arama_temizle(self) -> None:
        self.ent_arsiv_ara.delete(0, "end")
        self._arsiv_yukle()

    def _arsiv_yukle(self) -> None:
        self.tree_arsiv.delete(*self.tree_arsiv.get_children())
        self.tree_arsiv_detay.delete(*self.tree_arsiv_detay.get_children())

        sorgu = self.ent_arsiv_ara.get() if hasattr(self, "ent_arsiv_ara") else ""
        arsivler = self.depo.arsiv_ihaleleri_ara(sorgu)
        for ih in arsivler:
            tasarruf_txt = f"{ih.tasarruf_tutari:,.2f} {ih.baz_para_birimi} (%{ih.tasarruf_orani:.1f})"
            self.tree_arsiv.insert(
                "",
                "end",
                values=(
                    ih.id,
                    ih.ihale_adi,
                    ih.kazanan_firma or "-",
                    tasarruf_txt,
                    ih.baz_para_birimi,
                    ih.tamamlanma_tarihi or ih.olusturma_tarihi,
                    ih.karar_notu or "-",
                ),
            )
        self.lbl_arsiv_ozet.config(text=f"Tamamlanan İhale: {len(arsivler)}")

    def _arsiv_secili_ihale_getir(self) -> Optional[Ihale]:
        secim = self.tree_arsiv.selection()
        if not secim:
            return None
        ihale_id = int(self.tree_arsiv.item(secim[0])["values"][0])
        tamamlananlar = self.depo.tum_ihaleleri_getir(durum="TAMAMLANDI")
        return next((i for i in tamamlananlar if i.id == ihale_id), None)

    def _arsiv_secildi(self, event=None) -> None:
        self.tree_arsiv_detay.delete(*self.tree_arsiv_detay.get_children())
        ihale = self._arsiv_secili_ihale_getir()
        if not ihale:
            return

        malzemeler = self.depo.malzemeleri_getir(ihale.id)
        firmalar = self.depo.firmalari_getir(ihale.id)
        teklifler = self.depo.teklifleri_getir(ihale.id)
        analiz = self.hesaplayici.analiz_olustur(ihale, malzemeler, firmalar, teklifler)

        for satir in analiz["satirlar"]:
            m = satir["malzeme"]
            self.tree_arsiv_detay.insert(
                "",
                "end",
                values=(
                    m.stok_kodu,
                    m.aciklama,
                    f"{m.miktar} {m.birim}",
                    f"{satir['en_dusuk_birim']:,.2f} {ihale.baz_para_birimi}",
                    satir["en_uygun_firma"],
                    f"{satir['fark_yuzde'] * 100:.1f}%",
                ),
            )

    def _arsiv_excel_uret(self) -> None:
        ihale = self._arsiv_secili_ihale_getir()
        if not ihale:
            messagebox.showwarning(self.BASLIK_UYARI, "Lütfen arşivden bir ihale seçin.")
            return
        self._ihale_icin_rapor_uret(ihale)

    def _arsiv_yeniden_ac(self) -> None:
        ihale = self._arsiv_secili_ihale_getir()
        if not ihale:
            messagebox.showwarning(self.BASLIK_UYARI, "Lütfen arşivden bir ihale seçin.")
            return
        if not messagebox.askyesno("Yeniden Aç", f"'{ihale.ihale_adi}' tekrar aktif ihalelere alınsın mı?"):
            return
        self.depo.ihale_yeniden_ac(ihale.id)
        self._arsiv_yukle()
        self._ihaleleri_yukle(secili_ihale_id=ihale.id)
        self.notebook.select(0)

    def _arsiv_sil(self) -> None:
        ihale = self._arsiv_secili_ihale_getir()
        if not ihale:
            messagebox.showwarning(self.BASLIK_UYARI, "Lütfen arşivden bir ihale seçin.")
            return
        if not messagebox.askyesno("Onay", f"Arşivdeki '{ihale.ihale_adi}' kalıcı olarak silinecek. Emin misiniz?"):
            return
        self.depo.ihale_sil(ihale.id)
        self._arsiv_yukle()

    @staticmethod
    def _dosyayi_ac(yol: str) -> None:
        tam_yol = os.path.abspath(yol)
        try:
            if sys.platform.startswith("win"):
                os.startfile(tam_yol)
            elif sys.platform == "darwin":
                subprocess.call(["open", tam_yol])
            else:
                subprocess.call(["xdg-open", tam_yol])
        except Exception as hata:
            messagebox.showerror("Dosya Açma Hatası", f"Dosya açılamadı:\n{tam_yol}\n\nDetay: {hata}")