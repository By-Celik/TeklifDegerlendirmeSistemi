TeklifDegerlendirmeSistemi/
├── proje.md                     # Mimari kurallar ve faz planı
├── main.py                      # Uygulama giriş noktası
├── requirements.txt             # openpyxl, pandas
├── data/
│   └── teklif_veritabani.db     # SQLite veritabanı (otomatik oluşur)
├── cikti/                       # Üretilen Excel raporları buraya kaydedilir
├── Entities/                    # Varlık (Model) sınıfları
│   ├── __init__.py
│   ├── ihale.py                 # Ihale (Talep/Proje başlığı, baz para birimi, kurlar, KDV)
│   ├── malzeme.py               # Malzeme (Stok kodu, açıklama, miktar, birim)
│   ├── firma.py                 # Firma (Tedarikçi adı, referans firma mı, ticari koşullar)
│   └── teklif_kalemi.py         # TeklifKalemi (Firma-Malzeme fiyat ve döviz eşleşmesi)
├── DataAccess/                  # SQLite bağlantı ve Repository katmanı
│   ├── __init__.py
│   ├── veritabani_baglantisi.py # Tablo oluşturma ve bağlantı yönetimi
│   └── ihale_deposu.py          # CRUD ve sorgu işlemleri
├── Business/                    # İş mantığı, kur dönüşümü ve Excel motoru
│   ├── __init__.py
│   ├── hesaplama_servisi.py     # Çoklu döviz normalizasyonu, en düşük fiyat, karma en iyi, fark %
│   ├── ice_aktarma_servisi.py   # Excel/CSV'den malzeme listesi import etme
│   └── excel_rapor_servisi.py   # Dinamik formüllü, ısı haritalı ve grafikli Excel üretici
└── UI/                          # Masaüstü arayüz katmanı (Tkinter / ttk)
    ├── __init__.py
    └── ana_pencere.py           # Sekmeli arayüz (1. Genel & Kurlar, 2. Malzemeler, 3. Firmalar & Fiyatlar, 4. Rapor)
