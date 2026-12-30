from contextlib import contextmanager
import os
import sqlite3
from typing import Iterator


class VeritabaniBaglantisi:
    """SQLite veritabanı bağlantısını, tablo şemasını ve sürüm geçişlerini yönetir."""

    def __init__(self, db_yolu: str = "data/teklif_veritabani.db"):
        self.db_yolu = db_yolu
        dizin = os.path.dirname(self.db_yolu)
        if dizin:
            os.makedirs(dizin, exist_ok=True)
        self.tablolari_olustur()

    def baglanti_al(self) -> sqlite3.Connection:
        baglanti = sqlite3.connect(self.db_yolu)
        baglanti.row_factory = sqlite3.Row
        baglanti.execute("PRAGMA foreign_keys = ON;")
        return baglanti

    @contextmanager
    def baglanti_yonet(self) -> Iterator[sqlite3.Connection]:
        """Transaction yönetimiyle birlikte bağlantıyı güvenli şekilde kapatır."""
        conn = self.baglanti_al()
        try:
            with conn:
                yield conn
        finally:
            conn.close()

    def tablolari_olustur(self) -> None:
        with self.baglanti_yonet() as conn:
            conn.executescript(
                """
                CREATE TABLE IF NOT EXISTS ihaleler (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    ihale_adi TEXT NOT NULL,
                    baz_para_birimi TEXT NOT NULL DEFAULT 'EUR',
                    eur_kuru REAL NOT NULL DEFAULT 55.73,
                    usd_kuru REAL NOT NULL DEFAULT 51.20,
                    kdv_orani REAL NOT NULL DEFAULT 0.20,
                    aylik_vade_maliyeti REAL NOT NULL DEFAULT 0.035,
                    agirlik_fiyat REAL NOT NULL DEFAULT 0.60,
                    agirlik_termin REAL NOT NULL DEFAULT 0.25,
                    agirlik_vade REAL NOT NULL DEFAULT 0.15,
                    olusturma_tarihi TEXT NOT NULL,
                    durum TEXT NOT NULL DEFAULT 'AKTIF',
                    tamamlanma_tarihi TEXT DEFAULT '',
                    kazanan_firma TEXT DEFAULT '',
                    karar_notu TEXT DEFAULT '',
                    tasarruf_tutari REAL NOT NULL DEFAULT 0.0,
                    tasarruf_orani REAL NOT NULL DEFAULT 0.0
                );

                CREATE TABLE IF NOT EXISTS malzemeler (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    ihale_id INTEGER NOT NULL,
                    sira_no INTEGER NOT NULL,
                    stok_kodu TEXT NOT NULL,
                    aciklama TEXT DEFAULT '',
                    miktar REAL NOT NULL,
                    birim TEXT NOT NULL DEFAULT 'AD',
                    FOREIGN KEY (ihale_id) REFERENCES ihaleler(id) ON DELETE CASCADE
                );

                CREATE TABLE IF NOT EXISTS firmalar (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    ihale_id INTEGER NOT NULL,
                    firma_adi TEXT NOT NULL,
                    referans_mi INTEGER NOT NULL DEFAULT 0,
                    teslim_suresi TEXT DEFAULT '',
                    teslim_gun INTEGER NOT NULL DEFAULT 7,
                    odeme_vadesi TEXT DEFAULT '',
                    vade_gun INTEGER NOT NULL DEFAULT 0,
                    marka_mensei TEXT DEFAULT '',
                    notlar TEXT DEFAULT '',
                    FOREIGN KEY (ihale_id) REFERENCES ihaleler(id) ON DELETE CASCADE
                );

                CREATE TABLE IF NOT EXISTS teklif_kalemleri (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    ihale_id INTEGER NOT NULL,
                    malzeme_id INTEGER NOT NULL,
                    firma_id INTEGER NOT NULL,
                    birim_fiyat REAL,
                    para_birimi TEXT NOT NULL DEFAULT 'EUR',
                    malzeme_durumu TEXT NOT NULL DEFAULT 'Malzemeli',
                    UNIQUE(malzeme_id, firma_id),
                    FOREIGN KEY (ihale_id) REFERENCES ihaleler(id) ON DELETE CASCADE,
                    FOREIGN KEY (malzeme_id) REFERENCES malzemeler(id) ON DELETE CASCADE,
                    FOREIGN KEY (firma_id) REFERENCES firmalar(id) ON DELETE CASCADE
                );
                """
            )
            # 1. Faz veritabanı varsa eksik kolonları güvenle ekle
            self._kolon_ekle_yoksa(conn, "ihaleler", "aylik_vade_maliyeti", "REAL NOT NULL DEFAULT 0.035")
            self._kolon_ekle_yoksa(conn, "ihaleler", "agirlik_fiyat", "REAL NOT NULL DEFAULT 0.60")
            self._kolon_ekle_yoksa(conn, "ihaleler", "agirlik_termin", "REAL NOT NULL DEFAULT 0.25")
            self._kolon_ekle_yoksa(conn, "ihaleler", "agirlik_vade", "REAL NOT NULL DEFAULT 0.15")
            self._kolon_ekle_yoksa(conn, "firmalar", "teslim_gun", "INTEGER NOT NULL DEFAULT 7")
            self._kolon_ekle_yoksa(conn, "firmalar", "vade_gun", "INTEGER NOT NULL DEFAULT 0")
            # 3. Faz: İhale tamamlama ve arşiv alanları
            self._kolon_ekle_yoksa(conn, "ihaleler", "durum", "TEXT NOT NULL DEFAULT 'AKTIF'")
            self._kolon_ekle_yoksa(conn, "ihaleler", "tamamlanma_tarihi", "TEXT DEFAULT ''")
            self._kolon_ekle_yoksa(conn, "ihaleler", "kazanan_firma", "TEXT DEFAULT ''")
            self._kolon_ekle_yoksa(conn, "ihaleler", "karar_notu", "TEXT DEFAULT ''")
            self._kolon_ekle_yoksa(conn, "ihaleler", "tasarruf_tutari", "REAL NOT NULL DEFAULT 0.0")
            self._kolon_ekle_yoksa(conn, "ihaleler", "tasarruf_orani", "REAL NOT NULL DEFAULT 0.0")
            self._kolon_ekle_yoksa(conn, "teklif_kalemleri", "malzeme_durumu", "TEXT NOT NULL DEFAULT 'Malzemeli'")

    @staticmethod
    def _kolon_ekle_yoksa(conn: sqlite3.Connection, tablo: str, kolon: str, tip: str) -> None:
        mevcut = [r["name"] for r in conn.execute(f"PRAGMA table_info({tablo})").fetchall()]
        if kolon not in mevcut:
            conn.execute(f"ALTER TABLE {tablo} ADD COLUMN {kolon} {tip};")