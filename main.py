from DataAccess.veritabani_baglantisi import VeritabaniBaglantisi
from DataAccess.ihale_deposu import IhaleDeposu
from UI.ana_pencere import AnaPencere


def main() -> None:
    db_baglantisi = VeritabaniBaglantisi("data/teklif_veritabani.db")
    ihale_deposu = IhaleDeposu(db_baglantisi)

    uygulama = AnaPencere(ihale_deposu)
    uygulama.mainloop()


if __name__ == "__main__":
    main()