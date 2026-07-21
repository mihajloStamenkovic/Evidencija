# EvidencijaV2

Instalacija zavisnosti:

```powershell
python -m pip install -r requirements.txt
```

Pokretanje aplikacije:

```powershell
python app.py
```

Aplikacija je napravljena u PySide6. Dozvoljava izbor PDF i Excel fajla. Kada se Excel izabere, njegova putanja se čuva lokalno kroz `QSettings` i automatski postavlja pri narednom pokretanju aplikacije.

Za resetovanje putanje koristi dugme **Obriši podrazumevani Excel**.

## Obrada evidencije

PDF se čita stranu po stranu; svaka strana predstavlja jednog zaposlenog i sadrži jučerašnji i današnji datum. Program traži zaposlenog u sheet-u `ZAPOSLENI` (`B` ime, `C` department, `D` alias, `E` radno vreme), a zatim upisuje `CHECK IN` i `CHECK OUT` kao tekst u odgovarajuću mesečnu tabelu department sheet-a.

Ako tabela za zaposlenog ili mesec ne postoji, stvara se desno od postojećih tabela koristeći format postojeće tabele kao šablon. Ako PDF nema `CHECK OUT`, postojeća vrednost u Excelu ostaje nepromenjena.

Upis se vrši kroz nativni Microsoft Excel (`pywin32`), pa je za rad potreban instaliran Microsoft Excel. Fajl se snima direktno u izabrani Excel dokument; kod ne poziva operacije za brisanje komentara.

## Isprobavanje

U repozitorijumu se nalaze primer fajlovi (bez pravih ličnih podataka) za brzo testiranje:

- `Evidencija2026.xlsx` — primer Excel evidencije sa jednim izmišljenim zaposlenim (`John Doe`, IT).
- `primer_ulaz.pdf` — primer PDF izveštaja za istog zaposlenog, u formatu koji aplikacija očekuje.

Pokreni aplikaciju, izaberi `Evidencija2026.xlsx` kao Excel fajl i `primer_ulaz.pdf` kao PDF, i pogledaj kako se evidencija automatski upisuje.
