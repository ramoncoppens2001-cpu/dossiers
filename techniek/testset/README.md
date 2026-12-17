# Testset Dossierversies (DUMMY)

Alle gegevens in deze map zijn verzonnen: adressen, opdrachtgevers, personen, dossiernummers en paden. Er zit geen echte klant- of objectinformatie in. De structuur is wel exact gelijk aan de echte bestanden, zodat code die hierop werkt ook op de echte gegevens werkt.

Lees eerst CLAUDE.md. Deze README beschrijft alleen de testset.

## Inhoud

```
testset/
  CLAUDE.md                               projectinstructie (geanonimiseerd)
  README.md                               dit bestand
  invoer/
    scan_1/                               stand 01-12-2026
      rapport_dossiers.csv                bestandslijst T:\Dossiers (zelfde formaat als echt)
      rapport_archief.csv                 bestandslijst T:\Archief
      Dossierlijst v7.0 DUMMY.xlsx        zelfde tabbladen, rijen en kolommen als Dossierlijst v7.0.xlsm
    scan_2/                               stand 08-12-2026, met wijzigingen
      rapport_dossiers.csv
      rapport_archief.csv
      Dossierlijst v7.1 DUMMY.xlsx
  verwacht/
    scenarios.json                        geplante testgevallen met verwachte uitkomst
    scan_1/  en  scan_2/
      Inventarisatie dossierversies met bronnen DUMMY scan N.xlsx   verwachte Excel volgens het contract
      dossiers.csv, versies.csv, aandachtspunten.csv, verdachte_bestanden.csv,
      dossierlijst_zonder_bestand.csv, bronbestanden.csv, dossierlijst_overgeslagen.csv
    wijzigingen_scan_1_naar_2/
      bestanden.csv                       nieuw / gewijzigd / verwijderd, met file_id
      dossierlijst_regels.csv             gewijzigde en nieuwe Dossierlijst-regels
      vuile_dossiers.csv                  dossiers die opnieuw berekend moeten worden
      versies.csv                         verwachte verschillen per versie
      aandachtspunten.csv                 opgeloste en nieuwe aandachtspunten
    referentie/referentie.py              implementatie waarmee de verwachte uitkomst is gemaakt
  tests/
    test_regels_bestandsnamen.csv         bestandsnaam -> dossier, versie, datum, soort, uitgesloten
    test_regels_paden.csv                 relatief pad -> jaarmap, opdrachtgever
  generator/
    maak_testset.py                       maakt invoer/ en scenarios.json opnieuw (deterministisch)
```

## Kenmerken invoer

- Bestandslijsten: `;`, UTF-8 met BOM, alle velden tussen aanhalingstekens, regeleinde CRLF. Kolommen Submap, Bestandsnaam, Extensie, Bytes, Grootte, Gewijzigd, AlleenLezen, RelatiefPad, VolledigPad.
- Scan 1: 3.038 bestanden, waarvan 2.438 meetellen als versiebestand. De rest is ruis (foto's, huurlijsten, PO_RAPPORT-bestanden, .msg, Thumbs.db, DfsrPrivate, handtekeningen) en uitgesloten patronen.
- Dossierlijst: tabbladen in dezelfde volgorde als het origineel. dossierlijst en JOOST hebben kopregel 3, DosserlijstArchive kopregel 1. Kolom A t/m G zoals het origineel, JOOST kolom H = Versienummer.
- Verschil met het origineel: kolom AA "Version #" bevat in de dummy een vaste waarde (het aantal), geen formule. Dat is gelijk aan wat je krijgt als je het origineel met data_only leest. Het bestand is .xlsx in plaats van .xlsm (geen macro's).
- Hoogste dossiernummer in de dummy-Dossierlijst: 20400. Dossier 20450 en 20451 liggen daarboven.
- Dossiernummers in kolom A komen voor als geheel getal, als kommagetal (JOOST, bijv. 10115.0), als tekst met voorloopnul ("01023") en als niet-numerieke tekst die moet worden overgeslagen.

## Verwachte aantallen

| | Scan 1 | Scan 2 |
|---|---|---|
| Versiebestanden | 2.438 | 2.443 |
| Versies | 700 | 702 |
| Dossiers (incl. alleen Dossierlijst) | 318 | 319 |
| Aandachtspunten | 11 | 8 |
| Verdachte bestanden | 3 | 1 |
| Overgeslagen Dossierlijst-waarden | 4 | 4 |

## Geplante scenario's

Volledige details in verwacht/scenarios.json.

| ID | Dossier | Wat wordt getest | Verwacht scan 1 | Verwacht scan 2 |
|---|---|---|---|---|
| S01 | 10101 | Schoon dossier, twee taxaties | versies: [1, 2]; ontbrekend: ; aandachtspunten: []; status: {'1': 'Definitief', '2': 'Definitief'}; datum: {'1': '2023-03-14', '2': '2024-03-19'}; wijziging: {'2': 'Herwaardering'} | versies: [1, 2, 3]; status: {'3': 'Concept'}; aandachtspunten: [] |
| S02 | 10102 | Versie 03 ontbreekt op de schijf | versies: [1, 2, 4]; ontbrekend: 03; aandachtspunten_bevat: ['Ontbrekende versie(s)'] | - |
| S03 | 10103 | Hogere versie met oudere datum | aandachtspunten_bevat: ['Volgorde klopt niet']; signalering_bevat: {'3': 'Ouder dan v02'} | - |
| S04 | 10104 | Versie 02 bevat ook rapporten van het taxatiemoment van versie 03 | aandachtspunten_bevat: ['Versie mogelijk dubbel gebruikt']; verdacht: {'10104-02': '10104-03'}; datum: {'2': '2023-01-17'} | aandachtspunten: [] |
| S05 | 10105 | Afwijkend rapport onder v01 zonder bestaande versie met passende datum | aandachtspunten_bevat: ['Versie mogelijk dubbel gebruikt']; verdacht: {'10105-01': 'Geen bestaande versie'} | - |
| S06 | 10106 | Tweede versie voor andere opdrachtgever | wijziging: {'2': 'Andere opdrachtgever (Belegger Zeta B.V)'}; aandachtspunten: [] | - |
| S07 | 10107 | Correctie twee dagen na eerste uitgifte | wijziging: {'2': 'Heruitgifte / correctie binnen zelfde periode'}; signalering_bevat: {'2': 'Zelfde datum als v01'} | - |
| S08 | 10108 | Alleen versie 03 aanwezig | versies: [3]; ontbrekend: 01, 02; wijziging: {'3': 'Eerste gevonden versie (v01-v02 niet gevonden)'} | - |
| S09 | 10109 | Alleen Excel-berekeningen, geen rapport | status: {'1': 'Alleen berekening'}; datum: {'1': '2025-07-10'}; datum_bron: {'1': 'Oudste wijzigingsdatum bestand (geen datum in naam)'} | - |
| S10 | 10110 | Pdf zonder status- of datumwoord | status: {'1': 'Rapport (status onbekend)'}; datum: {'1': '2024-10-02'} | datum: {'1': '2024-10-03'} |
| S11 | 10111 | Waarderingsdatum 30-06-2024 heeft geen versiebestand | aandachtspunten_bevat: ['Taxatie zonder bestand'] | aandachtspunten: [] |
| S12 | 10112 | Staat in Dossierlijst, geen bestanden op schijf | dossierlijst_zonder_bestand: 2; versies: [] | - |
| S13 | 10113 | Dossiernummer ontbreekt in de Dossierlijst | aandachtspunten_bevat: ['Niet in Dossierlijst']; omschrijving_bron: bestandsnaam | aandachtspunten: [] |
| S27 | 20451 | Nieuw dossier in scan 2 (concept, na laatste Dossierlijstnummer) | - | versies: [1]; status: {'1': 'Concept'}; aandachtspunten: [] |
| S14 | 20450 | Nummer hoger dan de Dossierlijst, geen aandachtspunt | aandachtspunten: [] | - |
| S15 | 10115 | JOOST H noemt v02 bij waarderingsdatum die bij v01 hoort | aandachtspunten_bevat: ['Versienummer Dossierlijst wijkt af'] | - |
| S16 | 10116 | JOOST H noemt v05, die niet op schijf staat | aandachtspunten_bevat: ['Versienummer Dossierlijst niet op schijf'] | - |
| S17 | 10117 | Uitgesloten patronen (BIV, VES, -nnnnn-, -501, positie > 14, spatie, 00000, jpg) | versies: [1]; aandachtspunten: [] | - |
| S18 | 10118 | Datumvarianten in bestandsnamen | datum: {'1': '2022-04-01', '2': '2022-06-15', '3': '2022-09-01', '4': '2022-11-02', '5': '2022-12-05'} | - |
| S19 | 10119 | PREVIEW valt onder Rapport/overig; reviewer-initialen in naam | status: {'1': 'Concept'} | - |
| S20 | - | Niet-numerieke dossiernummers worden overgeslagen; tekst "01023" wordt 01023; #N/A-datum telt niet | overgeslagen: ['10120-02', '10121a', 'n.v.t.', '285.590964852404'] | - |
| S21 | 10123 | Bestanden op T:\Dossiers en T:\Archief, kopie onder XXX Oud | versies: [1, 2]; aandachtspunten: [] | - |
| S22 | 10124 | Pad langer dan 255 tekens met #, % en & | versies: [1]; pad_langer_dan_255: True | - |
| S23 | 10125 | Opdrachtgever is een (verzonnen) particulier | versies: [1] | - |
| S24 | 10126 | Opdrachtgever onder tussenmappen | opdrachtgever: {'1': 'Belegger Zeta B.V'} | - |
| S25 | 10127 | Extensies in hoofdletters worden meegenomen | status: {'1': 'Definitief'} | - |
| S26 | 10128 | Scan 1: v02 concept. Scan 2: definitief toegevoegd | status: {'2': 'Concept'} | status: {'2': 'Definitief'}; datum: {'2': '2026-12-03'} |

## Hoe Claude Code de testset gebruikt

1. Unit-tests: elke regel in tests/test_regels_bestandsnamen.csv en tests/test_regels_paden.csv moet exact dezelfde uitkomst geven.
2. Volledige run op invoer/scan_1. Vergelijk de eigen uitvoer met verwacht/scan_1 op sleutel, niet op volgorde:
   - versies op LinkTitle, dossiers op Dossiernummer, bronbestanden op ID;
   - aandachtspunten op (Dossiernummer, Type, Toelichting);
   - verdachte bestanden op Bestand - ID;
   - dossierlijst zonder bestand op (Dossiernummer, Waarderingsdatum, Opdrachtgever).
   Datums in de CSV's zijn ISO (jjjj-mm-dd, Gewijzigd als jjjj-mm-dd uu:mm).
3. Scenario-test: loop verwacht/scenarios.json door en controleer elke verwachting.
4. Incrementele run: start met de database van scan 1, verwerk daarna invoer/scan_2 incrementeel. Controleer:
   - de gedetecteerde bestandswijzigingen = verwacht/wijzigingen_scan_1_naar_2/bestanden.csv (11 bestanden, waarvan één alleen een nieuwe wijzigingsdatum heeft);
   - de gedetecteerde Dossierlijst-wijzigingen = dossierlijst_regels.csv;
   - de herberekende dossiers = vuile_dossiers.csv (8 dossiers, niet meer);
   - de uitkomst na de incrementele run = verwacht/scan_2 (exact, op sleutel);
   - een volledige run op scan_2 geeft hetzelfde als de incrementele run.
5. Zoektool: laad de verwachte Excel in Dossierzoeker.html en zoek op bijv. "Fictieweg 12", "10104" en "Bank Alfa".

Acceptatie: alle vergelijkingen 0 verschillen. Bij een verschil eerst nagaan of de eigen code of de regel in CLAUDE.md onduidelijk is. verwacht/referentie/referentie.py mag gebruikt worden om een verschil te verklaren, niet als basis voor de pipeline. Een regel aanpassen kan alleen na akkoord van de gebruiker, met nieuwe verwachte uitkomsten.

## Opnieuw genereren

```
python generator/maak_testset.py              standaard 250 extra willekeurige dossiers
python generator/maak_testset.py --extra 5000 grotere set voor snelheidstests
```

Let op: de generator maakt alleen invoer/ en verwacht/scenarios.json. De verwachte CSV's en Excel in verwacht/scan_N horen bij de standaardset (250). Bij een andere omvang zijn alleen de scenario-verwachtingen en de onderlinge vergelijking volledige run = incrementele run bruikbaar.
