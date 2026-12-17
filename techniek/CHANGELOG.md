# CHANGELOG - regels en uitvoer

Wijzigingen in de bedrijfsregels (CLAUDE.md paragraaf 5) en het Excel-contract (paragraaf 6). Nieuwste bovenaan.

## 15-12-2026 - Geen hyperlinks meer in de Excel

Akkoord gebruiker: 15-12-2026 ("er hoeven in de excel natuurlijk niet echte links komen te staan, als de linkjes in de HTML maar werken").

- De pipeline schrijft geen hyperlinks meer. Alle paden staan als tekst in de kolommen, zoals al het geval was; de Dossierzoeker maakt daar de links van en las de Excel-hyperlinks nooit.
- Controle 6 uit CLAUDE.md paragraaf 9 (aantal hyperlinks per tabblad) vervalt; er zijn nu 7 controles.
- De regel "Links" op Toelichting en het weglaten van links bij grote tabbladen (zie hieronder) vervallen daarmee ook.
- Bronbestanden blijft verdeeld over tabbladen van 55.000 regels, zodat de tabbladnamen gelijk blijven.
- Effect op de testset: geen (de tests vergelijken waarden, geen links).

## 15-12-2026 - Dossierlijst bevroren, bijwerken vanaf de schijf

Akkoord gebruiker: 15-12-2026 ("ik ben akkoord met de aanpak").

Wat verandert:
- De pipeline leest Dossierlijst v7.0.xlsm niet meer (die lijst is van vóór de schijf-tijd). De koppeling uit 5.8 is één keer gemaakt bij de eerste inventarisatie (8-12-2026) en wordt niet opnieuw uitgevoerd.
- Per dossier wordt overgenomen uit de vorige Excel: Omschrijving en Bron omschrijving als die uit de Dossierlijst komen, Regels Dossierlijst, Regels tabblad dossierlijst, Bron Dossierlijst, Opdrachtgevers Dossierlijst; per versie: Opdrachtgever Dossierlijst en Gekoppelde regel(s) Dossierlijst; de aandachtspunten Taxatie zonder bestand, Versienummer Dossierlijst niet op schijf en Versienummer Dossierlijst wijkt af; het hele tabblad Dossierlijst zonder bestand.
- "Niet in Dossierlijst" wordt nog wel berekend: dossier zonder Dossierlijst-regels in de Excel en nummer <= hoogste Dossierlijst-nummer (afgelezen uit de Bron Dossierlijst-verwijzingen).
- Een dossier na het hoogste Dossierlijst-nummer krijgt als Bron Dossierlijst "Na laatste nummer Dossierlijst (NNNNN)" en zijn omschrijving uit de bestandsnaam (5.7).
- Nieuwe versies worden niet aan de Dossierlijst gekoppeld.
- De regels 5.1 t/m 5.7 voor bestanden en versies zijn ongewijzigd.

Excel-contract (paragraaf 6), alleen toevoegingen:
- Toelichting met kolommen Kenmerk en Waarde, met onder meer "Datum scan".
- Tabbladen "Wijzigingen deze run" en "Bestanden deze run".
- Bij te veel links op één tabblad vervallen de links in de laatste linkkolom (Versies: Map bronbestand); het pad blijft als tekst. (Vervallen: zie hierboven, geen hyperlinks meer.)

Effect op de testset (scan 1 naar scan 2, tests/test_bijwerken.py):
- Alles gelijk aan testset/verwacht/scan_2, behalve:
  - dossiers 10111 en 10113: hun Dossierlijst-regels veranderen in scan 2 (de 2 Dossierlijst-wijzigingen); met een bevroren Dossierlijst blijven ze zoals in verwacht/scan_1;
  - tabblad Dossierlijst zonder bestand: blijft gelijk aan verwacht/scan_1.
- Daardoor worden 6 in plaats van 8 dossiers opnieuw doorgerekend.
- testset/verwacht is niet aangepast; de test legt de afwijking vast in de testcode (DL_ALLEEN).
