# Overdracht - Inventarisatie dossierversies en Dossierzoeker

Eigenaar: Ramon Coppens (Valuer, Savills Amsterdam)
Laatst bijgewerkt: 15-12-2026
Status: eerste volledige inventarisatie gedaan (8-12-2026), zoektool werkend (2.3), bijwerktool gebouwd en getest op dummygegevens (15-12-2026), nog niet gedraaid op T:.

Dit document beschrijft wat er is gebouwd, waar de gegevens vandaan komen, welke regels zijn gebruikt, wat er gecontroleerd is, wat de bekende beperkingen zijn en wat de volgende stap is. Het technische ontwerp voor de vervolgstap staat in CLAUDE.md.

---

## 1. Aanleiding en doel

Versiebeheer van taxaties gaat regelmatig mis: versienummers worden overgeslagen, dubbel gebruikt of staan niet in de juiste volgorde, en de Dossierlijst sluit niet altijd aan op wat er op de schijf staat.

Doel:

1. Per dossier vaststellen welke versies er werkelijk zijn, met datum, status en opdrachtgever.
2. Afwijkingen signaleren, met bij elke signalering een controleerbare bron (bestand op de T-schijf of cel in de Dossierlijst).
3. Een zoektool waarmee je op adres of dossiernummer ziet wanneer en hoe vaak een object is getaxeerd.
4. Vervolg: de inventarisatie periodiek bijwerken zonder elke keer alles opnieuw te verwerken (zie paragraaf 9 en CLAUDE.md).

## 2. Opgeleverde onderdelen

| Onderdeel | Bestand | Wat het is |
|---|---|---|
| Inventarisatie | Inventarisatie dossierversies met bronnen.xlsx (op T: als `dossiers.xlsx`, zie 7.2) | Excel met alle dossiers, versies, aandachtspunten en bronbestanden, met paden en celverwijzingen (de versie van 8-12-2026 heeft ook klikbare links; na de eerste bijwerkrun niet meer, zie CHANGELOG.md) |
| Eerdere versie | Inventarisatie dossierversies.xlsx | Eerste versie zonder bronverwijzingen, vervangen door bovenstaande |
| Zoektool | Dossierzoeker.html (in de projectmap) | Losse HTML-pagina die de Excel inleest en doorzoekbaar maakt (versie 2.3, versie 1 in archief/) |
| Bijwerktool | bijwerken.ps1 (in de projectmap), techniek/pipeline/, techniek/tests/ | Scant T:\Dossiers en T:\Archief en werkt dossiers.xlsx bij; vorige versie naar .nieuw\.oud |
| Bijwerken | BIJWERKEN.md (in de projectmap) | Gebruik van de bijwerktool (maandelijks) en hoe de zoeker de nieuwe versie vindt |
| Wijzigingen regels | CHANGELOG.md | Vastgelegde wijzigingen in de regels (Dossierlijst bevroren per 15-12-2026) |
| Overdracht | OVERDRACHT.md | Dit document |
| Instructie voor Claude | CLAUDE.md (in de projectmap) | Context, regels en technisch ontwerp voor verdere ontwikkeling |

Let op: de Python-scripts waarmee de Excel van 8-12-2026 is gemaakt zijn niet bewaard. De regels zijn opnieuw gebouwd in `pipeline/regels.py` en geven op de testset exact de verwachte uitkomst.

## 3. Bronnen

### 3.1 Bestandslijsten van de T-schijf

| Bestand | Schijf | Regels |
|---|---|---|
| rapport_dossiers.csv | T:\Dossiers | 490.305 |
| rapport_archief.csv | T:\Archief | 1.343.845 |

Formaat: scheidingsteken `;`, UTF-8 met BOM, alle velden tussen aanhalingstekens.

Kolommen: Submap, Bestandsnaam, Extensie, Bytes, Grootte, Gewijzigd (yyyy-MM-dd HH:mm), AlleenLezen, RelatiefPad, VolledigPad.

Gecontroleerd: VolledigPad is voor alle 1.834.150 regels gelijk aan `T:\Dossiers\` of `T:\Archief\` plus RelatiefPad.

Er stonden ook HTML-versies van dezelfde lijsten (rapport_dossiers.html, rapport_archief.html); die zijn niet gebruikt.

Niet in de lijsten: auteur, eigenaar, laatst opgeslagen door. Wie iets heeft gemaakt of aangepast is dus nog niet te zien (zie paragraaf 8).

### 3.2 Dossierlijst v7.0.xlsm

| Tabblad | Kopregel | Data vanaf | Regels met numeriek dossiernummer |
|---|---|---|---|
| dossierlijst | rij 3 | rij 4 | 14.020 |
| JOOST | rij 3 | rij 4 | 3.614 |
| DosserlijstArchive | rij 1 | rij 2 | 7.109 |

Kolommen (alle drie de tabbladen): A dossiernummer, B plaats, C adres, D type vastgoed, E wisselend gebruik (niet gebruikt), F opdrachtgever, G waarderingsdatum.

Bijzonderheden:

- JOOST kolom H "Versienummer" bevat 336 echte versienummers. Dit is de enige plek in de Dossierlijst met versienummers.
- dossierlijst kolom AA "Version #" is een formule (`=COUNTIF($A$4:$A$1048576,A4)`) en telt hoe vaak het dossiernummer voorkomt. Het is geen versienummer.
- Het hoogste dossiernummer in de Dossierlijst is 10556. Nieuwere dossiers zijn alleen op basis van de schijf beoordeeld.
- Regels met niet-numerieke nummers zijn overgeslagen, bijvoorbeeld 04324-02, 2648a, 2649a en n.v.t.
- Overige tabbladen (Maps, DefaulSettings, StdAddressCheck, projectlijst, deadfile overig, instructie dossierlijst) zijn niet gebruikt.
- Van de 24.743 regels hebben er 20.913 een waarderingsdatum; daarvan zijn er 17.306 aan een versie op de schijf gekoppeld.

## 4. Inhoud van de Excel

Bestand: Inventarisatie dossierversies met bronnen.xlsx (circa 22,6 MB).

| Tabblad | Regels | Inhoud |
|---|---|---|
| Toelichting | - | Bronnen, methode, controles |
| Dossiers | 12.797 | Eén regel per dossier: gevonden en ontbrekende versies, eerste en laatste datum, Dossierlijst-regels, aandachtspunten, link naar map |
| Versies | 29.709 | Eén regel per dossierversie, opgebouwd als de SharePoint-lijst testdossierversies (LinkTitle, Dossiernummer, Versie, Omschrijving, Datum, Wijziging) plus controle- en bronkolommen |
| Aandachtspunten | 4.634 | Alle signaleringen met Bron 1, Bron 2 en Bron Dossierlijst |
| Verdachte bestanden | 2.388 | Rapporten waarvan de datum niet past bij de versie waaronder ze staan, met de waarschijnlijk juiste versie |
| Dossierlijst zonder bestand | 2.863 | Taxaties uit de Dossierlijst zonder versiebestand met passende datum |
| Bronbestanden 1-3 | 155.641 | Alle gebruikte bestanden met ID, link en volledig pad (verdeeld over drie tabbladen vanwege de Excel-limiet van circa 65.000 hyperlinks per tabblad) |

### 4.1 Bronkolommen op tabblad Versies

| Kolom | Betekenis |
|---|---|
| Bron datum - soort | Rapportdatum in naam definitief rapport, rapportdatum in naam conceptrapport, andere datum in bestandsnaam, of oudste wijzigingsdatum |
| Bron datum - bestand | Link naar het bestand waaruit de datum komt |
| Bron datum - ID | Bestands-ID, terug te vinden op Bronbestanden 1-3 |
| Bron status - ID | Bestand waarop de status is gebaseerd |
| Bron omschrijving | Dossierlijst-cel (bijv. dossierlijst!B1234:C1234) of het bestand waaruit het adres is gehaald |
| Bron opdrachtgever (map) | Map op de schijf waaraan de opdrachtgevernaam is ontleend |
| Gekoppelde regel(s) Dossierlijst | Dossierlijst-regels waarvan de waarderingsdatum bij deze versie past |
| Toelichting wijziging | Waarom de kolom Wijziging deze waarde heeft |

Verwijzingen naar de Dossierlijst zijn tekst in de vorm `tabblad!cel`, bijvoorbeeld `JOOST!H797`. Er is geen klikbare link omdat de locatie van het originele bestand niet bekend was.

### 4.2 Aantallen aandachtspunten (run 8-12-2026)

| Type | Aantal | Betekenis |
|---|---|---|
| Taxatie zonder bestand | 1.665 | Regel in Dossierlijst, wel versies op schijf maar geen met passende datum |
| Versie mogelijk dubbel gebruikt | 1.501 | Onder één versienummer rapporten van meer dan 75 dagen uit elkaar |
| Ontbrekende versie(s) | 904 | Tussenliggende versienummers komen in geen enkele bestandsnaam voor |
| Volgorde klopt niet | 427 | Hogere versie heeft een datum die meer dan 14 dagen vóór de vorige versie ligt |
| Versienummer Dossierlijst wijkt af | 102 | JOOST kolom H noemt een andere versie dan op basis van de datum past |
| Versienummer Dossierlijst niet op schijf | 31 | Versie uit JOOST kolom H komt in geen bestandsnaam voor |
| Niet in Dossierlijst | 4 | Dossiernummer t/m 10556 op schijf maar niet in de Dossierlijst |

Daarnaast: 1.198 Dossierlijst-taxaties van dossiers waarvan helemaal geen bestand met dossiernummer-versie is gevonden.

## 5. Methode (samenvatting)

De volledige regels, inclusief reguliere expressies en drempels, staan in CLAUDE.md paragraaf 5. Hieronder in gewone taal.

1. Bestanden selecteren: pdf, doc(x), xls(x/m) waarvan de naam een dossiernummer met versie bevat, in de vorm 12345-01 of 12345_01.
2. Uitsluiten: BIV- en VES-bestanden (objectcodes van opdrachtgevers), nummers die verder dan 14 tekens in de naam staan, patronen als 01-12345-04 en 12345-01-501, en dossier 00000.
3. Datum uit de bestandsnaam halen (bijv. "dd 15-03-2024" of "2022_10_01"). Een datum die meer dan 400 dagen na de wijzigingsdatum ligt of vóór 2005 valt, wordt genegeerd.
4. Soort bepalen uit de naam: Concept (DRAFT, CONCEPT), Definitief (DEFINITIEF, FINAL, RAPPORT DD, SIGNED, GETEKEND), Berekening (Excel), anders Rapport/overig.
5. Opdrachtgever afleiden uit de map waarin het bestand staat.
6. Per versie de concept- en definitieve rapporten op datum groeperen. Liggen data meer dan 75 dagen uit elkaar, dan is dat een ander taxatiemoment. De grootste groep is de hoofdperiode van de versie; de rest wordt als verdacht gemarkeerd.
7. Versiedatum: laatste definitieve rapportdatum in de hoofdperiode, anders laatste concept, anders andere datum in de naam, anders oudste wijzigingsdatum.
8. Dossierlijst-regels koppelen aan de versie met de dichtstbijzijnde datum, binnen 30 dagen vóór tot 150 dagen ná de waarderingsdatum.
9. Kolom Wijziging afleiden: eerste versie, andere opdrachtgever, herwaardering (meer dan 60 dagen na vorige versie) of heruitgifte/correctie.

In de zoektool geldt daarnaast: versies en Dossierlijst-regels binnen 60 dagen van elkaar bij dezelfde opdrachtgever tellen als één taxatiemoment.

## 6. Uitgevoerde controles

- Alle 63.296 verwijzingen naar Dossierlijst-cellen zijn teruggelezen in het originele bestand. In kolom A van de genoemde rij staat in alle gevallen het juiste dossiernummer.
- Voor alle 29.709 versies is gecontroleerd dat het bronbestand bij hetzelfde dossier en dezelfde versie hoort en dat de datum exact overeenkomt met de bestandsnaam of de wijzigingsdatum.
- Voor alle verdachte bestanden en aandachtspunten is gecontroleerd dat de genoemde bestanden bij het juiste dossier horen.
- De links in de opgeslagen Excel zijn in het bestand zelf gecontroleerd (aantal en opbouw).

Wat niet gecontroleerd kon worden: de inhoud van de rapporten zelf. Alle signaleringen zijn gebaseerd op bestandsnamen, mappen en wijzigingsdata en moeten per dossier worden bevestigd.

## 7. Dossierzoeker.html

### 7.1 Wat het doet

- Leest de tabbladen Dossiers, Versies, Dossierlijst zonder bestand en Aandachtspunten uit de Excel.
- Zoeken op woorden uit adres, plaats of opdrachtgever, of op dossiernummer (bijv. 8320 of 08320-03). Een los getal van 3 tot 5 cijfers wordt altijd als dossiernummer gelezen.
- Huisnummers moeten exact kloppen. Dossiers met de zoekterm in het adres staan bovenaan.
- Per dossier: taxatiemomenten, alle versies met datum, status, opdrachtgever, bronbestand (link en knop Kopieer pad), gekoppelde Dossierlijst-regels, aandachtspunten.
- Getest met 13.000 dossiers en 26.000 versies: inlezen circa 3 seconden, zoeken binnen een halve seconde.

### 7.2 Gegevens laden (versie 2.2, 15-12-2026)

De zoeker werkt altijd met één vast bestand, net als Prognose. De Excel staat op `T:\Secretariaat\Team Assistants\Werkplanning & dossierlijst\.nieuw\dossiers.xlsx`. Het pad staat bovenin Dossierzoeker.html, in de regel `<meta name="dossierzoeker-bestand" ...>`.

1. Inventarisatie openen. De knop kopieert het pad en opent het kiesvenster; druk Ctrl+V en Enter.
2. Opgeslagen gegevens. De browser bewaart de gegevens (IndexedDB). Bij een volgend bezoek start de zoeker daar direct mee en toont hij de stand van de Excel. Kies je hetzelfde, ongewijzigde bestand nog eens, dan wordt het niet opnieuw ingelezen.

Onder de zoekbalk staat de stand van de Excel (de opslagdatum uit het bestand). Is die ouder dan 14 dagen, dan verschijnt een oranje label. Op echte omvang (dummy met 12.760 dossiers, 19 MB) duurt inlezen circa 1,6 seconde.

### 7.3 Bijwerken

Hoe de Excel over tijd wordt bijgewerkt (handmatig, of met PowerShell als geplande taak) en waar hij komt te staan: zie BIJWERKEN.md. SharePoint is niet nodig; de zoeker is een losse HTML-pagina.

Huisstijl: de zoeker is gebouwd op het sjabloon in `..\sharepoint\basis\sjabloon.html`, net als de andere sites.

### 7.4 Contract tussen Excel en tool

De tool leest op tabbladnaam en kolomkop. Wijzig deze niet zonder ook de tool aan te passen (constante USED in het script):

- Dossiers: Dossiernummer, Omschrijving, Bron omschrijving, Opdrachtgever (laatste), Opdrachtgevers Dossierlijst, Ontbrekende versies, Regels Dossierlijst, Bron Dossierlijst, Map laatste versie
- Versies: Dossiernummer, Versie, LinkTitle, Datum, Wijziging, Status, Opdrachtgever (map), Opdrachtgever Dossierlijst, Rapportdata hoofdperiode, Signalering, Bron datum - soort, Bron datum - bestand, Bron datum - ID, Gekoppelde regel(s) Dossierlijst, Map bronbestand, Volledig pad bron datum, Omschrijving, Toelichting wijziging
- Dossierlijst zonder bestand: Dossiernummer, Omschrijving, Opdrachtgever, Waarderingsdatum, Reden, Bron Dossierlijst
- Aandachtspunten: Dossiernummer, Type, Toelichting, Bron 1 - bestand, Bron 1 - ID, Bron 2 - bestand, Bron 2 - ID, Bron Dossierlijst

Datums mogen als Excel-datum of als tekst dd-mm-jjjj staan. Na een wijziging van de structuur: verhoog `cacheVersie` in CONFIG, zodat oude opgeslagen gegevens niet meer worden gebruikt.

## 8. Bekende beperkingen

1. Auteur en wijzigingen: niet beschikbaar in de bestandslijsten. Een PowerShell-script dat auteur, laatst opgeslagen door en Windows-eigenaar ophaalt staat in CLAUDE.md bijlage A. Pdf's bevatten meestal geen bruikbare auteur, de Windows-eigenaar is vaak een beheeraccount, en een echte wijzigingsgeschiedenis bestaat alleen als IT auditing op de server heeft aangezet.
2. Reviewers in bestandsnamen: circa 5.800 bestanden bevatten opmerkingen als "met opm Kees", "opm PK" of "review GVU". Dit is nog niet uitgewerkt. Let op dat een simpele zoekterm "review" ook PREVIEW raakt.
3. PREVIEW-bestanden worden nu niet als concept herkend en vallen onder Rapport/overig.
4. Bestands-ID's (B000001 enz.) zijn volgnummers van deze run en niet stabiel. Bij een nieuwe run krijgt hetzelfde bestand een ander ID. Voor de bijwerkbare versie moet dit een vaste sleutel worden (zie CLAUDE.md).
5. Links naar de T-schijf werken alleen op een computer waarop T: is gekoppeld. Vanuit een webpagina openen Edge en Chrome geen file://-links; een klik op een bestandsnaam kopieert daarom het pad (plakken in de Verkenner). Paden langer dan 255 tekens (954 in T:\Dossiers, 3.574 in T:\Archief) opent Windows soms niet.
6. Kolom Wijziging en Waarschijnlijk hoort bij zijn afgeleid, niet vastgelegd.
7. Opdrachtgever uit de map is soms een tussenmap (bijv. kwartaalmap) in plaats van de echte opdrachtgever.
8. Dossierlijst v7.0 loopt t/m 10556; voor latere dossiers is er geen vergelijking met de Dossierlijst.

## 9. SharePoint-lijst (alternatief of aanvulling)

Een lijst met 30.000 regels werkt prima in SharePoint (limiet 30 miljoen items). Aandachtspunten:

- Lijstweergavedrempel: 5.000 items per weergave of query. Zet vóór het vullen indexen op Dossiernummer, Datum en Status en laat elke weergave eerst filteren op een geïndexeerde kolom.
- Importeren vanuit Excel via Lists gaat tot 5.000 rijen. Voor 30.000 regels: Power Automate of PnP PowerShell in delen.
- Gebruik tekst met meerdere regels voor paden, Signalering en Gekoppelde regel(s) Dossierlijst (enkele regel tekst is maximaal 255 tekens).
- Bronbestanden (155.000 regels) niet in de lijst zetten; die horen in de Excel of database.

## 10. Bijwerkbare inventarisatie (gebouwd 15-12-2026)

Wens van de gebruiker: de Excel periodiek (maandelijks) bijwerken met nieuwe bestanden op de schijf, zonder de Dossierlijst v7.0.xlsm opnieuw te gebruiken.

Gebouwd:

1. `bijwerken.ps1` scant T:\Dossiers en T:\Archief met het bestaande `Map inventariseren.ps1` (alleen lezen).
2. `pipeline\bijwerken.py` vergelijkt de scan met het tabblad Bronbestanden van de huidige `dossiers.xlsx`: nieuw, gewijzigd, verdwenen, verplaatst (bijv. van Dossiers naar Archief).
3. Alleen dossiers met zo'n bestand worden opnieuw doorgerekend, met dezelfde regels (paragraaf 5). De rest wordt overgenomen.
4. De Dossierlijst-gegevens blijven zoals op 8-12-2026 (CHANGELOG.md).
5. Nieuwe tabbladen Wijzigingen deze run en Bestanden deze run; de datum van de scan staat op Toelichting en in de zoeker.
6. 7 controles; een mislukte controle = niets vervangen. Vorige Excel naar `.nieuw\.oud` met de datum in de naam.

Getest (alleen dummygegevens):
- 9 automatische tests (regels, scan 1 naar scan 2, geen wijziging, alles opnieuw, oude ID's, verplaatsing naar archief, onvolledige scan, Excel op slot): allemaal geslaagd.
- Volledige run van `bijwerken.ps1` op een nagebouwde schijf met 3.043 lege dummybestanden: 7 nieuw, 2 gewijzigd, 2 verdwenen, alle controles OK, vorige versie in `.oud`.
- Echte omvang (1,78 miljoen regels scan): 4,5 minuut na de scan, 1,4 GB geheugen.

Niet gebouwd (uit het oorspronkelijke ontwerp in CLAUDE.md paragraaf 7): SQLite-database, auteur en eigenaar uitlezen, handmatige beoordelingen.

Gebruik: BIJWERKEN.md.

## 11. Openstaande vragen

1. Opgelost 15-12-2026: de Excel staat op `T:\Secretariaat\Team Assistants\Werkplanning & dossierlijst\.nieuw\dossiers.xlsx`; jullie mogen daar wegschrijven, Claude komt niet op T:.
2. Opgelost 15-12-2026: openpyxl mag.
3. Opgelost 15-12-2026: maandelijks, met de hand (`bijwerken.ps1`). Een geplande taak kan later (BIJWERKEN.md paragraaf 8).
4. Is IT-auditing op T:\Dossiers en T:\Archief beschikbaar voor wie-heeft-gewijzigd?
5. Wie beoordeelt de aandachtspunten en waar worden de uitkomsten vastgelegd (Excel-tabblad of SharePoint-lijst)?
6. Moet de SharePoint-lijst testdossierversies uiteindelijk uit de database worden gevuld?
