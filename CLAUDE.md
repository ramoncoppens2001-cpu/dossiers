# CLAUDE.md - Dossierversies taxaties

Projectinstructie voor Claude Code. Deze versie bevat geen echte klant-, object- of persoonsgegevens. Alle voorbeelden komen uit de dummy-testset (zie paragraaf 11 en techniek/testset/README.md).

---

## 1. Gebruiker en werkwijze

- Gebruiker: taxateur bij een Nederlands taxatiekantoor, residentieel en gemengd vastgoed.
- Taal: communiceer in het Nederlands. Code-commentaar mag Nederlands of Engels, maar wees consequent per bestand.
- Toon: direct, zakelijk, geen opvulling. Als een vraag vaag is, zeg dat en vraag door.
- Opmaak in teksten voor de gebruiker: geen vet, geen lange streepjes (gebruik een gewoon "-").
- Traceerbaarheid is het belangrijkste. Elke afgeleide waarde moet terug te voeren zijn op een bestand (pad) of een cel in de Dossierlijst. Scheid altijd wat in de bron staat van wat berekend of afgeleid is.
- Niets verzinnen. Ontbreekt informatie, meld dat dan expliciet. Voeg geen velden, kolommen of aannames toe waar niet om is gevraagd.
- Bij gerichte correcties alleen het gevraagde aanpassen. Bestaande opmaak en structuur van Excel-bestanden behouden tenzij anders gevraagd.
- Controleer na elke run zelf de uitkomst (paragraaf 9) en rapporteer de controles met aantallen.
- Lever bruikbare resultaten op: complete scripts, kant-en-klare bestanden, korte instructie waar en hoe te gebruiken.

## 2. Omgeving en beperkingen

- Windows-werklaptop, PowerShell beschikbaar.
- Python: nog te bevestigen of pip-installaties zijn toegestaan. Ontwerp zo dat de kern draait met alleen de standaardbibliotheek (sqlite3, csv, zipfile, xml, hashlib, re, datetime). openpyxl alleen voor lezen van de Dossierlijst en schrijven van de Excel; als openpyxl niet mag, val terug op CSV-export plus Power Query in Excel (en lees de Dossierlijst via zipfile + XML).
- Git is beschikbaar, de GitHub CLI niet (niet toegestaan).
- Echte gegevens staan op netwerkschijf T: (T:\Dossiers en T:\Archief), samen circa 1,8 miljoen bestanden.
- Publicatie: de Excel staat op `T:\Secretariaat\Team Assistants\Werkplanning & dossierlijst\.nieuw\dossiers.xlsx` (besloten 15-12-2026). SharePoint is niet nodig. De pipeline mag daar wegschrijven als de gebruiker hem draait; dat is de enige uitzondering op het alleen-lezen in paragraaf 10.
- Claude komt nooit op T: (niet lezen, niet schrijven, geen paden openen of scannen). Alles wat T: raakt, draait de gebruiker zelf.
- Echte gegevens zijn vertrouwelijk. Ontwikkel en test uitsluitend op de dummy-testset. Vraag nooit om echte bestandslijsten, de echte Dossierlijst of de echte Excel. De gebruiker draait de scripts zelf lokaal op de echte gegevens.

## 3. Huidige onderdelen

Mapindeling (opgeruimd 15-12-2026): bovenin alleen wat de gebruiker gebruikt, de rest onder `techniek/`. Houd dat zo; zet geen hulp- of testbestanden bovenin.

```
dossiers/
  bijwerken.ps1          starten van het bijwerken (dit draait de gebruiker)
  BIJWERKEN.md           handleiding bijwerken
  Dossierzoeker.html     de zoeker
  CLAUDE.md
  techniek/
    pipeline/            bijwerken.py, regels.py, excel.py
    tests/               python -m unittest discover -s tests (vanuit techniek/)
    testset/             dummy-testset (paragraaf 11)
    archief/             vorige versies van de zoeker
    OVERDRACHT.md, CHANGELOG.md
    _test/               tijdelijk, door de tests gemaakt; mag weg
```

| Onderdeel | Status |
|---|---|
| Eerste inventarisatie (Excel) | Eenmalig gemaakt op echte gegevens. Scripts niet bewaard; opnieuw te bouwen volgens paragraaf 5. |
| Dossierzoeker.html | Werkend, versie 3.0 (17-12-2026), in de projectmap zelf. Losse HTML in de stijl van de Portefeuille Tool, altijd één vast bestand (zie paragraaf 8). Vorige versie in techniek/archief/. Bijwerken van de Excel: BIJWERKEN.md. |
| Bijwerkbare pipeline | Gebouwd 15-12-2026: `bijwerken.ps1` (start, scan) en `techniek/pipeline/` (bijwerken.py, regels.py, excel.py), tests in `techniek/tests/`. Werkt de bestaande dossiers.xlsx bij; zie 7.0 voor wat afwijkt van het oorspronkelijke ontwerp en BIJWERKEN.md voor het gebruik. Nog niet op echte gegevens gedraaid. |
| Testset | Aanwezig, zie paragraaf 11 en README.md. |

## 4. Bronnen en formaten

### 4.1 Bestandslijst

CSV, scheidingsteken `;`, UTF-8 met BOM, velden tussen aanhalingstekens.
Kolommen: Submap, Bestandsnaam, Extensie, Bytes, Grootte, Gewijzigd (yyyy-MM-dd HH:mm), AlleenLezen, RelatiefPad, VolledigPad.
VolledigPad = `T:\Dossiers\` of `T:\Archief\` + RelatiefPad.

### 4.2 Dossierlijst

Echte bestand: Dossierlijst v7.0.xlsm. Dummy: invoer/scan_N/Dossierlijst v7.x DUMMY.xlsx.

| Tabblad | Kopregel | Data vanaf |
|---|---|---|
| dossierlijst | 3 | 4 |
| JOOST | 3 | 4 |
| DosserlijstArchive | 1 | 2 |

Kolommen: A dossiernummer, B plaats, C adres, D type vastgoed, E niet gebruiken, F opdrachtgever, G waarderingsdatum.
JOOST kolom H = Versienummer (echte versienummers, alleen gevuld als getal).
dossierlijst kolom AA "Version #" = `COUNTIF` op het dossiernummer. Geen versienummer, nooit als versie gebruiken.
Lees met `data_only=True` (gecachte waarden).
Dossiernummer normaliseren: `str(waarde).strip()` moet volledig matchen op `^(\d+)(\.0)?$`; neem groep 1 en vul links aan tot 5 cijfers. Andere waarden (bijv. `10120-02`, `10121a`, `n.v.t.`, kommagetallen) overslaan en apart rapporteren met tabblad, rij en waarde.
Waarderingsdatum telt alleen als de cel een echte datum is; tekst als `#N/A` of `n.v.t.` = geen datum.
Hoogste dossiernummer: het maximum van alle genormaliseerde nummers (dummy: 20400).

Sinds 15-12-2026 bevroren (techniek/CHANGELOG.md): de pipeline leest de Dossierlijst niet meer. Wat er bij de eerste inventarisatie (8-12-2026) uit kwam, staat in dossiers.xlsx en wordt overgenomen; het hoogste dossiernummer leest de pipeline af uit de Bron Dossierlijst-verwijzingen in die Excel. Deze paragraaf beschrijft het formaat voor als de Dossierlijst ooit opnieuw moet worden ingelezen.

Verwijsformaat naar cellen: `tabblad!kolomrij`, bijv. `dossierlijst!A18`, `JOOST!H5`, `dossierlijst!B18:C18`.

## 5. Bedrijfsregels (canoniek)

Wijzig deze regels niet stilzwijgend. Bij een aanpassing: vastleggen in techniek/CHANGELOG.md, effect op de testset rapporteren en de verwachte uitkomsten laten bijwerken na akkoord.

### 5.1 Bestandsselectie

- Extensies (lowercase vergeleken): .pdf .docx .doc .xlsx .xlsm .xls
- Dossiernummer en versie: eerste match in Bestandsnaam van
  `(?<![\d.])(\d{5})\s?[-_]\s?(\d{2})(?![\d])`
  groep 1 = dossiernummer, groep 2 = versie als geheel getal.
- Uitsluiten als:
  - het teken direct vóór de match een `-` is (bijv. `01-10117-04`);
  - de naam begint met `BIV` of `VES` als los woord (`(?i)^(BIV|VES)\b`): objectcodes van opdrachtgevers;
  - de naam `\d{5}[-_]\d{2}[-_]\d` bevat (bijv. `10117-05-501`);
  - de match op positie > 14 begint (0-gebaseerd);
  - dossiernummer 00000 of versie 00.

### 5.2 Datum uit bestandsnaam

Probeer in deze volgorde; een patroon dat matcht maar een ongeldige datum geeft (bijv. 31-02-2022) telt als geen treffer en dan wordt het volgende patroon geprobeerd:

1. `(?<!\d)(\d{1,2})[-.](\d{1,2})[-.](20\d{2})(?!\d)` als dag-maand-jaar
2. `(?<!\d)(20\d{2})[-_.](\d{2})[-_.](\d{2})(?!\d)` als jaar-maand-dag
3. `^(\d{2})(\d{2})(\d{2})\s` aan het begin als jjmmdd (2000+jj)

De gevonden datum vervalt als die meer dan 400 dagen na de datum van Gewijzigd ligt of vóór 1-1-2005.

### 5.3 Soort

Op Bestandsnaam in hoofdletters, eerste die past:

1. bevat `DRAFT` of `CONCEPT` -> Concept
2. bevat `DEFINITIEF`, `FINAL`, `_RAPPORT_DD`, `RAPPORT DD`, `SIGNED` of `GETEKEND` -> Definitief
3. extensie .xls/.xlsx/.xlsm -> Berekening
4. anders -> Rapport/overig

`PREVIEW` valt bewust onder Rapport/overig (scenario S19). Voorstel om dit als Concept te behandelen alleen na akkoord.

### 5.4 Opdrachtgever en jaarmap

Split RelatiefPad op `\`. Jaarmap = eerste segment als dat volledig `20\d\d` is, anders leeg. Opdrachtgever: begin bij index 1 en sla segmenten over die matchen op `^(0\d\.|Nieuwe map|\d{4}$)`, zolang de index kleiner is dan (aantal segmenten - 1). Het eerstvolgende segment is de opdrachtgever; is dat het bestandsnaamsegment, dan leeg. De waarden `Berekeningen` en `Rapporten` gelden niet als opdrachtgever.

### 5.5 Adres uit bestandsnaam

Alleen gebruikt als de Dossierlijst geen omschrijving heeft. Extensie weg, alles tot en met het eerste dossiernummer-versie weg, afkappen bij de eerste van: DRAFT, CONCEPT, DEFINITIEF, FINAL, `_RAPPORT`, `\bRAPPORT\b`, `\bd\.?d\.?\b`, `\bdd\b`, `\(\d`, `v\d\b` (hoofdletterongevoelig). Underscores worden spaties, trimmen op ` -_,.`. Alleen gebruiken als lengte >= 6 en er minstens 3 letters achter elkaar in staan.

### 5.6 Per dossierversie

- Sorteer de bestanden van een versie op (Gewijzigd, VolledigPad).
- Neem de bestanden met soort Concept of Definitief én een datum in de naam, sorteer op (datum, Gewijzigd, VolledigPad).
- Groepeer: een nieuwe groep begint als het verschil met het vorige bestand meer dan 75 dagen is.
- Hoofdperiode = grootste groep; bij gelijke grootte de eerste. Bestanden in andere groepen zijn verdacht.
- Datum versie en bron (maximum steeds op (datum, Gewijzigd, VolledigPad)):
  1. laatste Definitief in hoofdperiode -> "Rapportdatum in naam definitief rapport"
  2. anders laatste Concept in hoofdperiode -> "Rapportdatum in naam conceptrapport"
  3. anders laatste datum in naam van enig bestand -> "Datum in bestandsnaam (geen concept/definitief)"
  4. anders datumdeel van het bestand met de oudste (Gewijzigd, VolledigPad) -> "Oudste wijzigingsdatum bestand (geen datum in naam)"
- Status en statusbestand:
  - Definitief als de hoofdperiode een Definitief bevat (bestand = bron datum);
  - anders Concept als er een hoofdperiode is (bestand = bron datum);
  - anders Definitief als er een Definitief-bestand is (bestand = laatste Definitief in sorteervolgorde);
  - anders Concept als er een Concept-bestand is (laatste Concept);
  - anders "Alleen berekening" als alle bestanden Berekening zijn (laatste bestand);
  - anders "Rapport (status onbekend)" (laatste Rapport/overig).
- Opdrachtgever versie: meest voorkomende opdrachtgever over de bestanden; bij gelijke telling de opdrachtgever die als eerste voorkomt in de sorteervolgorde.
- Adres versie: idem voor het adres uit de bestandsnaam.

### 5.7 Per dossier

- Ontbrekende versies: alle v in 1..max(versie)-1 die niet voorkomen. Bron 1 = bron datum van de laatste versie vóór het eerste gat (leeg als die er niet is), Bron 2 = bron datum van de eerste versie na het eerste gat.
- Volgorde klopt niet: datum versie < datum vorige gevonden versie - 14 dagen. Signalering "Ouder dan vNN".
- Versie mogelijk dubbel gebruikt: versie heeft meer dan één datumgroep.
- Wijziging (eerste die past):
  - eerste gevonden versie: "Eerste versie" als versie 1, anders "Eerste gevonden versie (v01-vNN niet gevonden)";
  - beide opdrachtgevers gevuld en verschillend: "Andere opdrachtgever (naam)";
  - meer dan 60 dagen na vorige versie: "Herwaardering";
  - anders: "Heruitgifte / correctie binnen zelfde periode".
- Signalering "Zelfde datum als vNN": beide Definitief en datums maximaal 3 dagen uit elkaar.
- Signalering "Meerdere opdrachtgevermappen: ..." als een versie bestanden in mappen van meer dan één opdrachtgever heeft.
- Verdacht bestand, waarschijnlijk juiste versie: de andere versie van hetzelfde dossier met het kleinste absolute datumverschil (bij gelijk verschil het laagste versienummer), maximaal 45 dagen. Anders: "Geen bestaande versie met passende datum - mogelijk ontbrekende/niet genummerde versie".
- Omschrijving dossier: eerste Dossierlijst-regel in de volgorde dossierlijst, JOOST, DosserlijstArchive en daarbinnen op rij, als "adres te plaats". Zonder Dossierlijst-regel: het adres van de hoogste versie die een adres uit de bestandsnaam heeft.

### 5.8 Koppeling met de Dossierlijst

Bevroren sinds 15-12-2026 (techniek/CHANGELOG.md): deze koppeling is één keer gemaakt bij de eerste inventarisatie en wordt niet opnieuw uitgevoerd. De pipeline neemt de uitkomst per dossier over (kolommen uit de Dossierlijst op Dossiers en Versies, de aandachtspunten Taxatie zonder bestand en Versienummer Dossierlijst, het tabblad Dossierlijst zonder bestand). Alleen "Niet in Dossierlijst" wordt nog berekend: dossier zonder Dossierlijst-regels in de Excel en nummer <= hoogste Dossierlijst-nummer. Nieuwe versies worden niet aan de Dossierlijst gekoppeld.

- Kandidaatdatums per versie: datum versie plus alle datums in de hoofdperiode.
- Een Dossierlijst-regel met waarderingsdatum W koppelt aan de versie met kandidaatdatum Z waarvoor -30 <= (Z - W) in dagen <= 150, met het kleinste absolute verschil; bij gelijk verschil de eerst gevonden kandidaat (laagste versie).
- Aandachtspunt "Taxatie zonder bestand": dossier heeft versies, regel heeft een datum en is niet gekoppeld. Eén aandachtspunt per (waarderingsdatum, opdrachtgever).
- Tabblad Dossierlijst zonder bestand, gegroepeerd per (dossier, waarderingsdatum, opdrachtgever):
  - dossier heeft versies: alleen regels met een datum die niet gekoppeld zijn, reden "Wel versies op schijf, geen versie met passende datum";
  - dossier heeft geen versies: alle regels (ook zonder datum), reden "Geen bestand met dossiernummer-versie in de naam gevonden".
- JOOST kolom H gevuld: versie komt niet voor -> "Versienummer Dossierlijst niet op schijf"; regel is gekoppeld aan een andere versie -> "Versienummer Dossierlijst wijkt af".
- Dossier met versies, nummer <= hoogste Dossierlijst-nummer en geen enkele Dossierlijst-regel -> "Niet in Dossierlijst".
- Dossiers zonder versies maar met Dossierlijst-regels krijgen een regel op tabblad Dossiers met status "Geen bestanden met dossiernummer-versie gevonden".

### 5.9 Zoektool: taxatiemomenten

Versies en Dossierlijst-regels, gesorteerd op datum. Samenvoegen met het vorige moment als het verschil maximaal 60 dagen is en de opdrachtgever (eerste woord, genormaliseerd) gelijk is of ontbreekt, of als het ene item een versie en het andere een Dossierlijst-regel is.

## 6. Uitvoer: Excel-contract

De zoektool en de gebruiker rekenen op deze tabbladen en kolomkoppen. Kolommen mogen worden toegevoegd. Bestaande koppen hernoemen of verwijderen alleen na overleg; daarna `cacheVersie` in de zoektool verhogen. De verwachte Excel in verwacht/scan_N volgt dit contract exact.

- Toelichting
- Dossiers: Dossiernummer, Omschrijving, Bron omschrijving, Opdrachtgever (laatste), Aantal versies gevonden, Hoogste versie, Gevonden versies, Ontbrekende versies, Eerste datum, Laatste datum, Status laatste versie, Regels Dossierlijst, Regels tabblad dossierlijst (= kolom AA Version #), Bron Dossierlijst, Aantal aandachtspunten, Aandachtspunten, Map laatste versie
- Versies: LinkTitle, Dossiernummer, Versie, Omschrijving, Datum, Wijziging, Status, Opdrachtgever (map), Opdrachtgever Dossierlijst, Rapportdata hoofdperiode, Aantal bestanden, Signalering, Bron datum - soort, Bron datum - bestand, Bron datum - ID, Bron status - ID, Bron omschrijving, Bron opdrachtgever (map), Toelichting wijziging, Gekoppelde regel(s) Dossierlijst, Map bronbestand, Volledig pad bron datum, Jaarmap, Schijf
- Aandachtspunten: Dossiernummer, Omschrijving, Type, Toelichting, Betekenis bronnen, Bron 1 - ID, Bron 1 - bestand, Bron 2 - ID, Bron 2 - bestand, Bron Dossierlijst
- Verdachte bestanden: Dossiernummer, Staat onder versie, Datum versie (hoofdperiode), Datum in bestandsnaam, Soort, Bestand - ID, Bestand, Waarschijnlijk hoort bij, Bron passende versie - ID, Bron passende versie - bestand, Bron hoofdperiode - ID, Volledig pad bestand
- Dossierlijst zonder bestand: Dossiernummer, Omschrijving, Opdrachtgever, Waarderingsdatum, Reden, Bron Dossierlijst
- Bronbestanden 1..n: ID, LinkTitle, Dossiernummer, Versie, Bestandsnaam, Soort, Datum in naam, Gewijzigd, Rol in analyse, Schijf, Volledig pad

Opmerkingen:
- ID's zijn de stabiele file_id uit 7.2 (12 hexadecimale tekens), niet meer volgnummers.
- Rol in analyse: "Bron datum versie", "Hoofdperiode versie", "Afwijkend taxatiemoment" of "Overig bestand versie".
- De zoektool leest op tabblad Dossiers ook een optionele kolom "Opdrachtgevers Dossierlijst" (alleen voor zoeken). Die staat niet in het contract; ontbreken is geen fout.
- Opmaak: Arial 10, kopregel donkerblauw (1F3864) met witte vette tekst, bovenste rij en kolom A bevroren, autofilter, datums dd-mm-jjjj.
- Geen hyperlinks in de Excel (besloten 15-12-2026: alleen de links in de Dossierzoeker zijn nodig). Zet het volledige pad altijd als tekst in een kolom; daar maakt de zoeker de links van. Bronbestanden blijft verdeeld over tabbladen van maximaal 55.000 regels (Bronbestanden 1..n), zoals in de eerste inventarisatie. De Excel van 8-12-2026 heeft nog wel hyperlinks; die verdwijnen bij de eerste run van de bijwerktool.
- Dossiernummers als tekst met voorloopnullen.

Toegevoegd door de bijwerkbare pipeline (15-12-2026):
- Toelichting: kolommen Kenmerk en Waarde. Vaste kenmerken: Datum scan (datum en tijd), Vorige scan, Bijgewerkt op, Hoogste dossiernummer Dossierlijst, Dossierlijst, Deze run, Bestands-ID, daarna de regels "Eerdere toelichting". De zoektool leest "Datum scan" (ontbreken is geen fout).
- Wijzigingen deze run: Dossiernummer, Omschrijving, Soort, LinkTitle, Veld, Oud, Nieuw.
- Bestanden deze run: Soort, Dossiernummer, Versie, Bestandsnaam, Gewijzigd, Oud pad, Nieuw pad.

## 7. Hoofdtaak: bijwerkbare pipeline

### 7.0 Zoals gebouwd (15-12-2026)

Op verzoek van de gebruiker is gebouwd wat hieronder staat. Het ontwerp in 7.1 t/m 7.6 is de oorspronkelijke opzet en geldt alleen waar het hier niet van afwijkt.

- Start: in de PowerShell-runner via `..\powershell\Scripts\Dossiers bijwerken.ps1` (doorgeefluik met alleen de schakelaars ZonderScan, Proef, Forceer, Alles; roept `bijwerken.ps1` aan met -GeenPauze), of `bijwerken.ps1` (projectmap) zelf. `bijwerken.ps1` zelf niet in de map Scripts zetten (vindt vanuit daar de pipeline niet). De runner voerde bij het inlezen scripts zonder spatie in de naam uit (paden als argumenten achter `-Command`); opgelost 15-12-2026 in `PowerShell-runner.pyw` (paden via PSRUNNER_PADEN). De pauze aan het eind wordt overgeslagen als er geen toetsenbord is (runner, geplande taak).
- `bijwerken.ps1` scant met `..\powershell\Scripts\Map inventariseren.ps1` (Get-ChildItem, alleen lezen) naar `Documenten\Dossierversies\scan` en roept `techniek\pipeline\bijwerken.py` aan. Opties: -ZonderScan, -Proef, -Forceer, -Alles, -GeenPauze; alle paden zijn parameters (standaard T:). Gebruik: BIJWERKEN.md.
- Bron van waarheid is de vorige `dossiers.xlsx` zelf, geen SQLite. Het tabblad Bronbestanden is de bestandstabel; oude volgnummer-ID's worden bij het lezen omgezet naar de stabiele file_id.
- De Dossierlijst wordt niet gelezen (bevroren, zie 4.2 en 5.8).
- Diff op VolledigPad: nieuw, gewijzigd (Gewijzigd tot op de minuut anders), verdwenen, verplaatst (zelfde naam, Gewijzigd en dossier, ander pad), telt niet meer mee. Meer dan max(50, 2%) verdwenen: stoppen, tenzij --forceer.
- Vuil: dossiers met zo'n bestand; alleen die worden doorgerekend met `techniek\pipeline\regels.py` (paragraaf 5, gelijk aan techniek/testset/verwacht/referentie). Schone dossiers worden regel voor regel overgenomen, inclusief extra kolommen.
- Wijzigingen: tabbladen "Wijzigingen deze run" en "Bestanden deze run" (paragraaf 6), geen tabel `changes`.
- Controles (paragraaf 9, aangepast; 7 stuks): bron datum per versie, ID-verwijzingen, paden in de scan, versies = unieke (dos, ver) op Bronbestanden, geen dubbele sleutels, Excel teruglezen met koppen en aantallen, steekproef 50 schone dossiers. Een mislukte controle = niet publiceren.
- Publiceren: vorige Excel naar `.nieuw\.oud` als `dossiers scan JJJJ-MM-DD.xlsx` (of `dossiers stand JJJJ-MM-DD.xlsx` als hij geen scandatum had), nieuwe via een tijdelijk bestand en `os.replace`. Excel op slot: duidelijke melding, niets vervangen.
- Logboek: `Documenten\Dossierversies\bijwerken-log.csv` (echte gegevens, buiten de projectmap; Claude komt daar niet).
- Niet gebouwd: verrijken met auteur en eigenaar (stap 3), handmatige beoordelingen (7.5), SQLite (7.4).
- Gemeten op een dummy op echte omvang (1,78 miljoen regels scan, 146.640 relevante bestanden, 42.180 versies): eerste opbouw 3,5 min; bijwerken met 10.560 verplaatsingen 4,5 min, piek 1,4 GB geheugen, Excel 23 MB.

### 7.1 Doel

De inventarisatie periodiek bijwerken (bijv. wekelijks als geplande taak) zonder elke keer alle bestanden en alle afleidingen opnieuw te verwerken. Resultaat na elke run: een bijgewerkte `dossiers.xlsx` in de vaste map op T: (paragraaf 2) en een overzicht van wat er sinds de vorige run is veranderd.

### 7.2 Uitgangspunten

- Eén bron van waarheid: SQLite-database `dossierversies.db`. De Excel is een export, nooit de bron.
- Stabiele sleutels:
  - bestand: `file_id` = eerste 12 tekens van de hexadecimale sha1 over VolledigPad in kleine letters met `/` vervangen door `\`, UTF-8 gecodeerd;
  - versie: `LinkTitle` = `NNNNN-VV`;
  - Dossierlijst-regel: (tabblad, rij) plus een hash over dossiernummer, plaats, adres, opdrachtgever, waarderingsdatum en kolom H.
- Alles is per dossier af te leiden. Herbereken daarom alleen dossiers die "vuil" zijn.
- Handmatige beoordelingen staan los van de afgeleide gegevens en worden nooit overschreven.
- Elke run wordt gelogd: start, eind, aantallen nieuw, gewijzigd, verdwenen, herberekende dossiers, fouten.

### 7.3 Stappen

1. Scan. Lijst van alle bestanden onder T:\Dossiers en T:\Archief met pad, grootte en wijzigingsdatum, in het formaat van 4.1. Snelle optie op netwerkschijven:
   `robocopy "T:\Dossiers" NULL /L /S /NJH /NJS /NDL /NC /FP /TS /BYTES /XJ /R:0 /W:0`
   Vergelijk de snelheid met Get-ChildItem voordat je kiest. Mappen overslaan op basis van hun wijzigingsdatum is niet betrouwbaar.
2. Diff tegen tabel `files` op VolledigPad:
   - nieuw: pad onbekend -> parse en invoegen, `first_seen` = nu;
   - gewijzigd: Bytes of Gewijzigd anders -> opnieuw parsen, `changed_at` = nu;
   - verdwenen: niet meer in de scan -> `deleted_at` = nu (niet fysiek verwijderen);
   - ongewijzigd: alleen `last_seen` bijwerken.
3. Verrijken, alleen nieuwe en gewijzigde bestanden: auteur, laatst opgeslagen door en aanmaakdatum uit `docProps/core.xml` (docx, xlsx, xlsm), Windows-eigenaar indien gewenst. Zie bijlage A. Niet in de testset (de dummy-CSV's hebben deze kolommen niet).
4. Dossierlijst: alleen opnieuw inlezen als het bestand gewijzigd is (mtime of hash). Vergelijk per regel de hash; nieuwe, gewijzigde of verdwenen regels maken het dossier vuil (bij een gewijzigd dossiernummer: oud én nieuw dossier).
5. Vuile dossiers: alle dossiers met een nieuw, gewijzigd of verdwenen relevant bestand (5.1) of een gewijzigde Dossierlijst-regel. Herbereken voor deze dossiers versies, aandachtspunten en verdachte bestanden volgens paragraaf 5 en vervang hun regels in de afgeleide tabellen. Let op: als het hoogste Dossierlijst-nummer verandert, kan "Niet in Dossierlijst" wijzigen voor dossiers daartussen; maak die dan ook vuil.
6. Wijzigingen vastleggen in `changes`: nieuwe of verdwenen versie, gewijzigde velden per versie, aandachtspunt opgelost of nieuw.
7. Export: bouw de Excel volledig opnieuw uit de database, met een extra tabblad "Wijzigingen sinds vorige run". Schrijf eerst naar een tijdelijk bestand, bewaar de vorige versie apart en vervang daarna `dossiers.xlsx` in de vaste map op T: (paragraaf 2). Houd die bestandsnaam aan.
8. Controles (paragraaf 9). Een mislukte controle = niet publiceren.

### 7.4 Voorstel databaseschema

```sql
CREATE TABLE files (
  file_id TEXT PRIMARY KEY, pad TEXT NOT NULL UNIQUE, schijf TEXT NOT NULL, bestandsnaam TEXT NOT NULL,
  extensie TEXT, bytes INTEGER, gewijzigd TEXT,
  dos TEXT, ver INTEGER, datum_naam TEXT, soort TEXT, opdrachtgever TEXT, jaarmap TEXT, adres_naam TEXT,
  auteur TEXT, laatst_door TEXT, aangemaakt TEXT, eigenaar TEXT,
  regel_versie INTEGER NOT NULL, first_seen TEXT, last_seen TEXT, changed_at TEXT, deleted_at TEXT
);
CREATE INDEX ix_files_dos ON files(dos, ver);
CREATE TABLE dl_rows (
  tabblad TEXT, rij INTEGER, dos TEXT, plaats TEXT, adres TEXT, type TEXT, opdrachtgever TEXT,
  waarderingsdatum TEXT, versienummer_h INTEGER, rij_hash TEXT, first_seen TEXT, last_seen TEXT, deleted_at TEXT,
  PRIMARY KEY (tabblad, rij)
);
CREATE INDEX ix_dl_dos ON dl_rows(dos);
CREATE TABLE dl_skipped (tabblad TEXT, rij INTEGER, waarde TEXT, PRIMARY KEY (tabblad, rij));
CREATE TABLE versions (
  link_title TEXT PRIMARY KEY, dos TEXT, ver INTEGER, datum TEXT, datum_bron_soort TEXT, datum_file_id TEXT,
  status TEXT, status_file_id TEXT, opdrachtgever TEXT, opdrachtgever_file_id TEXT, wijziging TEXT,
  toelichting_wijziging TEXT, signalering TEXT, berekend_op TEXT
);
CREATE TABLE issues (
  issue_key TEXT PRIMARY KEY,   -- sha1(dos|type|toelichting)[:12]
  dos TEXT, type TEXT, toelichting TEXT, bron1_file_id TEXT, bron2_file_id TEXT, bron_dl TEXT,
  first_seen TEXT, last_seen TEXT, opgelost_op TEXT
);
CREATE TABLE suspects (file_id TEXT PRIMARY KEY, dos TEXT, staat_onder TEXT, hoort_bij TEXT, hoort_bij_file_id TEXT);
CREATE TABLE reviews (sleutel TEXT PRIMARY KEY, soort TEXT, oordeel TEXT, opmerking TEXT, door TEXT, datum TEXT);
CREATE TABLE runs (run_id INTEGER PRIMARY KEY, start TEXT, eind TEXT, nieuw INTEGER, gewijzigd INTEGER,
  verdwenen INTEGER, vuile_dossiers INTEGER, regel_versie INTEGER, controles TEXT, fouten TEXT);
CREATE TABLE changes (run_id INTEGER, dos TEXT, link_title TEXT, soort TEXT, veld TEXT, oud TEXT, nieuw TEXT);
```

Regelversie: verhoog `regel_versie` als een regel uit paragraaf 5 verandert. Bestanden met een lagere regelversie worden dan opnieuw geparsed (zonder de schijf opnieuw te openen) en alle dossiers worden herberekend.

### 7.5 Handmatige beoordelingen

Opslaan in een aparte SharePoint-lijst of een aparte Excel met kolommen Sleutel, Soort, Oordeel (keuzelijst), Opmerking, Door, Datum. Nooit in de gegenereerde Excel laten invullen. Koppelen op stabiele sleutels (LinkTitle, issue_key, file_id), nooit op rijnummers.

### 7.6 Projectstructuur (oorspronkelijk voorstel; de werkelijke indeling staat in paragraaf 3)

```
dossierversies/
  CLAUDE.md
  CHANGELOG.md
  config.toml            paden, exportmap op T:, drempels (75, 60, 30/150, 45, 400, 14, 3 dagen)
  scan/scan.ps1
  pipeline/
    run.py               stap 2 t/m 8, opties --volledig en --incrementeel
    regels.py            paragraaf 5, puur en testbaar
    dossierlijst.py
    export_excel.py
    controles.py
  tests/                 unit- en integratietests tegen testset/
  testset/               deze dummy-testset
  web/Dossierzoeker.html
  data/                  niet in Git: db, scans, logs, exports
```

Zet `data/` en alle exportbestanden op echte gegevens in `.gitignore`. De testset mag wel in Git.

## 8. Dossierzoeker.html

- Eén bestand, geen externe bibliotheken. Leest xlsx met een eigen zip/XML-lezer (DecompressionStream, Edge en Chrome).
- Opmaak (3.0, 17-12-2026): losse HTML, geen SharePoint-pagina. Zelfde vormtaal als `..\portfolio\index.html` (Portefeuille Tool) en `..\bronbestand\index.html` (Referentie Tool): lichte, half doorzichtige kop zonder zwarte balk, tabs als pillen, cream papier, witte panelen. Tot 2.6 gebouwd op `..\sharepoint\basis\sjabloon.html` met de donkere SharePoint-kop; de markering `HUISSTIJL v1` is weg, zodat `zet-huisstijl.ps1` de oude kop niet terugzet. Het blok `HULPJES v1` (code) is ongewijzigd. Kleuren en maten als variabelen in `:root`.
- Altijd één bestand, zoals bij Prognose: het pad staat in `<meta name="dossierzoeker-bestand">` bovenin: `T:\Secretariaat\Team Assistants\Werkplanning & dossierlijst\.nieuw\dossiers.xlsx` (met `&amp;` voor de `&`). De knop Inventarisatie openen kopieert dat pad (`kopieerTekst`) en opent het kiesvenster; de gebruiker drukt Ctrl+V en Enter. `?bron=<pad>` gaat voor de meta-regel.
- Volgorde bij het openen: (1) opgeslagen gegevens van de vorige keer, met de stand erbij; (2) het startscherm. Geen live-koppeling en geen ophalen via een adres meer (weggehaald in 2.1: SharePoint is niet nodig).
- Stand van de gegevens (2.3): "Datum scan" uit tabblad Toelichting (Kenmerk/Waarde, gezet door de pipeline); ontbreekt die, dan `dcterms:modified` uit docProps/core.xml, anders de wijzigingsdatum van het bestand. Ouder dan `CONFIG.oudNaDagen` (45, past bij maandelijks bijwerken) geeft een oranje label. De scandatum staat ook in de cache (veld `scan`); een oudere cache zonder dat veld valt terug op de stand, daarom is `cacheVersie` niet verhoogd.
- Cache: IndexedDB `dossierzoeker`, store `c`, sleutel `laatste`, met naam, grootte, wijzigingsdatum, stand en alleen de gebruikte kolommen (constante USED). Zelfde, ongewijzigd bestand opnieuw gekozen -> cache. In een afgeschermd kader (`AFGESCHERMD`, zoals SharePoint) wordt niets onthouden.
- Bij een gewijzigde Excel-structuur: USED bijwerken en `cacheVersie` verhogen (nu 3).
- Bestandslinks (`a[data-pad]`): een klik kopieert het pad, want de browser opent geen T:-bestanden vanaf een webpagina. Alleen als de pagina zelf via file:// is geopend opent een pdf direct (`magOpenen`; nog niet getest op de werklaptop).
- Toetsen: `/` naar het zoekveld, Enter opent het dossier als er precies één resultaat is, Esc terug naar de resultaten.
- Geen SharePoint-kopie meer (weggehaald 17-12-2026, samen met `zet-dossierzoeker.ps1`): de zoeker is een losse HTML-pagina.
- Testen: dummy-Excel uit techniek/testset/verwacht (scan 1: 318 dossiers en 700 versies; scan 2: 319 en 702), zoeken op "Fictieweg 12", "10104" en "Bank Alfa", op 375 en 1280 px. Snelheid op echte omvang (12.760 dossiers, 19 MB, 15-12-2026): circa 1,6 s inlezen, zoeken onder 15 ms. `window.__dz` geeft toegang tot `leesWerkboek`, `bouwModel`, `zoek`, `laadBestand` en `S`.
- Opdrachtgevers (2.4): onderdeel opdrachtgever > relatie of portefeuille > dossiers, alleen in de zoeker afgeleid uit de mappen (`plekUitMap`). Op T: is het jaar \ opdrachtgever \ dossiermap (los object) of jaar \ opdrachtgever \ relatie \ dossiermap (relatie of portefeuille). Opdrachtgevermap = kolom "Bron opdrachtgever (map)" (in USED sinds 2.4, `cacheVersie` 3); dossiermap = eerste map daarna die met 5 cijfers begint; mappen die op `^(\d{1,2}\.|Nieuwe map$|Rapporten$|Berekeningen$|\d{4}$)` passen tellen niet als relatie. Geen dossiermap (2.5): de eerste map direct onder de opdrachtgever is de portefeuille (bijv. opdrachtgever \ Project X (Tranche 4) \ 05. Rapporten \ 5.2 Concept, of opdrachtgever \ Q4 - 25x objecten); welk dossier het is komt dan uit de bestandsnaam. Is die eerste map een standaardmap (05. Rapporten e.d.) of staan de bestanden direct onder de opdrachtgever: "Geen dossier- of portefeuillemap herkend". Relatie en portefeuille zijn hetzelfde niveau en worden niet onderscheiden. Schrijfwijzen van een opdrachtgever worden samengenomen via `normaal()`. De Dossierlijst heeft geen relatie en telt hier niet mee. De testset heeft geen relatiemappen; getest met een kopie van de scan 1-Excel waarin dummy-relatiemappen in de paden zijn gezet.
- Jaar kiezen (2.6): rij jaarknoppen (`jaarKeuze`) onder het zoekveld bij Zoeken, in de lijst Opdrachtgevers en in het scherm van een opdrachtgever; alleen jaren die in de resultaten voorkomen, nieuwste eerst, met aantal dossiers. Jaar = jaar van Datum van een versie of Waarderingsdatum van een Dossierlijst-regel zonder bestand (niet de jaarmap). `S.jaar` geldt voor beide tabbladen, wordt bij het laden van een Excel gewist. Breed scherm: knoppen lopen door op meerdere regels; 375 px: één schuifrij.
- Elke wijziging: `VERSIE` en de lijst `VERSIES` (getoond in Uitleg) bijwerken.
- Uitbreidingen alleen op verzoek.

## 9. Controles na elke run (verplicht)

1. Elke verwijzing naar een Dossierlijst-cel teruglezen: in kolom A van die rij staat het genoemde dossiernummer.
2. Voor elke versie: het bronbestand van de datum hoort bij hetzelfde dossier en dezelfde versie, en de datum is gelijk aan de datum in de naam of het datumdeel van Gewijzigd (afhankelijk van Bron datum - soort).
3. Elk pad in de export bestaat in `files` met lege `deleted_at`.
4. Aantal versies in de export = aantal unieke (dos, ver) in `files` zonder `deleted_at`.
5. Geen dubbele LinkTitle, file_id of issue_key.
6. Vervallen 15-12-2026: de Excel heeft geen hyperlinks meer (zie paragraaf 6).
7. Excel opnieuw openen en tabbladnamen en kolomkoppen vergelijken met paragraaf 6.
8. Bij een incrementele run: steekproef van 50 niet-vuile dossiers volledig herberekenen en vergelijken met de opgeslagen uitkomst.

Rapporteer elke controle met aantallen.

## 10. Niet doen

- Geen regels uit paragraaf 5 aanpassen zonder akkoord en vastlegging in techniek/CHANGELOG.md.
- Geen auteur, taxateur of reviewer afleiden als het niet in een bron staat. Initialen in bestandsnamen (bijv. "opm XY") zijn hooguit een aanwijzing.
- Kolom AA "Version #" niet als versienummer gebruiken.
- Geen bestanden op T: wijzigen, verplaatsen of hernoemen. De pipeline is alleen-lezen ten opzichte van de schijf en de Dossierlijst. Enige uitzondering: `dossiers.xlsx` (en de vorige versies daarvan) in de exportmap uit paragraaf 2, als de gebruiker de pipeline draait.
- Claude zelf komt nooit op T:.
- Geen gegevens naar externe diensten; geen echte gegevens opvragen of in de repository zetten.
- Geen volgnummers als sleutel gebruiken.
- De verwachte uitkomsten in techniek/testset/verwacht niet aanpassen om tests te laten slagen.

## 11. Testset

Map `techniek/testset/`, volledig beschreven in techniek/testset/README.md. Samengevat:

- invoer/scan_1 en invoer/scan_2: dummy-bestandslijsten en dummy-Dossierlijst in exact het echte formaat, scan 2 een week later met 11 bestandswijzigingen en 2 Dossierlijst-wijzigingen.
- verwacht/: verwachte Excel en CSV's per scan, de verwachte wijzigingen tussen de scans, en scenarios.json met 27 geplante testgevallen (elk type aandachtspunt, datumvarianten, uitsluitingen, lange paden, tussenmappen, hoofdletter-extensies, concept naar definitief, opgeloste aandachtspunten).
- tests/: bestandsnamen en paden met de verwachte uitkomst per regel.

Volgorde van werken:

1. regels.py bouwen tot tests/test_regels_*.csv volledig slagen.
2. Volledige run op scan_1 tot de uitvoer exact gelijk is aan verwacht/scan_1 (vergelijken op sleutel).
3. Incrementele run scan_1 -> scan_2: precies de 8 vuile dossiers herberekenen, uitkomst exact gelijk aan verwacht/scan_2 en aan een volledige run op scan_2.
4. Pas daarna de scan (bijlage A) en de export naar de vaste map op T: aansluiten.

Voorbeelden uit tests/test_regels_bestandsnamen.csv:

| Bestandsnaam | Gewijzigd | Verwacht |
|---|---|---|
| `10101-02 Fictieweg 12 in Amsterdam DEFINITIEF dd 19-03-2024.pdf` | 2024-03-19 11:00 | 10101, 2, 2024-03-19, Definitief |
| `10101-01_Fictieweg_12_in_Amsterdam_DRAFT_dd_06-03-2023.pdf` | 2023-03-07 15:00 | 10101, 1, 2023-03-06, Concept |
| `10118-01 Modelweg 9 Breda - 2022_04_01 - Definitief.pdf` | 2022-04-08 09:00 | 10118, 1, 2022-04-01, Definitief |
| `220615 10118-02 Modelweg 9 notitie.pdf` | 2022-06-15 09:00 | 10118, 2, 2022-06-15, Rapport/overig |
| `10118-03 Modelweg 9 Breda FINAL dd 01-01-2030.pdf` | 2022-09-01 09:00 | 10118, 3, geen datum (> 400 dagen), Definitief |
| `10118-04 Modelweg 9 Breda FINAL dd 31-02-2022.pdf` | 2022-11-02 09:00 | 10118, 4, geen datum (ongeldig), Definitief |
| `10131 - 02 Rekenpad 6 SIGNED.pdf` | 2025-05-04 10:00 | 10131, 2, geen datum, Definitief |
| `BIV - Taxatie 10117_02 _ 10117_02_Dummyplein, UTRECHT - 2024_04_01 - Definitief.pdf` | | uitgesloten |
| `01-10117-04 bijlage.pdf` | | uitgesloten |
| `10117-05-501-detailtekening.pdf` | | uitgesloten |
| `Overzicht taxaties per kwartaal 10117-06.pdf` | | uitgesloten (positie > 14) |
| `10117 07 Dummyplein 70 spatie.pdf` | | geen match |
| `1.10134-01 Testlaan 9.pdf` | | geen match (punt ervoor) |
| `10135-00 Testlaan 9.pdf` | | uitgesloten (versie 00) |

## Bijlage A - Scan met auteur en eigenaar (PowerShell)

Uitgangspunt voor stap 1 en 3. Leest docProps/core.xml uit Office-bestanden en de Windows-eigenaar. Bij een vorige scan worden ongewijzigde bestanden niet opnieuw geopend.

```powershell
param(
  [string[]]$Roots = @('T:\Dossiers','T:\Archief'),
  [string]$Output = "$PSScriptRoot\..\data\scan_$(Get-Date -Format yyyyMMdd).csv",
  [string]$Previous = ''
)
Add-Type -AssemblyName System.IO.Compression.FileSystem
$regex = '(?<![\d.])\d{5}\s?[-_]\s?\d{2}(?!\d)'
$ext   = '.pdf','.docx','.doc','.xlsx','.xlsm','.xls'

$prev = @{}
if ($Previous -and (Test-Path -LiteralPath $Previous)) {
  Import-Csv -LiteralPath $Previous -Delimiter ';' | ForEach-Object { $prev[$_.VolledigPad] = $_ }
}

function Get-OfficeProps($path) {
  $r = @{ Auteur=''; LaatstDoor=''; Aangemaakt='' }
  try {
    $zip = [System.IO.Compression.ZipFile]::OpenRead($path)
    try {
      $e = $zip.Entries | Where-Object { $_.FullName -eq 'docProps/core.xml' }
      if ($e) {
        $sr = New-Object System.IO.StreamReader($e.Open()); [xml]$x = $sr.ReadToEnd(); $sr.Close()
        $ns = New-Object System.Xml.XmlNamespaceManager($x.NameTable)
        $ns.AddNamespace('dc','http://purl.org/dc/elements/1.1/')
        $ns.AddNamespace('cp','http://schemas.openxmlformats.org/package/2006/metadata/core-properties')
        $ns.AddNamespace('dcterms','http://purl.org/dc/terms/')
        $r.Auteur     = "$($x.SelectSingleNode('//dc:creator',$ns).InnerText)"
        $r.LaatstDoor = "$($x.SelectSingleNode('//cp:lastModifiedBy',$ns).InnerText)"
        $r.Aangemaakt = "$($x.SelectSingleNode('//dcterms:created',$ns).InnerText)"
      }
    } finally { $zip.Dispose() }
  } catch {}
  return $r
}

$out = foreach ($root in $Roots) {
  Get-ChildItem -LiteralPath $root -Recurse -File -ErrorAction SilentlyContinue |
  Where-Object { $ext -contains $_.Extension.ToLower() -and $_.Name -match $regex } |
  ForEach-Object {
    $pad = $_.FullName; $gew = $_.LastWriteTime.ToString('yyyy-MM-dd HH:mm'); $old = $prev[$pad]
    if ($old -and $old.Bytes -eq "$($_.Length)" -and $old.Gewijzigd -eq $gew) {
      $old
    } else {
      $p = if ($_.Extension.ToLower() -in '.docx','.xlsx','.xlsm') { Get-OfficeProps $pad } else { @{Auteur='';LaatstDoor='';Aangemaakt=''} }
      $owner = try { (Get-Acl -LiteralPath $pad).Owner } catch { '' }
      [pscustomobject]@{
        Submap = $_.Directory.Name; Bestandsnaam = $_.Name; Extensie = $_.Extension; Bytes = $_.Length
        Gewijzigd = $gew; RelatiefPad = $pad.Substring($root.Length).TrimStart('\'); VolledigPad = $pad
        Auteur = $p.Auteur; LaatstOpgeslagenDoor = $p.LaatstDoor; AangemaaktOffice = $p.Aangemaakt; Eigenaar = $owner
      }
    }
  }
}
$out | Export-Csv -LiteralPath $Output -Delimiter ';' -NoTypeInformation -Encoding UTF8
"Klaar: $(@($out).Count) bestanden -> $Output"
```

Let op: Submap is hier de naam van de directe map; in de bestaande bestandslijsten is Submap het eerste segment van RelatiefPad. De pipeline gebruikt Submap niet. Pdf's leveren geen auteur op; de Windows-eigenaar is vaak een beheeraccount; wie wanneer iets wijzigde staat alleen in een server-auditlog.
