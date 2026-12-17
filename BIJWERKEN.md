# Bijwerken van de inventarisatie-Excel

Zo houd je `T:\Secretariaat\Team Assistants\Werkplanning & dossierlijst\.nieuw\dossiers.xlsx` actueel, bijvoorbeeld één keer per maand, en zo ziet de Dossierzoeker de nieuwe stand.

Laatst bijgewerkt: 15-12-2026.

---

## Snel: zo werk je bij

Aanbevolen, in de PowerShell-runner:

1. Zorg dat niemand `dossiers.xlsx` open heeft in Excel.
2. Dubbelklik `ClaudeProjects\powershell\PowerShell-runner.pyw`.
3. Kies links in de lijst Dossiers bijwerken. Tip: klik op het sterretje, dan staat hij voortaan bovenaan.
4. Laat alle knopjes uit en klik op Uitvoeren.
5. Wacht circa 40 minuten (35 minuten scan, 5 minuten rekenen). De uitvoer loopt mee in het venster.
6. Onderaan staat "Klaar." en alle 7 controles op OK? Dan is de Excel vervangen. Open in de Dossierzoeker: Nieuwste versie openen.

Zonder runner kan het ook (paragraaf 3).

## Wat staat waar

| Wat | Waar | Waarvoor |
|---|---|---|
| Dossiers bijwerken (in de runner) | `ClaudeProjects\powershell\Scripts\Dossiers bijwerken.ps1` | Wat je in de runner kiest. Alleen een doorgeefluik met vier knopjes; het start `bijwerken.ps1` hieronder. |
| `bijwerken.ps1` | `ClaudeProjects\dossiers` | Het echte script. Ook zelf te starten (paragraaf 3). |
| `BIJWERKEN.md` | `ClaudeProjects\dossiers` | Deze handleiding. |
| `Dossierzoeker.html` | `ClaudeProjects\dossiers` | De zoeker. |
| `CLAUDE.md` | `ClaudeProjects\dossiers` | Instructie voor Claude; niet nodig voor het bijwerken. |
| map `techniek` | `ClaudeProjects\dossiers\techniek` | De onderdelen achter het script, de tests en de overdracht. Hier hoef je niets mee. |
| `Map inventariseren.ps1` | `ClaudeProjects\powershell\Scripts` | De scan. Wordt door `bijwerken.ps1` gebruikt; niet verplaatsen of hernoemen. |

Zet `bijwerken.ps1` zelf niet in de map Scripts van de runner: vanuit die map vindt het de pipeline niet. Gebruik daar het doorgeefluik `Dossiers bijwerken.ps1`. (Tot 15-12-2026 zat er een fout in de runner waardoor een script zonder spatie in de naam bij het openen al werd uitgevoerd; die is opgelost en getest.)

## 1. In het kort

- Het script scant T:\Dossiers en T:\Archief, vergelijkt de bestanden met wat er al in `dossiers.xlsx` staat, en rekent alleen de dossiers met nieuwe, gewijzigde, verdwenen of verplaatste bestanden opnieuw door.
- Gaat alles goed, dan:
  - zet het de vorige Excel in de map `.oud`, met de datum van zijn scan in de naam;
  - zet het de nieuwe Excel op zijn plek, onder dezelfde naam.
- Gaat er iets mis (een controle faalt, de scan is onvolledig, de Excel staat open), dan blijft de oude Excel gewoon staan en komt er ook niets in `.oud` bij.
- In de zoeker: klik op Nieuwste versie openen. Onder de zoekbalk staat dan "scan van dd-mm-jjjj uu:mm".
- De Dossierlijst v7.0.xlsm wordt niet meer gelezen. Wat daaruit kwam (omschrijvingen, opdrachtgevers, waarderingsdatums, het tabblad Dossierlijst zonder bestand) blijft staan zoals het was bij de eerste inventarisatie van 8-12-2026. Zie paragraaf 6.

## 2. Wat je nodig hebt

- Python met het pakket openpyxl. Ontbreekt openpyxl, dan zegt het script dat, met de opdracht om het te installeren: `python -m pip install --user openpyxl`.
- T: gekoppeld, en schrijfrechten op de map `.nieuw` en `.nieuw\.oud`. Bestaat `.oud` nog niet, dan maakt het script hem aan.
- De mappen `dossiers` en `powershell` naast elkaar in `ClaudeProjects` (zo staan ze nu). Het script vindt de scan en de pipeline via die plek.
- De Excel van de eerste inventarisatie als `dossiers.xlsx` in `.nieuw` (staat er al).

Het script leest alleen op T:\Dossiers en T:\Archief en verandert daar niets. Het schrijft alleen `dossiers.xlsx`, een tijdelijk bestand ernaast tijdens het vervangen, en de kopie in `.oud`.

## 3. Starten: drie manieren

Alle drie doen precies hetzelfde. Kies er één.

### A. PowerShell-runner (aanbevolen)

Zie "Snel" bovenaan. Wat je in de runner ziet:

| Knopje | Wanneer aanzetten | Zelfde als in PowerShell |
|---|---|---|
| (alles uit) | Gewone maandelijkse run. | `.\bijwerken.ps1` |
| ZonderScan | De vorige keer stond de Excel open, of je wilt opnieuw rekenen zonder 35 minuten scannen. | `-ZonderScan` |
| Proef | Kijken wat er zou veranderen, zonder de Excel op T: te vervangen. Het resultaat komt in `Documenten\Dossierversies`. | `-Proef` |
| Forceer | Het script stopte omdat veel bestanden verdwenen lijken, en je weet zeker dat dat klopt. | `-Forceer` |
| Alles | Alle dossiers opnieuw doorrekenen (langzamer). Alleen als iemand je dat vraagt. | `-Alles` |

Verder in de runner:
- Afbreken stopt de run. Tijdens de scan en het rekenen (stap 1 tot en met 7) is dat veilig: de Excel op T: wordt pas in stap 8 vervangen, en dat duurt een paar seconden.
- Open log en Logmap: het volledige verslag van elke run staat in `ClaudeProjects\powershell\Logs`. Daarnaast houdt het script zelf een logboek bij (paragraaf 6).
- Open rapport opent de nieuwe `dossiers.xlsx`. Sluit hem daarna weer: een Excel die openstaat kan de volgende keer niet worden vervangen.
- De runner start het script met `-ExecutionPolicy Bypass`, alleen voor die ene run. Je hoeft dus niets aan het uitvoeringsbeleid van Windows te veranderen.

Getest op 15-12-2026 op een nagebouwde opstelling (nepschijf, kopie van de runner-map): gewone run, ZonderScan met Proef, en Excel op slot. Dat werkt met PowerShell 7 (wat de runner gebruikt) en met Windows PowerShell 5.1.

### B. In een PowerShell-venster

Open PowerShell (Start, typ PowerShell, Enter) en typ:

```powershell
cd "$env:USERPROFILE\Documents\ClaudeProjects\dossiers"
.\bijwerken.ps1
```

Met een optie, bijvoorbeeld zonder nieuwe scan en als proef:

```powershell
.\bijwerken.ps1 -ZonderScan -Proef
```

Krijg je een rode melding dat het uitvoeren van scripts is uitgeschakeld, start het dan zo (geldt alleen voor deze ene keer, net als in de runner):

```powershell
powershell -ExecutionPolicy Bypass -File .\bijwerken.ps1
```

Aan het eind wacht het venster op Enter, zodat je het verslag kunt lezen.

### C. Rechtsklik

Rechtsklik op `bijwerken.ps1` in de Verkenner > Uitvoeren met PowerShell. Er opent een venster dat aan het eind op Enter wacht. Opties kunnen hier niet; gebruik daarvoor A of B.

## 4. Wat je daarna ziet

Lees het verslag. Eerst de aantallen (nieuw, gewijzigd, verdwenen, verplaatst), daarna 7 controles. Allemaal OK en "geplaatst: ...dossiers.xlsx": de Excel is vervangen.

Wat er veranderd is, staat in de Excel zelf:

- tabblad Wijzigingen deze run: per dossier wat er anders is (nieuw dossier, nieuwe versie, versie gewijzigd met oud en nieuw per veld, aandachtspunt nieuw of opgelost, bestanden nieuw, verdwenen of verplaatst);
- tabblad Bestanden deze run: elk nieuw, gewijzigd, verdwenen of verplaatst bestand, met oud en nieuw pad;
- tabblad Toelichting: datum van deze scan, datum van de vorige scan, de aantallen van deze run en de toelichting van eerdere runs.

De eerste run na 8-12-2026 laat alles zien wat er sinds de eerste inventarisatie is bijgekomen; dat kan een lange lijst zijn.

Tijdsduur: de scan van beide schijven duurt naar schatting 35 minuten (circa 900 bestanden per seconde, 1,8 miljoen bestanden). Daarna nog ongeveer 5 minuten voor vergelijken, doorrekenen, schrijven en controleren (gemeten op een dummy op echte omvang: 4,5 minuut en 1,4 GB werkgeheugen).

## 4a. Als het niet lukt

| Melding | Wat te doen |
|---|---|
| ... waarschijnlijk geopend in Excel | Laat diegene de Excel sluiten en draai opnieuw met ZonderScan aan. Dan wordt de scan van zojuist opnieuw gebruikt; je hoeft niet weer 35 minuten te wachten. |
| ... bestanden zijn verdwenen (grens ...) | Er missen meer dan 2% van de bekende bestanden (minimaal 50). Meestal was een map tijdelijk niet bereikbaar. Draai het later opnieuw. Klopt het echt (er is veel opgeruimd), draai dan met ZonderScan en Forceer aan. |
| ... controle(s) mislukt | Er is niets vervangen. De nieuwe Excel staat ter inzage in `Documenten\Dossierversies`. Bewaar het verslag en het logboek. |
| De Excel is niet gevonden / Map niet bereikbaar | T: is niet gekoppeld, of het pad is veranderd. |
| De Excel past niet bij het contract | Iemand heeft de structuur van `dossiers.xlsx` veranderd (tabblad of kolom hernoemd of verwijderd). Zet de laatste goede versie uit `.oud` terug. |
| Niet gevonden: ...\dossiers\bijwerken.ps1 (in de runner) | De map `dossiers` staat niet meer naast `powershell` in `ClaudeProjects`, of `bijwerken.ps1` is hernoemd. |
| Python is niet gevonden / openpyxl ontbreekt | Zie paragraaf 2. |

Een eerdere versie terugzetten: kopieer het bestand uit `.oud` naar `.nieuw` en noem het `dossiers.xlsx`.

## 5. De map .oud

Bij elke run bewaart het script de Excel die vervangen wordt:

- `dossiers scan 2027-01-15.xlsx`: de Excel met de scan van 15-01-2027 (zo heten ze vanaf de tweede run);
- `dossiers stand 2026-12-15.xlsx`: de allereerste Excel, die nog geen scandatum had; de datum is dan de laatste opslagdatum van dat bestand;
- bestaat de naam al (twee runs op dezelfde dag), dan komt er " (2)" achter.

De map ligt buiten T:\Dossiers en T:\Archief, dus de scan neemt deze bestanden niet mee. Ruim oude versies zelf op als je ze niet meer nodig hebt (een Excel op echte omvang is circa 25 tot 30 MB).

## 6. Wat het script doet, en wat bewust niet

Stappen:

1. Scan van T:\Dossiers en T:\Archief (alleen pdf, doc, docx, xls, xlsx, xlsm). Eerst naar tijdelijke bestanden, zodat een afgebroken scan de vorige scan niet overschrijft. De scandatum is het moment waarop de scan begon.
2. Vergelijken met het tabblad Bronbestanden van de vorige Excel:
   - nieuw: pad was onbekend;
   - gewijzigd: zelfde pad, andere wijzigingsdatum;
   - verdwenen: niet meer in de scan;
   - verplaatst: zelfde bestandsnaam, zelfde wijzigingsdatum, zelfde dossier, ander pad (bijvoorbeeld van Dossiers naar Archief).
3. Alleen de dossiers waarin iets veranderde opnieuw doorrekenen, met dezelfde regels als de eerste inventarisatie (CLAUDE.md paragraaf 5). De andere dossiers worden ongewijzigd overgenomen.
4. Controles: bron datum per versie, verwijzingen naar bronbestanden, paden bestaan in de scan, aantal versies, geen dubbele sleutels, Excel opnieuw lezen, en een steekproef van 50 ongewijzigde dossiers die opnieuw worden doorgerekend en gelijk moeten blijven.
5. Plaatsen: vorige naar `.oud`, de nieuwe eerst als tijdelijk bestand naast `dossiers.xlsx` en dan in één keer vervangen.

Verplaatsen naar het archief: als er weer een deel van T:\Dossiers naar T:\Archief gaat, ziet het script dat als verplaatsing. Versies, datums en aandachtspunten blijven gelijk; alleen de paden en de kolom Schijf veranderen. Op Wijzigingen deze run staat per dossier één regel, bijvoorbeeld "3 verplaatst naar T:\Archief".

De Dossierlijst (bevroren op 8-12-2026):

- Het script leest Dossierlijst v7.0.xlsm niet meer. Die lijst is van vóór de schijf-tijd.
- Gegevens die uit de Dossierlijst kwamen blijven staan zoals bij de eerste inventarisatie: omschrijving en opdrachtgever uit de Dossierlijst, Regels Dossierlijst, Bron Dossierlijst, gekoppelde regels per versie, het tabblad Dossierlijst zonder bestand, en de aandachtspunten Taxatie zonder bestand en Versienummer Dossierlijst.
- Een nieuw dossier (na het hoogste nummer in de Dossierlijst) krijgt zijn omschrijving uit de bestandsnaam, met als Bron Dossierlijst "Na laatste nummer Dossierlijst".
- Een dossier dat wel in de Dossierlijst stond maar pas nu bestanden krijgt, verschijnt gewoon met zijn versies; de oude regel op Dossierlijst zonder bestand blijft staan zoals hij was. Wil je die lijst bijwerken, dan is daar een aparte stap voor nodig (vraag het).

Het logboek: elke run voegt een regel toe aan `Documenten\Dossierversies\bijwerken-log.csv` (datum, scan, aantallen, controles, uitkomst). In die map staan ook de scanbestanden van de laatste keer. Deze map bevat echte gegevens: niet in Git en niet delen.

Extra opties (alleen als het nodig is; in de runner zijn het de knopjes uit paragraaf 3A):

| Optie | Doet |
|---|---|
| `-ZonderScan` | De vorige scan opnieuw gebruiken. |
| `-Proef` | Alles behalve de Excel vervangen. |
| `-Forceer` | Doorgaan ondanks veel verdwenen bestanden. |
| `-Alles` | Alle dossiers opnieuw doorrekenen, niet alleen de gewijzigde. Langzamer; de uitkomst hoort gelijk te zijn. |
| `-GeenPauze` | Niet op Enter wachten aan het eind (voor een geplande taak). |

## 7. Links

De Excel bevat geen klikbare links: die zijn niet nodig. Het volledige pad staat als tekst in de kolommen (bijvoorbeeld Volledig pad bron datum, Map bronbestand, Volledig pad), en de Dossierzoeker maakt daar zijn links van. De Excel van 8-12-2026 had nog wel links; die verdwijnen bij de eerste run. Bronbestanden blijft verdeeld over tabbladen van 55.000 regels (Bronbestanden 1, 2, ...), zoals altijd.

## 8. Automatisch (geplande taak), later eventueel

Kan, maar is niet nodig bij maandelijks bijwerken. Een voorbeeld (één keer uitvoeren in PowerShell; het tijdstip pas je aan in Taakplanner):

```powershell
$taak    = "$env:USERPROFILE\Documents\ClaudeProjects\dossiers\bijwerken.ps1"
$actie   = New-ScheduledTaskAction -Execute 'powershell.exe' -Argument "-NoProfile -File `"$taak`" -GeenPauze"
$wanneer = New-ScheduledTaskTrigger -Weekly -WeeksInterval 4 -DaysOfWeek Monday -At 6am
$inst    = New-ScheduledTaskSettingsSet -StartWhenAvailable
Register-ScheduledTask -TaskName 'Dossierversies bijwerken' -Action $actie -Trigger $wanneer -Settings $inst
```

De laptop moet aan staan, je moet aangemeld zijn en T: moet gekoppeld zijn. Mag PowerShell geen scripts uitvoeren (uitvoeringsbeleid), vraag IT hoe dat voor een geplande taak is toegestaan.

## 9. De zoeker

- Het pad van de Excel staat bovenin `Dossierzoeker.html` (`<meta name="dossierzoeker-bestand">`, met `&amp;` voor de `&`). Verandert het pad ooit, pas dan alleen die regel aan.
- Sinds versie 2.3 toont de zoeker de datum van de scan (uit het tabblad Toelichting). Bij een Excel zonder scandatum toont hij, zoals eerder, de datum waarop de Excel is opgeslagen. Is de scan ouder dan 45 dagen, dan verschijnt een oranje label.
- Een klik op een bestandsnaam of map kopieert het pad; plak het in de Verkenner (Windows+E, Ctrl+L, Ctrl+V, Enter).
- Snelheid: een Excel op echte omvang leest in circa 2 seconden in; zoeken gaat binnen 15 ms.

## 10. Waarom geen Power Query voor de analyse

- De regels gebruiken reguliere expressies (dossiernummer-versie, datums in bestandsnamen, uitsluitingen); die heeft Power Query niet.
- Groeperen binnen 75 dagen en de volgorde-controles zijn in M omslachtig en traag op 1,8 miljoen regels.
- Direct uit de map lezen over het netwerk is erg traag.
- Traceerbaarheid en controles na elke run zijn in een script met tests beter te borgen.

## 11. SharePoint

Niet nodig: de Excel staat op T: en de zoeker werkt vanaf T: als losse HTML-pagina. Er is geen SharePoint-versie meer (weggehaald 17-12-2026).
