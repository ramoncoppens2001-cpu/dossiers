"""
Maakt de DUMMY-testset voor het project Dossierversies.

Alle adressen, opdrachtgevers, personen en dossiernummers zijn verzonnen.
Uitvoer (relatief aan de map testset/):
  invoer/scan_1/  rapport_dossiers.csv, rapport_archief.csv, Dossierlijst v7.0 DUMMY.xlsx
  invoer/scan_2/  idem, een week later, met wijzigingen (nieuw, gewijzigd, verwijderd)
  verwacht/scenarios.json   beschrijving van de geplante testgevallen

Gebruik:  python maak_testset.py [--extra N]   (N = aantal extra willekeurige dossiers, standaard 250)
Deterministisch: zelfde seed geeft exact dezelfde bestanden.
"""
import csv, json, os, random, sys, datetime as dt
from openpyxl import Workbook

ROOT = os.path.abspath(os.path.join(os.path.dirname(__file__), '..'))
EXTRA = int(sys.argv[sys.argv.index('--extra') + 1]) if '--extra' in sys.argv else 250
R = random.Random(20261215)
D = dt.datetime

KLANTEN = ['Bank Alfa N.V', 'Hypotheekbank Beta AG', 'Fonds Gamma B.V', 'Vastgoed Delta B.V',
           'Pensioenfonds Epsilon', 'Belegger Zeta B.V', 'Woningcorporatie Eta', 'Kredietbank Theta N.V']
PARTICULIER = 'Dhr. P. Voorbeeld'          # verzonnen particuliere opdrachtgever (AVG-testgeval)
STRATEN = ['Fictieweg', 'Testlaan', 'Proefstraat', 'Voorbeeldkade', 'Dummyplein', 'Oefengracht',
           'Modelweg', 'Schetsstraat', 'Ontwerplaan', 'Steekproefhof', 'Rekenpad', 'Kladdijk']
PLAATSEN = ['Amsterdam', 'Rotterdam', 'Utrecht', 'Den Haag', 'Eindhoven', 'Groningen', 'Zwolle',
            'Haarlem', 'Arnhem', 'Breda', 'Leiden', 'Amersfoort']
TYPES = ['woningen', 'appartementen', 'kantoorgebouw', 'winkel', 'bedrijfsruimte', 'gemengd']
REVIEWERS = ['opm Piet', 'met opm Fleur', 'opm XY', 'review QZ']

DL_MAX = 20400          # hoogste dossiernummer in de dummy-Dossierlijst
SCAN1 = D(2026, 12, 1, 6, 0)
SCAN2 = D(2026, 12, 8, 6, 0)


def adres_van(i):
    return f'{STRATEN[i % len(STRATEN)]} {10 + (i * 7) % 290}', PLAATSEN[(i // 3) % len(PLAATSEN)]


def fdd(d):        # 'dd 15-03-2024'
    return f'{d.day:02d}-{d.month:02d}-{d.year}'


class Bestand:
    def __init__(self, schijf, relpad, mtime, size):
        self.schijf, self.relpad, self.mtime, self.size = schijf, relpad, mtime, size

    @property
    def naam(self):
        return self.relpad.split('\\')[-1]


class Wereld:
    """Houdt bestanden en Dossierlijst-regels bij."""

    def __init__(self):
        self.files = {}     # (schijf, relpad) -> Bestand
        self.dl = {'dossierlijst': [], 'JOOST': [], 'DosserlijstArchive': []}   # lijst van dicts
        self.scen = []

    def add(self, schijf, relpad, mtime, size=None):
        size = size if size is not None else R.randint(40_000, 9_000_000)
        self.files[(schijf, relpad)] = Bestand(schijf, relpad, mtime, size)
        return relpad

    def dlrow(self, tab, nr, plaats, adres, typ, opdr, datum, h=None):
        self.dl[tab].append(dict(nr=nr, plaats=plaats, adres=adres, type=typ, opdr=opdr, datum=datum, h=h))

    # ---------- standaard bundel per versie ----------
    def versie(self, dos, ver, adres, plaats, klant, datum, schijf='dossiers', concept=True, definitief=True,
               berekening=True, stijl=None, jaar=None, extra=None, def_dagen=8):
        """Concept op 'datum', definitief 'def_dagen' later. Geeft lijst relpaden terug."""
        jaar = jaar or datum.year
        stijl = stijl or R.choice(['spatie', 'underscore', 'te', 'komma'])
        if schijf == 'dossiers':
            basis = f'{jaar}\\{klant}\\{dos} {adres} {plaats}'
            rap, ber = basis + '\\06. Rapport', basis + '\\05. Berekening'
        else:
            basis = f'{jaar}\\{klant}\\{dos}'
            rap, ber = basis + '\\Rapporten', basis + '\\Berekeningen'
        vv = f'{dos}-{ver:02d}'
        if stijl == 'underscore':
            stem = f'{vv}_{adres.replace(" ", "_")}_in_{plaats.replace(" ", "_")}'
        elif stijl == 'te':
            stem = f'{vv} {adres} te {plaats}'
        elif stijl == 'komma':
            stem = f'{vv} {plaats}, {adres}'
        else:
            stem = f'{vv} {adres} in {plaats}'
        out = []
        if berekening:
            out.append(self.add(schijf, f'{ber}\\{vv}.xlsm', datum - dt.timedelta(days=3, hours=-2)))
        if concept:
            if stijl == 'underscore':
                nm = f'{stem}_DRAFT_dd_{fdd(datum)}.pdf'
            else:
                nm = f'{stem} CONCEPT d.d. {fdd(datum)}.pdf'
            out.append(self.add(schijf, f'{rap}\\{nm}', datum + dt.timedelta(hours=15)))
            out.append(self.add(schijf, f'{rap}\\{nm[:-4]}.docx', datum + dt.timedelta(hours=14)))
        if definitief:
            d2 = datum + dt.timedelta(days=def_dagen)
            nm = (f'{stem}_RAPPORT_dd_{fdd(d2)}.pdf' if stijl == 'underscore'
                  else f'{stem} DEFINITIEF dd {fdd(d2)}.pdf')
            out.append(self.add(schijf, f'{rap}\\{nm}', d2 + dt.timedelta(hours=11)))
        if extra:
            for nm, mt in extra:
                out.append(self.add(schijf, f'{rap}\\{nm}', mt))
        return out

    def scenario(self, sid, dos, titel, verwacht, notitie=''):
        self.scen.append(dict(id=sid, dossier=dos, titel=titel, verwacht=verwacht, notitie=notitie))


def bouw_scan1(W):
    # ================= geplante scenario's =================
    # S01 schoon dossier: twee herwaarderingen, Dossierlijst klopt
    a, p = 'Fictieweg 12', 'Amsterdam'
    W.versie('10101', 1, a, p, KLANTEN[0], D(2023, 3, 6))
    W.versie('10101', 2, a, p, KLANTEN[0], D(2024, 3, 11))
    W.dlrow('dossierlijst', 10101, p, a, 'kantoorgebouw', 'Bank Alfa N.V.', D(2022, 12, 31))
    W.dlrow('dossierlijst', 10101, p, a, 'kantoorgebouw', 'Bank Alfa N.V.', D(2023, 12, 31))
    W.scenario('S01', '10101', 'Schoon dossier, twee taxaties',
               dict(versies=[1, 2], ontbrekend='', aandachtspunten=[], status={'1': 'Definitief', '2': 'Definitief'},
                    datum={'1': '2023-03-14', '2': '2024-03-19'}, wijziging={'2': 'Herwaardering'},
                    scan_2=dict(versies=[1, 2, 3], status={'3': 'Concept'}, aandachtspunten=[])))

    # S02 ontbrekende versie 03
    a, p = 'Testlaan 40', 'Utrecht'
    for v, d in [(1, D(2021, 5, 3)), (2, D(2022, 5, 9)), (4, D(2024, 5, 6))]:
        W.versie('10102', v, a, p, KLANTEN[1], d)
    W.dlrow('dossierlijst', 10102, p, a, 'winkel', 'Hypotheekbank Beta AG', D(2021, 3, 31))
    W.scenario('S02', '10102', 'Versie 03 ontbreekt op de schijf',
               dict(versies=[1, 2, 4], ontbrekend='03', aandachtspunten_bevat=['Ontbrekende versie(s)']))

    # S03 volgorde klopt niet: v03 is ouder dan v02
    a, p = 'Proefstraat 7', 'Rotterdam'
    W.versie('10103', 1, a, p, KLANTEN[2], D(2020, 2, 3))
    W.versie('10103', 2, a, p, KLANTEN[2], D(2023, 9, 4))
    W.versie('10103', 3, a, p, KLANTEN[2], D(2022, 6, 6))
    W.dlrow('dossierlijst', 10103, p, a, 'woningen', 'Fonds Gamma B.V.', D(2019, 12, 31))
    W.scenario('S03', '10103', 'Hogere versie met oudere datum',
               dict(aandachtspunten_bevat=['Volgorde klopt niet'], signalering_bevat={'3': 'Ouder dan v02'}))

    # S04 versie dubbel gebruikt: onder v02 staat ook een rapport dat bij v03 hoort
    a, p = 'Voorbeeldkade 88', 'Den Haag'
    W.versie('10104', 1, a, p, KLANTEN[3], D(2022, 1, 10))
    W.versie('10104', 2, a, p, KLANTEN[3], D(2023, 1, 9))
    W.versie('10104', 3, a, p, KLANTEN[3], D(2024, 1, 8))
    vreemd = f'10104-02 {a} te {p} DEFINITIEF dd 17-01-2024.pdf'
    W.add('dossiers', f'2023\\{KLANTEN[3]}\\10104 {a} {p}\\06. Rapport\\{vreemd}', D(2024, 1, 17, 12))
    W.add('dossiers', f'2023\\{KLANTEN[3]}\\10104 {a} {p}\\06. Rapport\\10104-02 {a} te {p} CONCEPT d.d. 10-01-2024.pdf',
          D(2024, 1, 10, 9))
    for wd in [D(2021, 12, 31), D(2022, 12, 31), D(2023, 12, 31)]:
        W.dlrow('dossierlijst', 10104, p, a, 'woningen', 'Vastgoed Delta B.V.', wd)
    W.scenario('S04', '10104', 'Versie 02 bevat ook rapporten van het taxatiemoment van versie 03',
               dict(aandachtspunten_bevat=['Versie mogelijk dubbel gebruikt'],
                    verdacht={'10104-02': '10104-03'}, datum={'2': '2023-01-17'},
                    scan_2=dict(aandachtspunten=[])),
               'Hoofdperiode v02 heeft 3 bestanden (concept pdf+docx, definitief), afwijkende groep 2 bestanden.')

    # S05 dubbel gebruikt zonder passende versie
    a, p = 'Dummyplein 3', 'Eindhoven'
    W.versie('10105', 1, a, p, KLANTEN[4], D(2021, 6, 7))
    W.add('dossiers', f'2021\\{KLANTEN[4]}\\10105 {a} {p}\\06. Rapport\\10105-01 {a} te {p} DEFINITIEF dd 20-04-2022.pdf',
          D(2022, 4, 20, 10))
    W.dlrow('dossierlijst', 10105, p, a, 'kantoorgebouw', 'Pensioenfonds Epsilon', D(2021, 5, 31))
    W.scenario('S05', '10105', 'Afwijkend rapport onder v01 zonder bestaande versie met passende datum',
               dict(aandachtspunten_bevat=['Versie mogelijk dubbel gebruikt'],
                    verdacht={'10105-01': 'Geen bestaande versie'}))

    # S06 andere opdrachtgever
    a, p = 'Oefengracht 150', 'Amsterdam'
    W.versie('10106', 1, a, p, KLANTEN[0], D(2022, 9, 5))
    W.versie('10106', 2, a, p, KLANTEN[5], D(2023, 2, 6))
    W.dlrow('dossierlijst', 10106, p, a, 'appartementen', 'Bank Alfa N.V.', D(2022, 9, 1))
    W.dlrow('dossierlijst', 10106, p, a, 'appartementen', 'Belegger Zeta B.V.', D(2023, 1, 31))
    W.scenario('S06', '10106', 'Tweede versie voor andere opdrachtgever',
               dict(wijziging={'2': 'Andere opdrachtgever (Belegger Zeta B.V)'}, aandachtspunten=[]))

    # S07 heruitgifte binnen periode en zelfde datum
    a, p = 'Modelweg 21', 'Zwolle'
    W.versie('10107', 1, a, p, KLANTEN[6], D(2024, 6, 3))
    W.versie('10107', 2, a, p, KLANTEN[6], D(2024, 6, 5), berekening=False)
    W.dlrow('dossierlijst', 10107, p, a, 'woningen', 'Woningcorporatie Eta', D(2024, 5, 31))
    W.scenario('S07', '10107', 'Correctie twee dagen na eerste uitgifte',
               dict(wijziging={'2': 'Heruitgifte / correctie binnen zelfde periode'},
                    signalering_bevat={'2': 'Zelfde datum als v01'}))

    # S08 eerste gevonden versie is v03
    a, p = 'Schetsstraat 5', 'Haarlem'
    W.versie('10108', 3, a, p, KLANTEN[7], D(2025, 2, 3))
    W.dlrow('dossierlijst', 10108, p, a, 'bedrijfsruimte', 'Kredietbank Theta N.V.', D(2025, 1, 31))
    W.scenario('S08', '10108', 'Alleen versie 03 aanwezig',
               dict(versies=[3], ontbrekend='01, 02', wijziging={'3': 'Eerste gevonden versie (v01-v02 niet gevonden)'}))

    # S09 alleen berekening
    a, p = 'Ontwerplaan 60', 'Arnhem'
    W.add('dossiers', f'2025\\{KLANTEN[1]}\\10109 {a} {p}\\05. Berekening\\10109-01.xlsm', D(2025, 7, 14, 16))
    W.add('dossiers', f'2025\\{KLANTEN[1]}\\10109 {a} {p}\\05. Berekening\\10109-01 kasstroom.xlsx', D(2025, 7, 10, 9))
    W.dlrow('dossierlijst', 10109, p, a, 'winkel', 'Hypotheekbank Beta AG', D(2025, 6, 30))
    W.scenario('S09', '10109', 'Alleen Excel-berekeningen, geen rapport',
               dict(status={'1': 'Alleen berekening'}, datum={'1': '2025-07-10'},
                    datum_bron={'1': 'Oudste wijzigingsdatum bestand (geen datum in naam)'}))

    # S10 rapport zonder status en zonder datum in naam
    a, p = 'Steekproefhof 2', 'Breda'
    W.add('dossiers', f'2024\\{KLANTEN[2]}\\10110 {a} {p}\\06. Rapport\\10110-01 {a} {p}.pdf', D(2024, 10, 2, 13))
    W.add('dossiers', f'2024\\{KLANTEN[2]}\\10110 {a} {p}\\06. Rapport\\10110-01 handtekeningenblad.pdf', D(2024, 10, 3, 8))
    W.dlrow('dossierlijst', 10110, p, a, 'kantoorgebouw', 'Fonds Gamma B.V.', D(2024, 9, 30))
    W.scenario('S10', '10110', 'Pdf zonder status- of datumwoord',
               dict(status={'1': 'Rapport (status onbekend)'}, datum={'1': '2024-10-02'},
                    scan_2=dict(datum={'1': '2024-10-03'})),
               'In scan 2 wordt de pdf opnieuw opgeslagen; de oudste wijzigingsdatum wordt dan die van het handtekeningenblad.')

    # S11 taxatie in Dossierlijst zonder passend bestand
    a, p = 'Rekenpad 44', 'Leiden'
    W.versie('10111', 1, a, p, KLANTEN[3], D(2022, 3, 7))
    W.dlrow('dossierlijst', 10111, p, a, 'woningen', 'Vastgoed Delta B.V.', D(2022, 3, 1))
    W.dlrow('dossierlijst', 10111, p, a, 'woningen', 'Vastgoed Delta B.V.', D(2024, 6, 30))
    W.scenario('S11', '10111', 'Waarderingsdatum 30-06-2024 heeft geen versiebestand',
               dict(aandachtspunten_bevat=['Taxatie zonder bestand'], scan_2=dict(aandachtspunten=[])),
               'In scan 2 is de waarderingsdatum in de Dossierlijst gecorrigeerd naar 28-02-2022.')

    # S12 alleen in Dossierlijst, geen enkel bestand
    W.dlrow('dossierlijst', 10112, 'Amersfoort', 'Kladdijk 9', 'winkel', 'Bank Alfa N.V.', D(2023, 6, 30))
    W.dlrow('DosserlijstArchive', 10112, 'Amersfoort', 'Kladdijk 9', 'winkel', 'Bank Alfa N.V.', D(2019, 6, 30))
    W.scenario('S12', '10112', 'Staat in Dossierlijst, geen bestanden op schijf',
               dict(dossierlijst_zonder_bestand=2, versies=[]))

    # S13 op schijf, niet in Dossierlijst (nummer <= DL_MAX)
    a, p = 'Fictieweg 300', 'Groningen'
    W.versie('10113', 1, a, p, KLANTEN[4], D(2025, 4, 7))
    W.scenario('S13', '10113', 'Dossiernummer ontbreekt in de Dossierlijst',
               dict(aandachtspunten_bevat=['Niet in Dossierlijst'], omschrijving_bron='bestandsnaam',
                    scan_2=dict(aandachtspunten=[])),
               'In scan 2 is het dossier aan de Dossierlijst toegevoegd.')

    # S14 nieuw dossier na laatste nummer Dossierlijst
    a, p = 'Testlaan 1', 'Amsterdam'
    W.versie('20450', 1, a, p, KLANTEN[0], D(2026, 11, 2))
    W.scenario('S27', '20451', 'Nieuw dossier in scan 2 (concept, na laatste Dossierlijstnummer)',
               dict(scan_2=dict(versies=[1], status={'1': 'Concept'}, aandachtspunten=[])))
    W.scenario('S14', '20450', 'Nummer hoger dan de Dossierlijst, geen aandachtspunt',
               dict(aandachtspunten=[]))

    # S15 JOOST kolom H wijkt af
    a, p = 'Proefstraat 120', 'Utrecht'
    W.versie('10115', 1, a, p, KLANTEN[5], D(2022, 1, 10))
    W.versie('10115', 2, a, p, KLANTEN[5], D(2023, 1, 9))
    W.dlrow('JOOST', 10115.0, p, a, 'appartementen', 'Belegger Zeta B.V.', D(2021, 12, 31), h=2)
    W.dlrow('JOOST', 10115.0, p, a, 'appartementen', 'Belegger Zeta B.V.', D(2022, 12, 31), h=2)
    W.scenario('S15', '10115', 'JOOST H noemt v02 bij waarderingsdatum die bij v01 hoort',
               dict(aandachtspunten_bevat=['Versienummer Dossierlijst wijkt af']))

    # S16 JOOST kolom H noemt versie die niet bestaat
    a, p = 'Voorbeeldkade 9', 'Rotterdam'
    W.versie('10116', 1, a, p, KLANTEN[6], D(2023, 7, 3))
    W.dlrow('JOOST', 10116.0, p, a, 'woningen', 'Woningcorporatie Eta', D(2023, 6, 30), h=5)
    W.scenario('S16', '10116', 'JOOST H noemt v05, die niet op schijf staat',
               dict(aandachtspunten_bevat=['Versienummer Dossierlijst niet op schijf']))

    # S17 uitsluitingen: deze bestanden mogen NERGENS als versie meetellen
    m = '2024\\Fonds Gamma B.V\\10117 Dummyplein 70 Utrecht\\06. Rapport\\'
    W.versie('10117', 1, 'Dummyplein 70', 'Utrecht', KLANTEN[2], D(2024, 2, 5))
    for nm in ['BIV - Taxatie 10117_02 _ 10117_02_Dummyplein, UTRECHT - 2024_04_01 - Definitief.pdf',
               'VES 10117-03 objectcode.pdf',
               '01-10117-04 bijlage.pdf',
               '10117-05-501-detailtekening.pdf',
               'Overzicht taxaties per kwartaal 10117-06.pdf',
               '10117 07 Dummyplein 70 spatie.pdf',
               '00000-01 sjabloon rapport.docx',
               '10117-01 foto.jpg']:
        W.add('dossiers', m + nm, D(2024, 4, 2, 10))
    W.dlrow('dossierlijst', 10117, 'Utrecht', 'Dummyplein 70', 'kantoorgebouw', 'Fonds Gamma B.V.', D(2024, 1, 31))
    W.scenario('S17', '10117', 'Uitgesloten patronen (BIV, VES, -nnnnn-, -501, positie > 14, spatie, 00000, jpg)',
               dict(versies=[1], aandachtspunten=[]))

    # S18 datumvarianten
    m = '2022\\Pensioenfonds Epsilon\\10118 Modelweg 9 Breda\\06. Rapport\\'
    W.add('dossiers', m + '10118-01 Modelweg 9 Breda - 2022_04_01 - Definitief.pdf', D(2022, 4, 8, 9))
    W.add('dossiers', m + '220615 10118-02 Modelweg 9 notitie.pdf', D(2022, 6, 15, 9))
    W.add('dossiers', m + '10118-03 Modelweg 9 Breda FINAL dd 01-01-2030.pdf', D(2022, 9, 1, 9))
    W.add('dossiers', m + '10118-04 Modelweg 9 Breda FINAL dd 31-02-2022.pdf', D(2022, 11, 2, 9))
    W.add('dossiers', m + '10118-05 Modelweg 9 Breda FINAL dd 1-12-2004.pdf', D(2022, 12, 5, 9))
    W.dlrow('dossierlijst', 10118, 'Breda', 'Modelweg 9', 'bedrijfsruimte', 'Pensioenfonds Epsilon', D(2022, 3, 31))
    W.scenario('S18', '10118', 'Datumvarianten in bestandsnamen',
               dict(datum={'1': '2022-04-01', '2': '2022-06-15', '3': '2022-09-01', '4': '2022-11-02', '5': '2022-12-05'}),
               'v01 jjjj_mm_dd; v02 jjmmdd aan begin; v03 datum > 400 dagen na wijziging (genegeerd); '
               'v04 ongeldige datum (genegeerd); v05 datum voor 2005 (genegeerd).')

    # S19 PREVIEW en reviewer-initialen
    a, p = 'Schetsstraat 77', 'Leiden'
    W.versie('10119', 1, a, p, KLANTEN[7], D(2025, 9, 1), definitief=False,
             extra=[(f'10119-01 {a} {p} PREVIEW dd 25-08-2025.pdf', D(2025, 8, 25, 10)),
                    (f'10119-01 {a} {p} CONCEPT d.d. 01-09-2025 met opm Fleur.pdf', D(2025, 9, 2, 10))])
    W.dlrow('dossierlijst', 10119, p, a, 'woningen', 'Kredietbank Theta N.V.', D(2025, 8, 31))
    W.scenario('S19', '10119', 'PREVIEW valt onder Rapport/overig; reviewer-initialen in naam',
               dict(status={'1': 'Concept'}))

    # S20 Dossierlijst met niet-numerieke nummers en #N/A
    W.dlrow('dossierlijst', '10120-02', 'Zwolle', 'Kladdijk 1', 'winkel', 'Bank Alfa N.V.', D(2020, 1, 1))
    W.dlrow('dossierlijst', '10121a', 'Zwolle', 'Kladdijk 3', 'winkel', 'Bank Alfa N.V.', D(2020, 1, 1))
    W.dlrow('dossierlijst', 'n.v.t.', 'Zwolle', 'Hotel Dummy', 'hotel', 'Belegger Zeta B.V.', 'n.v.t.')
    W.dlrow('dossierlijst', 285.590964852404, None, None, None, None, None)
    W.dlrow('dossierlijst', 10122, '#N/A', '#N/A', '#N/A', '#N/A', '#N/A')
    W.dlrow('dossierlijst', '01023', 'Leiden', 'Rekenpad 2', 'woningen', 'Bank Alfa N.V.', D(2015, 6, 30))
    W.scenario('S20', '-', 'Niet-numerieke dossiernummers worden overgeslagen; tekst "01023" wordt 01023; #N/A-datum telt niet',
               dict(overgeslagen=['10120-02', '10121a', 'n.v.t.', '285.590964852404']))

    # S21 zelfde dossier op Dossiers en in Archief
    a, p = 'Oefengracht 12', 'Amsterdam'
    W.versie('10123', 1, a, p, KLANTEN[0], D(2016, 3, 7), schijf='archief')
    W.versie('10123', 2, a, p, KLANTEN[0], D(2025, 3, 3))
    W.add('archief', f'XXX Oud\\Rapporten\\Rapporten 2016\\{KLANTEN[0]}\\10123-01 {a} te {p} DEFINITIEF dd 15-03-2016.pdf',
          D(2016, 3, 15, 11))
    W.dlrow('DosserlijstArchive', 10123, p, a, 'kantoorgebouw', 'Bank Alfa N.V.', D(2015, 12, 31))
    W.dlrow('dossierlijst', 10123, p, a, 'kantoorgebouw', 'Bank Alfa N.V.', D(2024, 12, 31))
    W.scenario('S21', '10123', 'Bestanden op T:\\Dossiers en T:\\Archief, kopie onder XXX Oud',
               dict(versies=[1, 2], aandachtspunten=[]))

    # S22 lastige paden: lang, #, %, &
    a, p = 'Dummyplein 1 & 3', 'Den Haag'
    diep = '\\'.join(['Submap niveau ' + str(i) + ' met een behoorlijk lange omschrijving' for i in range(4)])
    W.add('dossiers', f'2025\\{KLANTEN[4]}\\10124 Dummyplein #1 100% {p}\\{diep}\\10124-01 {a} te {p} DEFINITIEF dd 12-05-2025.pdf',
          D(2025, 5, 12, 10))
    W.dlrow('dossierlijst', 10124, p, a, 'gemengd', 'Pensioenfonds Epsilon', D(2025, 4, 30))
    W.scenario('S22', '10124', 'Pad langer dan 255 tekens met #, % en &', dict(versies=[1], pad_langer_dan_255=True))

    # S23 particuliere opdrachtgever (AVG)
    a, p = 'Kladdijk 22', 'Arnhem'
    W.versie('10125', 1, a, p, PARTICULIER, D(2024, 11, 4))
    W.dlrow('dossierlijst', 10125, p, a, 'woningen', PARTICULIER, D(2024, 10, 31))
    W.scenario('S23', '10125', 'Opdrachtgever is een (verzonnen) particulier', dict(versies=[1]))

    # S24 jaarmap en tussenmappen ('01. Werkmap', 'Nieuwe map')
    W.add('dossiers', f'2026\\Nieuwe map\\01. Werkmap\\{KLANTEN[5]}\\10126 Rekenpad 8\\10126-01 Rekenpad 8 te Breda DEFINITIEF dd 02-02-2026.pdf',
          D(2026, 2, 2, 12))
    W.dlrow('dossierlijst', 10126, 'Breda', 'Rekenpad 8', 'winkel', 'Belegger Zeta B.V.', D(2026, 1, 31))
    W.scenario('S24', '10126', 'Opdrachtgever onder tussenmappen', dict(opdrachtgever={'1': KLANTEN[5]}))

    # S25 hoofdletter-extensies
    W.add('dossiers', f'2025\\{KLANTEN[6]}\\10127 Modelweg 3\\10127-01 Modelweg 3 te Zwolle FINAL d.d. 07-07-2025.PDF', D(2025, 7, 7, 12))
    W.add('dossiers', f'2025\\{KLANTEN[6]}\\10127 Modelweg 3\\10127-01 Modelweg 3 te Zwolle CONCEPT d.d. 30-06-2025.Docx', D(2025, 6, 30, 12))
    W.dlrow('dossierlijst', 10127, 'Zwolle', 'Modelweg 3', 'woningen', 'Woningcorporatie Eta', D(2025, 6, 30))
    W.scenario('S25', '10127', 'Extensies in hoofdletters worden meegenomen', dict(status={'1': 'Definitief'}))

    # S26 wijzigt in scan 2: concept wordt definitief
    a, p = 'Fictieweg 77', 'Eindhoven'
    W.versie('10128', 1, a, p, KLANTEN[1], D(2025, 11, 3))
    W.versie('10128', 2, a, p, KLANTEN[1], D(2026, 11, 23), definitief=False)
    W.dlrow('dossierlijst', 10128, p, a, 'appartementen', 'Hypotheekbank Beta AG', D(2025, 10, 31))
    W.dlrow('dossierlijst', 10128, p, a, 'appartementen', 'Hypotheekbank Beta AG', D(2026, 10, 31))
    W.scenario('S26', '10128', 'Scan 1: v02 concept. Scan 2: definitief toegevoegd',
               dict(status={'2': 'Concept'}, scan_2=dict(status={'2': 'Definitief'}, datum={'2': '2026-12-03'})))

    # ================= willekeurige gewone dossiers =================
    nrs = R.sample(range(10200, DL_MAX - 50), EXTRA)
    for i, n in enumerate(sorted(nrs)):
        dos = f'{n:05d}'
        a, p = adres_van(n)
        klant = R.choice(KLANTEN)
        nv = R.choices([1, 2, 3, 4, 5, 6], [30, 25, 18, 12, 9, 6])[0]
        start = D(R.randint(2008, 2023), R.randint(1, 12), R.randint(1, 25))
        d = start
        archief = d.year < 2016
        for v in range(1, nv + 1):
            sch = 'archief' if (archief and d.year < 2018) else 'dossiers'
            W.versie(dos, v, a, p, klant, d, schijf=sch,
                     concept=R.random() < 0.85, definitief=R.random() < 0.9, berekening=R.random() < 0.8)
            tab = 'DosserlijstArchive' if d.year < 2016 else 'dossierlijst'
            wd = D(d.year, d.month, 1) - dt.timedelta(days=1)
            W.dlrow(tab, n, p, a, R.choice(TYPES), klant + ('.' if klant.endswith('N.V') else ''), wd)
            d = d + dt.timedelta(days=R.choice([365, 365, 182, 400, 730]))
            if d > SCAN1 - dt.timedelta(days=30):
                break
        if R.random() < 0.1:   # reviewer-opmerking
            W.add('dossiers', f'{start.year}\\{klant}\\{dos} {a} {p}\\06. Rapport\\{dos}-01 {a} CONCEPT d.d. {fdd(start)} {R.choice(REVIEWERS)}.pdf',
                  start + dt.timedelta(days=1))

    # Dossierlijst: nummers zonder taxatiedetails die nooit bestanden kregen
    for n in R.sample(range(10200, DL_MAX), 40):
        if not any(r['nr'] == n for t in W.dl.values() for r in t):
            a, p = adres_van(n)
            W.dlrow('dossierlijst', n, p, a, R.choice(TYPES), R.choice(KLANTEN), D(R.randint(2010, 2025), 6, 30))
    W.dlrow('dossierlijst', DL_MAX, 'Utrecht', 'Testlaan 400', 'winkel', 'Bank Alfa N.V.', None)

    # ================= ruis =================
    W.add('dossiers', 'DfsrPrivate\\ConflictAndDeletedManifest.xml', D(2016, 4, 7, 18), 98)
    for nm in ['Handtekening Voorbeeld.jpg', 'handtekening Test Persoon.PNG']:
        W.add('dossiers', f'Digitale handtekeningen\\{nm}', D(2026, 1, 20, 14))
    for i in range(600):
        jr = R.randint(2010, 2026)
        k = R.choice(KLANTEN)
        nm = R.choice([f'Foto {i}.jpg', f'Huurlijst {i}.xlsx', f'Bestemmingsplan {i}.pdf', f'PO_RAPPORT_9101{i:05d}_PO installatie.pdf',
                       f'Meetstaat {i}.pdf', f'Kadaster uittreksel {i}.pdf', f'Mail {i}.msg', f'Thumbs.db'])
        W.add(R.choice(['dossiers', 'archief']), f'{jr}\\{k}\\Diversen\\{nm}', D(jr, R.randint(1, 11 if jr == 2026 else 12), R.randint(1, 28), 10))


def maak_scan2(W):
    """Kopieert wereld en past wijzigingen toe. Geeft (wereld2, verwachte_bestandswijzigingen)."""
    import copy
    W2 = copy.deepcopy(W)
    wijz = []
    # 1 nieuw: S01 krijgt v03 (concept)
    for rp in W2.versie('10101', 3, 'Fictieweg 12', 'Amsterdam', KLANTEN[0], D(2026, 12, 2), definitief=False):
        wijz.append(('nieuw', 'dossiers', rp))
    # 2 S26: definitief toegevoegd bij v02
    rp = W2.add('dossiers', f'2026\\{KLANTEN[1]}\\10128 Fictieweg 77 Eindhoven\\06. Rapport\\10128-02 Fictieweg 77 in Eindhoven DEFINITIEF dd 03-12-2026.pdf',
                D(2026, 12, 3, 11))
    wijz.append(('nieuw', 'dossiers', rp))
    # 3 gewijzigd: S10 pdf opnieuw opgeslagen (grootte en datum anders)
    k = ('dossiers', '2024\\Fonds Gamma B.V\\10110 Steekproefhof 2 Breda\\06. Rapport\\10110-01 Steekproefhof 2 Breda.pdf')
    W2.files[k].size += 1234
    W2.files[k].mtime = D(2026, 12, 4, 9, 30)
    wijz.append(('gewijzigd', 'dossiers', k[1]))
    # 4 verwijderd: verdachte bestanden van S04 opgeruimd
    for k in [kk for kk in W2.files if kk[1].endswith('10104-02 Voorbeeldkade 88 te Den Haag DEFINITIEF dd 17-01-2024.pdf')
              or kk[1].endswith('10104-02 Voorbeeldkade 88 te Den Haag CONCEPT d.d. 10-01-2024.pdf')]:
        del W2.files[k]
        wijz.append(('verwijderd', k[0], k[1]))
    # 5 nieuw dossier na DL_MAX
    for rp in W2.versie('20451', 1, 'Oefengracht 5', 'Utrecht', KLANTEN[2], D(2026, 11, 30), definitief=False):
        wijz.append(('nieuw', 'dossiers', rp))
    # 6 alleen mtime veranderd (aangeraakt, zelfde grootte) -> telt als gewijzigd
    k = sorted(kk for kk in W2.files if '10106' in kk[1] and kk[1].endswith('.xlsm'))[0]
    W2.files[k].mtime = D(2026, 12, 5, 8)
    wijz.append(('gewijzigd', k[0], k[1]))
    # Dossierlijst v7.1: S13 toegevoegd, S11 datum gecorrigeerd
    W2.dlrow('dossierlijst', 10113, 'Groningen', 'Fictieweg 300', 'kantoorgebouw', 'Pensioenfonds Epsilon', D(2025, 3, 31))
    for r in W2.dl['dossierlijst']:
        if r['nr'] == 10111 and r['datum'] == D(2024, 6, 30):
            r['datum'] = D(2022, 2, 28)
    return W2, wijz


def schrijf_csv(W, map_, scan_dt):
    os.makedirs(map_, exist_ok=True)
    for schijf, fn in [('dossiers', 'rapport_dossiers.csv'), ('archief', 'rapport_archief.csv')]:
        rows = sorted((b for b in W.files.values() if b.schijf == schijf), key=lambda b: b.relpad.lower())
        pre = 'T:\\Dossiers\\' if schijf == 'dossiers' else 'T:\\Archief\\'
        with open(os.path.join(map_, fn), 'w', encoding='utf-8-sig', newline='') as f:
            w = csv.writer(f, delimiter=';', quoting=csv.QUOTE_ALL, lineterminator='\r\n')
            w.writerow(['Submap', 'Bestandsnaam', 'Extensie', 'Bytes', 'Grootte', 'Gewijzigd', 'AlleenLezen', 'RelatiefPad', 'VolledigPad'])
            for b in rows:
                assert b.mtime <= scan_dt, (b.relpad, b.mtime)
                ext = os.path.splitext(b.naam)[1]
                g = (f'{b.size / 1048576:.1f} MB' if b.size >= 1048576 else f'{b.size / 1024:.1f} KB' if b.size >= 1024 else f'{b.size} B').replace('.', ',')
                w.writerow([b.relpad.split('\\')[0], b.naam, ext, b.size, g, b.mtime.strftime('%Y-%m-%d %H:%M'),
                            'True' if b.relpad.startswith('DfsrPrivate') else 'False', b.relpad, pre + b.relpad])


def schrijf_dossierlijst(W, pad, versie):
    wb = Workbook()
    wb.active.title = 'Maps'
    for t in ['DefaulSettings', 'StdAddressCheck']:
        wb.create_sheet(t)
    hdr = ['dossier\nnr.', 'plaats', 'adres', 'type vastgoed', None, 'opdrachtgever', 'waarderings\ndatum']
    for tab in ['dossierlijst', 'JOOST']:
        ws = wb.create_sheet(tab)
        ws.append([f"Dossierlijst one off's en portefeuilles DUMMY {versie}", None, None, None, None, 'Laatst uitgegeven\ndeadfilenummer'])
        ws.append([None])
        h = hdr + (['Filter'] if tab == 'dossierlijst' else ['Versienummer'])
        h += [None] * (26 - len(h)) + (['Version #', 'Last Dossier', 'Address Combo'] if tab == 'dossierlijst' else [])
        ws.append(h)
        rows = W.dl[tab]
        tel = {}
        for r in rows:
            tel[r['nr']] = tel.get(r['nr'], 0) + 1
        for r in rows:
            rij = [r['nr'], r['plaats'], r['adres'], r['type'], None, r['opdr'], r['datum'], r['h']]
            if tab == 'dossierlijst':
                rij += [None] * (26 - len(rij)) + [tel[r['nr']], r['nr'], f"{r['adres']} {r['plaats']}"]
            ws.append(rij)
        for c in ws['G']:
            c.number_format = 'dd-mm-yyyy'
    for t in ['projectlijst', 'deadfile overig', 'instructie dossierlijst']:
        wb.create_sheet(t)
    ws = wb.create_sheet('DosserlijstArchive')
    ws.append(hdr + ['Filter'])
    for r in W.dl['DosserlijstArchive']:
        ws.append([r['nr'], r['plaats'], r['adres'], r['type'], None, r['opdr'], r['datum']])
    for c in ws['G']:
        c.number_format = 'dd-mm-yyyy'
    wb.save(pad)


def main():
    W = Wereld()
    bouw_scan1(W)
    W2, wijz = maak_scan2(W)
    for W_, n, sdt, v in [(W, 1, SCAN1, 'v7.0'), (W2, 2, SCAN2, 'v7.1')]:
        m = os.path.join(ROOT, 'invoer', f'scan_{n}')
        schrijf_csv(W_, m, sdt)
        schrijf_dossierlijst(W_, os.path.join(m, f'Dossierlijst {v} DUMMY.xlsx'), v)
    os.makedirs(os.path.join(ROOT, 'verwacht'), exist_ok=True)
    with open(os.path.join(ROOT, 'verwacht', 'scenarios.json'), 'w', encoding='utf-8') as f:
        json.dump(dict(dossierlijst_max=DL_MAX, scan_1=SCAN1.isoformat(), scan_2=SCAN2.isoformat(),
                       scenarios=W.scen,
                       bestandswijzigingen_scan_2=[dict(soort=s, schijf=sc, relatief_pad=rp) for s, sc, rp in wijz],
                       dossierlijst_wijzigingen_scan_2=[
                           'dossierlijst: nieuwe regel 10113 (Fictieweg 300 te Groningen, wd 31-03-2025)',
                           'dossierlijst: regel 10111 waarderingsdatum 30-06-2024 gewijzigd naar 28-02-2022']),
                  f, ensure_ascii=False, indent=2)
    print('bestanden scan 1:', len(W.files), 'scan 2:', len(W2.files), 'wijzigingen:', len(wijz))


if __name__ == '__main__':
    main()
