"""Integratietests voor pipeline/bijwerken.py op de dummy-testset. Draaien: python -m unittest discover tests

Verwachting bij bijwerken van scan 1 naar scan 2 met bevroren Dossierlijst:
gelijk aan testset/verwacht/scan_2, behalve dossiers 10111 en 10113 (die veranderen in scan 2 alleen
door de Dossierlijst) en het tabblad Dossierlijst zonder bestand: die blijven zoals in scan 1.
"""
import csv, datetime as dt, io, os, shutil, sys, unittest
from collections import Counter
from contextlib import redirect_stdout

HIER = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, os.path.join(HIER, '..', 'pipeline'))
import bijwerken, excel, regels  # noqa: E402

TS = os.path.join(HIER, '..', 'testset')
WERK = os.path.join(HIER, '..', '_test', 'bijwerken')
VERW = {n: os.path.join(TS, 'verwacht', f'scan_{n}', f'Inventarisatie dossierversies met bronnen DUMMY scan {n}.xlsx') for n in (1, 2)}
SCAN = {n: os.path.join(TS, 'invoer', f'scan_{n}') for n in (1, 2)}
DL_ALLEEN = {'10111', '10113'}        # in scan 2 alleen door de Dossierlijst gewijzigd


def draai(basis, scan, scandatum, naam, *extra, scanmap=None):
    """Kopieert de basis naar een eigen map (zoals T:\\...\\.nieuw\\dossiers.xlsx) en draait bijwerken."""
    m = os.path.join(WERK, naam)
    shutil.rmtree(m, ignore_errors=True)
    os.makedirs(os.path.join(m, '.nieuw'))
    doel = os.path.join(m, '.nieuw', 'dossiers.xlsx')
    shutil.copy2(basis, doel)
    sm = scanmap or SCAN[scan]
    uit = io.StringIO()
    with redirect_stdout(uit):
        code = bijwerken.main(['--excel', doel, '--oud-map', os.path.join(m, '.nieuw', '.oud'), '--dossiers', os.path.join(sm, 'rapport_dossiers.csv'),
                               '--archief', os.path.join(sm, 'rapport_archief.csv'), '--scandatum', scandatum, '--werkmap', os.path.join(m, 'werk'), *extra])
    return code, uit.getvalue(), doel, m


def t(v): return bijwerken.tekst(v)


def sheets(pad):
    b = excel.lees(pad)['bladen']
    for k in b: bijwerken.normaliseer(k, b[k]['rijen'])
    return b


def vergelijk(test, kreeg, verwacht, uitsluiten=()):
    """Per tabblad op sleutel vergelijken (contractkolommen, als tekst)."""
    sleutels = {'Dossiers': 'Dossiernummer', 'Versies': 'LinkTitle', 'Bronbestanden': 'ID'}
    for blad, kop in bijwerken.CONTRACT.items():
        def tup(r): return tuple(t(r.get(k)) for k in kop)
        k_rijen = [r for r in kreeg[blad]['rijen'] if r.get('Dossiernummer') not in uitsluiten]
        v_rijen = [r for r in verwacht[blad]['rijen'] if r.get('Dossiernummer') not in uitsluiten]
        if blad in sleutels:
            s = sleutels[blad]
            kk = {r[s]: tup(r) for r in k_rijen}; vv = {r[s]: tup(r) for r in v_rijen}
            test.assertEqual(sorted(kk), sorted(vv), f'{blad}: sleutels verschillen')
            for key in vv:
                if kk[key] != vv[key]:
                    afw = [(kop[i], a, b) for i, (a, b) in enumerate(zip(kk[key], vv[key])) if a != b]
                    test.fail(f'{blad} {key}: {afw}')
        else:
            test.assertEqual(Counter(map(tup, k_rijen)), Counter(map(tup, v_rijen)), f'{blad}: regels verschillen')


class Bijwerken(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.v1, cls.v2 = sheets(VERW[1]), sheets(VERW[2])

    def test_1_scan1_naar_scan2(self):
        code, log, doel, m = draai(VERW[1], 2, '2026-12-08 06:00', 'scan1_naar_2')
        self.assertEqual(code, 0, log)
        self.assertIn('nieuw 7, gewijzigd 2, verdwenen 2, verplaatst 0', log)
        self.assertIn('6 dossiers opnieuw doorrekenen', log)
        kreeg = sheets(doel)
        vergelijk(self, kreeg, self.v2, uitsluiten=DL_ALLEEN)
        # 10111 en 10113: bevroren, dus zoals in scan 1
        for blad in ('Dossiers', 'Versies', 'Aandachtspunten'):
            k = [tuple(t(r.get(c)) for c in bijwerken.CONTRACT[blad]) for r in kreeg[blad]['rijen'] if r['Dossiernummer'] in DL_ALLEEN]
            v = [tuple(t(r.get(c)) for c in bijwerken.CONTRACT[blad]) for r in self.v1[blad]['rijen'] if r['Dossiernummer'] in DL_ALLEEN]
            self.assertEqual(Counter(k), Counter(v), blad)
        zb = lambda b: Counter(tuple(t(r.get(c)) for c in bijwerken.CONTRACT['Dossierlijst zonder bestand']) for r in b['Dossierlijst zonder bestand']['rijen'])
        self.assertEqual(zb(kreeg), zb(self.v1))
        # vorige versie bewaard met de datum in de naam
        oud = os.listdir(os.path.join(m, '.nieuw', '.oud'))
        self.assertEqual(len(oud), 1); self.assertTrue(oud[0].startswith('dossiers stand '), oud)
        # wijzigingen
        w = kreeg['Wijzigingen deze run']['rijen']
        soorten = Counter(r['Soort'] for r in w)
        self.assertEqual(soorten['Nieuw dossier'], 1)                          # 20451
        self.assertEqual(soorten['Nieuwe versie'], 2)                          # 10101-03, 20451-01
        self.assertIn(('10128-02', 'Status', 'Concept', 'Definitief'), {(r['LinkTitle'], r['Veld'], r['Oud'], r['Nieuw']) for r in w})
        self.assertIn(('10104', 'Versie mogelijk dubbel gebruikt'), {(r['Dossiernummer'], r['Veld']) for r in w if r['Soort'] == 'Aandachtspunt opgelost'})
        self.assertEqual(len(kreeg['Bestanden deze run']['rijen']), 11)
        toel = {r[0]: r[1] for r in excel.lees(doel)['toelichting'] if len(r) > 1}
        self.assertEqual(toel['Datum scan'], dt.datetime(2026, 12, 8, 6, 0))

        # Tweede run op dezelfde scan: niets te doen, en de vorige krijgt nu de scandatum in de naam.
        code, log, doel2, m2 = draai(doel, 2, '2026-12-08 07:00', 'scan2_nogmaals')
        self.assertEqual(code, 0, log)
        self.assertIn('0 dossiers opnieuw doorrekenen', log)
        vergelijk(self, sheets(doel2), kreeg)
        self.assertEqual(os.listdir(os.path.join(m2, '.nieuw', '.oud')), ['dossiers scan 2026-12-08.xlsx'])
        self.assertIn('50 van 50 gelijk', log)
        toel2 = [r for r in excel.lees(doel2)['toelichting'] if r[0] == 'Eerdere toelichting']
        self.assertEqual(len(toel2), 3); self.assertTrue(all(not str(r[1]).startswith('Eerdere') for r in toel2))
        self.assertEqual({r[0]: r[1] for r in excel.lees(doel2)['toelichting']}['Vorige scan'], dt.datetime(2026, 12, 8, 6, 0))

    def test_2_niets_veranderd(self):
        code, log, doel, _ = draai(VERW[1], 1, '2026-12-01 06:00', 'scan1_zelfde', '--proef')
        self.assertEqual(code, 0, log)
        self.assertIn('nieuw 0, gewijzigd 0, verdwenen 0, verplaatst 0', log)
        vergelijk(self, sheets(os.path.join(os.path.dirname(doel), '..', 'werk', 'dossiers nieuw.xlsx')), self.v1)

    def test_3_alles_herberekenen(self):
        """Alle 318 dossiers opnieuw doorrekenen moet exact de verwachte uitkomst van scan 1 geven."""
        code, log, doel, _ = draai(VERW[1], 1, '2026-12-01 06:00', 'scan1_alles', '--alles', '--proef')
        self.assertEqual(code, 0, log)
        vergelijk(self, sheets(os.path.join(os.path.dirname(doel), '..', 'werk', 'dossiers nieuw.xlsx')), self.v1)

    def test_4_volgnummers_als_id(self):
        """De eerste inventarisatie gebruikte volgnummers als ID: die worden omgezet."""
        b = os.path.join(WERK, 'volgnummers.xlsx'); os.makedirs(WERK, exist_ok=True)
        v = sheets(VERW[1]); kaart = {}
        for i, r in enumerate(v['Bronbestanden']['rijen'], start=1): kaart[r['ID']] = i
        for blad, ks in bijwerken.ID_KOLOMMEN.items():
            for r in v[blad]['rijen']:
                for k in ks:
                    if r.get(k): r[k] = kaart.get(r[k], r[k])
        excel.schrijf(b, [dict(naam=n, kop=v[n]['kop'], rijen=v[n]['rijen']) for n in bijwerken.CONTRACT])
        code, log, doel, _ = draai(b, 1, '2026-12-01 06:00', 'volgnummers', '--proef')
        self.assertEqual(code, 0, log)
        self.assertIn("oude bestands-ID's omgezet", log)
        vergelijk(self, sheets(os.path.join(os.path.dirname(doel), '..', 'werk', 'dossiers nieuw.xlsx')), self.v1)

    def test_5_verplaatst_naar_archief(self):
        """Alle bestanden van 2022 van Dossiers naar Archief: alleen 'verplaatst', inhoudelijk niets anders."""
        sm = os.path.join(WERK, 'scan_verplaatst'); os.makedirs(sm, exist_ok=True)
        with open(os.path.join(SCAN[2], 'rapport_dossiers.csv'), encoding='utf-8-sig', newline='') as f:
            rijen = list(csv.DictReader(f, delimiter=';')); kop = list(rijen[0])
        with open(os.path.join(SCAN[2], 'rapport_archief.csv'), encoding='utf-8-sig', newline='') as f:
            arch = list(csv.DictReader(f, delimiter=';'))
        blijft = [r for r in rijen if not r['RelatiefPad'].startswith('2022\\')]
        weg = [dict(r, VolledigPad='T:\\Archief\\' + r['RelatiefPad']) for r in rijen if r['RelatiefPad'].startswith('2022\\')]
        for naam, lijst in (('rapport_dossiers.csv', blijft), ('rapport_archief.csv', arch + weg)):
            with open(os.path.join(sm, naam), 'w', encoding='utf-8-sig', newline='') as f:
                s = csv.DictWriter(f, fieldnames=kop, delimiter=';', quoting=csv.QUOTE_ALL); s.writeheader(); s.writerows(lijst)
        basis = os.path.join(WERK, 'scan1_naar_2', '.nieuw', 'dossiers.xlsx')
        if not os.path.exists(basis): self.test_1_scan1_naar_scan2()
        voor = sheets(basis)
        code, log, doel, _ = draai(basis, None, '2026-12-15 06:00', 'verplaatst', scanmap=sm)
        self.assertEqual(code, 0, log)
        self.assertRegex(log, r'nieuw 0, gewijzigd 0, verdwenen 0, verplaatst [1-9]')
        na = sheets(doel)
        w = na['Wijzigingen deze run']['rijen']
        self.assertTrue(w)
        self.assertEqual({r['Soort'] for r in w}, {'Bestanden'}, [r for r in w if r['Soort'] != 'Bestanden'][:3])
        self.assertTrue(all('verplaatst naar T:\\Archief' in r['Nieuw'] for r in w))
        self.assertEqual(len(na['Versies']['rijen']), len(voor['Versies']['rijen']))
        self.assertEqual(Counter(r['Type'] for r in na['Aandachtspunten']['rijen']), Counter(r['Type'] for r in voor['Aandachtspunten']['rijen']))

    def test_6_scan_onvolledig(self):
        """Ontbreekt een groot deel van de bestanden (schijf niet bereikbaar), dan wordt niets gepubliceerd."""
        sm = os.path.join(WERK, 'scan_half'); os.makedirs(sm, exist_ok=True)
        shutil.copy(os.path.join(SCAN[1], 'rapport_dossiers.csv'), sm)
        with open(os.path.join(SCAN[1], 'rapport_archief.csv'), encoding='utf-8-sig') as f: kop = f.readline()
        with open(os.path.join(sm, 'rapport_archief.csv'), 'w', encoding='utf-8-sig') as f: f.write(kop + '"x";"a.txt";".txt";"1";"1 B";"2026-12-01 06:00";"False";"x\\a.txt";"T:\\Archief\\x\\a.txt"\n')
        code, log, doel, m = draai(VERW[1], None, '2026-12-15 06:00', 'half', scanmap=sm)
        self.assertEqual(code, 1, log)
        self.assertIn('GESTOPT', log)
        self.assertFalse(os.path.exists(os.path.join(m, '.nieuw', '.oud')))

    def test_7_excel_geopend(self):
        """Is dossiers.xlsx geopend (op slot), dan een duidelijke melding en geen half bestand."""
        if os.name != 'nt': self.skipTest('alleen Windows')
        m = os.path.join(WERK, 'slot'); shutil.rmtree(m, ignore_errors=True); os.makedirs(os.path.join(m, '.nieuw'))
        doel = os.path.join(m, '.nieuw', 'dossiers.xlsx'); shutil.copy2(VERW[1], doel)
        f = open(doel, 'rb')     # zoals Excel: lezen mag, vervangen niet
        try:
            uit = io.StringIO()
            with redirect_stdout(uit):
                code = bijwerken.main(['--excel', doel, '--oud-map', os.path.join(m, '.nieuw', '.oud'), '--dossiers', os.path.join(SCAN[2], 'rapport_dossiers.csv'),
                                       '--archief', os.path.join(SCAN[2], 'rapport_archief.csv'), '--scandatum', '2026-12-08 06:00', '--werkmap', os.path.join(m, 'werk')])
        finally:
            f.close()
        self.assertEqual(code, 1, uit.getvalue())
        self.assertIn('geopend in Excel', uit.getvalue())
        self.assertEqual(sorted(os.listdir(os.path.join(m, '.nieuw'))), ['.oud', 'dossiers.xlsx'])     # geen half bestand
        self.assertEqual(open(doel, 'rb').read(), open(VERW[1], 'rb').read())                              # oude Excel ongewijzigd
        self.assertEqual(os.listdir(os.path.join(m, '.nieuw', '.oud')), [])                              # geen overbodige kopie in .oud


if __name__ == '__main__':
    unittest.main()
