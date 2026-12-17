"""Regeltests uit testset/tests (CLAUDE.md paragraaf 11, stap 1). Draaien: python -m unittest discover tests"""
import csv, os, sys, unittest, datetime as dt

HIER = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, os.path.join(HIER, '..', 'pipeline'))
import regels  # noqa: E402

TESTS = os.path.join(HIER, '..', 'testset', 'tests')


def lees(naam):
    with open(os.path.join(TESTS, naam), encoding='utf-8-sig', newline='') as f:
        return list(csv.DictReader(f, delimiter=';'))


class Bestandsnamen(unittest.TestCase):
    def test_alle_regels(self):
        rijen = lees('test_regels_bestandsnamen.csv')
        self.assertGreater(len(rijen), 20)
        for r in rijen:
            with self.subTest(naam=r['Bestandsnaam']):
                naam = r['Bestandsnaam']
                pv = regels.parse_name(naam)
                ext = os.path.splitext(naam)[1].lower()
                if r['uitgesloten'] != 'nee':
                    self.assertTrue(pv is None or ext not in regels.EXT, f'zou uitgesloten moeten zijn: {pv}')
                    continue
                self.assertIsNotNone(pv)
                self.assertEqual(pv, (r['dossier'], int(r['versie'])))
                mod = dt.datetime.strptime(r['Gewijzigd'], '%Y-%m-%d %H:%M')
                nd = regels.ndate(naam, mod)
                self.assertEqual(nd.isoformat() if nd else '', r['datum_in_naam'])
                self.assertEqual(regels.soort(naam, ext), r['soort'])
                self.assertEqual(regels.adres(naam), r['adres_uit_naam'])


class Paden(unittest.TestCase):
    def test_alle_paden(self):
        for r in lees('test_regels_paden.csv'):
            with self.subTest(pad=r['RelatiefPad']):
                parts = r['RelatiefPad'].split('\\')
                self.assertEqual(parts[0] if parts[0].isdigit() and len(parts[0]) == 4 and parts[0].startswith('20') else '', r['jaarmap'])
                seg = regels.client(parts)
                self.assertEqual(seg, r['opdrachtgever_segment'])
                self.assertEqual('ja' if seg not in ('', 'Berekeningen', 'Rapporten') else 'nee', r['telt_als_opdrachtgever'])


if __name__ == '__main__':
    unittest.main()
