"""Werkt de inventarisatie-Excel bij met een nieuwe scan van de schijf.

Werkwijze (BIJWERKEN.md, besluit 15-12-2026):
  1. De vorige Excel is de basis. De Dossierlijst wordt niet meer gelezen: wat de eerste
     inventarisatie daaruit haalde, blijft bevroren staan.
  2. De nieuwe bestandslijsten (T:\\Dossiers en T:\\Archief) worden vergeleken met de tabbladen
     Bronbestanden: nieuw, gewijzigd, verdwenen, verplaatst.
  3. Alleen dossiers met zo'n bestand worden opnieuw doorgerekend (regels.py, CLAUDE.md par. 5).
  4. Nieuwe Excel met tabbladen "Wijzigingen deze run" en "Bestanden deze run", eerst als
     tijdelijk bestand. Controles (CLAUDE.md par. 9). Pas daarna: vorige Excel naar de map
     met oude versies (met de scandatum in de naam) en de nieuwe op zijn plek.

Gebruik (meestal via bijwerken.ps1):
  python bijwerken.py --excel <dossiers.xlsx> --oud-map <map> --dossiers <csv> --archief <csv>
                      --scandatum "2026-12-08 06:00" --werkmap <map> [--proef] [--alles] [--forceer]
"""
import argparse, csv, datetime as dt, os, random, re, shutil, sys, time
from collections import Counter, defaultdict
from pathlib import Path

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import regels  # noqa: E402
import excel   # noqa: E402

CONTRACT = {
    'Dossiers': ['Dossiernummer', 'Omschrijving', 'Bron omschrijving', 'Opdrachtgever (laatste)', 'Aantal versies gevonden', 'Hoogste versie',
                 'Gevonden versies', 'Ontbrekende versies', 'Eerste datum', 'Laatste datum', 'Status laatste versie', 'Regels Dossierlijst',
                 'Regels tabblad dossierlijst (= kolom AA Version #)', 'Bron Dossierlijst', 'Aantal aandachtspunten', 'Aandachtspunten', 'Map laatste versie'],
    'Versies': ['LinkTitle', 'Dossiernummer', 'Versie', 'Omschrijving', 'Datum', 'Wijziging', 'Status', 'Opdrachtgever (map)', 'Opdrachtgever Dossierlijst',
                'Rapportdata hoofdperiode', 'Aantal bestanden', 'Signalering', 'Bron datum - soort', 'Bron datum - bestand', 'Bron datum - ID',
                'Bron status - ID', 'Bron omschrijving', 'Bron opdrachtgever (map)', 'Toelichting wijziging', 'Gekoppelde regel(s) Dossierlijst',
                'Map bronbestand', 'Volledig pad bron datum', 'Jaarmap', 'Schijf'],
    'Aandachtspunten': ['Dossiernummer', 'Omschrijving', 'Type', 'Toelichting', 'Betekenis bronnen', 'Bron 1 - ID', 'Bron 1 - bestand', 'Bron 2 - ID',
                        'Bron 2 - bestand', 'Bron Dossierlijst'],
    'Verdachte bestanden': ['Dossiernummer', 'Staat onder versie', 'Datum versie (hoofdperiode)', 'Datum in bestandsnaam', 'Soort', 'Bestand - ID', 'Bestand',
                            'Waarschijnlijk hoort bij', 'Bron passende versie - ID', 'Bron passende versie - bestand', 'Bron hoofdperiode - ID', 'Volledig pad bestand'],
    'Dossierlijst zonder bestand': ['Dossiernummer', 'Omschrijving', 'Opdrachtgever', 'Waarderingsdatum', 'Reden', 'Bron Dossierlijst'],
    'Bronbestanden': ['ID', 'LinkTitle', 'Dossiernummer', 'Versie', 'Bestandsnaam', 'Soort', 'Datum in naam', 'Gewijzigd', 'Rol in analyse', 'Schijf', 'Volledig pad'],
}
ID_KOLOMMEN = {'Versies': ['Bron datum - ID', 'Bron status - ID'], 'Aandachtspunten': ['Bron 1 - ID', 'Bron 2 - ID'],
               'Verdachte bestanden': ['Bestand - ID', 'Bron passende versie - ID', 'Bron hoofdperiode - ID'], 'Bronbestanden': ['ID']}
DOSSIER_DL = ['Regels Dossierlijst', 'Regels tabblad dossierlijst (= kolom AA Version #)', 'Bron Dossierlijst', 'Opdrachtgevers Dossierlijst']
VERSIE_DL = ['Opdrachtgever Dossierlijst', 'Gekoppelde regel(s) Dossierlijst']
VELDEN_VERSIE = ['Omschrijving', 'Datum', 'Wijziging', 'Status', 'Opdrachtgever (map)', 'Rapportdata hoofdperiode', 'Aantal bestanden', 'Signalering',
                 'Bron datum - soort', 'Bron datum - bestand', 'Toelichting wijziging']
DATUMKOLOMMEN = {'Eerste datum', 'Laatste datum', 'Datum', 'Datum versie (hoofdperiode)', 'Datum in bestandsnaam', 'Waarderingsdatum', 'Datum in naam'}
WIJZ_KOP = ['Dossiernummer', 'Omschrijving', 'Soort', 'LinkTitle', 'Veld', 'Oud', 'Nieuw']
BEST_KOP = ['Soort', 'Dossiernummer', 'Versie', 'Bestandsnaam', 'Gewijzigd', 'Oud pad', 'Nieuw pad']
SCANKOP = ['Submap', 'Bestandsnaam', 'Extensie', 'Bytes', 'Grootte', 'Gewijzigd', 'AlleenLezen', 'RelatiefPad', 'VolledigPad']
LABELS = ['Datum scan', 'Vorige scan', 'Bijgewerkt op', 'Hoogste dossiernummer Dossierlijst', 'Dossierlijst', 'Deze run', 'Bestands-ID']


class Stop(Exception):
    """Bewust gestopt: niets gepubliceerd."""


def meld(*a):
    print(*a, flush=True)


def g(n):
    """Getal met punt als duizendtalscheiding."""
    return f'{n:,}'.replace(',', '.')


# ---------------------------------------------------------------- hulpjes
def vijf(v):
    """Dossiernummer als tekst met voorloopnullen."""
    if v is None: return ''
    s = str(v).strip()
    m = re.match(r'^(\d+)(\.0)?$', s)
    return m[1].zfill(5) if m else s


def als_int(v):
    try: return int(float(v))
    except (TypeError, ValueError): return v


def als_datum(v):
    if isinstance(v, dt.datetime): return v.date()
    if isinstance(v, dt.date): return v
    if isinstance(v, str):
        for f in ('%d-%m-%Y', '%Y-%m-%d'):
            try: return dt.datetime.strptime(v.strip()[:10], f).date()
            except ValueError: pass
    return v


def als_tijd(v):
    """Gewijzigd -> datetime op de minuut, of date als er geen tijd bekend is."""
    if isinstance(v, dt.datetime): return v.replace(second=0, microsecond=0)
    if isinstance(v, dt.date): return v
    if isinstance(v, str):
        s = v.strip()
        for f in ('%Y-%m-%d %H:%M', '%d-%m-%Y %H:%M', '%Y-%m-%d %H:%M:%S'):
            try: return dt.datetime.strptime(s, f)
            except ValueError: pass
        d = als_datum(s)
        if isinstance(d, dt.date): return d
    return None


def zelfde_tijd(oud, nieuw):
    if oud is None: return False
    if isinstance(oud, dt.datetime): return oud == nieuw
    return oud == nieuw.date()          # oude waarde zonder tijd: alleen de datum vergelijken


def tekst(v):
    if v is None: return ''
    if isinstance(v, dt.datetime): return v.strftime('%d-%m-%Y %H:%M') if (v.hour or v.minute) else v.strftime('%d-%m-%Y')
    if isinstance(v, dt.date): return v.strftime('%d-%m-%Y')
    if isinstance(v, float) and v.is_integer(): return str(int(v))
    return str(v)


def normaliseer(blad, rijen):
    for r in rijen:
        for k in list(r):
            if k == 'Dossiernummer': r[k] = vijf(r[k])
            elif k in ('Versie', 'Aantal versies gevonden', 'Hoogste versie', 'Aantal bestanden', 'Regels Dossierlijst',
                       'Regels tabblad dossierlijst (= kolom AA Version #)', 'Aantal aandachtspunten'):
                r[k] = als_int(r[k]) if r[k] not in (None, '') else None
            elif k in DATUMKOLOMMEN: r[k] = als_datum(r[k]) if r[k] not in (None, '') else None
            elif k == 'Gewijzigd': r[k] = als_tijd(r[k])
            elif r[k] is not None and not isinstance(r[k], str) and k.endswith('ID'): r[k] = tekst(r[k])
            elif isinstance(r[k], str) and r[k] == '': r[k] = None


def map_ids(v, kaart):
    """Een of meer ID's (gescheiden door ; of ,) omzetten met kaart."""
    if v in (None, ''): return v
    s = str(v)
    delen = re.split(r'(\s*[;,]\s*)', s)
    return ''.join(kaart.get(d, d) if i % 2 == 0 else d for i, d in enumerate(delen))


# ---------------------------------------------------------------- invoer
def lees_scan(pad, schijf):
    """-> (meetellende bestanden {pad lower: bestand}, alle paden lower, aantal regels)."""
    if not os.path.isfile(pad): raise Stop(f'Bestandslijst niet gevonden: {pad}')
    cur, alle, n = {}, set(), 0
    with open(pad, encoding='utf-8-sig', newline='') as f:
        lezer = csv.DictReader(f, delimiter=';')
        ontbreekt = [k for k in SCANKOP if k not in (lezer.fieldnames or [])]
        if ontbreekt: raise Stop(f'Bestandslijst {pad} mist kolommen: {", ".join(ontbreekt)}')
        for r in lezer:
            n += 1
            p = r['VolledigPad'].lower()
            alle.add(p)
            try:
                b = regels.bestand(r, schijf)
            except ValueError:
                raise Stop(f'Onleesbare regel {n + 1} in {pad}: Gewijzigd = {r.get("Gewijzigd")!r}')
            if b: cur[p] = b
    if n == 0: raise Stop(f'Bestandslijst {pad} is leeg. Was de schijf bereikbaar?')
    return cur, alle, n


def lees_basis(pad):
    if not os.path.isfile(pad): raise Stop(f'Excel niet gevonden: {pad}')
    t0 = time.time()
    oud = excel.lees(pad, alleen=set(CONTRACT))
    b = oud['bladen']
    fouten = []
    for blad, kop in CONTRACT.items():
        if blad not in b: fouten.append(f'tabblad {blad} ontbreekt'); continue
        mist = [k for k in kop if k not in b[blad]['kop']]
        if mist: fouten.append(f'{blad}: kolom(men) ' + ', '.join(mist) + ' ontbreken')
    if fouten: raise Stop('De Excel past niet bij het contract (CLAUDE.md par. 6): ' + '; '.join(fouten))
    for blad in b: normaliseer(blad, b[blad]['rijen'])
    meld(f'  Excel gelezen in {time.time() - t0:.0f} s: ' + ', '.join(f'{k} {g(len(v["rijen"]))}' for k, v in b.items()))
    return oud


def kenmerk(toelichting, label):
    for r in toelichting:
        if r and str(r[0]).strip() == label and len(r) > 1: return r[1]
    return None


def hoogste_dl(oud):
    v = kenmerk(oud['toelichting'], 'Hoogste dossiernummer Dossierlijst')
    if v not in (None, ''): return int(v)
    kand = []
    for r in oud['bladen']['Dossiers']['rijen']:
        m = re.search(r'Na laatste nummer Dossierlijst \((\d+)\)', str(r.get('Bron Dossierlijst') or ''))
        if m: kand.append(int(m[1]))
        if (r.get('Regels Dossierlijst') or 0) > 0 and str(r['Dossiernummer']).isdigit(): kand.append(int(r['Dossiernummer']))
    for r in oud['bladen']['Aandachtspunten']['rijen']:
        m = re.search(r'lijst loopt t/m (\d+)', str(r.get('Toelichting') or ''))
        if m: kand.append(int(m[1]))
    return max(kand) if kand else 0


DL_OMS = re.compile(r'(?i)\b(dossierlijst|joost|dosserlijstarchive)!')


def bevroren(d, oud_dos, oud_ver_per_dos, oud_iss_per_dos):
    o = oud_dos.get(d)
    if o is None: return None
    uit_dl = bool(DL_OMS.search(str(o.get('Bron omschrijving') or '')))
    return dict(heeft_dl=(o.get('Regels Dossierlijst') or 0) > 0,
                oms=(o.get('Omschrijving') or '') if uit_dl else None, omsb=o.get('Bron omschrijving') if uit_dl else None,
                dossier_dl={k: o[k] for k in DOSSIER_DL if k in o},
                versie_dl={v['LinkTitle']: {k: v.get(k) for k in VERSIE_DL} for v in oud_ver_per_dos.get(d, [])},
                dl_issues=[dict(i) for i in oud_iss_per_dos.get(d, []) if i.get('Type') in regels.DL_TYPES])


# ---------------------------------------------------------------- de run
def bijwerken(a):
    t0 = time.time()
    nu = dt.datetime.now().replace(microsecond=0)
    scandatum = dt.datetime.strptime(a.scandatum, '%Y-%m-%d %H:%M')
    werkmap = Path(a.werkmap); werkmap.mkdir(parents=True, exist_ok=True)
    meld(f'Bijwerken inventarisatie, scan van {scandatum:%d-%m-%Y %H:%M}')

    meld('1. Vorige Excel lezen')
    oud = lees_basis(a.excel)
    B = oud['bladen']
    maxdl = hoogste_dl(oud)

    # Oude ID's (ook volgnummers uit de eerste inventarisatie) omzetten naar de stabiele bestands-ID.
    kaart = {}
    for r in B['Bronbestanden']['rijen']:
        if r.get('Volledig pad'): kaart[tekst(r.get('ID'))] = regels.fid(r['Volledig pad'])
    omgezet = sum(1 for k, v in kaart.items() if k != v)
    for blad, kolommen in ID_KOLOMMEN.items():
        for r in B[blad]['rijen']:
            for k in kolommen:
                if k in r: r[k] = map_ids(r[k], kaart)
    if omgezet: meld(f'  {g(omgezet)} oude bestands-ID\'s omgezet naar de stabiele ID')

    bekend = {}
    for r in B['Bronbestanden']['rijen']:
        if r.get('Volledig pad'): bekend[r['Volledig pad'].lower()] = r

    meld('2. Bestandslijsten lezen')
    cur, alle, n = {}, set(), 0
    for pad, schijf in ((a.dossiers, 'dossiers'), (a.archief, 'archief')):
        c, al, k = lees_scan(pad, schijf)
        meld(f'  {os.path.basename(pad)}: {g(k)} bestanden, waarvan {g(len(c))} meetellend')
        cur.update(c); alle |= al; n += k

    meld('3. Vergelijken met de vorige Excel')
    nieuw = [f for p, f in cur.items() if p not in bekend]
    gewijzigd = [(bekend[p], f) for p, f in cur.items() if p in bekend and not zelfde_tijd(bekend[p].get('Gewijzigd'), f['mod'])]
    weg = [r for p, r in bekend.items() if p not in cur and p not in alle]
    telt_niet = [r for p, r in bekend.items() if p not in cur and p in alle]
    # Verplaatst: zelfde naam, wijzigingsdatum en dossier, ander pad (bijv. van Dossiers naar Archief).
    kandidaat = defaultdict(list)
    for f in nieuw: kandidaat[(f['naam'].lower(), f['mod'], f['dos'])].append(f)
    verplaatst, verhuis = [], {}
    for r in weg:
        tijd = r.get('Gewijzigd')
        lijst = kandidaat.get((str(r.get('Bestandsnaam') or '').lower(), tijd, r.get('Dossiernummer'))) if isinstance(tijd, dt.datetime) else None
        if lijst:
            f = lijst.pop(0); verplaatst.append((r, f)); verhuis[r['ID']] = f['fid']
    vp_oud = {id(r) for r, _ in verplaatst}; vp_nieuw = {f['fid'] for _, f in verplaatst}
    nieuw = [f for f in nieuw if f['fid'] not in vp_nieuw]
    weg = [r for r in weg if id(r) not in vp_oud]
    meld(f'  nieuw {len(nieuw)}, gewijzigd {len(gewijzigd)}, verdwenen {len(weg)}, verplaatst {len(verplaatst)}, '
         f'telt niet meer mee {len(telt_niet)} (van {g(len(bekend))} bekende bestanden)')
    grens = max(50, round(0.02 * len(bekend)))
    if len(weg) > grens and not a.forceer:
        raise Stop(f'{len(weg)} bestanden zijn verdwenen (grens {grens}). Dat wijst eerder op een onvolledige scan (schijf niet bereikbaar, '
                   'map zonder toegang) dan op echt verwijderde bestanden. Niets gepubliceerd. Klopt het toch, draai dan opnieuw met -Forceer.')

    vuil = {f['dos'] for f in nieuw} | {f['dos'] for _, f in gewijzigd} | {r['Dossiernummer'] for r in weg + telt_niet}
    for r, f in verplaatst: vuil |= {r['Dossiernummer'], f['dos']}
    oud_dos = {r['Dossiernummer']: r for r in B['Dossiers']['rijen']}
    if a.alles:
        vuil |= {f['dos'] for f in cur.values()} | {r['Dossiernummer'] for r in B['Versies']['rijen']}
    meld(f'  {len(vuil)} dossiers opnieuw doorrekenen')

    meld('4. Doorrekenen')
    per_dos = defaultdict(list)
    for f in cur.values(): per_dos[f['dos']].append(f)
    oud_ver = defaultdict(list); oud_iss = defaultdict(list); oud_vd = defaultdict(list); oud_bron = defaultdict(list)
    for r in B['Versies']['rijen']: oud_ver[r['Dossiernummer']].append(r)
    for r in B['Aandachtspunten']['rijen']: oud_iss[r['Dossiernummer']].append(r)
    for r in B['Verdachte bestanden']['rijen']: oud_vd[r['Dossiernummer']].append(r)
    for r in B['Bronbestanden']['rijen']: oud_bron[r['Dossiernummer']].append(r)

    def reken(d):
        bev = bevroren(d, oud_dos, oud_ver, oud_iss)
        if bev:          # bevroren Dossierlijst-aandachtspunten: verplaatste bronbestanden volgen
            for i in bev['dl_issues']:
                for k in ('Bron 1', 'Bron 2'):
                    if i.get(f'{k} - ID') in verhuis: i[f'{k} - ID'] = verhuis[i[f'{k} - ID']]
        return regels.bereken_dossier(d, per_dos.get(d, []), maxdl, bev), bev

    uit = {k: [] for k in ('Dossiers', 'Versies', 'Aandachtspunten', 'Verdachte bestanden', 'Bronbestanden')}
    for d, r in oud_dos.items():
        if d not in vuil: uit['Dossiers'].append(r)
    for blad, bron in (('Versies', oud_ver), ('Aandachtspunten', oud_iss), ('Verdachte bestanden', oud_vd), ('Bronbestanden', oud_bron)):
        for d, rijen in bron.items():
            if d not in vuil: uit[blad].extend(rijen)
    nieuw_per_dos, vervallen = {}, []
    for d in sorted(vuil):
        res, bev = reken(d)
        if res is None:
            o = oud_dos.get(d)
            if o and bev and bev['heeft_dl']:
                rij = {k: o.get(k) for k in o}
                rij.update({'Opdrachtgever (laatste)': None, 'Aantal versies gevonden': 0, 'Hoogste versie': None, 'Gevonden versies': None,
                            'Ontbrekende versies': None, 'Eerste datum': None, 'Laatste datum': None,
                            'Status laatste versie': 'Geen bestanden met dossiernummer-versie gevonden', 'Aantal aandachtspunten': 0,
                            'Aandachtspunten': None, 'Map laatste versie': None})
                uit['Dossiers'].append(rij)
            if o: vervallen.append(d)
            continue
        # Kolommen die niet in het contract staan (bijv. eigen kolommen) overnemen uit de vorige regel.
        o = oud_dos.get(d)
        if o:
            for k, v in o.items(): res['dossier'].setdefault(k, v)
        ov = {v['LinkTitle']: v for v in oud_ver.get(d, [])}
        for v in res['versies']:
            for k, w in ov.get(v['LinkTitle'], {}).items(): v.setdefault(k, w)
        nieuw_per_dos[d] = res
        uit['Dossiers'].append(res['dossier'])
        uit['Versies'].extend(res['versies']); uit['Aandachtspunten'].extend(res['issues'])
        uit['Verdachte bestanden'].extend(res['verdacht']); uit['Bronbestanden'].extend(res['bron'])
    uit['Dossiers'].sort(key=lambda r: r['Dossiernummer'])
    uit['Versies'].sort(key=lambda r: (r['Dossiernummer'], r['Versie'] or 0))
    for blad in ('Aandachtspunten', 'Verdachte bestanden'): uit[blad].sort(key=lambda r: r['Dossiernummer'])
    uit['Bronbestanden'].sort(key=lambda r: (r['Dossiernummer'], r.get('Versie') or 0, r.get('Gewijzigd') or dt.datetime.min, r.get('Volledig pad') or ''))
    uit['Dossierlijst zonder bestand'] = B['Dossierlijst zonder bestand']['rijen']

    meld('5. Wijzigingen vastleggen')
    wijz, best = wijzigingen(vuil, oud_dos, oud_ver, oud_iss, nieuw_per_dos, vervallen, nieuw, gewijzigd, weg, telt_niet, verplaatst)
    tel = Counter(w['Soort'] for w in wijz)
    samenvatting = (f"{len(nieuw)} nieuwe, {len(gewijzigd)} gewijzigde, {len(weg)} verdwenen en {len(verplaatst)} verplaatste bestanden; "
                    f"{len(vuil)} dossiers herberekend; {tel['Nieuw dossier']} nieuwe dossiers, {tel['Nieuwe versie']} nieuwe versies, "
                    f"{len({w['LinkTitle'] for w in wijz if w['Soort'] == 'Versie gewijzigd'})} gewijzigde versies, "
                    f"{tel['Aandachtspunt nieuw']} nieuwe en {tel['Aandachtspunt opgelost']} opgeloste aandachtspunten")
    meld('  ' + samenvatting)

    vorige = kenmerk(oud['toelichting'], 'Datum scan')
    toel = [{'Kenmerk': 'Datum scan', 'Waarde': scandatum},
            {'Kenmerk': 'Vorige scan', 'Waarde': vorige if vorige else 'onbekend (vorige Excel is de eerste inventarisatie)'},
            {'Kenmerk': 'Bijgewerkt op', 'Waarde': nu},
            {'Kenmerk': 'Hoogste dossiernummer Dossierlijst', 'Waarde': maxdl},
            {'Kenmerk': 'Dossierlijst', 'Waarde': 'Wordt sinds 15-12-2026 niet meer gelezen. Alles wat uit de Dossierlijst komt (omschrijvingen, '
                                                   'gekoppelde regels, tabblad Dossierlijst zonder bestand en de aandachtspunten daarover) staat bevroren '
                                                   'op de stand van de eerste inventarisatie. Nieuwe versies worden niet aan de Dossierlijst gekoppeld.'},
            {'Kenmerk': 'Deze run', 'Waarde': samenvatting},
            {'Kenmerk': 'Bestands-ID', 'Waarde': 'Eerste 12 tekens van sha1 over het volledige pad in kleine letters (CLAUDE.md 7.2).'}]
    for r in oud['toelichting']:
        if r and str(r[0]).strip() in LABELS: continue
        if r and str(r[0]).strip() == 'Kenmerk': continue
        if r and str(r[0]).strip() == 'Eerdere toelichting':
            tekstje = tekst(r[1]) if len(r) > 1 else ''
        else:
            tekstje = ' '.join(tekst(v) for v in r if v not in (None, ''))
        if tekstje: toel.append({'Kenmerk': 'Eerdere toelichting', 'Waarde': tekstje})

    def kop(blad):
        k = list(B[blad]['kop']) if blad in B else []
        for c in CONTRACT[blad]:
            if c not in k: k.append(c)
        return k

    bladen = [
        dict(naam='Toelichting', kop=['Kenmerk', 'Waarde'], rijen=toel, filter=False, tijd={'Waarde'}),
        dict(naam='Wijzigingen deze run', kop=WIJZ_KOP, rijen=wijz),
        dict(naam='Dossiers', kop=kop('Dossiers'), rijen=uit['Dossiers']),
        dict(naam='Versies', kop=kop('Versies'), rijen=uit['Versies']),
        dict(naam='Aandachtspunten', kop=kop('Aandachtspunten'), rijen=uit['Aandachtspunten']),
        dict(naam='Verdachte bestanden', kop=kop('Verdachte bestanden'), rijen=uit['Verdachte bestanden']),
        dict(naam='Dossierlijst zonder bestand', kop=kop('Dossierlijst zonder bestand'), rijen=uit['Dossierlijst zonder bestand']),
        dict(naam='Bestanden deze run', kop=BEST_KOP, rijen=best, tijd={'Gewijzigd'}),
        dict(naam='Bronbestanden', kop=kop('Bronbestanden'), rijen=uit['Bronbestanden']),
    ]

    meld('6. Nieuwe Excel schrijven')
    stam = Path(a.excel).stem
    tijdelijk = werkmap / f'{stam} nieuw.xlsx'
    t1 = time.time()
    excel.schrijf(str(tijdelijk), bladen)
    meld(f'  {tijdelijk} ({tijdelijk.stat().st_size / 1e6:.1f} MB, {time.time() - t1:.0f} s)')

    meld('7. Controles')
    uitslag = controles(uit, cur, vuil, str(tijdelijk), per_dos, maxdl, oud_dos, oud_ver, oud_iss, a)
    blok = [c for c in uitslag if c[1] is False]
    for naam, ok, toel_ in uitslag:
        meld(f"  {'OK  ' if ok else ('LET OP' if ok is None else 'FOUT')} {naam}: {toel_}")
    log = dict(scan=f'{scandatum:%Y-%m-%d %H:%M}', start=nu.isoformat(sep=' '), nieuw=len(nieuw), gewijzigd=len(gewijzigd), verdwenen=len(weg),
               verplaatst=len(verplaatst), vuil=len(vuil), controles='fout' if blok else 'ok')
    if blok:
        schrijf_log(werkmap, log, 'niet gepubliceerd (controle mislukt)')
        raise Stop(f'{len(blok)} controle(s) mislukt. Niets gepubliceerd; de vorige Excel blijft staan. Het nieuwe bestand staat ter inzage in {tijdelijk}.')

    if a.proef:
        schrijf_log(werkmap, log, 'proef, niet gepubliceerd')
        meld(f'Proefrun: niets gepubliceerd. Resultaat: {tijdelijk}')
        return 0

    meld('8. Publiceren')
    publiceer(Path(a.excel), Path(a.oud_map), tijdelijk, vorige, oud['opgeslagen'])
    schrijf_log(werkmap, log, 'gepubliceerd')
    meld(f'Klaar in {time.time() - t0:.0f} s.')
    return 0


def wijzigingen(vuil, oud_dos, oud_ver, oud_iss, nieuw_per_dos, vervallen, nieuw, gewijzigd, weg, telt_niet, verplaatst):
    wijz = []
    def w(d, oms, soort, lt='', veld='', oud='', nieuw_=''):
        wijz.append({'Dossiernummer': d, 'Omschrijving': oms, 'Soort': soort, 'LinkTitle': lt, 'Veld': veld, 'Oud': tekst(oud), 'Nieuw': tekst(nieuw_)})
    # bestanden, per dossier samengevat
    best = []
    perd = defaultdict(Counter)
    for f in nieuw:
        best.append({'Soort': 'Nieuw', 'Dossiernummer': f['dos'], 'Versie': f['ver'], 'Bestandsnaam': f['naam'], 'Gewijzigd': f['mod'], 'Nieuw pad': f['pad']})
        perd[f['dos']]['nieuw'] += 1
    for r, f in gewijzigd:
        best.append({'Soort': 'Gewijzigd', 'Dossiernummer': f['dos'], 'Versie': f['ver'], 'Bestandsnaam': f['naam'], 'Gewijzigd': f['mod'], 'Nieuw pad': f['pad']})
        perd[f['dos']]['gewijzigd'] += 1
    for r in weg:
        best.append({'Soort': 'Verdwenen', 'Dossiernummer': r['Dossiernummer'], 'Versie': r.get('Versie'), 'Bestandsnaam': r.get('Bestandsnaam'),
                     'Gewijzigd': r.get('Gewijzigd'), 'Oud pad': r.get('Volledig pad')})
        perd[r['Dossiernummer']]['verdwenen'] += 1
    for r in telt_niet:
        best.append({'Soort': 'Telt niet meer mee (regels)', 'Dossiernummer': r['Dossiernummer'], 'Versie': r.get('Versie'),
                     'Bestandsnaam': r.get('Bestandsnaam'), 'Gewijzigd': r.get('Gewijzigd'), 'Oud pad': r.get('Volledig pad')})
        perd[r['Dossiernummer']]['telt niet meer mee'] += 1
    for r, f in verplaatst:
        best.append({'Soort': 'Verplaatst', 'Dossiernummer': f['dos'], 'Versie': f['ver'], 'Bestandsnaam': f['naam'], 'Gewijzigd': f['mod'],
                     'Oud pad': r.get('Volledig pad'), 'Nieuw pad': f['pad']})
        naar = '\\'.join(f['pad'].split('\\')[:2])
        perd[f['dos']][f'verplaatst naar {naar}'] += 1
    best.sort(key=lambda b: (b['Dossiernummer'], b['Soort'], b.get('Versie') or 0, b.get('Bestandsnaam') or ''))

    for d in sorted(vuil):
        res = nieuw_per_dos.get(d)
        o = oud_dos.get(d)
        oms = (res['dossier']['Omschrijving'] if res else (o or {}).get('Omschrijving')) or ''
        if perd.get(d): w(d, oms, 'Bestanden', nieuw_=', '.join(f'{n} {k}' for k, n in perd[d].items()))
        if res and not o: w(d, oms, 'Nieuw dossier', nieuw_=f"{len(res['versies'])} versie(s)")
        if d in vervallen: w(d, oms, 'Dossier zonder bestanden', oud=f"{len(oud_ver.get(d, []))} versie(s)")
        if res and o and (o.get('Omschrijving') or '') != (res['dossier']['Omschrijving'] or ''):
            w(d, oms, 'Dossier gewijzigd', veld='Omschrijving', oud=o.get('Omschrijving'), nieuw_=res['dossier']['Omschrijving'])
        ov = {v['LinkTitle']: v for v in oud_ver.get(d, [])}
        nv = {v['LinkTitle']: v for v in (res['versies'] if res else [])}
        for lt in sorted(set(ov) | set(nv)):
            if lt not in ov:
                v = nv[lt]; w(d, oms, 'Nieuwe versie', lt, nieuw_=f"{v['Status']} {tekst(v['Datum'])}")
            elif lt not in nv:
                v = ov[lt]; w(d, oms, 'Versie vervallen', lt, oud=f"{v.get('Status')} {tekst(v.get('Datum'))}")
            else:
                for k in VELDEN_VERSIE:
                    if tekst(ov[lt].get(k)) != tekst(nv[lt].get(k)): w(d, oms, 'Versie gewijzigd', lt, k, ov[lt].get(k), nv[lt].get(k))
        sl = lambda i: (i.get('Type'), tekst(i.get('Toelichting')))
        oi = Counter(sl(i) for i in oud_iss.get(d, [])); ni = Counter(sl(i) for i in (res['issues'] if res else []))
        for (typ, tl), n in (ni - oi).items():
            for _ in range(n): w(d, oms, 'Aandachtspunt nieuw', veld=typ, nieuw_=tl)
        for (typ, tl), n in (oi - ni).items():
            for _ in range(n): w(d, oms, 'Aandachtspunt opgelost', veld=typ, oud=tl)
    return wijz, best


def controles(uit, cur, vuil, pad, per_dos, maxdl, oud_dos, oud_ver, oud_iss, a):
    """CLAUDE.md par. 9, aangepast: de Dossierlijst wordt niet meer gelezen (controle 1 vervalt).
    Elke uitslag: (naam, True | False | None, toelichting). False blokkeert het publiceren, None is een waarschuwing."""
    u = []
    bron = {r['ID']: r for r in uit['Bronbestanden']}
    # 2. bron datum hoort bij dezelfde versie en de datum klopt
    fout_vuil, fout_rest = [], []
    for v in uit['Versies']:
        b = bron.get(v.get('Bron datum - ID'))
        ok = b is not None and b.get('Dossiernummer') == v['Dossiernummer'] and b.get('Versie') == v['Versie']
        if ok:
            if str(v.get('Bron datum - soort') or '').startswith('Oudste wijzigingsdatum'):
                verwacht = b['Gewijzigd'].date() if isinstance(b.get('Gewijzigd'), dt.datetime) else b.get('Gewijzigd')
            else:
                verwacht = b.get('Datum in naam')
            ok = verwacht == v.get('Datum')
        if not ok: (fout_vuil if v['Dossiernummer'] in vuil else fout_rest).append(v['LinkTitle'])
    u.append(('Bron datum per versie', False if fout_vuil else (None if fout_rest else True),
              f"{g(len(uit['Versies']) - len(fout_vuil) - len(fout_rest))} van {g(len(uit['Versies']))} kloppen"
              + (f"; fout in herberekende versies: {', '.join(fout_vuil[:10])}" if fout_vuil else '')
              + (f"; afwijkend in ongewijzigde versies (uit de vorige Excel): {len(fout_rest)}, bijv. {', '.join(fout_rest[:5])}" if fout_rest else '')))
    # 2b. elke bestands-ID waarnaar verwezen wordt, staat op Bronbestanden
    zoek = [('Versies', k) for k in ID_KOLOMMEN['Versies']] + [('Aandachtspunten', k) for k in ID_KOLOMMEN['Aandachtspunten']] + \
           [('Verdachte bestanden', k) for k in ID_KOLOMMEN['Verdachte bestanden']]
    mis_vuil, mis_rest, totaal = 0, 0, 0
    for blad, k in zoek:
        for r in uit[blad]:
            for i in re.split(r'\s*[;,]\s*', str(r.get(k) or '')):
                if not i: continue
                totaal += 1
                if i not in bron:
                    if r['Dossiernummer'] in vuil: mis_vuil += 1
                    else: mis_rest += 1
    u.append(('Verwijzingen naar bronbestanden', False if mis_vuil else (None if mis_rest else True),
              f'{g(totaal - mis_vuil - mis_rest)} van {g(totaal)} gevonden' + (f'; {mis_rest} ontbreken in ongewijzigde regels uit de vorige Excel' if mis_rest else '')))
    # 3. elk pad bestaat in de nieuwe scan
    paden = [r['Volledig pad'] for r in uit['Bronbestanden']]
    mis = [p for p in paden if p.lower() not in cur]
    u.append(('Paden bestaan in de scan', not mis, f'{g(len(paden) - len(mis))} van {g(len(paden))}' + (f'; bijv. {mis[0]}' if mis else '')))
    # 4. aantal versies = unieke (dossier, versie) op Bronbestanden
    paren = {(r['Dossiernummer'], r['Versie']) for r in uit['Bronbestanden']}
    vs = {(v['Dossiernummer'], v['Versie']) for v in uit['Versies']}
    u.append(('Versies gelijk aan bronbestanden', paren == vs, f'{g(len(vs))} versies, {g(len(paren))} op Bronbestanden'))
    # 5. geen dubbele sleutels
    dub = [n for n, lijst in (('LinkTitle', [v['LinkTitle'] for v in uit['Versies']]), ('bestands-ID', [r['ID'] for r in uit['Bronbestanden']]),
                              ('Dossiernummer', [r['Dossiernummer'] for r in uit['Dossiers']])) if len(lijst) != len(set(lijst))]
    u.append(('Geen dubbele sleutels', not dub, 'LinkTitle, bestands-ID, Dossiernummer' + (f'; dubbel: {", ".join(dub)}' if dub else '')))
    # 6. Excel opnieuw openen (geen controle op links meer: de Excel heeft geen hyperlinks, besloten 15-12-2026): tabbladen en kolomkoppen
    terug = excel.lees(pad, alleen=set(CONTRACT))['bladen']
    mist = [f'{b}: {k}' for b, ks in CONTRACT.items() for k in ks if b not in terug or k not in terug[b]['kop']]
    aantallen_ok = all(len(terug[b]['rijen']) == len(uit[b]) for b in CONTRACT if b in terug)
    u.append(('Excel opnieuw gelezen', not mist and aantallen_ok, 'tabbladen, kolomkoppen en aantallen kloppen' if not mist and aantallen_ok
              else f'ontbreekt: {", ".join(mist[:5])}; aantallen gelijk: {aantallen_ok}'))
    # 7. steekproef: 50 niet-herberekende dossiers opnieuw doorrekenen en vergelijken
    rest = sorted(d for d in per_dos if d not in vuil and d in oud_dos)
    rnd = random.Random(20261215)
    steek = rnd.sample(rest, min(50, len(rest)))
    gelijk, verschil = 0, []
    for d in steek:
        res = regels.bereken_dossier(d, per_dos[d], maxdl, bevroren(d, oud_dos, oud_ver, oud_iss))
        ov = {v['LinkTitle']: v for v in oud_ver.get(d, [])}
        nv = {v['LinkTitle']: v for v in res['versies']}
        afw = [f'{lt} {k}' for lt in set(ov) | set(nv) for k in VELDEN_VERSIE
               if tekst((ov.get(lt) or {}).get(k)) != tekst((nv.get(lt) or {}).get(k))]
        if afw: verschil.append(f"{d} ({afw[0]})")
        else: gelijk += 1
    u.append(('Steekproef ongewijzigde dossiers', True if not verschil else None,
              f'{gelijk} van {len(steek)} gelijk na opnieuw doorrekenen' + (f'; afwijkend: {", ".join(verschil[:5])}' if verschil else '')))
    return u


def naam_oud(map_, stam, vorige, opgeslagen, excel_pad):
    if isinstance(vorige, dt.datetime): label = f'scan {vorige:%Y-%m-%d}'
    elif isinstance(opgeslagen, dt.datetime): label = f'stand {opgeslagen:%Y-%m-%d}'
    else: label = f'stand {dt.datetime.fromtimestamp(os.path.getmtime(excel_pad)):%Y-%m-%d}'
    doel = map_ / f'{stam} {label}.xlsx'; n = 2
    while doel.exists(): doel = map_ / f'{stam} {label} ({n}).xlsx'; n += 1
    return doel


def publiceer(doel, oud_map, tijdelijk, vorige, opgeslagen):
    oud_map.mkdir(parents=True, exist_ok=True)
    kopie = None
    if doel.exists():
        kopie = naam_oud(oud_map, doel.stem, vorige, opgeslagen, doel)
        try:
            shutil.copy2(doel, kopie)
        except PermissionError:
            raise Stop(f'{doel.name} kon niet worden gelezen om te bewaren (op slot?). Niets gepubliceerd. Probeer het later opnieuw met -ZonderScan; '
                       f'de nieuwe versie staat klaar in {tijdelijk}.')
        meld(f'  vorige versie bewaard: {kopie}')
    tussen = doel.with_name(doel.stem + ' (wordt geplaatst).xlsx')
    shutil.copyfile(tijdelijk, tussen)
    try:
        os.replace(tussen, doel)
    except PermissionError:
        # Niet vervangen: de oude Excel staat er nog, dus ook de kopie in .oud weghalen (anders komt er bij elke poging één bij).
        for weg in (tussen, kopie):
            if weg is None: continue
            try: os.remove(weg)
            except OSError: pass
        raise Stop(f'{doel.name} kon niet worden vervangen: het bestand is waarschijnlijk geopend in Excel. Sluit het en draai bijwerken '
                   f'opnieuw met -ZonderScan (de scan hoeft niet over). De nieuwe versie staat klaar in {tijdelijk}.')
    meld(f'  geplaatst: {doel}')


def schrijf_log(werkmap, log, uitkomst):
    pad = werkmap / 'bijwerken-log.csv'
    nieuw = not pad.exists()
    with open(pad, 'a', encoding='utf-8-sig' if nieuw else 'utf-8', newline='') as f:
        s = csv.writer(f, delimiter=';')
        if nieuw: s.writerow(list(log) + ['uitkomst'])
        s.writerow(list(log.values()) + [uitkomst])


def main(argv=None):
    p = argparse.ArgumentParser(description='Werkt de inventarisatie-Excel bij met een nieuwe scan.')
    p.add_argument('--excel', required=True, help='de Excel die wordt bijgewerkt (dossiers.xlsx)')
    p.add_argument('--oud-map', required=True, help='map voor de vorige versies')
    p.add_argument('--dossiers', required=True, help='bestandslijst T:\\Dossiers (csv)')
    p.add_argument('--archief', required=True, help='bestandslijst T:\\Archief (csv)')
    p.add_argument('--scandatum', required=True, help='moment van de scan, "jjjj-mm-dd uu:mm"')
    p.add_argument('--werkmap', required=True, help='map voor het tijdelijke bestand en het logboek')
    p.add_argument('--proef', action='store_true', help='alles doen behalve publiceren')
    p.add_argument('--alles', action='store_true', help='alle dossiers opnieuw doorrekenen, niet alleen de gewijzigde')
    p.add_argument('--forceer', action='store_true', help='ook doorgaan als er veel bestanden verdwenen zijn')
    a = p.parse_args(argv)
    try:
        return bijwerken(a)
    except Stop as e:
        meld(f'GESTOPT: {e}')
        return 1


if __name__ == '__main__':
    sys.exit(main())
