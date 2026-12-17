"""Regels uit CLAUDE.md paragraaf 5, per dossier en zonder Dossierlijst.

De Dossierlijst wordt niet meer gelezen (besluit 15-12-2026). Wat de eerste inventarisatie
eruit haalde, staat bevroren in de Excel en komt hier binnen als `bev` (zie bijwerken.py).
Overgenomen uit testset/verwacht/referentie/referentie.py, zodat de uitkomst gelijk blijft.
Alleen standaardbibliotheek; puur en testbaar (geen bestanden, geen schijf).
"""
import re, hashlib, datetime as dt
from collections import Counter, defaultdict

TOK = re.compile(r'(?<![\d.])(\d{5})\s?[-_]\s?(\d{2})(?![\d])')
EXT = {'.pdf', '.docx', '.doc', '.xlsx', '.xlsm', '.xls'}

# Aandachtspunten die uit de Dossierlijst komen: bevroren, nooit herberekend.
DL_TYPES = ('Taxatie zonder bestand', 'Versienummer Dossierlijst niet op schijf', 'Versienummer Dossierlijst wijkt af')
BETEKENIS = {
    'Ontbrekende versie(s)': 'Bron 1 = laatste versie vóór het gat, Bron 2 = eerste versie na het gat',
    'Volgorde klopt niet': 'Bron 1 = bron datum deze versie, Bron 2 = bron datum vorige versie',
    'Versie mogelijk dubbel gebruikt': 'Bron 1 = bron datum hoofdperiode, Bron 2 = eerste afwijkend rapport (overige: tabblad Verdachte bestanden)',
    'Niet in Dossierlijst': 'Bron 1 = bron datum eerste versie',
}


def fid(pad):
    """Stabiele bestands-ID (CLAUDE.md 7.2)."""
    return hashlib.sha1(pad.lower().replace('/', '\\').encode('utf-8')).hexdigest()[:12]


def ndate(s, mod):
    """Datum in de bestandsnaam (5.2) of None."""
    d = None
    for pat, o in [(r'(?<!\d)(\d{1,2})[-.](\d{1,2})[-.](20\d{2})(?!\d)', (3, 2, 1)),
                   (r'(?<!\d)(20\d{2})[-_.](\d{2})[-_.](\d{2})(?!\d)', (1, 2, 3))]:
        m = re.search(pat, s)
        if m:
            try:
                d = dt.date(int(m[o[0]]), int(m[o[1]]), int(m[o[2]])); break
            except ValueError:
                pass
    if d is None:
        m = re.match(r'^(\d{2})(\d{2})(\d{2})\s', s)
        if m:
            try:
                d = dt.date(2000 + int(m[1]), int(m[2]), int(m[3]))
            except ValueError:
                pass
    if d is None:
        return None
    if (d - mod.date()).days > 400 or d < dt.date(2005, 1, 1):
        return None
    return d


def soort(naam, ext):
    u = naam.upper()
    if re.search('DRAFT|CONCEPT', u): return 'Concept'
    if re.search('DEFINITIEF|FINAL|_RAPPORT_DD|RAPPORT DD|SIGNED|GETEKEND', u): return 'Definitief'
    if ext in ('.xls', '.xlsx', '.xlsm'): return 'Berekening'
    return 'Rapport/overig'


def client(parts):
    i = 1
    while i < len(parts) - 1 and re.match(r'^(0\d\.|Nieuwe map|\d{4}$)', parts[i]): i += 1
    return parts[i] if i < len(parts) - 1 else ''


def adres(s):
    s = re.sub(r'\.\w+$', '', s)
    s = re.split(r'(?<![\d.])\d{5}\s?[-_]\s?\d{2}(?!\d)', s, maxsplit=1)[-1]
    s = re.split(r'(?i)DRAFT|CONCEPT|DEFINITIEF|FINAL|_RAPPORT|\bRAPPORT\b|\bd\.?d\.?\b|\bdd\b|\(\d|v\d\b', s)[0]
    s = re.sub(r'_+', ' ', s).strip(' -_,.')
    return s if len(s) >= 6 and re.search(r'[A-Za-z]{3}', s) else ''


def parse_name(naam):
    """(dossier, versie) volgens 5.1, of None."""
    m = TOK.search(naam)
    if not m: return None
    p = m.start()
    if p > 0 and naam[p - 1] == '-': return None
    if re.match(r'(?i)^(BIV|VES)\b', naam): return None
    if re.search(r'\d{5}[-_]\d{2}[-_]\d', naam): return None
    if p > 14: return None
    if m[1] == '00000' or int(m[2]) == 0: return None
    return m[1], int(m[2])


def bestand(r, schijf):
    """Eén regel uit een bestandslijst (4.1) -> bestand als dict, of None als het niet meetelt."""
    naam = r['Bestandsnaam']
    ext = r['Extensie'].lower()
    if ext not in EXT: return None
    pv = parse_name(naam)
    if not pv: return None
    mod = dt.datetime.strptime(r['Gewijzigd'], '%Y-%m-%d %H:%M')
    pad = r['VolledigPad']
    parts = r['RelatiefPad'].split('\\')
    return dict(fid=fid(pad), pad=pad, naam=naam, schijf=schijf, dos=pv[0], ver=pv[1], mod=mod, nd=ndate(naam, mod),
                soort=soort(naam, ext), client=client(parts), jaar=parts[0] if re.match(r'^20\d\d$', parts[0]) else '',
                adres=adres(naam), map=pad.rsplit('\\', 1)[0], wortel='\\'.join(pad.split('\\')[:2]))


def fd(d): return d.strftime('%d-%m-%Y') if d else ''


def _versie(d, v, L):
    """5.6: datum, bron, status en opdrachtgever van een versie. L staat op (Gewijzigd, pad)."""
    key = lambda t: (t['nd'], t['mod'], t['pad'])
    rep = sorted([t for t in L if t['soort'] in ('Definitief', 'Concept') and t['nd']], key=key)
    groups = []
    for t in rep:
        if groups and (t['nd'] - groups[-1][-1]['nd']).days <= 75: groups[-1].append(t)
        else: groups.append([t])
    main = max(groups, key=len) if groups else []
    outl = [t for g in groups if g is not main for t in g]
    defs = [t for t in main if t['soort'] == 'Definitief']
    if defs: src = max(defs, key=key); datum = src['nd']; bron = 'Rapportdatum in naam definitief rapport'
    elif main: src = max(main, key=key); datum = src['nd']; bron = 'Rapportdatum in naam conceptrapport'
    elif any(t['nd'] for t in L):
        src = max([t for t in L if t['nd']], key=key); datum = src['nd']; bron = 'Datum in bestandsnaam (geen concept/definitief)'
    else:
        src = min(L, key=lambda t: (t['mod'], t['pad'])); datum = src['mod'].date(); bron = 'Oudste wijzigingsdatum bestand (geen datum in naam)'
    so = [t['soort'] for t in L]
    laatste = lambda k: [t for t in L if t['soort'] == k][-1]
    if defs: st, sfile = 'Definitief', src['fid']
    elif main: st, sfile = 'Concept', src['fid']
    elif 'Definitief' in so: st, sfile = 'Definitief', laatste('Definitief')['fid']
    elif 'Concept' in so: st, sfile = 'Concept', laatste('Concept')['fid']
    elif all(x == 'Berekening' for x in so): st, sfile = 'Alleen berekening', L[-1]['fid']
    else: st, sfile = 'Rapport (status onbekend)', laatste('Rapport/overig')['fid']
    cl = Counter(t['client'] for t in L if t['client'] not in ('', 'Berekeningen', 'Rapporten'))
    cln = cl.most_common(1)[0][0] if cl else ''
    clf = next((t for t in L if t['client'] == cln), None) if cln else None
    ad = Counter(t['adres'] for t in L if t['adres'])
    return dict(dos=d, ver=v, datum=datum, bron=bron, dfile=src['fid'], sfile=sfile, status=st, n=len(L), client=cln,
                cfile=clf['fid'] if clf else '', clients=sorted(cl), adres=ad.most_common(1)[0][0] if ad else '',
                main=sorted({t['nd'] for t in main}), mainf=[t['fid'] for t in main], outl=[t['fid'] for t in outl],
                ngroups=len(groups), jaar=', '.join(sorted({t['jaar'] for t in L} - {''})),
                schijf=', '.join(sorted({t['schijf'] for t in L})))


def bereken_dossier(d, L, maxdl, bev=None):
    """Alle afgeleide regels van dossier d uit zijn meetellende bestanden L.

    bev: bevroren Dossierlijst-gegevens uit de vorige Excel, of None voor een nieuw dossier:
      oms, omsb        omschrijving en bron, alleen als die uit de Dossierlijst komen (anders None)
      dossier_dl       dict met de Dossierlijst-kolommen van tabblad Dossiers
      versie_dl        LinkTitle -> dict met 'Opdrachtgever Dossierlijst' en 'Gekoppelde regel(s) Dossierlijst'
      dl_issues        aandachtspunten van de typen in DL_TYPES, als rijen van tabblad Aandachtspunten
      heeft_dl         True als het dossier regels in de Dossierlijst had
    Geeft None als er geen bestanden meer zijn, anders dict met dossier, versies, issues, verdacht, bron.
    """
    if not L: return None
    bev = bev or {}
    FI = {t['fid']: t for t in L}
    G = defaultdict(list)
    for t in sorted(L, key=lambda t: (t['ver'], t['mod'], t['pad'])): G[t['ver']].append(t)
    xs = [_versie(d, v, G[v]) for v in sorted(G)]
    heeft_dl = bool(bev.get('heeft_dl'))

    if bev.get('oms') is not None:
        oms, omsb = bev['oms'], bev['omsb']
    else:
        a = [x for x in xs if x['adres']]
        oms = a[-1]['adres'] if a else ''
        omsb = f"Bestandsnaam {FI[a[-1]['dfile']]['naam']}" if a else 'Niet gevonden'

    issues, versies, verdacht = [], [], []

    def iss(typ, tl, b1='', b2=''):
        issues.append({'Dossiernummer': d, 'Omschrijving': oms, 'Type': typ, 'Toelichting': tl, 'Betekenis bronnen': BETEKENIS[typ],
                       'Bron 1 - ID': b1, 'Bron 1 - bestand': FI[b1]['naam'] if b1 else '',
                       'Bron 2 - ID': b2, 'Bron 2 - bestand': FI[b2]['naam'] if b2 else '', 'Bron Dossierlijst': ''})

    def clientmap(f_):
        if not f_: return ''
        t = FI[f_]; p = t['pad'].split('\\')
        return '\\'.join(p[:p.index(t['client']) + 1]) if t['client'] in p else ''

    vers = [x['ver'] for x in xs]; mx = max(vers); gaps = [v for v in range(1, mx) if v not in vers]
    if gaps:
        prv = [x for x in xs if x['ver'] < gaps[0]]; nxt = [x for x in xs if x['ver'] > gaps[0]][0]
        iss('Ontbrekende versie(s)', 'Versie ' + ', '.join(f'{v:02d}' for v in gaps) + ' komt in geen enkele bestandsnaam voor. Gevonden: ' + ', '.join(f'{v:02d}' for v in vers),
            prv[-1]['dfile'] if prv else '', nxt['dfile'])
    prev = None
    for x in xs:
        w = []
        if prev and x['datum'] < prev['datum'] - dt.timedelta(days=14):
            iss('Volgorde klopt niet', f"v{x['ver']:02d} ({fd(x['datum'])}) is ouder dan v{prev['ver']:02d} ({fd(prev['datum'])})", x['dfile'], prev['dfile'])
            w.append(f"Ouder dan v{prev['ver']:02d}")
        if x['ngroups'] > 1:
            od = sorted({FI[o]['nd'] for o in x['outl']})
            iss('Versie mogelijk dubbel gebruikt', f"v{x['ver']:02d} hoofdperiode rond {fd(x['datum'])}; ook rapporten met datum " + ', '.join(fd(z) for z in od), x['dfile'], x['outl'][0])
            w.append('Bestanden uit ander taxatiemoment onder deze versie')
            for o in x['outl']:
                z = FI[o]['nd']; c = [y for y in xs if y['ver'] != x['ver']]
                sug, sf = 'Geen bestaande versie met passende datum - mogelijk ontbrekende/niet genummerde versie', ''
                if c:
                    y = min(c, key=lambda y: (abs((y['datum'] - z).days), y['ver']))
                    if abs((y['datum'] - z).days) <= 45: sug, sf = f"{d}-{y['ver']:02d} (datum {fd(y['datum'])})", y['dfile']
                verdacht.append({'Dossiernummer': d, 'Staat onder versie': f"{d}-{x['ver']:02d}", 'Datum versie (hoofdperiode)': x['datum'],
                                 'Datum in bestandsnaam': z, 'Soort': FI[o]['soort'], 'Bestand - ID': o, 'Bestand': FI[o]['naam'],
                                 'Waarschijnlijk hoort bij': sug, 'Bron passende versie - ID': sf,
                                 'Bron passende versie - bestand': FI[sf]['naam'] if sf else '', 'Bron hoofdperiode - ID': x['dfile'],
                                 'Volledig pad bestand': FI[o]['pad']})
        if len(x['clients']) > 1: w.append('Meerdere opdrachtgevermappen: ' + '; '.join(x['clients']))
        if prev is None:
            wz = 'Eerste versie' if x['ver'] == 1 else f"Eerste gevonden versie (v01-v{x['ver'] - 1:02d} niet gevonden)"; tw = 'Laagste versienummer op schijf'
        elif x['client'] and prev['client'] and x['client'] != prev['client']:
            wz = f"Andere opdrachtgever ({x['client']})"; tw = f"Opdrachtgevermap {x['client']}; v{prev['ver']:02d}: {prev['client']}"
        elif (x['datum'] - prev['datum']).days > 60:
            wz = 'Herwaardering'; tw = f"Datum {(x['datum'] - prev['datum']).days} dagen na v{prev['ver']:02d}"
        else:
            wz = 'Heruitgifte / correctie binnen zelfde periode'; tw = f"Datum {(x['datum'] - prev['datum']).days} dagen na v{prev['ver']:02d}"
        if prev and abs((x['datum'] - prev['datum']).days) <= 3 and x['status'] == 'Definitief' and prev['status'] == 'Definitief':
            w.append(f"Zelfde datum als v{prev['ver']:02d}")
        lt = f"{d}-{x['ver']:02d}"
        vdl = (bev.get('versie_dl') or {}).get(lt, {})
        s = FI[x['dfile']]
        versies.append({'LinkTitle': lt, 'Dossiernummer': d, 'Versie': x['ver'], 'Omschrijving': oms, 'Datum': x['datum'],
                        'Wijziging': wz, 'Status': x['status'], 'Opdrachtgever (map)': x['client'],
                        'Opdrachtgever Dossierlijst': vdl.get('Opdrachtgever Dossierlijst') or '',
                        'Rapportdata hoofdperiode': ', '.join(fd(z) for z in x['main']), 'Aantal bestanden': x['n'], 'Signalering': '; '.join(w),
                        'Bron datum - soort': x['bron'], 'Bron datum - bestand': s['naam'], 'Bron datum - ID': x['dfile'],
                        'Bron status - ID': x['sfile'], 'Bron omschrijving': omsb, 'Bron opdrachtgever (map)': clientmap(x['cfile']),
                        'Toelichting wijziging': tw, 'Gekoppelde regel(s) Dossierlijst': vdl.get('Gekoppelde regel(s) Dossierlijst') or '',
                        'Map bronbestand': s['map'], 'Volledig pad bron datum': s['pad'], 'Jaarmap': x['jaar'], 'Schijf': x['schijf']})
        prev = x
    if not heeft_dl and int(d) <= maxdl:
        iss('Niet in Dossierlijst', f'Dossiernummer staat op de schijf maar niet in de Dossierlijst (lijst loopt t/m {maxdl})', xs[0]['dfile'])
    for r in bev.get('dl_issues') or []:
        issues.append(dict(r, Omschrijving=oms))

    ddl = bev.get('dossier_dl') or {}
    dossier = {'Dossiernummer': d, 'Omschrijving': oms, 'Bron omschrijving': omsb, 'Opdrachtgever (laatste)': xs[-1]['client'],
               'Aantal versies gevonden': len(vers), 'Hoogste versie': mx, 'Gevonden versies': ', '.join(f'{v:02d}' for v in vers),
               'Ontbrekende versies': ', '.join(f'{v:02d}' for v in gaps), 'Eerste datum': min(x['datum'] for x in xs),
               'Laatste datum': max(x['datum'] for x in xs), 'Status laatste versie': xs[-1]['status'],
               'Regels Dossierlijst': ddl.get('Regels Dossierlijst', 0) or 0,
               'Regels tabblad dossierlijst (= kolom AA Version #)': ddl.get('Regels tabblad dossierlijst (= kolom AA Version #)', 0) or 0,
               'Bron Dossierlijst': ddl.get('Bron Dossierlijst') or ('Niet in Dossierlijst' if int(d) <= maxdl else f'Na laatste nummer Dossierlijst ({maxdl})'),
               'Aantal aandachtspunten': len(issues), 'Aandachtspunten': '; '.join(sorted({i['Type'] for i in issues})),
               'Map laatste versie': FI[xs[-1]['dfile']]['map']}
    for k, v in ddl.items():           # optionele Dossierlijst-kolommen (bijv. Opdrachtgevers Dossierlijst)
        dossier.setdefault(k, v)

    rol = {}
    for x in xs:
        for f_ in x['mainf']: rol[f_] = 'Hoofdperiode versie'
        for f_ in x['outl']: rol[f_] = 'Afwijkend taxatiemoment'
        rol[x['dfile']] = 'Bron datum versie'
    bron = [{'ID': t['fid'], 'LinkTitle': f"{d}-{t['ver']:02d}", 'Dossiernummer': d, 'Versie': t['ver'], 'Bestandsnaam': t['naam'],
             'Soort': t['soort'], 'Datum in naam': t['nd'], 'Gewijzigd': t['mod'], 'Rol in analyse': rol.get(t['fid'], 'Overig bestand versie'),
             'Schijf': t['wortel'], 'Volledig pad': t['pad']}
            for t in sorted(L, key=lambda t: (t['ver'], t['mod'], t['pad']))]
    return dict(dossier=dossier, versies=versies, issues=issues, verdacht=verdacht, bron=bron)
