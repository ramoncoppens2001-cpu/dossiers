"""Referentie-implementatie van CLAUDE.md paragraaf 5 (alleen voor het maken van de verwachte uitkomsten)."""
import csv, re, hashlib, datetime as dt, os, sys
from collections import Counter, defaultdict
import openpyxl

TOK = re.compile(r'(?<![\d.])(\d{5})\s?[-_]\s?(\d{2})(?![\d])')
EXT = {'.pdf', '.docx', '.doc', '.xlsx', '.xlsm', '.xls'}


def fid(pad):
    return hashlib.sha1(pad.lower().replace('/', '\\').encode('utf-8')).hexdigest()[:12]


def ndate(s, mod):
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
    """(dos, ver) of None volgens 5.1"""
    m = TOK.search(naam)
    if not m: return None
    p = m.start()
    if p > 0 and naam[p - 1] == '-': return None
    if re.match(r'(?i)^(BIV|VES)\b', naam): return None
    if re.search(r'\d{5}[-_]\d{2}[-_]\d', naam): return None
    if p > 14: return None
    if m[1] == '00000' or int(m[2]) == 0: return None
    return m[1], int(m[2])


def lees_bestanden(map_):
    F = []
    for fn, schijf in [('rapport_dossiers.csv', 'dossiers'), ('rapport_archief.csv', 'archief')]:
        with open(os.path.join(map_, fn), encoding='utf-8-sig', newline='') as f:
            for r in csv.DictReader(f, delimiter=';'):
                ext = r['Extensie'].lower()
                if ext not in EXT: continue
                pv = parse_name(r['Bestandsnaam'])
                if not pv: continue
                mod = dt.datetime.strptime(r['Gewijzigd'], '%Y-%m-%d %H:%M')
                parts = r['RelatiefPad'].split('\\')
                F.append(dict(fid=fid(r['VolledigPad']), pad=r['VolledigPad'], naam=r['Bestandsnaam'], schijf=schijf,
                              dos=pv[0], ver=pv[1], mod=mod, bytes=int(r['Bytes']), nd=ndate(r['Bestandsnaam'], mod),
                              soort=soort(r['Bestandsnaam'], ext), client=client(parts),
                              jaar=parts[0] if re.match(r'^20\d\d$', parts[0]) else '', adres=adres(r['Bestandsnaam']),
                              map=r['VolledigPad'].rsplit('\\', 1)[0]))
    F.sort(key=lambda t: (t['dos'], t['ver'], t['mod'], t['pad']))
    return F


def lees_dl(pad):
    wb = openpyxl.load_workbook(pad, read_only=True, data_only=True)
    rows, overgeslagen = [], []
    for sh, start in [('dossierlijst', 4), ('JOOST', 4), ('DosserlijstArchive', 2)]:
        for i, r in enumerate(wb[sh].iter_rows(min_row=start, max_col=8, values_only=True), start=start):
            r = list(r) + [None] * (8 - len(r))
            if r[0] is None: continue
            m = re.match(r'^(\d+)(\.0)?$', str(r[0]).strip())
            if not m:
                overgeslagen.append(dict(tabblad=sh, rij=i, waarde=str(r[0]))); continue
            d = r[6].date() if isinstance(r[6], dt.datetime) else (r[6] if isinstance(r[6], dt.date) else None)
            h = r[7] if (sh == 'JOOST' and isinstance(r[7], (int, float)) and not isinstance(r[7], bool)) else None
            rows.append(dict(sh=sh, rij=i, dos=m[1].zfill(5), plaats=str(r[1] or '').strip(), adres=str(r[2] or '').strip(),
                             opdr=str(r[5] or '').strip(), datum=d, h=int(h) if h is not None else None, ref=f'{sh}!A{i}'))
    return rows, overgeslagen


def fd(d): return d.strftime('%d-%m-%Y') if d else ''


def bereken(F, DL):
    order = {'dossierlijst': 0, 'JOOST': 1, 'DosserlijstArchive': 2}
    DL.sort(key=lambda r: (order[r['sh']], r['rij']))
    MAXDL = max(int(r['dos']) for r in DL)
    FI = {t['fid']: t for t in F}
    G = defaultdict(list)
    for t in F: G[(t['dos'], t['ver'])].append(t)
    V = {}
    for (d, v), L in G.items():
        rep = sorted([t for t in L if t['soort'] in ('Definitief', 'Concept') and t['nd']], key=lambda t: (t['nd'], t['mod'], t['pad']))
        groups = []
        for t in rep:
            if groups and (t['nd'] - groups[-1][-1]['nd']).days <= 75: groups[-1].append(t)
            else: groups.append([t])
        main = max(groups, key=len) if groups else []
        outl = [t for g in groups if g is not main for t in g]
        defs = [t for t in main if t['soort'] == 'Definitief']
        key = lambda t: (t['nd'], t['mod'], t['pad'])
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
        V[(d, v)] = dict(dos=d, ver=v, datum=datum, bron=bron, dfile=src['fid'], sfile=sfile, status=st, n=len(L), client=cln,
                         cfile=clf['fid'] if clf else '', clients=sorted(cl), adres=ad.most_common(1)[0][0] if ad else '',
                         main=sorted({t['nd'] for t in main}), mainf=[t['fid'] for t in main], outl=[t['fid'] for t in outl], ngroups=len(groups),
                         jaar=', '.join(sorted({t['jaar'] for t in L} - {''})), schijf=', '.join(sorted({t['schijf'] for t in L})))
    VD = defaultdict(list)
    for x in V.values(): VD[x['dos']].append(x)
    for k in VD: VD[k].sort(key=lambda x: x['ver'])
    DD = defaultdict(list)
    for r in DL: DD[r['dos']].append(r)
    # koppeling
    for d, rows in DD.items():
        cand = [(x['ver'], z) for x in VD.get(d, []) for z in [x['datum']] + x['main']]
        for r in rows:
            r['mv'] = None
            if not r['datum']: continue
            best = None
            for v, z in cand:
                df = (z - r['datum']).days
                if -30 <= df <= 150 and (best is None or abs(df) < abs(best[1])): best = (v, df)
            if best: r['mv'] = best[0]
    versies, dossiers, issues, verdacht = [], [], [], []

    def clientmap(f_):
        if not f_: return ''
        t = FI[f_]; p = t['pad'].split('\\')
        return '\\'.join(p[:p.index(t['client']) + 1]) if t['client'] in p else ''

    for d in sorted(set(VD) | set(DD)):
        xs, rows = VD.get(d, []), DD.get(d, [])
        if rows:
            oms = f"{rows[0]['adres']} te {rows[0]['plaats']}".strip(); omsb = f"Dossierlijst {rows[0]['sh']}!B{rows[0]['rij']}:C{rows[0]['rij']}"
        else:
            a = [x for x in xs if x['adres']]
            oms = a[-1]['adres'] if a else ''
            omsb = f"Bestandsnaam {FI[a[-1]['dfile']]['naam']}" if a else 'Niet gevonden'
        my = []

        def iss(typ, tl, b1='', b2='', dl=''):
            my.append(dict(Dossiernummer=d, Omschrijving=oms, Type=typ, Toelichting=tl, b1=b1, b2=b2, dl=dl))
        if not xs:
            dossiers.append({'Dossiernummer': d, 'Omschrijving': oms, 'Bron omschrijving': omsb, 'Opdrachtgever (laatste)': '',
                             'Aantal versies gevonden': 0, 'Hoogste versie': None, 'Gevonden versies': '', 'Ontbrekende versies': '',
                             'Eerste datum': None, 'Laatste datum': None, 'Status laatste versie': 'Geen bestanden met dossiernummer-versie gevonden',
                             'Regels Dossierlijst': len(rows), 'Regels tabblad dossierlijst (= kolom AA Version #)': sum(r['sh'] == 'dossierlijst' for r in rows),
                             'Bron Dossierlijst': '; '.join(r['ref'] for r in rows), 'Aantal aandachtspunten': 0, 'Aandachtspunten': '', 'Map laatste versie': ''})
            continue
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
            kop = [r for r in rows if r['mv'] == x['ver']]
            s = FI[x['dfile']]
            versies.append({'LinkTitle': f"{d}-{x['ver']:02d}", 'Dossiernummer': d, 'Versie': x['ver'], 'Omschrijving': oms, 'Datum': x['datum'],
                            'Wijziging': wz, 'Status': x['status'], 'Opdrachtgever (map)': x['client'],
                            'Opdrachtgever Dossierlijst': '; '.join(sorted({r['opdr'] for r in kop} - {''})),
                            'Rapportdata hoofdperiode': ', '.join(fd(z) for z in x['main']), 'Aantal bestanden': x['n'], 'Signalering': '; '.join(w),
                            'Bron datum - soort': x['bron'], 'Bron datum - bestand': s['naam'], 'Bron datum - ID': x['dfile'],
                            'Bron status - ID': x['sfile'], 'Bron omschrijving': omsb, 'Bron opdrachtgever (map)': clientmap(x['cfile']),
                            'Toelichting wijziging': tw, 'Gekoppelde regel(s) Dossierlijst': '; '.join(f"{r['ref']} (wd {fd(r['datum'])})" for r in kop),
                            'Map bronbestand': s['map'], 'Volledig pad bron datum': s['pad'], 'Jaarmap': x['jaar'], 'Schijf': x['schijf']})
            prev = x
        if not rows and int(d) <= MAXDL:
            iss('Niet in Dossierlijst', f'Dossiernummer staat op de schijf maar niet in de Dossierlijst (lijst loopt t/m {MAXDL})', xs[0]['dfile'])
        groups = defaultdict(list)
        for r in rows:
            if r['datum'] and r['mv'] is None: groups[(r['datum'], r['opdr'])].append(r)
        for (wd, op), g in sorted(groups.items()):
            iss('Taxatie zonder bestand', f'Waarderingsdatum {fd(wd)} ({op}) uit Dossierlijst; geen versie met rapportdatum tussen 30 dagen ervoor en 150 dagen erna',
                dl='; '.join(r['ref'] for r in g))
        for r in rows:
            if r['h'] is None: continue
            if r['h'] not in vers:
                iss('Versienummer Dossierlijst niet op schijf', f"JOOST kolom H noemt versie {r['h']:02d} (wd {fd(r['datum'])}); deze versie komt niet voor in bestandsnamen", dl=f"JOOST!H{r['rij']}")
            elif r['mv'] is not None and r['mv'] != r['h']:
                xh = next(x for x in xs if x['ver'] == r['h']); xm = next(x for x in xs if x['ver'] == r['mv'])
                iss('Versienummer Dossierlijst wijkt af',
                    f"JOOST kolom H noemt versie {r['h']:02d} bij waarderingsdatum {fd(r['datum'])}. Op de schijf ligt versie {r['mv']:02d} (datum {fd(xm['datum'])}) het dichtst bij die waarderingsdatum; versie {r['h']:02d} heeft datum {fd(xh['datum'])}.",
                    xh['dfile'], xm['dfile'], f"JOOST!H{r['rij']}")
        issues += my
        dossiers.append({'Dossiernummer': d, 'Omschrijving': oms, 'Bron omschrijving': omsb, 'Opdrachtgever (laatste)': xs[-1]['client'],
                         'Aantal versies gevonden': len(vers), 'Hoogste versie': mx, 'Gevonden versies': ', '.join(f'{v:02d}' for v in vers),
                         'Ontbrekende versies': ', '.join(f'{v:02d}' for v in gaps), 'Eerste datum': min(x['datum'] for x in xs),
                         'Laatste datum': max(x['datum'] for x in xs), 'Status laatste versie': xs[-1]['status'],
                         'Regels Dossierlijst': len(rows), 'Regels tabblad dossierlijst (= kolom AA Version #)': sum(r['sh'] == 'dossierlijst' for r in rows),
                         'Bron Dossierlijst': '; '.join(r['ref'] for r in rows) if rows else ('Niet in Dossierlijst' if int(d) <= MAXDL else f'Na laatste nummer Dossierlijst ({MAXDL})'),
                         'Aantal aandachtspunten': len(my), 'Aandachtspunten': '; '.join(sorted({i['Type'] for i in my})),
                         'Map laatste versie': FI[xs[-1]['dfile']]['map']})
    dz = []
    gg = defaultdict(list)
    for r in DL:
        if r['dos'] in VD and (r['datum'] is None or r['mv'] is not None): continue
        gg[(r['dos'], r['datum'], r['opdr'])].append(r)
    for (d, wd, op), g in sorted(gg.items(), key=lambda k: (k[0][0], k[0][1] or dt.date.min, k[0][2])):
        e = g[0]
        dz.append({'Dossiernummer': d, 'Omschrijving': f"{e['adres']} te {e['plaats']}", 'Opdrachtgever': op, 'Waarderingsdatum': wd,
                   'Reden': 'Wel versies op schijf, geen versie met passende datum' if d in VD else 'Geen bestand met dossiernummer-versie in de naam gevonden',
                   'Bron Dossierlijst': '; '.join(r['ref'] for r in g)})
    rol = {}
    for x in V.values():
        for f_ in x['mainf']: rol[f_] = 'Hoofdperiode versie'
        for f_ in x['outl']: rol[f_] = 'Afwijkend taxatiemoment'
        rol[x['dfile']] = 'Bron datum versie'
    for t in F: t['rol'] = rol.get(t['fid'], 'Overig bestand versie')
    return dict(F=F, FI=FI, versies=versies, dossiers=dossiers, issues=issues, verdacht=verdacht, dz=dz, DL=DL, MAXDL=MAXDL)
