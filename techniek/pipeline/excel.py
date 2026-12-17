"""Lezen en schrijven van de inventarisatie-Excel (CLAUDE.md paragraaf 6).

Schrijven gebeurt in de snelle modus van openpyxl (write_only): de echte Excel heeft
circa 155.000 bronbestanden. Opmaak volgens het contract: Arial 10, kopregel donkerblauw
met witte vette tekst, bovenste rij en kolom A bevroren, autofilter, datums dd-mm-jjjj.
Geen hyperlinks (besloten 15-12-2026): paden staan als tekst; de Dossierzoeker maakt er links van.
"""
import datetime as dt
import openpyxl
from openpyxl import Workbook
from openpyxl.cell import WriteOnlyCell
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.utils.indexed_list import IndexedList

MAX_BRON_PER_BLAD = 55000           # Bronbestanden 1..n, zoals in de eerste inventarisatie (contract, CLAUDE.md par. 6)
BREED = {'Omschrijving', 'Toelichting', 'Bestandsnaam', 'Bestand', 'Waarde'}
KOP_FONT = Font(name='Arial', sz=10, b=True, color='FFFFFF')
KOP_VULLING = PatternFill('solid', fgColor='1F3864')


def lees(pad, alleen=None):
    """-> dict met 'bladen' (naam -> {'kop': [...], 'rijen': [dict]}), 'toelichting' (ruwe rijen) en 'opgeslagen'.
    De tabbladen 'Bronbestanden 1..n' komen samen onder 'Bronbestanden'. alleen: alleen deze tabbladen lezen
    (Toelichting wordt altijd gelezen); de andere worden overgeslagen, wat bij een grote Excel tijd scheelt."""
    wb = openpyxl.load_workbook(pad, read_only=True, data_only=True)
    bladen, toelichting = {}, []
    for ws in wb.worksheets:
        groep = 'Bronbestanden' if ws.title.startswith('Bronbestanden') else ws.title
        if alleen is not None and ws.title != 'Toelichting' and groep not in alleen: continue
        rijen = ws.iter_rows(values_only=True)
        if ws.title == 'Toelichting':
            toelichting = [list(r) for r in rijen if any(v not in (None, '') for v in r)]
            continue
        try:
            kop = [str(v).strip() if v is not None else '' for v in next(rijen)]
        except StopIteration:
            kop = []
        while kop and kop[-1] == '': kop.pop()
        naam = 'Bronbestanden' if ws.title.startswith('Bronbestanden') else ws.title
        blad = bladen.setdefault(naam, {'kop': kop, 'rijen': [], 'tabbladen': []})
        blad['tabbladen'].append(ws.title)
        for r in rijen:
            if r is None or all(v is None or v == '' for v in r): continue
            blad['rijen'].append({k: (r[i] if i < len(r) else None) for i, k in enumerate(kop) if k})
    opgeslagen = wb.properties.modified
    wb.close()
    return dict(bladen=bladen, toelichting=toelichting, opgeslagen=opgeslagen)


def schrijf(pad, bladen):
    """bladen: lijst van dict(naam, kop, rijen, filter=True, tijd={kolommen met datum en tijd}).
    Een blad met naam 'Bronbestanden' wordt verdeeld over 'Bronbestanden 1..n'."""
    wb = Workbook(write_only=True)
    wb._fonts = IndexedList([Font(name='Arial', sz=10, family=2)])     # standaardlettertype van alle cellen
    for b in bladen:
        delen = [b['rijen'][i:i + MAX_BRON_PER_BLAD] for i in range(0, max(len(b['rijen']), 1), MAX_BRON_PER_BLAD)] \
            if b['naam'] == 'Bronbestanden' else [b['rijen']]
        for n, deel in enumerate(delen, start=1):
            naam = f"Bronbestanden {n}" if b['naam'] == 'Bronbestanden' else b['naam']
            ws = wb.create_sheet(naam)
            kop = b['kop']
            for i, k in enumerate(kop, start=1):
                ws.column_dimensions[get_column_letter(i)].width = 45 if k in BREED else 15
            if b.get('filter', True):
                ws.freeze_panes = 'B2'
                ws.auto_filter.ref = f"A1:{get_column_letter(len(kop))}{len(deel) + 1}"
            kopcellen = []
            for k in kop:
                c = WriteOnlyCell(ws, k); c.font = KOP_FONT; c.fill = KOP_VULLING; kopcellen.append(c)
            ws.append(kopcellen)
            for r in deel:
                cellen = []
                for k in kop:
                    v = r.get(k)
                    if v == '': v = None
                    if isinstance(v, (dt.date, dt.datetime)):
                        c = WriteOnlyCell(ws, v)
                        c.number_format = 'dd-mm-yyyy hh:mm' if isinstance(v, dt.datetime) and k in (b.get('tijd') or ()) else 'dd-mm-yyyy'
                        cellen.append(c)
                    else:
                        cellen.append(v)
                ws.append(cellen)
    wb.save(pad)
