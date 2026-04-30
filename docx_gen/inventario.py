"""Lettura e normalizzazione inventario opere dal file Excel."""
import re, os
import openpyxl

EXCEL_PATH = os.path.join(os.path.dirname(__file__), '..', 'data', 'opere.xlsx')
SHEET_NAME = 'OrdineN.INV'
_cache = None

def _normalizza_misure(raw):
    if not raw or str(raw).strip() in ('', 'nan'): return ''
    s = str(raw).strip()
    match = re.match(r'(cm|mm)\s*([\d,.\s x\u00d7X]+)', s, re.IGNORECASE)
    if not match: return s
    unita = match.group(1).lower()
    numeri_raw = re.split(r'[x\u00d7X]', match.group(2))
    try:
        numeri = [float(n.strip().replace(',', '.')) for n in numeri_raw if n.strip()]
        if unita == 'mm': numeri = [n / 10 for n in numeri]
        def fmt(n): return str(int(n)) if n == int(n) else f"{n:.1f}".replace('.', ',')
        return 'cm ' + 'x'.join(fmt(n) for n in numeri)
    except ValueError: return s

def _fmt_valore(raw):
    if raw is None or str(raw).strip() in ('', 'nan'): return ''
    try:
        v = int(float(str(raw)))
        return f"{v:,}".replace(',', '.')
    except: return str(raw).strip()

def carica_opere():
    global _cache
    if _cache is not None: return _cache
    wb = openpyxl.load_workbook(EXCEL_PATH, read_only=True, data_only=True)
    ws = wb[SHEET_NAME]
    opere = []
    intestazione = None
    for row in ws.iter_rows(values_only=True):
        if intestazione is None:
            intestazione = [str(c).strip() if c else '' for c in row]; continue
        riga = dict(zip(intestazione, row))
        artista = str(riga.get('ARTISTA') or '').strip()
        titolo  = str(riga.get('TITOLO')  or '').strip()
        if not artista and not titolo: continue
        inv_raw = riga.get('N\u00b0 INV.')
        try:    inv = str(int(float(str(inv_raw)))) if inv_raw not in (None, '') and str(inv_raw).strip() not in ('', 'nan') else ''
        except: inv = ''
        opere.append({
            'inv':      inv,
            'artista':  artista,
            'titolo':   titolo,
            'anno':     str(riga.get('ANNO') or '').strip(),
            'tecnica':  str(riga.get('TECNICA') or '').strip(),
            'misure':   _normalizza_misure(riga.get('MISURE')),
            'valore':   _fmt_valore(riga.get('VALORE')),
            'posizione':str(riga.get('POSIZIONE') or '').strip(),
        })
    wb.close()
    _cache = opere
    return opere

def cerca_opere(query):
    q = query.strip().lower()
    if len(q) < 2: return []
    return [o for o in carica_opere()
            if q in o['artista'].lower() or q in o['titolo'].lower()][:20]

def opera_per_inv(n_inv):
    for o in carica_opere():
        if o['inv'] == str(n_inv).strip(): return o
    return None
