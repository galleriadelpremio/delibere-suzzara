"""
Lettura e normalizzazione del catalogo opere dal file Excel.
Foglio di riferimento: OrdineN.INV
"""
import re
import openpyxl
from functools import lru_cache

EXCEL_PATH = "data/opere.xlsx"
SHEET_NAME = "OrdineN.INV"


def _normalizza_misure(val):
    """Converte mm in cm, uniforma il formato a 'cm LxH'."""
    if not val or str(val).strip() in ("", "nan"):
        return ""
    val = str(val).strip()
    # Estrae numero e unità
    match = re.match(r"(mm|cm)\s*([\d,x×X\s\.]+)", val, re.IGNORECASE)
    if not match:
        return val
    unita = match.group(1).lower()
    numeri_raw = match.group(2).strip()
    # normalizza separatori
    numeri_raw = numeri_raw.replace("×", "x").replace("X", "x").replace(" ", "")
    parti = re.split(r"x", numeri_raw)
    try:
        valori = [float(p.replace(",", ".")) for p in parti if p]
        if unita == "mm":
            valori = [round(v / 10, 1) for v in valori]
        # Formatta: usa virgola decimale italiana, rimuove .0 inutili
        def fmt(n):
            if n == int(n):
                return str(int(n))
            return str(n).replace(".", ",")
        return "cm " + "x".join(fmt(v) for v in valori)
    except ValueError:
        return val


def _pulisci(val):
    if val is None:
        return ""
    s = str(val).strip()
    return "" if s.lower() == "nan" else s


@lru_cache(maxsize=1)
def carica_opere():
    """Restituisce lista di dict con le opere del catalogo."""
    wb = openpyxl.load_workbook(EXCEL_PATH, read_only=True, data_only=True)
    ws = wb[SHEET_NAME]
    rows = list(ws.iter_rows(values_only=True))
    if not rows:
        return []
    header = [str(c).strip() if c else "" for c in rows[0]]
    opere = []
    for row in rows[1:]:
        d = {header[i]: row[i] for i in range(len(header))}
        artista = _pulisci(d.get("ARTISTA", ""))
        titolo = _pulisci(d.get("TITOLO", ""))
        if not artista and not titolo:
            continue
        valore_raw = d.get("VALORE", "")
        try:
            valore_num = float(str(valore_raw).replace(",", ".")) if valore_raw else None
        except ValueError:
            valore_num = None
        opera = {
            "inv": _pulisci(d.get("N° INV.", "")),
            "artista": artista,
            "titolo": titolo,
            "anno": _pulisci(d.get("ANNO", "")),
            "tecnica": _pulisci(d.get("TECNICA", "")),
            "misure": _normalizza_misure(d.get("MISURE", "")),
            "valore": valore_num,
            "valore_fmt": f"{valore_num:,.0f}".replace(",", ".") if valore_num else "",
            "posizione": _pulisci(d.get("POSIZIONE", "")),
        }
        opere.append(opera)
    wb.close()
    return opere


def cerca_opere(query):
    """Ricerca full-text su artista, titolo, numero inventario."""
    query = query.strip().lower()
    if not query or len(query) < 2:
        return []
    tutte = carica_opere()
    risultati = []
    for o in tutte:
        searchable = f"{o['artista']} {o['titolo']} {o['inv']}".lower()
        if query in searchable:
            risultati.append(o)
        if len(risultati) >= 20:
            break
    return risultati


def opera_per_inv(inv):
    """Restituisce l'opera con il numero di inventario indicato."""
    inv = str(inv).strip()
    for o in carica_opere():
        if o["inv"] == inv:
            return o
    return None
