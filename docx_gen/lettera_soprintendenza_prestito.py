"""
Generatore .docx — Lettera alla Soprintendenza
Tipologia: Richiesta autorizzazione trasporto e prestito opere d'arte
"""
import io
import sys, os
sys.path.insert(0, os.path.dirname(os.path.dirname(__file__)))
from config_manager import get as cfg
from docx import Document
from docx.shared import Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.oxml import OxmlElement


# ── Costanti mittente ────────────────────────────────────────────────────────
MITTENTE = [
    ("Erika Vecchietti", True),
    ("Conservatore", False),
    ("Museo Galleria del Premio Suzzara", False),
    ("Via Don Giovanni Bosco 2/A", False),
    ("46029 Suzzara (MN)", False),
    ("erika.vecchietti@comune.suzzara.mn.it", False),
    ("protocollo@comune.suzzara.mn.legalmail.it", False),
]

DESTINATARI = [
    [
        ("Alla c.a. di", False),
        ("dott.ssa Debora Trevisan", True),
        ("Responsabile Area Patrimonio Storico Artistico", False),
        ("Soprintendenza Archeologia Belle Arti e Paesaggio di Cremona Lodi Mantova", True),
        ("Patrimonio Storico e Artistico", False),
        ("Palazzo Ducale, piazza Paccagnini 3, 46100 Mantova", False),
        ("Email: debora.trevisan@cultura.gov.it", False),
    ],
    [
        ("Alla c.a. di Dott.ssa Aria Amato", True),
        ("Responsabile Area Restauro", False),
        ("Soprintendenza Archeologia Belle Arti e Paesaggio di Cremona Lodi Mantova", True),
        ("Palazzo Ducale, piazza Paccagnini 3, 46100 Mantova", False),
        ("Email: aria.amato@cultura.gov.it", False),
    ],
]

PEC_SOPRI = "PEC: sabap-mn@pec.cultura.gov.it"

CONDIZIONE_GIURIDICA = "proprietà della Città di Suzzara – Museo Galleria del Premio Suzzara"
UBICAZIONE = "Museo Galleria del Premio, via Don Giovanni Bosco 2/A, 46029 Suzzara (MN)"

ALLEGATI_DEFAULT = [
    "richiesta di prestito",
    "progetto scientifico della mostra",
    "facility report della sede espositiva",
    "elenco delle opere in mostra",
    "contratto di prestito (condizioni generali)",
    "condition report e schede SIRBEC delle opere",
    "certificato di assicurazione",
    "polizza assicurativa (condizioni generali)",
]


# ── Helpers paragrafo ────────────────────────────────────────────────────────

def _p(doc, testo='', bold=False, size=11,
       align=WD_ALIGN_PARAGRAPH.LEFT,
       space_before=0, space_after=4, italic=False, color=None):
    p = doc.add_paragraph()
    p.alignment = align
    p.paragraph_format.space_before = Pt(space_before)
    p.paragraph_format.space_after = Pt(space_after)
    if testo:
        run = p.add_run(testo)
        run.bold = bold
        run.italic = italic
        run.font.size = Pt(size)
        run.font.name = "Arial"
        if color:
            run.font.color.rgb = RGBColor(*color)
    return p


def _tabella_opera(doc, opera):
    """Inserisce la scheda tecnica dell'opera come tabella senza bordi visibili."""
    campi = [
        ("Titolo:", opera.get("titolo", "___")),
        ("Autore:", opera.get("artista", "___")),
        ("Datazione:", opera.get("anno", "___")),
        ("Tecnica:", opera.get("tecnica", "___")),
        ("Misure:", opera.get("misure", "___")),
        ("Inventario n.:", opera.get("inv", "___")),
        ("Ubicazione:", UBICAZIONE),
        ("Condizione giuridica:", CONDIZIONE_GIURIDICA),
        ("Valore assicurativo €:", f"{opera.get('valore_fmt', '___')},00"),
    ]

    table = doc.add_table(rows=len(campi), cols=2)
    table.style = "Table Grid"

    # Larghezze colonne: 4 cm etichetta, 12 cm valore
    col_w = [Cm(4.5), Cm(12)]

    # Rimuove bordi visibili
    from docx.oxml.ns import qn as _qn
    from docx.oxml import OxmlElement as _el
    tblPr = table._tbl.tblPr
    tblBorders = _el("w:tblBorders")
    for side in ["top", "left", "bottom", "right", "insideH", "insideV"]:
        b = _el(f"w:{side}")
        b.set(_qn("w:val"), "none")
        tblBorders.append(b)
    tblPr.append(tblBorders)

    for i, (label, value) in enumerate(campi):
        row = table.rows[i]
        # Imposta larghezze
        for j, cell in enumerate(row.cells):
            tc = cell._tc
            tcPr = tc.get_or_add_tcPr()
            tcW = OxmlElement("w:tcW")
            tcW.set(qn("w:w"), str(int(col_w[j].twips)))
            tcW.set(qn("w:type"), "dxa")
            tcPr.append(tcW)

        c0, c1 = row.cells
        # Etichetta
        p0 = c0.paragraphs[0]
        p0.paragraph_format.space_after = Pt(2)
        r0 = p0.add_run(label)
        r0.bold = True
        r0.font.size = Pt(10)
        r0.font.name = "Arial"
        # Valore
        p1 = c1.paragraphs[0]
        p1.paragraph_format.space_after = Pt(2)
        r1 = p1.add_run(value)
        r1.font.size = Pt(10)
        r1.font.name = "Arial"

    # Spazio dopo tabella
    doc.add_paragraph().paragraph_format.space_after = Pt(6)


# ── Generatore principale ─────────────────────────────────────────────────────

def genera_lettera_soprintendenza_prestito(dati):
    """
    dati: dict con le chiavi:
      opere        : lista di dict opera (artista, titolo, anno, tecnica,
                     misure, inv, valore_fmt)
      titolo_mostra: str
      luogo        : str
      data_apertura: str  (es. "7 novembre 2025")
      data_chiusura: str  (es. "18 febbraio 2026")
      ente_richiedente: str
      prot_ente    : str  (es. "34114")
      data_prot_ente: str (es. "30/07/2025")
      trasporti    : str  (ditta trasporti)
      responsabile_sicurezza: str (es. "ing. Gherardo Centini")
      data_lettera : str  (es. "21.10.2025")
      allegati_extra: lista str (allegati aggiuntivi, opzionale)
    Restituisce: BytesIO con il .docx
    """
    d = dati
    opere = d.get("opere", [])

    # Oggetto
    titoli_opere = " e ".join(
        f"{o.get('titolo', '').upper()} di {o.get('artista', '').upper()}"
        for o in opere
    )
    oggetto = (
        f"Oggetto: richiesta autorizzazione trasporto e prestito "
        f"per {'le opere d\u2019arte' if len(opere) > 1 else 'l\u2019opera d\u2019arte'} "
        f"{titoli_opere}, "
        f"conservat{'e' if len(opere) > 1 else 'a'} presso il Museo Galleria del Premio Suzzara, "
        f"per mostra"
    )

    doc = Document()

    # Margini A4
    for section in doc.sections:
        section.page_width = Cm(21)
        section.page_height = Cm(29.7)
        section.top_margin = Cm(2.5)
        section.bottom_margin = Cm(2.5)
        section.left_margin = Cm(3)
        section.right_margin = Cm(2.5)

    # ── Blocco mittente (allineato a destra) ────────────────────────────────
    for testo, bold in MITTENTE:
        _p(doc, testo, bold=bold, size=10,
           align=WD_ALIGN_PARAGRAPH.RIGHT, space_after=1)

    _p(doc, space_after=8)  # spazio

    # ── Destinatari ─────────────────────────────────────────────────────────
    for dest in DESTINATARI:
        for testo, bold in dest:
            _p(doc, testo, bold=bold, size=11, space_after=1)
        _p(doc, space_after=4)

    _p(doc, PEC_SOPRI, size=11, space_after=10)

    # ── Oggetto ─────────────────────────────────────────────────────────────
    _p(doc, oggetto, italic=True, size=11,
       align=WD_ALIGN_PARAGRAPH.JUSTIFY, space_after=10)

    # ── Corpo lettera ────────────────────────────────────────────────────────
    ente = d.get("ente_richiedente", "___")
    prot_ente = d.get("prot_ente", "___")
    data_prot_ente = d.get("data_prot_ente", "___")
    n_opere = "le seguenti opere d\u2019arte" if len(opere) > 1 else "la seguente opera d\u2019arte"
    trasporti = d.get("trasporti", "___")
    resp_sic = d.get("responsabile_sicurezza", "")
    luogo = d.get("luogo", "___")
    data_ap = d.get("data_apertura", "___")
    data_ch = d.get("data_chiusura", "___")
    mostra = d.get("titolo_mostra", "___")

    testo_intro = (
        f"Con la presente si fa seguito alla richiesta pervenutaci da {ente} "
        f"(Prot. Gen.le n.\u00a0{prot_ente} del {data_prot_ente}) "
        f"richiedendo il trasporto e prestito di {n_opere}:"
    )
    _p(doc, testo_intro, size=11, align=WD_ALIGN_PARAGRAPH.JUSTIFY, space_after=8)

    # ── Schede opere ────────────────────────────────────────────────────────
    for opera in opere:
        _tabella_opera(doc, opera)

    # ── Sede e date ─────────────────────────────────────────────────────────
    testo_mostra = (
        f"Per la mostra {mostra}, presso {luogo}, "
        f"dal {data_ap} al {data_ch}."
    )
    _p(doc, testo_mostra, size=11, align=WD_ALIGN_PARAGRAPH.JUSTIFY, space_after=6)

    # ── Trasporti e sicurezza ────────────────────────────────────────────────
    _p(doc, f"Il trasporto avverr\u00e0 per mezzo della ditta {trasporti}.",
       size=11, space_after=4)
    if resp_sic:
        _p(doc, f"Il nominativo del responsabile per la sicurezza \u00e8 {resp_sic}.",
           size=11, space_after=8)

    # ── Allegati ────────────────────────────────────────────────────────────
    _p(doc, "Si allegano alla presente richiesta:", size=11, space_after=4)

    allegati = list(ALLEGATI_DEFAULT)
    for extra in d.get("allegati_extra", []):
        if extra.strip():
            allegati.append(extra.strip())

    for allegato in allegati:
        p = doc.add_paragraph()
        p.paragraph_format.left_indent = Cm(0.8)
        p.paragraph_format.space_after = Pt(2)
        run = p.add_run(f"\u2013 {allegato}")
        run.font.size = Pt(11)
        run.font.name = "Arial"

    _p(doc, space_after=12)

    # ── Chiusura ─────────────────────────────────────────────────────────────
    _p(doc, "Distinti saluti,", size=11, space_after=16)

    _p(doc, f"Suzzara, {d.get('data_lettera', '___')}",
       size=11, space_after=0)

    buf = io.BytesIO()
    doc.save(buf)
    buf.seek(0)
    return buf
