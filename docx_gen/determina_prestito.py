"""
Generatore .docx — Determinazione dirigenziale: Prestito opere d'arte
Struttura fedele alle bozze Valbelluna ed Empoli
"""
import io
import sys, os
sys.path.insert(0, os.path.dirname(os.path.dirname(__file__)))
from config_manager import get as cfg
from docx import Document
from docx.shared import Pt, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH


# ── Costanti fisse ────────────────────────────────────────────────────────────

# Provvedimento sindacale (aggiornare se cambia dirigente)
PROV_SINDACALE_PROT = cfg("provvedimento_sindacale", "prot", "___")
PROV_SINDACALE_DATA = cfg("provvedimento_sindacale", "data", "___")
PROV_SINDACALE_TESTO = (
    "RICHIAMATO il provvedimento sindacale prot. {prot} del {data} con il quale "
    "la scrivente veniva nominata Dirigente ad Interim del Settore Servizi al Cittadino "
    "fino all'ultimo giorno del secondo mese successivo alla cessazione della carica sindacale;"
)

DUP_N = cfg("dup_peg", "dup_n", "___")
DUP_DATA = cfg("dup_peg", "dup_data", "___")
PEG_N = cfg("dup_peg", "peg_n", "___")
PEG_DATA = cfg("dup_peg", "peg_data", "___")

# Determinazione condizioni generali prestito (fissa)
DET_CONDIZIONI_N = cfg("determina_condizioni_prestito", "n", "___")
DET_CONDIZIONI_DATA = cfg("determina_condizioni_prestito", "data", "___")


# ── Helper paragrafo ─────────────────────────────────────────────────────────

def _p(doc, testo='', bold=False, size=12,
       align=WD_ALIGN_PARAGRAPH.JUSTIFY,
       space_before=0, space_after=6, italic=False):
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
    return p


def _opera_str(o):
    """Formatta una riga opera per corpo testo."""
    parti = []
    if o.get('artista'):
        parti.append(o['artista'])
    if o.get('titolo'):
        parti.append(f"\u201c{o['titolo']}\u201d")
    if o.get('anno'):
        parti.append(str(o['anno']))
    if o.get('tecnica'):
        parti.append(o['tecnica'])
    if o.get('misure'):
        parti.append(o['misure'])
    if o.get('inv'):
        parti.append(f"(inv. {o['inv']})")
    return ', '.join(parti)


def _bullet(doc, testo, size=12):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    p.paragraph_format.left_indent = Cm(0.8)
    p.paragraph_format.space_after = Pt(3)
    run = p.add_run(testo)
    run.font.size = Pt(size)
    run.font.name = "Arial"
    return p


def _opera_bullet(doc, opera, size=12):
    """Riga opera come punto elenco."""
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    p.paragraph_format.left_indent = Cm(0.8)
    p.paragraph_format.space_after = Pt(3)
    run = p.add_run(_opera_str(opera) + ';')
    run.font.size = Pt(size)
    run.font.name = "Arial"
    return p


def _punto(doc, numero, testo, size=12):
    """Punto numerato nella sezione DETERMINA."""
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    p.paragraph_format.space_before = Pt(4)
    p.paragraph_format.space_after = Pt(4)
    run_n = p.add_run(f"{numero}. ")
    run_n.bold = True
    run_n.font.size = Pt(size)
    run_n.font.name = "Arial"
    run_t = p.add_run(testo)
    run_t.font.size = Pt(size)
    run_t.font.name = "Arial"
    return p


# ── Generatore principale ─────────────────────────────────────────────────────

def genera_determina_prestito(dati):
    """
    dati: dict con le chiavi:
      opere            : lista di dict opera
      ente_richiedente : str
      coorg            : str (co-organizzatore, opzionale)
      prot_richiesta   : str
      data_prot_richiesta: str
      n_delibera       : str  (es. "242")
      data_delibera    : str  (es. "03/12/2025")
      titolo_mostra    : str
      curatore         : str
      contesto         : str (es. "Olimpiadi Invernali Milano-Cortina", opzionale)
      luogo            : str
      data_apertura    : str
      data_chiusura    : str
      trasporti        : str
      prot_soprintendenza: str (opzionale, se già ricevuta)
      data_prot_soprintendenza: str (opzionale)
      soprintendenza_ricevuta: bool
    Restituisce: bytes del .docx
    """
    d = dati
    opere = d.get('opere', [])

    ente = d.get('ente_richiedente', '___')
    coorg = d.get('coorg', '').strip()
    richiedente = f"{ente} in collaborazione con {coorg}" if coorg else ente
    richiedente_breve = ente  # per il DETERMINA

    prot_rich = d.get('prot_richiesta', '___')
    data_prot_rich = d.get('data_prot_richiesta', '___')

    n_delib = d.get('n_delibera', '___')
    data_delib = d.get('data_delibera', '___')

    mostra = d.get('titolo_mostra', '___')
    curatore = d.get('curatore', '').strip()
    contesto = d.get('contesto', '').strip()
    luogo = d.get('luogo', '___')
    data_ap = d.get('data_apertura', '___')
    data_ch = d.get('data_chiusura', '___')
    trasporti = d.get('trasporti', '___')

    sopri_ricevuta = d.get('soprintendenza_ricevuta', False)
    prot_sopri = d.get('prot_soprintendenza', '___')
    data_prot_sopri = d.get('data_prot_soprintendenza', '___')

    # Oggetto
    opere_oggetto = ' E '.join(
        f'"{o.get("titolo","").upper()}" DI {o.get("artista","").upper()}'
        for o in opere
    )
    oggetto = (
        f'OGGETTO: AUTORIZZAZIONE PRESTITO '
        f'{"DELLE OPERE" if len(opere) > 1 else "DELL\u2019OPERA"} '
        f'{opere_oggetto} '
        f'A {ente.upper()} '
        f'PER LA MOSTRA "{mostra.upper()}" '
        f'({luogo.upper()}, {data_ap.upper()} \u2013 {data_ch.upper()})'
    )

    # Testo CONSIDERATO mostra
    frase_curatore = f', a cura di {curatore},' if curatore else ''
    frase_contesto = f', peraltro legata anche a un evento di grande richiamo quali {contesto},' if contesto else ''

    # Stato Soprintendenza
    if sopri_ricevuta and prot_sopri != '___':
        testo_sopri = (
            f'PRESO ATTO che la necessaria autorizzazione alla movimentazione e al prestito '
            f'\u00e8 stata ricevuta dalla competente Soprintendenza Archeologia Belle Arti e Paesaggio '
            f'(Prot. n.\u00a0{prot_sopri} del {data_prot_sopri});'
        )
        testo_determina_sopri = 'DI CONCEDERE'
    else:
        testo_sopri = (
            'PRESO ATTO che si rimane in attesa della necessaria autorizzazione '
            'alla movimentazione e al prestito dalla competente Soprintendenza '
            'Archeologia Belle Arti e Paesaggio;'
        )
        testo_determina_sopri = 'DI CONCEDERE, previa acquisizione dalla competente Soprintendenza della necessaria autorizzazione alla movimentazione,'

    # Valori opere
    valori_str_list = []
    for o in opere:
        vf = o.get('valore_fmt', '')
        if vf:
            valori_str_list.append(
                f'euro {vf},00 per {_opera_str(o)}'
            )

    doc = Document()
    for section in doc.sections:
        section.page_width = Cm(21)
        section.page_height = Cm(29.7)
        section.left_margin = Cm(3)
        section.right_margin = Cm(2.5)
        section.top_margin = Cm(2.5)
        section.bottom_margin = Cm(2.5)

    # ── OGGETTO ──────────────────────────────────────────────────────────────
    _p(doc, oggetto, bold=True, space_after=12)

    # ── BLOCCO FISSO DUP/PEG ─────────────────────────────────────────────────
    _p(doc, PROV_SINDACALE_TESTO.format(
        prot=PROV_SINDACALE_PROT, data=PROV_SINDACALE_DATA), space_before=4)

    _p(doc, (
        f'PREMESSO che con Deliberazione n.\u00a0{DUP_N} del {DUP_DATA} '
        'il Consiglio Comunale ha approvato il Documento Unico di Programmazione '
        '(DUP) 2025/2027 e il Bilancio di previsione 2025/2027 e relativi allegati;'
    ))

    _p(doc, (
        f'VISTA la Deliberazione n.\u00a0{PEG_N} del {PEG_DATA}, dichiarata immediatamente '
        'eseguibile, con la quale la Giunta Comunale ha approvato il Piano Esecutivo di '
        'Gestione (PEG) 2025/2027 - parte contabile assegnando le risorse ai dirigenti '
        'ed ai responsabili di P.O.;'
    ))

    _p(doc, (
        'CONSIDERATO che con l\u2019adozione del PEG i Responsabili dei Servizi/Settori '
        'sono stati autorizzati, ai sensi dell\u2019art. 169 del D.\u00a0Lgs. n.\u00a0267/2000 '
        'ad adottare gli atti relativi alla gestione finanziaria delle spese connesse '
        'alla realizzazione degli obiettivi loro assegnati nonch\u00e9 a procedere '
        'all\u2019esecuzione delle spese nel rispetto della normativa vigente;'
    ))

    # ── VISTA richiesta ───────────────────────────────────────────────────────
    _p(doc, (
        f'VISTA la richiesta presentata da {richiedente}, '
        f'agli atti con Prot. n.\u00a0{prot_rich} del {data_prot_rich}, '
        f'relativa alla concessione in prestito '
        f'{"delle seguenti opere" if len(opere) > 1 else "della seguente opera"}:'
    ), space_before=4)

    for o in opere:
        _opera_bullet(doc, o)

    # ── RICHIAMATA det. condizioni generali ───────────────────────────────────
    _p(doc, (
        f'RICHIAMATA la Determinazione n.\u00a0{DET_CONDIZIONI_N} del {DET_CONDIZIONI_DATA}, '
        'avente a oggetto l\u2019acquisizione dello schema di contratto contenente '
        'le condizioni generali di prestito di opere d\u2019arte del patrimonio museale '
        'del Museo Galleria del Premio Suzzara;'
    ), space_before=4)

    # ── RICHIAMATA delibera di Giunta ─────────────────────────────────────────
    opere_delib = ' e di '.join(
        f'{o.get("artista","")}, \u201c{o.get("titolo","")}\u201d, '
        f'{o.get("anno","")}, {o.get("tecnica","")}, {o.get("misure","")} (inv. {o.get("inv","")})'
        for o in opere
    )
    _p(doc, (
        f'RICHIAMATA la Deliberazione di Giunta Comunale n.\u00a0{n_delib} del {data_delib} '
        f'relativa alla concessione del prestito '
        f'{"delle opere di" if len(opere) > 1 else "dell\u2019opera di"} {opere_delib} '
        f'in occasione della mostra \u201c{mostra}\u201d'
        f'{frase_curatore} '
        f'presso {luogo};'
    ), space_before=4)

    # ── PRESO ATTO esposizione ────────────────────────────────────────────────
    _p(doc, (
        f'PRESO ATTO che dette opere, di propriet\u00e0 del Comune di Suzzara, '
        f'saranno esposte in occasione della mostra \u201c{mostra}\u201d'
        f'{frase_curatore} '
        f'presso {luogo}, dal {data_ap} al {data_ch}'
        f'{", per un evento culturale inserito nelle manifestazioni "+contesto if contesto else ""};'
    ), space_before=4)

    # ── CONSIDERATO rilevanza ─────────────────────────────────────────────────
    _p(doc, 'CONSIDERATO che:', space_before=4)
    _bullet(doc, 'come presentato nel progetto scientifico inviato dalla curatela, '
            'la mostra si presenta di rilevante interesse per la valorizzazione '
            'delle opere della collezione permanente;')
    _bullet(doc, f'la mostra rappresenta un evento di rilievo nella programmazione '
            f'culturale nazionale{frase_contesto};')
    if curatore:
        _bullet(doc, f'l\u2019esposizione \u00e8 curata da {curatore};')

    # ── VISTO Regolamento ─────────────────────────────────────────────────────
    _p(doc, (
        'VISTO il Regolamento del Museo Galleria del Premio Suzzara, approvato con '
        'Deliberazione di Consiglio Comunale n.\u00a072 del 19/12/2003, che all\u2019art.\u00a015 '
        'prevede la concessione in prestito di beni di pertinenza delle collezioni per '
        'mostre ed esposizioni di particolare rilevanza culturale, anche al fine della '
        'valorizzazione del patrimonio, alle seguenti condizioni:'
    ), space_before=4)
    _bullet(doc, 'rilevante interesse scientifico e culturale delle mostre ed esposizioni di opere d\u2019arte;')
    _bullet(doc, 'verifica delle condizioni per la salvaguardia delle opere dal punto di vista '
            'conservativo e di sicurezza durante il trasporto e in ambito espositivo;')
    _bullet(doc, 'copertura assicurativa in base al valore stimato dal responsabile delle collezioni, '
            'con formula assicurativa di massima tutela nei confronti del proprietario;')

    # ── VISTA Circolare 29 ────────────────────────────────────────────────────
    _p(doc, (
        'VISTA altresì la Circolare n.\u00a029 del Ministero per i beni e le attività culturali '
        'e per il turismo – Direzione Generale Archeologia Belle Arti e Paesaggio, avente per '
        'oggetto: \u201cPrestiti per mostre ed esposizioni, ai sensi dell\u2019articolo 48 del '
        'Decreto Legislativo 42/2004. Istruzioni e procedure operative per il rilascio delle '
        'autorizzazioni. Delega ai Soprintendenti delle autorizzazioni relative alle '
        'manifestazioni che si svolgono sul territorio nazionale\u201d, che stabilisce le '
        'procedure di prestito di opere d\u2019arte per mostre ed esposizioni;'
    ), space_before=4)

    # ── DATO ATTO coordinamento/trasporti ────────────────────────────────────
    _p(doc, (
        f'DATO ATTO che il coordinamento organizzativo generale sar\u00e0 seguito da '
        f'{richiedente}, che si occuper\u00e0 di tutte le fasi organizzative, che \u00e8 stata '
        f'incaricata una ditta qualificata di trasporto e movimentazione delle opere '
        f'({trasporti}), e che verr\u00e0 stipulata con primaria compagnia assicurativa '
        f'polizza \u201cda chiodo a chiodo All risks\u201d, con stima del valore accettata;'
    ), space_before=4)

    # ── CONSIDERATO ulteriore ─────────────────────────────────────────────────
    _p(doc, 'CONSIDERATO che:', space_before=4)
    _bullet(doc, 'la mostra, per la quale vengono richieste le opere sopra citate, '
            '\u00e8 di grande rilevanza culturale nazionale;')
    _bullet(doc, 'per esposizioni di riconosciuta importanza e per manifestazioni culturali, '
            '\u00e8 sempre stato concesso il prestito di opere d\u2019arte di propriet\u00e0 di questo Ente;')

    # ── DATO ATTO valori ─────────────────────────────────────────────────────
    if valori_str_list:
        _p(doc, (
            'DATO ATTO che il valore delle opere, in base alla quotazione degli artisti, '
            'si pu\u00f2 quantificare in:'
        ), space_before=4)
        for v in valori_str_list:
            _bullet(doc, v + ';')

    # ── VALUTATO spese ────────────────────────────────────────────────────────
    _p(doc, 'VALUTATO che:', space_before=4)
    _bullet(doc, 'nessuna spesa \u00e8 a carico del Comune;')
    _bullet(doc, 'i prestiti favoriscono la conoscenza di opere della collezione '
            'conservate presso il Museo Galleria del Premio Suzzara;')

    # ── PRESO ATTO Soprintendenza ─────────────────────────────────────────────
    _p(doc, testo_sopri, space_before=4)

    # ── VISTI finali ─────────────────────────────────────────────────────────
    _p(doc, (
        'VISTI gli artt.\u00a013 e 22 del vigente Regolamento sull\u2019ordinamento '
        'dei servizi e degli uffici;'
    ), space_before=4)
    _p(doc, 'VISTO il D.\u00a0Lgs.\u00a018 agosto 2000, n.\u00a0267 e successive modificazioni;')
    _p(doc, 'VISTO il vigente Statuto Comunale;')

    # ── DETERMINA ────────────────────────────────────────────────────────────
    _p(doc, 'D E T E R M I N A', bold=True,
       align=WD_ALIGN_PARAGRAPH.CENTER, space_before=12, space_after=10)

    # Punto 1 — concessione prestito
    p1 = doc.add_paragraph()
    p1.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    p1.paragraph_format.space_before = Pt(4)
    p1.paragraph_format.space_after = Pt(4)
    run_n = p1.add_run('1. ')
    run_n.bold = True
    run_n.font.size = Pt(12)
    run_n.font.name = 'Arial'
    run_t = p1.add_run(
        f'{testo_determina_sopri} a {richiedente_breve} il prestito '
        f'{"delle opere" if len(opere) > 1 else "dell\u2019opera"}:'
    )
    run_t.font.size = Pt(12)
    run_t.font.name = 'Arial'

    for o in opere:
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        p.paragraph_format.left_indent = Cm(0.8)
        p.paragraph_format.space_after = Pt(3)
        run = p.add_run(_opera_str(o) + ',')
        run.font.size = Pt(12)
        run.font.name = 'Arial'

    # chiusura punto 1
    p_ch = doc.add_paragraph()
    p_ch.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    p_ch.paragraph_format.space_after = Pt(4)
    run_ch = p_ch.add_run(
        f'di propriet\u00e0 del Comune di Suzzara, per la mostra \u201c{mostra}\u201d '
        f'presso {luogo}, dal {data_ap} al {data_ch}.'
    )
    run_ch.font.size = Pt(12)
    run_ch.font.name = 'Arial'

    # Punto 2
    _punto(doc, '2',
           'DI VERIFICARE lo stato di conservazione '
           f'{"delle opere" if len(opere) > 1 else "dell\u2019opera"} '
           'in via preventiva, prima del trasferimento e al momento della restituzione, '
           'da parte del conservatore del Museo Galleria del Premio Suzzara.')

    # Punto 3
    _punto(doc, '3',
           'DI DARE ATTO altresì che il presente provvedimento non comporta né impegno '
           'di spesa né diminuzione di entrata e, pertanto diviene esecutivo con la '
           'sottoscrizione del Dirigente del Settore competente.')

    buf = io.BytesIO()
    doc.save(buf)
    buf.seek(0)
    return buf.read()
