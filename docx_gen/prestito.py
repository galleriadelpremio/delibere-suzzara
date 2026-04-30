"""
Genera il file .docx della Deliberazione di Giunta Comunale
per il prestito di opere d'arte.
"""
import io
import sys, os
sys.path.insert(0, os.path.dirname(os.path.dirname(__file__)))
from config_manager import get as cfg
from docx import Document
from docx.shared import Pt, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH


def _p(doc, testo='', bold=False, italic=False, size=11,
       align=WD_ALIGN_PARAGRAPH.JUSTIFY, space_before=0, space_after=6):
    p = doc.add_paragraph()
    p.alignment = align
    p.paragraph_format.space_before = Pt(space_before)
    p.paragraph_format.space_after = Pt(space_after)
    if testo:
        run = p.add_run(testo)
        run.bold = bold
        run.italic = italic
        run.font.size = Pt(size)
    return p


def _pm(doc, parti, align=WD_ALIGN_PARAGRAPH.JUSTIFY, space_before=0, space_after=6):
    """Paragrafo misto: parti = lista di (testo, bold, italic)"""
    p = doc.add_paragraph()
    p.alignment = align
    p.paragraph_format.space_before = Pt(space_before)
    p.paragraph_format.space_after = Pt(space_after)
    for testo, bold, italic in parti:
        r = p.add_run(testo)
        r.bold = bold
        r.italic = italic
        r.font.size = Pt(11)
    return p


def _righe_opere(opere):
    righe = []
    for o in opere:
        parti = [o.get('artista', '')]
        if o.get('titolo'):   parti.append(f", {o['titolo']}")
        if o.get('anno'):     parti.append(f", {o['anno']}")
        if o.get('tecnica'):  parti.append(f", {o['tecnica']}")
        if o.get('misure'):   parti.append(f", {o['misure']} cm")
        if o.get('inv'):      parti.append(f" (inv. n. {o['inv']})")
        righe.append(''.join(parti) + ';')
    return righe


def _val_tot(opere):
    voci = [f"€ {o['valore_assicurativo']} ({o['artista']})"
            for o in opere if o.get('valore_assicurativo')]
    return ' e '.join(voci) if voci else '___'


def genera_delibera_prestito(dati):
    d = dati
    opere = d.get('opere', [])
    richiedente = d['ente']
    if d.get('coorganizzatore'):
        richiedente += f" in collaborazione con {d['coorganizzatore']}"
    val_tot = _val_tot(opere)

    nomi_opere = ' E '.join(
        f"DELL\u2019OPERA DI {o['artista'].upper()}"
        + (f" ({o['titolo'].upper()})" if o.get('titolo') else '')
        for o in opere
    )
    oggetto = (
        f"OGGETTO: AUTORIZZAZIONE AL PRESTITO {nomi_opere} "
        f"A {d['ente'].upper()} PER LA MOSTRA "
        f"\u201c{d['titolo_mostra'].upper()}\u201d "
        f"({d['luogo_esposizione'][:60].upper()}, "
        f"{d['data_apertura']} \u2013 {d['data_chiusura']})"
    )

    doc = Document()
    for section in doc.sections:
        section.page_width    = Cm(21)
        section.page_height   = Cm(29.7)
        section.top_margin    = Cm(2.5)
        section.bottom_margin = Cm(2.5)
        section.left_margin   = Cm(2.5)
        section.right_margin  = Cm(2.5)
    doc.styles['Normal'].font.name = 'Arial'
    doc.styles['Normal'].font.size = Pt(11)

    # Oggetto
    _p(doc, oggetto, bold=True, space_after=14)

    # Righe opere (lista)
    righe = _righe_opere(opere)

    _pm(doc, [
        ('VISTA ', True, False),
        (f'la richiesta presentata da {richiedente}, agli atti con Prot. n. {d["prot_richiesta"]} del {d["data_prot_richiesta"]}, relativa alla concessione in prestito delle seguenti opere:', False, False),
    ], space_after=4)
    for r in righe:
        _pm(doc, [('\u2013 ', False, False), (r, False, True)], space_after=2)
    _p(doc, '', space_after=4)

    _pm(doc, [
        ('PRESO ATTO ', True, False),
        (f'che dette opere, di propriet\u00e0 della Citt\u00e0 di Suzzara, saranno esposte dal {d["data_apertura"]} al {d["data_chiusura"]}, in occasione della mostra ', False, False),
        (d['titolo_mostra'], False, True),
        (f', presso {d["luogo_esposizione"]};', False, False),
    ], space_after=6)

    curatore_str = f' \u2013 a cura di {d["curatore"]}' if d.get('curatore') else ''
    contesto_str = f' e inserita nelle manifestazioni {d["contesto"]}' if d.get('contesto') else ''
    _pm(doc, [
        ('CONSIDERATO ', True, False),
        (f'che la mostra{curatore_str}{contesto_str} \u2013 rappresenta un\u2019opportunit\u00e0 di grande rilievo per la valorizzazione delle opere della collezione del Museo Galleria del Premio Suzzara;', False, False),
    ], space_after=6)

    _pm(doc, [
        ('VISTO ', True, False),
        ('il Regolamento del Museo Galleria del Premio Suzzara, approvato con Deliberazione di Consiglio Comunale n. 72 del 19/12/2003, che all\u2019art. 15 prevede la concessione in prestito di beni di pertinenza delle collezioni per mostre ed esposizioni di particolare rilevanza culturale, alle seguenti condizioni:', False, False),
    ], space_after=4)
    for c in [
        'rilevante interesse scientifico e culturale delle mostre ed esposizioni di opere d\u2019arte;',
        'verifica delle condizioni per la salvaguardia delle opere dal punto di vista conservativo e di sicurezza durante il trasporto e in ambito espositivo;',
        'verifica dello stato conservativo delle opere oggetto di prestito, per programmare eventuali interventi di restauro prima di procedere al trasferimento;',
        'copertura assicurativa in base al valore stimato dal responsabile delle collezioni, con formula assicurativa di massima tutela nei confronti del proprietario;',
    ]:
        _pm(doc, [('\u2013 ', False, False), (c, False, False)], space_after=2)
    _p(doc, '', space_after=4)

    _pm(doc, [
        ('VISTI ', True, False),
        ('il D.Lgs. 42/2004 recante \u201cCodice dei Beni Culturali e del Paesaggio\u201d, e in particolare l\u2019art. 48 \u201cAutorizzazione per mostre ed esposizioni\u201d, nonch\u00e9 la Circolare n. 29/2019 DG-ABAP in materia di prestiti per mostre ed esposizioni;', False, False),
    ], space_after=6)

    ditta_str = f' (affidate alla ditta specializzata {d["ditta_trasporti"]})' if d.get('ditta_trasporti') else ''
    _pm(doc, [
        ('DATO ATTO ', True, False),
        (f'che il coordinamento organizzativo generale sar\u00e0 seguito da {richiedente}, che si occuper\u00e0 di tutte le fasi organizzative comprese le operazioni di imballaggio e trasporto{ditta_str}, e che sar\u00e0 stipulata con primaria compagnia assicurativa polizza di copertura \u201cda chiodo a chiodo\u201d e formula \u201call risks\u201d, con stima del valore accettata;', False, False),
    ], space_after=6)

    _pm(doc, [
        ('CONSIDERATO ', True, False),
        ('che la mostra per la quale vengono richieste le opere sopra citate, appartenenti alla collezione del Museo Galleria del Premio Suzzara, \u00e8 di grande rilevanza culturale nazionale;', False, False),
    ], space_after=6)

    _pm(doc, [
        ('PRESO ATTO ', True, False),
        (f'che il richiedente ha accettato e sottoscritto le condizioni generali di prestito (Prot. n. {d["prot_accettazione"]} del {d["data_prot_accettazione"]});', False, False),
    ], space_after=6)

    _pm(doc, [
        ('DATO ATTO ', True, False),
        (f'che il valore delle opere si quantifica in {val_tot};', False, False),
    ], space_after=6)

    _pm(doc, [
        ('VALUTATO ', True, False),
        ('che nessuna spesa \u00e8 a carico del Comune e che i prestiti favoriscono la conoscenza di opere della collezione conservate presso il Museo Galleria del Premio Suzzara;', False, False),
    ], space_after=6)

    _pm(doc, [
        ('PRESO ATTO ', True, False),
        (f'che la necessaria richiesta di autorizzazione al prestito \u00e8 stata inviata alla competente Soprintendenza Archeologia Belle Arti e Paesaggio (Prot. n. {d["prot_soprintendenza"]} del {d["data_prot_soprintendenza"]});', False, False),
    ], space_after=6)

    _pm(doc, [
        ('VISTO ', True, False),
        ('l\u2019allegato parere favorevole in ordine alla regolarit\u00e0 tecnica espresso dal Dirigente ad interim del Settore Servizi alla Persona, ai sensi dell\u2019art. 49 del D.Lgs. 18/08/2000, n. 267 e s.m.i.;', False, False),
    ], space_after=6)

    _pm(doc, [
        ('VISTO ', True, False),
        ('che ai sensi dell\u2019art. 49 del D.Lgs. 18.08.2000, n. 267 e s.m.i., non necessita il parere di regolarit\u00e0 contabile in quanto il presente atto non comporta riflessi diretti o indiretti sulla situazione economico-finanziaria o sul patrimonio dell\u2019ente;', False, False),
    ], space_after=10)

    _p(doc, 'A voti unanimi;', space_after=10)

    # DELIBERA
    _p(doc, 'D  E  L  I  B  E  R  A', bold=True, size=12, align=WD_ALIGN_PARAGRAPH.CENTER, space_before=4, space_after=12)

    _pm(doc, [('1) ', True, False), (f'Di concedere in prestito a {richiedente} le opere:', False, False)], space_after=4)
    for r in righe:
        _pm(doc, [('\u2013 ', False, False), (r, False, True)], space_after=2)
    _pm(doc, [
        ('', False, False),
        (f'di propriet\u00e0 della Citt\u00e0 di Suzzara, previa presentazione della polizza di assicurazione \u201cda chiodo a chiodo\u201d per il valore di {val_tot}, per la mostra ', False, False),
        (d['titolo_mostra'], False, True),
        (f', presso {d["luogo_esposizione"]}, dal {d["data_apertura"]} al {d["data_chiusura"]}.', False, False),
    ], space_before=6, space_after=6)

    for num, testo in [
        ('2)', 'Di attendere l\u2019autorizzazione al prestito dalla competente Soprintendenza Archeologia Belle Arti e Paesaggio, per le valutazioni obbligatorie di legge.'),
        ('3)', 'Di verificare lo stato di conservazione delle opere in via preventiva, prima del trasferimento e al momento della restituzione, da parte del conservatore del Museo Galleria del Premio Suzzara.'),
        ('4)', 'Di darsi atto dell\u2019allegato parere favorevole in ordine alla regolarit\u00e0 tecnica espresso dal Dirigente ad interim del Settore Servizi alla Persona, ai sensi dell\u2019art. 49 del D.Lgs. 18/08/2000, n. 267 e s.m.i.'),
        ('5)', 'Di dare atto che ai sensi dell\u2019art. 49 del D.Lgs. 18.08.2000, n. 267 e s.m.i., non necessita il parere di regolarit\u00e0 contabile in quanto il presente atto non comporta riflessi diretti o indiretti sulla situazione economico-finanziaria o sul patrimonio dell\u2019ente.'),
    ]:
        _pm(doc, [(f'{num} ', True, False), (testo, False, False)], space_after=6)

    _p(doc, '', space_after=10)
    _pm(doc, [('Infine la Giunta Comunale, stante l\u2019urgenza di provvedere, con separata ed unanime votazione', False, False)], space_after=10)
    _p(doc, 'D  E  L  I  B  E  R  A', bold=True, size=12, align=WD_ALIGN_PARAGRAPH.CENTER, space_before=4, space_after=10)
    _pm(doc, [
        ('Di dichiarare ', False, False),
        ('il presente provvedimento immediatamente eseguibile', False, True),
        (', ai sensi dell\u2019art. 134, comma 4, del D. Lgs. n. 267/2000 e s.m.i.', False, False),
    ])


    buf = io.BytesIO()
    doc.save(buf)
    buf.seek(0)
    return buf.read()
