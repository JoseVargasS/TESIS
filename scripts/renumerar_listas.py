# -*- coding: utf-8 -*-
"""Reinicia la numeración de cada lista (List Number) en 1.

El DOCX es la fuente de verdad: este script no reconstruye el documento, solo
asigna a cada grupo de párrafos numerados una definición de numeración propia
con startOverride=1.

Uso:
    python scripts/renumerar_listas.py            # dry-run
    python scripts/renumerar_listas.py --aplicar  # guarda (con respaldo)
"""
import sys, shutil, datetime
from pathlib import Path
from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

DOCX = Path('Borrador_tesis_laboratorio_UNAC.docx')
BACKUP_DIR = Path('extracciones')


def get_style_num_id(doc):
    st = doc.styles['List Number']
    pPr = st.element.pPr
    numPr = pPr.numPr if pPr is not None else None
    if numPr is None:
        raise SystemExit('List Number sin numPr')
    return int(numPr.numId.val)


def get_abstract_id(numbering, num_id):
    for num in numbering.findall(qn('w:num')):
        if num.get(qn('w:numId')) == str(num_id):
            a = num.find(qn('w:abstractNumId'))
            return int(a.get(qn('w:val')))
    raise SystemExit(f'numId {num_id} no encontrado')


def build_num(numbering, num_id, abstract_id):
    num = OxmlElement('w:num')
    num.set(qn('w:numId'), str(num_id))
    a = OxmlElement('w:abstractNumId')
    a.set(qn('w:val'), str(abstract_id))
    num.append(a)
    ov = OxmlElement('w:lvlOverride')
    ov.set(qn('w:ilvl'), '0')
    start = OxmlElement('w:startOverride')
    start.set(qn('w:val'), '1')
    ov.append(start)
    num.append(ov)
    numbering.append(num)
    return num


def assign_num(par, num_id):
    pPr = par._p.get_or_add_pPr()
    for el in pPr.findall(qn('w:numPr')):
        pPr.remove(el)
    numPr = OxmlElement('w:numPr')
    ilvl = OxmlElement('w:ilvl')
    ilvl.set(qn('w:val'), '0')
    numPr.append(ilvl)
    numId = OxmlElement('w:numId')
    numId.set(qn('w:val'), str(num_id))
    numPr.append(numId)
    ps = pPr.find(qn('w:pStyle'))
    if ps is not None:
        ps.addnext(numPr)
    else:
        pPr.insert(0, numPr)


def main():
    aplicar = '--aplicar' in sys.argv
    doc = Document(str(DOCX))

    # Agrupar párrafos consecutivos con estilo List Number
    groups = []
    cur = None
    for p in doc.paragraphs:
        if p.style is not None and p.style.name == 'List Number':
            if cur is None:
                cur = []
                groups.append(cur)
            cur.append(p)
        else:
            cur = None

    numbering = doc.part.numbering_part.element
    base_num = get_style_num_id(doc)
    abstract = get_abstract_id(numbering, base_num)
    existing = [int(n.get(qn('w:numId'))) for n in numbering.findall(qn('w:num'))]
    next_id = max(existing) + 1

    print(f'GRUPOS: {len(groups)}  (numId base {base_num}, abstract {abstract})')
    for gi, g in enumerate(groups):
        new_id = next_id + gi
        print(f'  grupo {gi+1}: P{g[0]._p.getparent().index(g[0]._p)}.. '
              f'{len(g)} items, primer texto: {g[0].text[:60]!r} -> numId {new_id}')
        if aplicar:
            build_num(numbering, new_id, abstract)
            for p in g:
                assign_num(p, new_id)

    if aplicar:
        stamp = datetime.datetime.now().strftime('%Y%m%d_%H%M')
        bak = BACKUP_DIR / f'backup_docx_{stamp}.docx'
        shutil.copy2(DOCX, bak)
        print(f'Respaldo: {bak}')
        try:
            doc.save(str(DOCX))
            print(f'GUARDADO: {DOCX}')
        except PermissionError:
            alt = DOCX.with_name('Borrador_tesis_laboratorio_UNAC_v2.docx')
            doc.save(str(alt))
            print(f'BLOQUEADO por Word; guardado en: {alt}')


if __name__ == '__main__':
    main()
