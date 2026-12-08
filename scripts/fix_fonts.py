# -*- coding: utf-8 -*-
"""Fija Arial explícito en los estilos y runs que usan fuentes de tema.

Los estilos Heading 1/2/3 y Title traen w:asciiTheme="majorHAnsi" (Calibri
Light en el tema por defecto), lo que incumple la Directiva (Arial). Este
script reemplaza las referencias al tema por Arial explícito.

Uso:
    python scripts/fix_fonts.py            # dry-run
    python scripts/fix_fonts.py --aplicar  # guarda (con respaldo)
"""
import sys, shutil, datetime
from pathlib import Path
from docx import Document
from docx.oxml.ns import qn

DOCX = Path('Borrador_tesis_laboratorio_UNAC.docx')
BACKUP_DIR = Path('extracciones')
THEME_ATTRS = ['asciiTheme', 'hAnsiTheme', 'eastAsiaTheme', 'cstheme']


def fix_rfonts(rfonts, label):
    changed = False
    for a in THEME_ATTRS:
        if rfonts.get(qn('w:' + a)) is not None:
            del rfonts.attrib[qn('w:' + a)]
            changed = True
    if changed:
        for a in ['ascii', 'hAnsi', 'eastAsia', 'cs']:
            rfonts.set(qn('w:' + a), 'Arial')
    return changed


def main():
    aplicar = '--aplicar' in sys.argv
    doc = Document(str(DOCX))
    changes = []

    for st in doc.styles:
        el = st.element
        rPr = el.rPr
        if rPr is None:
            continue
        rf = rPr.find(qn('w:rFonts'))
        if rf is None:
            continue
        if any(rf.get(qn('w:' + a)) is not None for a in THEME_ATTRS):
            changes.append(f'estilo "{st.name}"')
            if aplicar:
                fix_rfonts(rf, st.name)

    for i, p in enumerate(doc.paragraphs):
        for r in p.runs:
            rPr = r._r.rPr
            if rPr is None:
                continue
            rf = rPr.find(qn('w:rFonts'))
            if rf is None:
                continue
            if any(rf.get(qn('w:' + a)) is not None for a in THEME_ATTRS):
                changes.append(f'P{i} run {r.text[:30]!r}')
                if aplicar:
                    fix_rfonts(rf, 'run')

    for ti, tb in enumerate(doc.tables):
        for ri, row in enumerate(tb.rows):
            for ci, cell in enumerate(row.cells):
                for p in cell.paragraphs:
                    for r in p.runs:
                        rPr = r._r.rPr
                        if rPr is None:
                            continue
                        rf = rPr.find(qn('w:rFonts'))
                        if rf is None:
                            continue
                        if any(rf.get(qn('w:' + a)) is not None for a in THEME_ATTRS):
                            changes.append(f'T{ti}F{ri}C{ci} {r.text[:30]!r}')
                            if aplicar:
                                fix_rfonts(rf, 'tabla')

    print(f'CAMBIOS DE FUENTE: {len(changes)}')
    for c in changes[:60]:
        print('  -', c)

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
