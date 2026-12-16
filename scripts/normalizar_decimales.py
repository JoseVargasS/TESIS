# -*- coding: utf-8 -*-
"""Normaliza el formato numérico del DOCX: punto -> coma y espacio antes de «%».

Uso:
    python scripts/normalizar_decimales.py --dry-run
    python scripts/normalizar_decimales.py --aplicar

Reglas:
- Solo cambia el separador decimal y el espaciado del porcentaje («13,31 %»).
  No agrupa miles ni redondea.
- No toca numeración de secciones ni de tablas ("1.1", "2.2.5", "Tabla 4.").
- No toca DOIs ni URL (10.1039/..., https://...) ni el código OCDE 2.04.01.
- No toca el abstract (texto en inglés, donde el punto decimal es lo correcto).
"""
import re
import sys
import shutil
import datetime
from pathlib import Path
from docx import Document
from docx.text.paragraph import Paragraph

DOCX = Path('Borrador_tesis_laboratorio_UNAC.docx')
BACKUP_DIR = Path('extracciones')

PROTEGIDO = re.compile(r'(https?://\S+|2\.04\.01)')
DECIMAL = re.compile(r'(?<=\d)\.(?=\d)')
PORCENTAJE = re.compile(r'(?<=\d)%')
ABSTRACTO = 'This study assessed salt precipitation'


def convertir(texto):
    partes = PROTEGIDO.split(texto)
    for i in range(0, len(partes), 2):  # posiciones pares: texto no protegido
        partes[i] = PORCENTAJE.sub(' %', DECIMAL.sub(',', partes[i]))
    return ''.join(partes)


def set_text_keep_font_label(par, new_text):
    """Reemplaza el texto conservando formato y negritas de etiqueta."""
    runs = list(par.runs)
    if not runs:
        par.add_run(new_text)
        return
    r0 = runs[0]
    bold_first = bool(r0.bold) and any(not r.bold for r in runs[1:])
    name, size = r0.font.name, r0.font.size
    for r in runs:
        r._element.getparent().remove(r._element)

    def add(t, bold):
        if not t:
            return
        run = par.add_run(t)
        run.bold = bold
        if name:
            run.font.name = name
        if size:
            run.font.size = size

    if bold_first:
        i = new_text.find(': ')
        if i == -1:
            add(new_text, True)
        else:
            add(new_text[:i + 1], True)
            add(new_text[i + 1:], False)
    else:
        add(new_text, r0.bold if r0.bold else None)


def main():
    aplicar = '--aplicar' in sys.argv
    doc = Document(str(DOCX))
    cambios, saltados = [], []

    for i, p in enumerate(doc.paragraphs):
        estilo = p.style.name if p.style is not None else ''
        if estilo.startswith('Heading'):
            continue
        if p.text.strip().startswith(ABSTRACTO):
            saltados.append((f'P{i}', 'abstract en inglés'))
            continue
        nuevo = convertir(p.text)
        if nuevo != p.text:
            cambios.append((f'P{i}', p.text, nuevo))
            if aplicar:
                set_text_keep_font_label(p, nuevo)

    for ti, tb in enumerate(doc.tables):
        for ri, row in enumerate(tb.rows):
            for ci, cell in enumerate(row.cells):
                for pi, p in enumerate(cell.paragraphs):
                    nuevo = convertir(p.text)
                    if nuevo != p.text:
                        cambios.append((f'T{ti}F{ri}C{ci}P{pi}', p.text, nuevo))
                        if aplicar:
                            set_text_keep_font_label(p, nuevo)

    print(f'CAMBIOS: {len(cambios)}')
    for ref, old, new in cambios:
        print(f'  [{ref}] {old[:90]}  ->  {new[:90]}')
    for ref, motivo in saltados:
        print(f'  (sin tocar) [{ref}] {motivo}')

    if aplicar:
        stamp = datetime.datetime.now().strftime('%Y%m%d_%H%M')
        bak = BACKUP_DIR / f'backup_docx_{stamp}.docx'
        shutil.copy2(DOCX, bak)
        print(f'\nRespaldo: {bak}')
        try:
            doc.save(str(DOCX))
            print(f'GUARDADO: {DOCX}')
        except PermissionError:
            alt = DOCX.with_name('Borrador_tesis_laboratorio_UNAC_v2.docx')
            doc.save(str(alt))
            print(f'BLOQUEADO por Word; guardado en: {alt}')


if __name__ == '__main__':
    main()
