# -*- coding: utf-8 -*-
"""Editor quirúrgico de Proyecto_de_Tesis.docx (proyecto de investigación).

Uso:
    python scripts/editar_proyecto.py --dry-run
    python scripts/editar_proyecto.py --aplicar

Edita el DOCX existente sin regenerarlo. El DOCX es la fuente de verdad (también
se edita en Word y la coautora lo modifica); este editor es la vía segura para
cambios puntuales. El generador (generar_proyecto_tesis.py) es el andamio inicial
y su contenido se mantiene sincronizado con el DOCX; no debe correrse para
sobrescribir el Word manual salvo reconstrucción intencional con --reconstruir.
Los cambios van en PAIRS (texto viejo -> texto nuevo) con respaldo previo.
"""
import sys
import shutil
import datetime
from pathlib import Path

from docx import Document

DOCX = Path('Proyecto_de_Tesis.docx')
BACKUP_DIR = Path('extracciones')

# (viejo, nuevo) — orden específico → genérico.
# Se aplica sobre el texto completo de cada párrafo o celda.
PAIRS = [
    # Agregar reemplazos puntuales aquí.
]


def transform(text):
    out = text
    for old, new in PAIRS:
        if old in out:
            out = out.replace(old, new)
    return out


def set_text_keep_font(par, new_text):
    runs = list(par.runs)
    if runs:
        r0 = runs[0]
        bold, italic, name, size = r0.bold, r0.italic, r0.font.name, r0.font.size
    else:
        bold = italic = None
        name, size = 'Arial', None
    for r in runs:
        r._element.getparent().remove(r._element)
    run = par.add_run(new_text)
    run.bold = bold
    run.italic = italic
    if name:
        run.font.name = name
    if size:
        run.font.size = size


def main():
    aplicar = '--aplicar' in sys.argv
    dry_run = '--dry-run' in sys.argv or not aplicar
    if not DOCX.exists():
        print(f'ERROR: no existe {DOCX}')
        sys.exit(1)
    if not PAIRS:
        print('PAIRS está vacío: no hay cambios definidos.')
        print('Agrega pares (viejo, nuevo) en scripts/editar_proyecto.py.')
        sys.exit(0)

    doc = Document(str(DOCX))
    changes = []

    for i, p in enumerate(doc.paragraphs):
        new = transform(p.text)
        if new != p.text:
            changes.append((f'P{i}', p.text, new))
            if aplicar:
                set_text_keep_font(p, new)

    for ti, tb in enumerate(doc.tables):
        for ri, row in enumerate(tb.rows):
            for ci, cell in enumerate(row.cells):
                for pi, p in enumerate(cell.paragraphs):
                    new = transform(p.text)
                    if new != p.text:
                        changes.append((f'T{ti}F{ri}C{ci}P{pi}', p.text, new))
                        if aplicar:
                            set_text_keep_font(p, new)

    print(f'CAMBIOS {"APLICADOS" if aplicar else "PROPUESTOS (dry-run)"}: {len(changes)}')
    for ref, old, new in changes[:200]:
        print(f'\n[{ref}]')
        print(f'  ANTES: {old[:220]}')
        print(f'  AHORA: {new[:220]}')

    if aplicar and changes:
        stamp = datetime.datetime.now().strftime('%Y%m%d_%H%M%S')
        bak = BACKUP_DIR / f'backup_proyecto_{stamp}.docx'
        shutil.copy2(DOCX, bak)
        print(f'\nRespaldo: {bak}')
        doc.save(str(DOCX))
        print(f'GUARDADO: {DOCX}')
    elif aplicar and not changes:
        print('Sin cambios; no se guardó ni se creó respaldo.')
    else:
        print('\nDry-run: no se modificó el archivo. Usa --aplicar para guardar.')


if __name__ == '__main__':
    main()
