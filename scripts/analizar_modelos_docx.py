import sys
from pathlib import Path
from docx import Document

SRC = Path('fuentes/formato_referencia/MODELOO  TESIS UNACC ABONO TOMATE.docx')
OUT_DIR = Path('extracciones/imagenes_tomate')
OUT_DIR.mkdir(parents=True, exist_ok=True)

doc = Document(SRC)
lines = []
lines.append(f'PARAGRAFOS: {len(doc.paragraphs)}  TABLAS: {len(doc.tables)}  SECCIONES: {len(doc.sections)}')

# Images embedded in the package
img_count = 0
for rel in doc.part.rels.values():
    if 'image' in rel.reltype:
        img_count += 1
        blob = rel.target_part.blob
        ext = rel.target_part.partname.ext or 'png'
        p = OUT_DIR / f'img_{img_count}.{ext}'
        p.write_bytes(blob)
        lines.append(f'IMAGEN {img_count}: {rel.target_part.partname} ({len(blob)} bytes) -> {p}')
lines.append(f'TOTAL IMAGENES: {img_count}')

# Outline: non-empty paragraphs with style info (first 160)
lines.append('--- ESQUEMA (parrafos no vacios, estilo) ---')
count = 0
for i, p in enumerate(doc.paragraphs):
    t = p.text.strip()
    if not t:
        continue
    st = p.style.name if p.style is not None else '?'
    lines.append(f'[{i}] ({st}) {t[:150]}')
    count += 1
    if count >= 160:
        break

# Full text dump for grepping
full = '\n'.join(p.text for p in doc.paragraphs)
for tb in doc.tables:
    for row in tb.rows:
        full += '\n' + ' | '.join(c.text for c in row.cells)
Path('extracciones/tesis_tomate_texto.txt').write_text(full, encoding='utf-8')
lines.append(f'TEXTO COMPLETO -> extracciones/tesis_tomate_texto.txt ({len(full)} chars)')

print('\n'.join(lines))
