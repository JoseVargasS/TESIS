from docx import Document
from pathlib import Path
import sys

SRC = Path('Borrador_tesis_laboratorio_UNAC.docx')
doc = Document(SRC)
texts = [p.text for p in doc.paragraphs]
Path('extracciones/estado_actual_docx.txt').write_text('\n'.join(f'[{i}] {t}' for i, t in enumerate(texts)), encoding='utf-8')

KEY = ['excel', 'xlsm', 'libro', 'hoja', 'pestaña', 'pestañas', 'cuadroscc', 'cuadrol.cal', 'ensonah', 'ccr70', 'ccr85', 'ccr95', '1rad', '8515', 'cuadrosdsimple', 'cuadrosasc', 'gráficascc', 'redestilación', 'workbook', 'registros', 'celdas', 'pestañas']
hits = []
for i, t in enumerate(texts):
    low = t.lower()
    if any(k in low for k in KEY) and t.strip():
        hits.append((i, t))
print(f'TOTAL PARRAFOS: {len(texts)}  |  MENCIONES A EXCEL/REGISTROS: {len(hits)}')
for i, t in hits:
    print(f'\n[{i}] {t[:400]}')
print('\n--- TABLAS ---')
for ti, tb in enumerate(doc.tables):
    for ri, row in enumerate(tb.rows):
        cells = [c.text for c in row.cells]
        joined = ' | '.join(cells)
        low = joined.lower()
        if any(k in low for k in KEY):
            print(f'TABLA {ti} fila {ri}: {joined[:350]}')
