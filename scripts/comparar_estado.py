import difflib
from pathlib import Path
from docx import Document

CURRENT = Path('Borrador_tesis_laboratorio_UNAC.docx')
CUR_TXT = Path('extracciones/estado_actual_docx.txt')

cur = [p.text for p in Document(CURRENT).paragraphs]
saved = []
for line in CUR_TXT.read_text(encoding='utf-8').splitlines():
    if line.startswith('[') and '] ' in line:
        saved.append(line.split('] ', 1)[1])
if not saved:
    saved = cur

def build_expected():
    src = Path('scripts/rewrite_lab_thesis.py').read_text(encoding='utf-8')
    src = src.replace("OUT='Borrador_tesis_laboratorio_UNAC.docx'", "OUT='extracciones/_esperado.docx'")
    ns = {'__name__': '__main__'}
    exec(compile(src, 'rewrite_lab_thesis.py', 'exec'), ns)
    return [p.text for p in Document('extracciones/_esperado.docx').paragraphs]

try:
    exp = build_expected()
except Exception as e:
    print('ERROR construyendo esperado:', e)
    raise SystemExit(1)

print(f'PARRAFOS actual={len(cur)} generado={len(exp)}')
sm = difflib.SequenceMatcher(None, exp, cur)
diff_count = 0
for tag, i1, i2, j1, j2 in sm.get_opcodes():
    if tag == 'equal':
        continue
    diff_count += 1
    print(f'\n=== {tag.upper()} generado[{i1}:{i2}] vs actual[{j1}:{j2}] ===')
    for t in exp[i1:i2]:
        print(f'  GEN: {t[:220]}')
    for t in cur[j1:j2]:
        print(f'  ACT: {t[:220]}')
print(f'\nBLOQUES DISTINTOS: {diff_count}')
