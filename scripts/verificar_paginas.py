# -*- coding: utf-8 -*-
"""Renderiza páginas del DOCX para verificar paginación (carátula, preliminares).

Uso (desde la raíz del repo):
    python scripts/verificar_paginas.py                # páginas 1,2
    python scripts/verificar_paginas.py --pages 1,2,3
    python scripts/verificar_paginas.py --input otro.docx

Imprime las rutas de las imágenes y el total de páginas. El agente debe leer
las imágenes y confirmar que la carátula (y cualquier bloque que deba ir junto)
no se partió a la página siguiente. Luego eliminar la carpeta temporal.
"""
import sys, json, subprocess, uuid
from pathlib import Path

NODE = r'C:\Users\JoseV\AppData\Local\Programs\DeepSeek Harness\resources\runtime\primary-runtime\dependencies\node\bin\node.exe'
CLI = r'C:\Users\JoseV\AppData\Local\Programs\DeepSeek Harness\resources\app.asar.unpacked\dsh\node_modules\@deepseek-ai\libreoffice-kit\lib\cli.js'


def main():
    args = sys.argv[1:]
    inp = 'Borrador_tesis_laboratorio_UNAC.docx'
    pages = '1,2'
    if '--input' in args:
        inp = args[args.index('--input') + 1]
    if '--pages' in args:
        pages = args[args.index('--pages') + 1]

    root = Path(f'.dsh-office-{uuid.uuid4().hex}')
    root.mkdir(exist_ok=True)
    out = root / 'render'

    cmd = [NODE, CLI, 'render', '--input', inp, '--output-dir', str(out), '--pages', pages]
    r = subprocess.run(cmd, capture_output=True, text=True, cwd='.')
    if r.returncode != 0:
        print('ERROR al renderizar:')
        print(r.stdout[-2000:])
        print(r.stderr[-2000:])
        sys.exit(1)

    data = json.loads(r.stdout)
    print(f'PÁGINAS EN EL DOCUMENTO: {data.get("pageCount")}')
    print(f'CARPETA TEMPORAL: {root}')
    for img in data.get('images', []):
        print(f"  página {img['page']}: {img['path']}")
    print('\nRevisa las imágenes: la carátula debe caber completa en la página 1 '
          '(instituciones, escudo, título, autores, asesor, línea, CALLAO y año).')
    print('Si algo se desbordó, compensa (quita párrafos vacíos/ajusta espaciado) y vuelve a renderizar.')


if __name__ == '__main__':
    main()
