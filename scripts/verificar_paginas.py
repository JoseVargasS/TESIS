# -*- coding: utf-8 -*-
"""Renderiza páginas del DOCX para verificar paginación (carátula, preliminares).

Uso (desde la raíz del repo):
    python scripts/verificar_paginas.py                # páginas 1,2
    python scripts/verificar_paginas.py --pages 1,2,3
    python scripts/verificar_paginas.py --input otro.docx
    python scripts/verificar_paginas.py --limpiar      # borra los renders

Las imágenes se escriben en la carpeta temporal del sistema (%TEMP%/tesis-render),
nunca en el repo. Se borran solas al volver a ejecutar el script, y también con
--limpiar. Se imprimen las rutas: el agente debe leerlas y confirmar que la
carátula (y cualquier bloque que deba ir junto) no se partió a la página
siguiente. Quedan en disco tras la corrida para poder revisarlas.
"""
import json
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path

NODE = r'C:\Users\JoseV\AppData\Local\Programs\DeepSeek Harness\resources\runtime\primary-runtime\dependencies\node\bin\node.exe'
CLI = r'C:\Users\JoseV\AppData\Local\Programs\DeepSeek Harness\resources\app.asar.unpacked\dsh\node_modules\@deepseek-ai\libreoffice-kit\lib\cli.js'

SALIDA = Path(tempfile.gettempdir()) / 'tesis-render'


def limpiar():
    if SALIDA.exists():
        shutil.rmtree(SALIDA, ignore_errors=True)


def main():
    args = sys.argv[1:]

    if '--limpiar' in args or '--clean' in args:
        limpiar()
        print(f'Renders eliminados: {SALIDA}')
        return

    inp = 'Borrador_tesis_laboratorio_UNAC.docx'
    pages = '1,2'
    if '--input' in args:
        inp = args[args.index('--input') + 1]
    if '--pages' in args:
        pages = args[args.index('--pages') + 1]

    # Cada corrida reemplaza los renders anteriores: no se acumulan.
    limpiar()
    SALIDA.mkdir(parents=True, exist_ok=True)   # el CLI crea 'render' dentro
    out = SALIDA / 'render'

    cmd = [NODE, CLI, 'render', '--input', inp, '--output-dir', str(out), '--pages', pages]
    r = subprocess.run(cmd, capture_output=True, text=True, cwd='.')
    if r.returncode != 0:
        print('ERROR al renderizar:')
        print(r.stdout[-2000:])
        print(r.stderr[-2000:])
        sys.exit(1)

    data = json.loads(r.stdout)
    print(f'PÁGINAS EN EL DOCUMENTO: {data.get("pageCount")}')
    print(f'IMÁGENES (temporal del sistema, se limpian en la próxima corrida): {SALIDA}')
    for img in data.get('images', []):
        print(f"  página {img['page']}: {img['path']}")
    print('\nRevisa las imágenes: la carátula debe caber completa en la página 1 '
          '(instituciones, escudo, título, autores, asesor, línea, CALLAO y año).')
    print('Si algo se desbordó, compensa (quita párrafos vacíos/ajusta espaciado) y vuelve a renderizar.')
    print('Para borrarlas ahora: python scripts/verificar_paginas.py --limpiar')


if __name__ == '__main__':
    main()
