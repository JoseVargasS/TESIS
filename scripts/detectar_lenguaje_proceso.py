# -*- coding: utf-8 -*-
"""Detecta lenguaje de proceso interno en el borrador (solo lectura).

Marca los párrafos que hablan de archivos, extracciones o confirmaciones
pendientes en lugar del contenido de la investigación. Sirve para reescribirlos
o para trasladar la pregunta al autor.

Uso:
    python scripts/detectar_lenguaje_proceso.py
    python scripts/detectar_lenguaje_proceso.py --docx otro.docx
    python scripts/detectar_lenguaje_proceso.py --informe PENDIENTES_AUTOR.md

Código de salida: 1 si hay marcas, 0 si no hay ninguna. No modifica el DOCX.
"""
import argparse
import sys
from pathlib import Path

from docx import Document

from estilo_listas import LENGUAJE_PROCESO

INICIO = 'RESUMEN'
FIN = 'VIII. REFERENCIAS BIBLIOGRÁFICAS'


def analizar(parrafos):
    """parrafos: iterable de (número, sección, texto) -> lista de hallazgos."""
    hallazgos = []
    for num, seccion, texto in parrafos:
        bajo = ' '.join(texto.split()).lower()
        frases = [f for f in LENGUAJE_PROCESO if f in bajo]
        if frases:
            hallazgos.append({'parrafo': num, 'seccion': seccion,
                              'frases': frases, 'texto': texto})
    return hallazgos


def leer(doc):
    """Devuelve (número, sección, texto) del cuerpo, sin títulos ni vacíos."""
    ps = doc.paragraphs
    ini = fin = None
    for i, p in enumerate(ps):
        t = p.text.strip().upper()
        if ini is None and t.startswith(INICIO):
            ini = i + 1
        elif ini is not None and t.startswith(FIN):
            fin = i
            break
    if ini is None:
        return []
    fin = fin if fin is not None else len(ps)

    seccion, filas = '', []
    for i in range(ini, fin):
        p, t = ps[i], ps[i].text.strip()
        if not t:
            continue
        if (p.style.name or '').startswith('Heading'):
            seccion = t
            continue
        filas.append((i, seccion, t))
    return filas


def informe_md(hallazgos):
    lineas = ['# Lenguaje de proceso detectado', '',
              'Párrafos del cuerpo que describen el armado del documento o '
              'datos por confirmar.', '']
    for h in hallazgos:
        lineas.append('- **P%d — %s**: %s'
                      % (h['parrafo'], h['seccion'], ', '.join(h['frases'])))
        lineas.append('  > %s' % ' '.join(h['texto'].split())[:160])
    if not hallazgos:
        lineas.append('Sin marcas.')
    return '\n'.join(lineas) + '\n'


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('--docx', default='Borrador_tesis_laboratorio_UNAC.docx')
    ap.add_argument('--informe', help='ruta del informe Markdown a escribir')
    args = ap.parse_args()

    hallazgos = analizar(leer(Document(args.docx)))
    for h in hallazgos:
        print('P%d | %s | %s | %s'
              % (h['parrafo'], h['seccion'], ', '.join(h['frases']),
                 ' '.join(h['texto'].split())[:120]))
    print('\nPÁRRAFOS MARCADOS: %d' % len(hallazgos))

    if args.informe:
        destino = Path(args.informe)
        if destino.exists() and not destino.read_text(
                encoding='utf-8').startswith('# Lenguaje de proceso detectado'):
            print('NO SE ESCRIBE %s: el archivo no lo generó este script.' % destino)
            return 1 if hallazgos else 0
        with open(destino, 'w', encoding='utf-8') as f:
            f.write(informe_md(hallazgos))
        print('INFORME: %s' % destino)
    return 1 if hallazgos else 0


if __name__ == '__main__':
    sys.exit(main())
