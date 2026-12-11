# -*- coding: utf-8 -*-
"""Verificación de integridad entre un texto original y su reescritura.

Compara las cifras, unidades, citas, DOI, URL, términos técnicos y pendientes
entre corchetes del original y del texto reescrito. Avisa de lo que se perdió
y de lo que apareció sin respaldo. Puede escribir un diff por palabra.

Uso:
    python scripts/verificar_reescritura.py --original orig.txt --reescrito nuevo.txt
    python scripts/verificar_reescritura.py --original orig.txt --reescrito nuevo.txt ^
        --terminos "%Psalt,°GL,SDFC,TDS" --diff informe.md --json

Cubre citas del tipo «(Autor, 2024)» y «(Autor et al., 2024, p. 12)», citas
numéricas «[3]», DOI y URL. No modifica nada; devuelve 1 si hay hallazgos.
"""
import argparse
import difflib
import json
import re
import sys
from collections import Counter
from pathlib import Path

CIFRA = re.compile(
    r'\d+(?:[.,]\d+)*'
    r'(?:\s*(?:°GL|°C|µS/cm|mS/cm|mg/L|g/L|kg/L|ppm|mg|kg|mL|µL|min|seg|'
    r'horas|mM|kN|kPa|M|L|g|h|m|%)(?![A-Za-zÁÉÍÓÚÑÜáéíóúñü]))?')
CITA = re.compile(
    r'\(\s*[A-ZÁÉÍÓÚÑÜ][\wÁÉÍÓÚÑÜáéíóúñ.\- ]{1,60}?,\s*\d{4}[a-z]?'
    r'(?:,\s*p{1,2}\.\s*\d+(?:\s*[-–]\s*\d+)?)?'
    r'(?:\s*;\s*[^()]{1,80}?,\s*\d{4}[a-z]?)?\s*\)')
CITA_NUM = re.compile(r'\[\s*\d+(?:\s*[-–,]\s*\d+)*\s*\]')
DOI = re.compile(r'\b10\.\d{4,9}/[-._;()/:A-Za-z0-9]+\b')
URL = re.compile(r'https?://[^\s)\]>]+')
CORCHETE = re.compile(r'\[(?!\s*\d)[^\]\n]{1,200}\]')


def leer(ruta):
    return Path(ruta).read_text(encoding='utf-8')


def normalizar(texto):
    """Quita el espacio de millar para comparar 47 115,6 con 47115,6."""
    texto = texto.replace('\u00a0', ' ').replace('\u202f', ' ')
    return re.sub(r'(?<=\d)[ ](?=\d)', '', texto)


def bolsa(patron, texto):
    return Counter(re.sub(r'\s+', ' ', m).strip() for m in patron.findall(texto))


def comparar(original, reescrito, terminos=None):
    orig = normalizar(original)
    nuevo = normalizar(reescrito)

    cifras_o, cifras_n = bolsa(CIFRA, orig), bolsa(CIFRA, nuevo)
    citas_o = bolsa(CITA, orig) + bolsa(CITA_NUM, orig)
    citas_n = bolsa(CITA, nuevo) + bolsa(CITA_NUM, nuevo)
    doi_o, doi_n = bolsa(DOI, orig), bolsa(DOI, nuevo)
    url_o, url_n = bolsa(URL, orig), bolsa(URL, nuevo)
    cor_o = Counter(re.sub(r'\s+', ' ', c) for c in CORCHETE.findall(original))
    cor_n = Counter(re.sub(r'\s+', ' ', c) for c in CORCHETE.findall(reescrito))

    faltan_terminos = []
    for termino in terminos or []:
        if termino.lower() in original.lower() and termino.lower() not in reescrito.lower():
            faltan_terminos.append(termino)

    resultado = {
        'palabras_original': len(normalizar(original).split()),
        'palabras_reescrito': len(normalizar(reescrito).split()),
        'cifras_faltan': sorted(cifras_o - cifras_n),
        'cifras_sobran': sorted(cifras_n - cifras_o),
        'citas_faltan': sorted(citas_o - citas_n),
        'citas_sobran': sorted(citas_n - citas_o),
        'doi_faltan': sorted(doi_o - doi_n),
        'url_faltan': sorted(url_o - url_n),
        'terminos_faltan': faltan_terminos,
        'corchetes_faltan': sorted(cor_o - cor_n),
        'corchetes_sobran': sorted(cor_n - cor_o),
    }
    resultado['hallazgos'] = [
        'cifras o unidades perdidas: %s' % resultado['cifras_faltan'],
        'cifras o unidades sin respaldo: %s' % resultado['cifras_sobran'],
        'citas perdidas: %s' % resultado['citas_faltan'],
        'citas sin respaldo: %s' % resultado['citas_sobran'],
        'DOI perdidos: %s' % resultado['doi_faltan'],
        'URL perdidas: %s' % resultado['url_faltan'],
        'términos técnicos perdidos: %s' % resultado['terminos_faltan'],
        'pendientes entre corchetes perdidos: %s' % resultado['corchetes_faltan'],
    ]
    resultado['hallazgos'] = [h for h in resultado['hallazgos']
                              if not h.endswith('[]')]
    return resultado


def diff_markdown(original, reescrito):
    palabras_o = original.split()
    palabras_n = reescrito.split()
    partes = []
    tramos = 0
    for etiqueta, i1, i2, j1, j2 in difflib.SequenceMatcher(
            None, palabras_o, palabras_n).get_opcodes():
        if etiqueta == 'equal':
            partes.append(' '.join(palabras_n[j1:j2]))
        elif etiqueta == 'replace':
            tramos += 1
            partes.append('~~%s~~ **%s**' % (' '.join(palabras_o[i1:i2]),
                                             ' '.join(palabras_n[j1:j2])))
        elif etiqueta == 'insert':
            tramos += 1
            partes.append('**%s**' % ' '.join(palabras_n[j1:j2]))
        else:
            tramos += 1
            partes.append('~~%s~~' % ' '.join(palabras_o[i1:i2]))
    cabecera = (
        '# Informe de cambios\n\n'
        '- Palabras originales: %d\n'
        '- Palabras reescritas: %d\n'
        '- Tramos modificados: %d\n\n'
        '## Cambios\n\n' % (len(palabras_o), len(palabras_n), tramos))
    return cabecera + ' '.join(partes) + '\n'


def informe(r):
    proporcion = 100.0 * r['palabras_reescrito'] / max(r['palabras_original'], 1)
    salida = [
        'Original: %d palabras | Reescrito: %d (%s %%)'
        % (r['palabras_original'], r['palabras_reescrito'],
           ('%.1f' % proporcion).replace('.', ',')),
    ]
    if r['hallazgos']:
        salida.append('')
        salida.append('HALLAZGOS (%d):' % len(r['hallazgos']))
        for hallazgo in r['hallazgos']:
            salida.append('  - ' + hallazgo)
    else:
        salida.append('OK: no se perdió ninguna cifra, cita ni término.')
    return '\n'.join(salida)


def main():
    ap = argparse.ArgumentParser(
        description='Integridad entre texto original y reescritura.')
    ap.add_argument('--original', '-o', required=True)
    ap.add_argument('--reescrito', '-r', required=True)
    ap.add_argument('--terminos', help='términos técnicos separados por coma '
                                       'que deben sobrevivir')
    ap.add_argument('--diff', '-d', help='ruta del informe de cambios (.md)')
    ap.add_argument('--json', action='store_true')
    args = ap.parse_args()

    terminos = [t.strip() for t in (args.terminos or '').split(',') if t.strip()]
    resultado = comparar(leer(args.original), leer(args.reescrito), terminos)
    if args.diff:
        Path(args.diff).write_text(
            diff_markdown(leer(args.original), leer(args.reescrito)),
            encoding='utf-8')
    if args.json:
        print(json.dumps(resultado, ensure_ascii=False, indent=2))
    else:
        print(informe(resultado))
    return 1 if resultado['hallazgos'] else 0


if __name__ == '__main__':
    sys.exit(main())
