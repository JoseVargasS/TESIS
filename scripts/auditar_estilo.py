# -*- coding: utf-8 -*-
"""Auditoría de estilo del borrador (solo lectura).

Mide el cuerpo del documento (del RESUMEN a las REFERENCIAS, sin títulos ni
tablas) y avisa si el texto vuelve a los patrones que se corrigieron.

Uso:
    python scripts/auditar_estilo.py
    python scripts/auditar_estilo.py --docx otro.docx

No modifica nada. Los umbrales están en UMBRALES y provienen de la pasada de
edición documentada en GUIA_ESTILO.md.
"""
import argparse
import re
import sys
import unicodedata

from docx import Document

INICIO = 'RESUMEN'
FIN = 'VIII. REFERENCIAS BIBLIOGRÁFICAS'

ORACION = re.compile(r'(?<=[.!?])\s+(?=[A-ZÁÉÍÓÚÑ¿¡“])')
CIFRA = re.compile(r'\d+(?:[.,]\d+)*')

# Cautelas: cuentan como riesgo cuando se acumulan o se repiten.
HEDGES = [
    'debe ', 'deben ', 'deberá', 'deberían', 'puede ', 'pueden ', 'podría',
    'no se puede', 'no cabe', 'no obstante', 'sin embargo', 'sujeto a',
    'sujeta a', 'si se confirma', 'si consta', 'si constan', 'cuando sea posible',
    'sin atribuir causalidad', 'debe interpretarse', 'queda sujeta',
    'no se combina', 'no se mezcla', 'no se mezclan', 'por separado',
]
# Discurso meta: el texto habla de sí mismo o anuncia lo que hará.
META = [
    'la tesis se delimita', 'se delimita', 'el objetivo es', 'en este marco',
    'la presente investigación', 'se presentarán', 'se reportarán',
    'se conservarán', 'se tratarán', 'se expondrá', 'en el presente trabajo',
    'cabe señalar', 'se procedió a',
]
# Conectores y fórmulas previsibles.
CONECTORES = [
    'por tanto', 'por ello', 'en consecuencia', 'en tal sentido',
    'de manera especial', 'de una u otra manera', 'a buen término',
    'cabe mencionar', 'es importante destacar', 'en conclusión', 'en resumen',
    'no solo', 'no sólo', 'de igual manera', 'de igual modo', 'en primer lugar',
    'por otro lado', 'en síntesis', 'en definitiva',
]
RELLENO = [
    'en el mundo actual', 'desempeña un papel', 'juega un papel',
    'resulta evidente', 'sin lugar a dudas', 'de manera significativa',
    'de forma integral', 'holístico', 'sinergia', 'en la era',
]

UMBRALES = {
    'media_max': 21.0,
    'largas40_pct_max': 4.0,
    'cortas12_pct_min': 25.0,
    'hedges_max': 45,
    'meta_max': 6,
    'conectores_max': 3,
}


def cuerpo(doc):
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
    return [p for p in ps[ini:fin]
            if p.text.strip() and not (p.style.name or '').startswith('Heading')]


def contar(texto, lista):
    bajo = texto.lower()
    return {k: bajo.count(k) for k in lista if bajo.count(k)}


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('--docx', default='Borrador_tesis_laboratorio_UNAC.docx')
    args = ap.parse_args()

    doc = Document(args.docx)
    parrafos = cuerpo(doc)
    if not parrafos:
        print('No se encontró el cuerpo del documento.')
        return 1
    texto = ' '.join(p.text for p in parrafos)

    oraciones = []
    for p in parrafos:
        for s in ORACION.split(p.text.strip()):
            if len(s.split()) >= 2:
                oraciones.append(s)
    largos = [len(s.split()) for s in oraciones]
    n = len(largos)
    media = sum(largos) / n
    ordenados = sorted(largos)
    mediana = (ordenados[n // 2] if n % 2 else
               (ordenados[n // 2 - 1] + ordenados[n // 2]) / 2)

    m = {
        'palabras': len(texto.split()),
        'oraciones': n,
        'media': media,
        'mediana': mediana,
        'max': max(largos),
        'cortas12': 100.0 * sum(1 for x in largos if x <= 12) / n,
        'largas40': 100.0 * sum(1 for x in largos if x >= 40) / n,
    }
    hedges = contar(texto, HEDGES)
    meta = contar(texto, META)
    conect = contar(texto, CONECTORES)
    relleno = contar(texto, RELLENO)

    print('Cuerpo: %d párrafos, %d palabras, %d oraciones'
          % (len(parrafos), m['palabras'], n))
    print('Oración media %.1f | mediana %.1f | máx %d'
          % (media, mediana, m['max']))
    print('Oraciones ≤12 palabras: %.1f %% | ≥40 palabras: %.1f %%'
          % (m['cortas12'], m['largas40']))
    print()
    for nombre, dic in (('CAUTELAS', hedges), ('DISCURSO META', meta),
                        ('CONECTORES', conect), ('RELLENO', relleno)):
        print('%s: %d %s' % (nombre, sum(dic.values()),
                             dict(sorted(dic.items(), key=lambda x: -x[1])) or ''))
    print('Listas (i)/(ii): %d' % (len(re.findall(r'\(\s*i{1,3}\s*\)', texto))))
    print('Patrón "no es… sino": %d'
          % len(re.findall(r'\bno (?:es|son|se trata de|equivale a)\b[^.]{0,60}\bsino\b',
                           texto.lower())))
    print()

    alertas = []
    if media > UMBRALES['media_max']:
        alertas.append('oración media %.1f > %.1f' % (media, UMBRALES['media_max']))
    if m['largas40'] > UMBRALES['largas40_pct_max']:
        alertas.append('oraciones ≥40 palabras %.1f %% > %.1f %%'
                       % (m['largas40'], UMBRALES['largas40_pct_max']))
    if m['cortas12'] < UMBRALES['cortas12_pct_min']:
        alertas.append('oraciones ≤12 palabras %.1f %% < %.1f %%'
                       % (m['cortas12'], UMBRALES['cortas12_pct_min']))
    if sum(hedges.values()) > UMBRALES['hedges_max']:
        alertas.append('cautelas %d > %d' % (sum(hedges.values()),
                                             UMBRALES['hedges_max']))
    if sum(meta.values()) > UMBRALES['meta_max']:
        alertas.append('discurso meta %d > %d' % (sum(meta.values()),
                                                  UMBRALES['meta_max']))
    if sum(conect.values()) > UMBRALES['conectores_max']:
        alertas.append('conectores %d > %d' % (sum(conect.values()),
                                               UMBRALES['conectores_max']))

    if alertas:
        print('ALERTAS (%d):' % len(alertas))
        for a in alertas:
            print('  -', a)
    else:
        print('OK: el texto se mantiene dentro de los umbrales de estilo.')
    return 0


if __name__ == '__main__':
    sys.exit(main())
