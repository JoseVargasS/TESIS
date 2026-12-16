# -*- coding: utf-8 -*-
"""Diagnóstico de ritmo y uniformidad estilística (solo lectura).

Mide variación de longitud de oración, banda media, tramos uniformes y
arranques repetidos, y cuenta cautelas, conectores y discurso meta en un texto
plano (.txt, .md) o en la entrada estándar. Sirve para decidir qué párrafos
necesitan reescritura de forma, no para reescribir.

Uso:
    python scripts/medir_ritmo.py --texto seccion.txt
    Get-Content seccion.txt | python scripts/medir_ritmo.py
    python scripts/medir_ritmo.py --texto seccion.txt --json

No modifica nada. Los umbrales están en scripts/estilo_listas.py y se
documentan en GUIA_ESTILO.md.
"""
import argparse
import json
import re
import sys
from pathlib import Path

from estilo_listas import (CONECTORES, HEDGES, META, RELLENO, UMBRALES)

ORACION = re.compile(r'(?<=[.!?])\s+(?=[A-ZÁÉÍÓÚÑÜ¿¡“«(])')
ARRANQUE = re.compile(r'[^\wÁÉÍÓÚÑÜáéíóúñ]+')


def leer_texto(ruta):
    if ruta:
        return Path(ruta).read_text(encoding='utf-8')
    return sys.stdin.read()


def prosa(texto):
    """Une el texto en un solo flujo: fuera encabezados y filas de tabla."""
    lineas = []
    for linea in texto.splitlines():
        limpia = linea.strip()
        if not limpia or limpia.startswith('#') or limpia.startswith('|'):
            continue
        lineas.append(limpia)
    return ' '.join(lineas)


def partir_oraciones(texto):
    return [s.strip() for s in ORACION.split(texto) if len(s.split()) >= 2]


def contar(texto, lista):
    bajo = texto.lower()
    return {k: bajo.count(k) for k in lista if bajo.count(k)}


def num(valor, decimales=1):
    return ('%.' + str(decimales) + 'f') % valor


def diagnosticar(texto):
    cuerpo = prosa(texto)
    oraciones = partir_oraciones(cuerpo)
    largos = [len(s.split()) for s in oraciones]
    n = len(largos)
    if not n:
        return {'error': 'no se encontraron oraciones'}

    ordenados = sorted(largos)
    mediana = (ordenados[n // 2] if n % 2 else
               (ordenados[n // 2 - 1] + ordenados[n // 2]) / 2)
    media = sum(largos) / n
    desviacion = (sum((x - media) ** 2 for x in largos) / n) ** 0.5
    rango = max(largos) - min(largos)

    banda_media = 100.0 * sum(1 for x in largos if 10 <= x <= 22) / n
    cortas12 = 100.0 * sum(1 for x in largos if x <= 12) / n
    largas40 = 100.0 * sum(1 for x in largos if x >= 40) / n

    if n >= 4:
        arranques = [ARRANQUE.sub('', s.split()[0]).lower() for s in oraciones]
        diversidad = 100.0 * len(set(arranques)) / n
    else:
        diversidad = 100.0

    tramos = []
    for i in range(n - 2):
        ventana = largos[i:i + 3]
        if max(ventana) - min(ventana) <= 4:
            tramos.append((i + 1, ventana))

    hedges = contar(cuerpo, HEDGES)
    conect = contar(cuerpo, CONECTORES)
    meta = contar(cuerpo, META)
    relleno = contar(cuerpo, RELLENO)

    senales = []
    if n < 4:
        senales.append('muestra corta (%d oraciones): el diagnóstico no es fiable'
                       % n)
    else:
        if rango < UMBRALES['rango_min']:
            senales.append('rango bajo (%d palabras; mínimo %d)'
                           % (rango, UMBRALES['rango_min']))
        if desviacion < UMBRALES['desviacion_min']:
            senales.append('variación baja (desv. %s; mínimo %s)'
                           % (num(desviacion, 2),
                              num(UMBRALES['desviacion_min'])))
        if banda_media >= UMBRALES['banda_media_max']:
            senales.append('banda media dominante (%s %% de oraciones entre 10 '
                           'y 22 palabras; máximo %s %%)'
                           % (num(banda_media), num(UMBRALES['banda_media_max'])))
        if diversidad < UMBRALES['arranques_min']:
            senales.append('arranques repetidos (%s %% distintos; mínimo %s %%)'
                           % (num(diversidad), num(UMBRALES['arranques_min'])))
    if tramos:
        senales.append('tramo uniforme en %d ventana(s) de tres oraciones'
                       % len(tramos))
    if media > UMBRALES['media_max']:
        senales.append('oración media %s > %s'
                       % (num(media), num(UMBRALES['media_max'])))
    if largas40 > UMBRALES['largas40_pct_max']:
        senales.append('oraciones ≥40 palabras %s %% > %s %%'
                       % (num(largas40), num(UMBRALES['largas40_pct_max'])))
    if cortas12 < UMBRALES['cortas12_pct_min']:
        senales.append('oraciones ≤12 palabras %s %% < %s %%'
                       % (num(cortas12), num(UMBRALES['cortas12_pct_min'])))
    if (len(cuerpo.split()) >= UMBRALES['cortas6_ventana']
            and not any(x <= 6 for x in largos)):
        senales.append('sin ninguna frase de 6 palabras o menos en %d palabras'
                       % len(cuerpo.split()))

    marcadas = []
    for i, largo in enumerate(largos, 1):
        motivos = []
        if largo > 50:
            motivos.append('oración de %d palabras' % largo)
        if any(inicio - 1 <= i - 1 <= inicio + 1 for inicio, _ in tramos):
            motivos.append('tramo uniforme')
        if motivos:
            marcadas.append({'oracion': i, 'palabras': largo,
                             'motivos': motivos,
                             'texto': oraciones[i - 1][:120]})

    return {
        'palabras': len(cuerpo.split()),
        'oraciones': n,
        'media': media,
        'mediana': mediana,
        'desviacion': desviacion,
        'rango': rango,
        'min': min(largos),
        'max': max(largos),
        'banda_media': banda_media,
        'cortas12': cortas12,
        'largas40': largas40,
        'arranques': diversidad,
        'tramos': tramos,
        'cautelas': hedges,
        'conectores': conect,
        'discurso_meta': meta,
        'relleno': relleno,
        'no_es_sino': len(re.findall(
            r'\bno (?:es|son|se trata de|equivale a)\b[^.]{0,60}\bsino\b',
            cuerpo.lower())),
        'listas_romanas': len(re.findall(r'\(\s*i{1,3}\s*\)', cuerpo)),
        'senales': senales,
        'marcadas': marcadas,
    }


def informe(m):
    if 'error' in m:
        return 'Error: %s' % m['error']
    salida = [
        'Texto: %d palabras, %d oraciones' % (m['palabras'], m['oraciones']),
        'Longitud: media %s | mediana %s | desv. %s | rango %d (%d–%d)'
        % (num(m['media']), num(m['mediana']), num(m['desviacion'], 2),
           m['rango'], m['min'], m['max']),
        'Banda 10–22: %s %% | ≤12 palabras: %s %% | ≥40 palabras: %s %%'
        % (num(m['banda_media']), num(m['cortas12']), num(m['largas40'])),
        'Arranques distintos: %s %%' % num(m['arranques']),
    ]
    for nombre, dic in (('CAUTELAS', m['cautelas']),
                        ('CONECTORES', m['conectores']),
                        ('DISCURSO META', m['discurso_meta']),
                        ('RELLENO', m['relleno'])):
        salida.append('%s: %d %s' % (
            nombre, sum(dic.values()),
            dict(sorted(dic.items(), key=lambda x: -x[1])) or ''))
    salida.append('Listas (i)/(ii): %d | Patrón «no es… sino»: %d'
                  % (m['listas_romanas'], m['no_es_sino']))
    salida.append('')
    if m['senales']:
        salida.append('SEÑALES (%d):' % len(m['senales']))
        for senal in m['senales']:
            salida.append('  - ' + senal)
    else:
        salida.append('OK: el ritmo se mantiene variado.')
    if m['marcadas']:
        salida.append('')
        salida.append('Oraciones para revisar:')
        for item in m['marcadas'][:10]:
            salida.append('  [S%d] %d palabras (%s): «%s»'
                          % (item['oracion'], item['palabras'],
                             ', '.join(item['motivos']), item['texto']))
    return '\n'.join(salida)


def main():
    ap = argparse.ArgumentParser(
        description='Diagnóstico de ritmo y uniformidad estilística.')
    ap.add_argument('--texto', help='archivo .txt o .md (si se omite, stdin)')
    ap.add_argument('--json', action='store_true', help='salida JSON')
    args = ap.parse_args()

    if hasattr(sys.stdout, 'reconfigure'):
        sys.stdout.reconfigure(encoding='utf-8', errors='replace')

    metricas = diagnosticar(leer_texto(args.texto))
    if args.json:
        print(json.dumps(metricas, ensure_ascii=False, indent=2))
    else:
        print(informe(metricas))
    return 0


if __name__ == '__main__':
    sys.exit(main())
