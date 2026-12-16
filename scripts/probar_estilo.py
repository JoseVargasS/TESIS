# -*- coding: utf-8 -*-
"""Autoprueba de medir_ritmo.py y verificar_reescritura.py.

Uso:
    python scripts/probar_estilo.py

No toca archivos del repo: los casos se construyen en memoria.
"""
import sys

import medir_ritmo
import detectar_lenguaje_proceso as proceso
import verificar_reescritura as verificar


def revisar(condicion, mensaje):
    if not condicion:
        print('FALLA: %s' % mensaje)
        sys.exit(1)


UNIFORME = ('El ensayo se realizó con la mezcla preparada y el solvente '
            'agregado en una sola etapa. La mezcla se dejó reposar durante '
            'treinta minutos antes de la separación de fases del sistema. '
            'La fase orgánica se recuperó por decantación y se midió su '
            'volumen final con una probeta graduada de laboratorio. '
            'El concentrado restante se filtró con una membrana de 0,45 '
            'micrómetros y se guardó en frascos ámbar refrigerados. '
            'La densidad se determinó por triplicado con un picnómetro '
            'calibrado y se anotó el promedio de las lecturas obtenidas.')

VARIADO = ('Se mezcló. El ensayo se realizó con la mezcla preparada y el '
           'solvente agregado en una sola etapa, sin calentamiento previo. '
           'La fase pesó 42 g. La fase orgánica se recuperó por decantación, '
           'se midió su volumen final y se comparó con el registrado en la '
           'prueba anterior para estimar la contracción del sistema completo. '
           'Se filtró.')

ORIGINAL = ('La extracción alcanzó 9,16 % a 20 °C y 7,02 % a 55 °C '
            '(Vásquez Salazar et al., 2024). El concentrado pesó '
            '47 115,6 mg/L de TDS y %Psalt se calculó con la fórmula. '
            '[Pendiente: método analítico] El pH fue 7,10.')

REESCRITO_OK = ('A 20 °C la extracción llegó a 9,16 %; a 55 °C, a 7,02 % '
                '(Vásquez Salazar et al., 2024). Los TDS del concentrado '
                'fueron 47115,6 mg/L y %Psalt se calculó con la fórmula. '
                '[Pendiente: método analítico] El pH fue 7,10.')


def probar_ritmo():
    m = medir_ritmo.diagnosticar(UNIFORME)
    revisar(any('uniforme' in s for s in m['senales']),
            'no marcó el texto de ritmo uniforme: %s' % m['senales'])
    revisar(m['rango'] <= 6, 'el rango del texto uniforme no es bajo')

    m = medir_ritmo.diagnosticar(VARIADO)
    revisar(not any('rango bajo' in s for s in m['senales']),
            'marcó un texto variado como rango bajo: %s' % m['senales'])
    revisar(any(x <= 6 for x in [len(o.split())
                                 for o in medir_ritmo.partir_oraciones(
                                     medir_ritmo.prosa(VARIADO))]),
            'no encontró las frases breves del texto variado')

    m = medir_ritmo.diagnosticar('Podría decirse que ' + 'palabra ' * 60 + '.')
    revisar(any('oración de' in m_ for m_ in
                [motivo for item in m['marcadas'] for motivo in item['motivos']]),
            'no marcó la oración de más de 50 palabras')
    revisar(m['cautelas'].get('podría'), 'no contó la cautela «podría»')


def probar_integridad():
    r = verificar.comparar(ORIGINAL, REESCRITO_OK, ['%Psalt'])
    revisar(not r['hallazgos'], 'marcó diferencias donde no las hay: %s'
            % r['hallazgos'])

    r = verificar.comparar(ORIGINAL, REESCRITO_OK.replace('7,02 %', '7,0 %'), [])
    revisar('7,02 %' in r['cifras_faltan'], 'no detectó una cifra perdida: %s'
            % r['cifras_faltan'])

    r = verificar.comparar(ORIGINAL, REESCRITO_OK.replace('9,16 %', '9,16'), [])
    revisar('9,16 %' in r['cifras_faltan'], 'no detectó la unidad perdida: %s'
            % r['cifras_faltan'])

    r = verificar.comparar(ORIGINAL, REESCRITO_OK + ' Se añadió 15 %.', [])
    revisar('15 %' in r['cifras_sobran'], 'no detectó la cifra añadida: %s'
            % r['cifras_sobran'])

    r = verificar.comparar(ORIGINAL, REESCRITO_OK.replace(
        ' (Vásquez Salazar et al., 2024)', ''), [])
    revisar(r['citas_faltan'], 'no detectó la cita perdida')

    r = verificar.comparar(ORIGINAL, REESCRITO_OK.replace('%Psalt', 'sales'),
                           ['%Psalt'])
    revisar('%Psalt' in r['terminos_faltan'], 'no detectó el término perdido')

    r = verificar.comparar(ORIGINAL, REESCRITO_OK.replace(
        '[Pendiente: método analítico] ', ''), [])
    revisar(r['corchetes_faltan'], 'no detectó el pendiente perdido')


def probar_proceso():
    sucio = [
        (80, '1.5 Delimitantes', 'Se ordenan los datos recibidos de la tabla maestra.'),
        (81, '1.5 Delimitantes', 'El material textual no se usa como autoridad.'),
    ]
    r = proceso.analizar(sucio)
    revisar(len(r) == 2, 'no marcó los dos párrafos de proceso: %s' % r)
    revisar(set(r[0]['frases']) == {'datos recibidos', 'tabla maestra'},
            'frases del primer párrafo: %s' % r[0]['frases'])

    limpio = [(90, '4.4 Lugar', 'Los ensayos se realizaron en el laboratorio de '
                                 'la Facultad con concentrado de RO1.')]
    revisar(not proceso.analizar(limpio), 'marcó un párrafo de laboratorio limpio')


if __name__ == '__main__':
    probar_ritmo()
    probar_integridad()
    probar_proceso()
    print('OK: todas las comprobaciones pasaron.')
