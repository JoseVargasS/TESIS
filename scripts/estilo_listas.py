# -*- coding: utf-8 -*-
"""Listas y umbrales de estilo compartidos por los auditores.

Un solo origen para las palabras que se vigilan y para los límites medibles.
Los valores provienen de la pasada de edición documentada en GUIA_ESTILO.md.
"""

# Cautelas: cuentan como riesgo cuando se acumulan o se repiten.
HEDGES = [
    'debe ', 'deben ', 'deberá', 'deberían', 'puede ', 'pueden ', 'podría',
    'no se puede', 'no cabe', 'no obstante', 'sin embargo', 'sujeto a',
    'sujeta a', 'si se confirma', 'si consta', 'si constan', 'cuando sea posible',
    'sin atribuir causalidad', 'debe interpretarse', 'queda sujeta',
    'no se combina', 'no se mezcla', 'no se mezclan', 'por separado',
    'hasta cierto punto', 'en cierta medida', 'de algún modo', 'resulta probable',
    'cabe la posibilidad', 'tiende a', 'relativamente',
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

# Lenguaje de proceso interno: describe cómo se armó el documento o qué falta
# confirmar, en lugar de lo que se investigó.
LENGUAJE_PROCESO = [
    'datos recibidos', 'material textual', 'extraído', 'marcas temporales',
    'tabla maestra', 'copia inalterada', 'se extraen los datos',
    'se verifican denominadores', 'se reconstruyen', 'el asesor pide',
    'si el asesor', 'habrá que definir', 'hasta entonces', 'una vez citado',
    'no se usa como autoridad', 'pertenencia y trazabilidad', 'si se confirma',
    'si consta', 'si constan', 'cuando constan', 'solo cuando constan',
    'no consta', 'quedan pendientes', 'por confirmar',
    'sin haber verificado', 'nombre del archivo', 'hoja de cálculo',
    'registros primarios',
]

RELLENO = [
    'en el mundo actual', 'desempeña un papel', 'juega un papel',
    'resulta evidente', 'sin lugar a dudas', 'de manera significativa',
    'de forma integral', 'holístico', 'sinergia', 'en la era',
]

UMBRALES = {
    # Documento completo (auditar_estilo.py).
    'media_max': 21.0,
    'largas40_pct_max': 4.0,
    'cortas12_pct_min': 25.0,
    'hedges_max': 45,
    'meta_max': 6,
    'conectores_max': 3,
    # Sección o texto suelto (medir_ritmo.py).
    'rango_min': 18,
    'desviacion_min': 5.0,
    'banda_media_max': 55.0,
    'arranques_min': 60.0,
    'cortas6_ventana': 150,
}
