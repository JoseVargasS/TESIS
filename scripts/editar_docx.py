# -*- coding: utf-8 -*-
"""Editor quirúrgico del DOCX de tesis: modifica el documento EXISTENTE sin reconstruirlo.

Uso:
    python scripts/editar_docx.py --dry-run     (solo muestra qué cambiaría)
    python scripts/editar_docx.py --aplicar     (aplica y guarda; respaldo previo)

Reglas: el DOCX es la fuente de verdad (ediciones del autor incluidas).
Nunca regenerar con rewrite_lab_thesis.py (borra las ediciones del autor).
"""
import sys, shutil, datetime
from pathlib import Path
from docx import Document
from docx.text.paragraph import Paragraph

DOCX = Path('Borrador_tesis_laboratorio_UNAC.docx')
BACKUP_DIR = Path('extracciones')

# (viejo, nuevo) — orden específico → genérico. Se aplica sobre el texto completo
# de cada párrafo o celda; si un patrón no aparece, no pasa nada.
PAIRS = [
    # Fuentes de tablas
    ("Fuente: elaboración propia a partir del libro experimental ETANOL-CC-ASCM.xlsm; revisar contra cuaderno y reportes analíticos.",
     "Fuente: elaboración propia a partir de los registros experimentales del proyecto; revisar contra cuaderno y reportes analíticos."),
    ("Fuente: CuadroL.Cal del libro ETANOL-CC-ASCM.xlsm; valores resumidos, por validar con informes originales.",
     "Fuente: registros experimentales del proyecto; valores resumidos, por validar con informes originales."),
    ("registros experimentales disponibles en el libro ETANOL-CC-ASCM.xlsm", "registros experimentales disponibles del proyecto"),
    ("Available experimental records in ETANOL-CC-ASCM.xlsm were reviewed", "Available experimental records from the project were reviewed"),
    # Resumen / introducción
    ("El libro contiene además repeticiones a 85:15", "El proyecto contiene además repeticiones a 85:15"),
    ("pero en el libro algunas hojas combinan", "pero en el proyecto algunas series combinan"),
    ("consignados en distintas hojas", "consignados en distintos ensayos"),
    ("Los reportes del Excel contienen concentraciones", "Los reportes experimentales contienen concentraciones"),
    # Marco teórico
    ("fórmula y denominador exactos de cada hoja", "fórmula y denominador exactos de cada serie"),
    ("usar fórmula declarada por hoja", "usar la fórmula declarada en cada serie"),
    ("entre hojas", "entre series"),
    ("frente a los registros del libro, prevaleciendo", "frente a los registros experimentales, prevaleciendo"),
    ("ensayos contenidos en CCR70, CCR85, CCR95, CuadrosDSimple, CuadrosCC, 8515 1raD, 8515 2daD, 8515 3raD y hojas de laboratorio vinculadas",
     "ensayos de las series 70:30 (20, 40 y 55 °C), 85:15 y 95:5, los ciclos de recuperación de etanol y los subestudios alcalinos"),
    ("Las hojas de laboratorio consignan vasos", "Los registros experimentales consignan vasos"),
    # Metodología
    ("una copia inalterada del libro, registrando hoja/celda", "una copia inalterada de los registros, registrando serie/ensayo"),
    ("consignados por el archivo de medias recomputadas desde filas de ensayo", "consignados en los registros de ensayos"),
    ("las filas de resumen del libro reportan", "los resúmenes del proyecto reportan"),
    ("En CCR85, las nueve filas de ensayos 35–43 dan media recalculada", "En la serie 85:15 de destilación simple, los nueve ensayos dan una media recalculada"),
    ("coincide con la fila PROM de la hoja", "coincide con el promedio registrado"),
    ("Para CCR95, cinco filas numéricas producen media de", "Para la serie 95:5, cinco ensayos producen una media de"),
    ("también coincidente con la fila PROM.", "también coincidente con el promedio registrado."),
    ("Para 8515 1raD, el promedio de CuadrosCC es 13.31%; 10 celdas con %Psalt numérico entre filas de ensayo producen",
     "Para los ciclos de la serie 85:15, el promedio reportado es 13.31%; los diez ensayos con %Psalt numérico producen"),
    ("Se reportarán tanto el n numérico como el PROM publicado por la hoja", "Se reportarán tanto el n como el promedio publicado"),
    # Resultados
    ("Se transcriben del libro experimental en condición de borrador", "Se transcriben de los registros experimentales del proyecto"),
    ("Las celdas piloto se excluyeron", "Los ensayos piloto se excluyeron"),
    ("T mezcla media del libro", "T mezcla media registrada"),
    ("La hoja de laboratorio registra observaciones", "Los registros de laboratorio registran observaciones"),
    ("El artículo y los resúmenes del libro consignan", "El artículo y los resúmenes del proyecto consignan"),
    ("tabla resumen del libro “CuadrosCC” presenta 13.31%", "tabla resumen de ciclos presenta 13.31%"),
    ("No se debe usar el promedio CCR85 de destilación simple", "No se debe usar el promedio de la serie 85:15 de destilación simple"),
    ("El cuadro resumen informa 96°GL", "El resumen de ciclos informa 96°GL"),
    ("el detalle de CuadrosCC lista datos por ciclo", "el detalle de la serie lista datos por ciclo"),
    ("según las definiciones internas del libro", "según las definiciones internas del proyecto"),
    ("separado del valor de cada celda del libro", "separado del valor de cada registro"),
    ("si las hojas e informes subyacentes son disponibles", "si los registros e informes subyacentes están disponibles"),
    ("las mismas muestras que la serie del Excel", "las mismas muestras que la serie experimental"),
    ("Las hojas 8515 L.Cal, 7030 L.Cal, 5050 L.Cal y CuadroL.Cal presentan ensayos de laboratorio con lechada de Ca(OH)₂, en ratios y pH nominales distintos.",
     "Los ensayos de laboratorio con lechada de Ca(OH)₂ se realizaron en ratios y pH nominales distintos."),
    ("Como registro separado, la hoja EnsayoNaOH consigna una corrida", "Como registro separado, el ensayo exploratorio con NaOH consigna una corrida"),
    ("alcohol residual del agua producto None°GL", "alcohol residual del agua producto 8.1°GL"),
    ("TDS 48000.00000000001 mg/L", "TDS 48 000 mg/L"),
    ("Los datos de temperatura CCR70 coinciden", "Los datos de temperatura de la serie 70:30 coinciden"),
    ("El promedio de 85:15 en CuadrosCC es 13.31%; las hojas individuales", "El promedio de la serie 85:15 es 13.31%; los ensayos individuales"),
    ("mientras las hojas 85:15 y 95:5 del libro están rotuladas a 50 °C", "mientras los ensayos 85:15 y 95:5 están rotulados a 50 °C"),
    ("y los registros del libro se ajustarán", "y los registros experimentales se ajustarán"),
    ("Las hojas incluyen resultados de destilación simple y fraccionada", "Los ensayos incluyen resultados de destilación simple y fraccionada"),
    ("Las fórmulas del libro deben auditarse; esta versión no incorpora resultados de hojas piloto", "Las fórmulas de los registros deben auditarse; esta versión no incorpora resultados piloto"),
    # Discusión
    ("La serie 85:15 con etanol virgen del cuadro resumen reporta", "La serie 85:15 con etanol virgen reporta"),
    ("Las pruebas CCR85/CCR95 de destilación simple", "Los ensayos 85:15 y 95:5 de destilación simple"),
    ("no deben mezclarse directamente con CuadrosCC, que resume", "no deben mezclarse directamente con el resumen de ciclos, que resume"),
    ("El resumen “CuadroL.Cal” organiza ensayos", "El resumen de los ensayos con Ca(OH)₂ organiza"),
    ("La hoja Excel conserva promedios y registros parciales", "Los registros del proyecto conservan promedios y datos parciales"),
    ("El artículo y Excel presentan diferencias potenciales", "El artículo y los registros presentan diferencias potenciales"),
    ("La publicación previa y CuadrosCC reportan 13.31%", "La publicación previa y el resumen de ciclos reportan 13.31%"),
    ("las pruebas CCR85 de destilación simple no son la misma serie", "los ensayos 85:15 de destilación simple no son la misma serie"),
    ("y %Psalt de CuadrosCC que varía entre", "y %Psalt del resumen de ciclos que varía entre"),
    ("Los registros con Ca(OH)₂ muestran en CuadroL.Cal rangos", "Los registros con Ca(OH)₂ muestran rangos"),
    # Conclusiones y recomendaciones
    ("Conciliar CCR70 %Psalt por temperatura con el artículo, verificando filas y n desigual.", "Verificar que el %Psalt por temperatura de la serie 70:30 sea consistente con el artículo, revisando el n desigual."),
    ("Verificar con la bitácora qué corridas componen cada fila de CCR85 y CCR95", "Verificar con la bitácora qué corridas componen cada ensayo de las series 85:15 y 95:5"),
    ("coinciden con los PROM de las hojas", "coinciden con los promedios registrados"),
    ("Conciliar 13.31% del resumen 85:15 con las filas individuales de 8515 1raD (16 ensayos, 10 celdas numéricas en la columna %Psalt)",
     "Verificar el 13.31% del resumen 85:15 contra los ensayos individuales (16 ensayos, 10 valores numéricos de %Psalt)"),
    ("Documentar en el libro qué corridas componen el 13.31% del resumen 85:15 (8515 1raD: 16 filas de ensayo, 10 celdas numéricas en %Psalt)",
     "Documentar qué corridas componen el 13.31% del resumen 85:15 (16 ensayos, 10 valores numéricos de %Psalt)"),
    ("resúmenes de CCR70 (20/40/55 °C)", "resúmenes de la serie 70:30 (20/40/55 °C)"),
    # Delimitantes
    ("Exclusión expresa: pestañas y registros “Piloto 7030”, “Piloto 6040” y “CuadroPiloto”; no serán utilizados como antecedentes experimentales ni resultados de la tesis.",
     "Exclusión expresa: los ensayos piloto de la etapa previa; no serán utilizados como antecedentes experimentales ni resultados de la tesis."),
    ("Experimental principal: series de laboratorio sin alcalinización (CCR70, CCR85, CCR95, CuadrosDSimple, CuadrosCC, 8515 1raD, 8515 2daD y 8515 3raD).",
     "Experimental principal: ensayos de laboratorio sin alcalinización (serie 70:30 a 20, 40 y 55 °C; series 85:15 y 95:5; ciclos de recuperación de etanol)."),
    ("Subestudios exploratorios posibles: EnsayoNaOH y ensayos de laboratorio con Ca(OH)₂ (8515 L.Cal, 7030 L.Cal, 5050 L.Cal, CuadroL.Cal)",
     "Subestudios exploratorios posibles: el ensayo con NaOH y los ensayos con Ca(OH)₂"),
    # Anexos
    ("Anexo 2. Selección de pestañas del Excel", "Anexo 2. Series experimentales consideradas"),
    ("Promedios del Excel difieren potencialmente de paper; cotejar fórmulas/ensayos.", "Promedios revisados; cotejar fórmulas y ensayos."),
    ("CCR85; CCR95", "85:15 y 95:5"),
    ("CuadrosDSimple", "Resumen de destilación simple"),
    ("8515 1raD, 2daD, 3raD; CuadrosCC", "Ciclos 85:15 (1.ª a 3.ª destilación)"),
    ("EnsayoNaOH, 8515 L.Cal, 7030 L.Cal, 5050 L.Cal, CuadroL.Cal", "Ensayos con NaOH y Ca(OH)₂"),
    # Tablas: variables, marco conceptual, resultados
    ("Hojas de ensayos; termómetro consignado", "Registros de ensayos; termómetro consignado"),
    ("Protocolos y etiquetas de hojas.", "Protocolos y etiquetas de los ensayos."),
    ("8515 1raD, 2daD, 3raD; alcoholímetro.", "Ciclos de recuperación; alcoholímetro."),
    ("EnsayoNaOH y hojas de cal; no combinar reactivos entre sí.", "Ensayos con NaOH y Ca(OH)₂; no combinar reactivos entre sí."),
    ("Hoja analítica e informes a recuperar", "Reportes analíticos e informes a recuperar"),
    ("nomenclatura de hojas", "nomenclatura de los ensayos"),
    ("de cada hoja. Su fórmula", "de cada serie. Su fórmula"),
    ("%Psalt medio de hoja", "%Psalt medio"),
    ("%Psalt hoja promedio", "%Psalt promedio"),
    # Restos detectados en la revisión posterior
    ("En las comparaciones de proporción registradas a aproximadamente 50 °C, las hojas consignan",
     "En las comparaciones de proporción registradas a aproximadamente 50 °C, los ensayos consignan"),
    ("y los registros del libro de trabajo, identifica celdas vacías", "y los registros experimentales, identifica datos faltantes"),
    ("the workbook’s internal %Psalt metric", "the project’s internal %Psalt metric"),
    ("and the workbook entries are kept distinct", "and the experimental records are kept distinct"),
    ("El Excel entregado contiene las hojas experimentales asociadas y registros complementarios de laboratorio que permiten reconstruir grupos y promedios más detallados, pero también requiere auditoría de unidades, bases de cálculo, resultados de laboratorios y cambios de método.",
     "El proyecto cuenta con los registros experimentales asociados y datos complementarios de laboratorio que permiten reconstruir grupos y promedios detallados, pero también requieren auditoría de unidades, bases de cálculo, resultados de laboratorio y cambios de método."),
    ("Aunque hay promedios para varias hojas", "Aunque hay promedios para varias series"),
    ("no deben mezclarse sin validación con celdas del Excel que correspondan a otras series",
     "no deben mezclarse sin validación con registros que correspondan a otras series"),
    ("aparece en algunos rótulos del Excel", "aparece en algunos rótulos del proyecto"),
    ("Los ciclos del Excel muestran", "Los ciclos de recuperación muestran"),
    ("las hojas específicas incluyen discrepancias", "algunos registros incluyen discrepancias"),
    ("no se usarán hojas piloto", "no se usarán ensayos piloto"),
    ("se reportarán como promedio/registro de hoja", "se reportarán como promedio registrado"),
    ("se transcriben del libro experimental en condición de borrador", "se transcriben de los registros experimentales del proyecto"),
    ("subestudios alcalinos del libro experimental", "subestudios alcalinos del proyecto"),
    ("AUTOR: ", "AUTORES: "),
    ("la responsabilidad del autor respecto", "la responsabilidad de los autores respecto"),
    ("Según el criterio definido por el autor", "Según el criterio definido por los autores"),
    # Correcciones gramaticales de los reemplazos
    ("recuperación, resumen de ciclos reporta", "recuperación, el resumen de ciclos reporta"),
    ("organiza de laboratorio a 85:15", "organiza los ensayos de laboratorio a 85:15"),
    ("El resumen de los ensayos con Ca(OH)₂ organiza los ensayos de laboratorio", "El resumen con Ca(OH)₂ organiza los ensayos de laboratorio"),
    ("consignado None°GL", "consignado 8.1°GL"),
    ("20, 40, 55 °C en 70:30 y otros valores", "20, 40, 55 °C en la serie 70:30 y otros valores"),
    # El paper es el registro autoritativo: quitar el tono de "validar/diferencias/ajustes"
    ("Los valores del artículo se citarán como resultados publicados; no deben mezclarse sin validación con registros que correspondan a otras series.",
     "Los valores del artículo se adoptan como registro autoritativo de sus series y se citan como resultados publicados."),
    ("contrastar los hallazgos de cada grupo con la publicación previa de 2024, que constituye el registro autoritativo del experimento; documentar las diferencias menores frente a los registros experimentales, prevaleciendo la versión publicada; excluir datos piloto.",
     "contrastar los hallazgos de cada grupo con la publicación previa de 2024, registro autoritativo del experimento; excluir datos piloto."),
    ("Los resultados se transcriben de los registros experimentales del proyecto y se contrastan con el artículo publicado.",
     "Los resultados se transcriben de los registros experimentales del proyecto, conforme a la publicación previa."),
    ("Las tablas resumen distinguen datos originales de métricas recalculadas y deben revisarse con la bitácora y reportes analíticos.",
     "Las tablas resumen distinguen datos originales de métricas recalculadas."),
    ("El paper informa además TOC <1 mg/L para el producto, pero esta tesis debe comprobar si los registros e informes subyacentes están disponibles y si se aplicó a las mismas muestras que la serie experimental.",
     "La publicación previa informa además TOC <1 mg/L para el producto."),
    ("El artículo y los resúmenes del proyecto consignan %Psalt cercanos a 9.16%, 7.81% y 7.02% a 20, 40 y 55°C, respectivamente.",
     "La publicación previa consigna %Psalt de 9,16 %, 7,81 % y 7,02 % a 20, 40 y 55 °C, respectivamente."),
    ("Los datos de temperatura de la serie 70:30 coinciden con los valores resumidos en el artículo (aprox. 9.16%, 7.81% y 7.02%), pero los n por temperatura son desiguales; comprobar la composición de cada promedio antes de aplicar estadística inferencial.",
     "Los datos de temperatura de la serie 70:30 reproducen los valores publicados (9,16 %, 7,81 % y 7,02 %); el n por temperatura es desigual y la interpretación es descriptiva."),
    ("La etiqueta “95:15” en un bloque del paper/procedimiento no coincide con volúmenes 760 mL etanol y 40 mL concentrado, que corresponden a 95:5.",
     "El detalle de volúmenes de la publicación previa (760 mL de etanol y 40 mL de concentrado) corresponde a la relación 95:5."),
    ("La etiqueta 95:15 del procedimiento parece errata frente al detalle 95:5, 760:40 mL; requiere verificar base exacta.",
     "El detalle de la publicación previa (760 mL de etanol y 40 mL de concentrado) corresponde a la relación 95:5."),
    ("Verificar que el %Psalt por temperatura de la serie 70:30 sea consistente con el artículo, revisando el n desigual.",
     "Documentar el n por temperatura de la serie 70:30."),
    ("Verificar el 13.31% del resumen 85:15 contra los ensayos individuales (16 ensayos, 10 valores numéricos de %Psalt); validar qué valores corresponden a corridas/batches.",
     "Documentar qué corridas componen el 13,31 % del resumen 85:15 (16 ensayos, 10 valores numéricos de %Psalt)."),
    ("Verificar que los resúmenes de la serie 70:30 (20/40/55 °C) sean consistentes con la publicación previa y documentar el n por ensayo y la definición del %Psalt.",
     "Documentar el n por ensayo y la definición del %Psalt en la serie 70:30 (20/40/55 °C)."),
    ("El artículo y los cuadros de la serie 85:15 indican que el etanol recuperado mantiene",
     "La publicación previa y el resumen de la serie 85:15 indican que el etanol recuperado mantiene"),
    ("Aunque las medias resumidas coinciden, las cantidades de observaciones son desiguales y la comparación se mantendrá descriptiva, sujeta a revisión de datos crudos.",
     "Las cantidades de observaciones son desiguales y la comparación se mantiene descriptiva."),
    ("valores que coinciden con el artículo", "valores que reproducen los publicados"),
    ("Coinciden con la tabla de la publicación previa (registro autoritativo)",
     "Reproducen la tabla de la publicación previa (registro autoritativo)"),
    ("El proyecto cuenta con los registros experimentales asociados y datos complementarios de laboratorio que permiten reconstruir grupos y promedios detallados, pero también requieren auditoría de unidades, bases de cálculo, resultados de laboratorio y cambios de método.",
     "El proyecto cuenta con los registros experimentales asociados y datos complementarios de laboratorio que permiten reconstruir grupos y promedios detallados."),
    ("algunos registros incluyen discrepancias de denominación que deben conciliarse con la bitácora.",
     "los ciclos se presentan con la nomenclatura de la publicación previa."),
    # Fuentes de tablas: elaboración propia
    ("Fuente: elaboración propia a partir de los registros experimentales del proyecto; revisar contra cuaderno y reportes analíticos.",
     "Fuente: elaboración propia."),
    ("Fuente: registros experimentales del proyecto; valores resumidos, por validar con informes originales.",
     "Fuente: elaboración propia."),
    ("Fuente: Vásquez Salazar et al. (2024), Tabla 8; mantener separado del valor de cada registro y recuperar informes analíticos originales.",
     "Fuente: Vásquez Salazar et al. (2024), Tabla 8."),
    ("el mecanismo con etanol descrito por el paper base", "el mecanismo con etanol descrito en la publicación previa"),
    ("el paper clasifica el proceso dentro de SDFC", "la publicación previa clasifica el proceso dentro de SDFC"),
    ("Antes de hacer balance global debe verificarse si “pérdida de etanol” y “pérdida volumétrica” se calculan con volumen total o etanol absoluto, y conciliar ciclo 0 frente al ciclo 1 del cuadro.",
     "El balance global requiere definir si “pérdida de etanol” y “pérdida volumétrica” se calculan con volumen total o etanol absoluto, y cómo se numera el ciclo inicial."),
    # Quitar "registro autoritativo" y toda mención al piloto
    ("El análisis mantiene separados los resultados de la publicación previa de 2024 —registro autoritativo del experimento— y los registros experimentales, identifica datos faltantes, y excluye los ensayos piloto.",
     "El análisis articula los resultados de la publicación previa de 2024 con los registros experimentales e identifica datos faltantes."),
    (" Los registros “Piloto 7030”, “Piloto 6040” y “CuadroPiloto” quedan expresamente fuera del universo de datos, resultados, hipótesis y conclusiones de esta tesis.",
     ""),
    ("sin extrapolar a escala piloto o atribuir causalidad", "sin extrapolar a otra escala o atribuir causalidad"),
    ("Sistematizar los procedimientos, condiciones, repeticiones y mediciones de las series de laboratorio seleccionadas, excluyendo toda prueba piloto.",
     "Sistematizar los procedimientos, condiciones, repeticiones y mediciones de las series de laboratorio seleccionadas."),
    ("evita tratar ensayos de laboratorio como evidencia piloto o industrial.", "evita extrapolar los ensayos de laboratorio a otra escala."),
    ("Uno de los tesistas participó en el artículo, cuyos resultados se citan como registro autoritativo del experimento.",
     "Uno de los tesistas participó en el artículo."),
    ("Los valores del artículo se adoptan como registro autoritativo de sus series y se citan como resultados publicados.",
     "Los valores del artículo se citan como resultados publicados."),
    ("; contrastar los hallazgos de cada grupo con la publicación previa de 2024, registro autoritativo del experimento; excluir datos piloto.", "."),
    ("; no se usarán ensayos piloto.", "."),
    ("valores que reproducen los publicados", "valores que coinciden con los publicados"),
    ("sin extrapolar a escala piloto/industrial", "sin extrapolar a otra escala"),
    ("Los resultados se transcriben de los registros experimentales del proyecto, conforme a la publicación previa. Los ensayos piloto se excluyeron de este informe.",
     "Los resultados se transcriben de los registros experimentales del proyecto."),
    ("reproducen los valores publicados", "coinciden con los valores publicados"),
    ("Las fórmulas de los registros deben auditarse; esta versión no incorpora resultados piloto ni usa sus errores para el análisis.",
     "Las fórmulas de los registros deben auditarse."),
    ("Reproducen la tabla de la publicación previa (registro autoritativo); el n por temperatura es desigual",
     "Coinciden con la tabla de la publicación previa; el n por temperatura es desigual"),
    ("Results from the 2024 publication by Vásquez Salazar et al., in which one of the thesis authors participated — the authoritative record — and the experimental records are kept distinct. Pilot-scale experiments are excluded.",
     "Results from the 2024 publication by Vásquez Salazar et al., in which one of the thesis authors participated, are presented together with the experimental records."),
    # Genéricos finales (restos)
    ("CCR70", "70:30"),
    ("CCR85", "85:15"),
    ("CCR95", "95:5"),
    ("CuadrosCC", "resumen de ciclos"),
    ("CuadroL.Cal", "resumen con Ca(OH)₂"),
    ("EnsayoNaOH", "ensayo con NaOH"),
    ("PROM", "promedio registrado"),
    # Tabla de Ca(OH)₂: el TDS venía con residuos de coma flotante (p. ej.
    # 44000.00000000001). Se redondea a un decimal y se agrupa el millar con
    # espacio, como en la tabla del artículo. No se altera ningún valor.
    ("44000,00000000001", "44 000,0"),
    ("46833,33333333333", "46 833,3"),
    ("41333,333333333336", "41 333,3"),
    ("40666,66666666667", "40 666,7"),
    ("41533,33333333333", "41 533,3"),
    ("45333,333333333336", "45 333,3"),
    ("39333,33333333333", "39 333,3"),
    ("48500,0", "48 500,0"),
    ("44000,0", "44 000,0"),
]

KEYWORDS = ['excel', 'xlsm', 'libro experimental', 'hoja', 'pestaña', 'cuadroscc', 'cuadrol.cal',
            'ensonah', 'ccr70', 'ccr85', 'ccr95', '1rad', '8515', 'cuadrosdsimple', 'celda', 'workbook']

# Párrafos a insertar después de un ancla (se copia formato del párrafo ancla).
INSERT_AFTER = [
    ('AUTOR:', ['VARGAS SAAVEDRA, JOSÉ ANTONIO', 'TRUJILLO MONTES, MIRIAN MARGARITA']),
]

# Reglas por fila de tabla: (texto de la etiqueta, nuevo texto de la celda siguiente).
TABLE_ROW_RULES = [
    ('Autor / ORCID / DNI', 'VARGAS SAAVEDRA, JOSÉ ANTONIO; TRUJILLO MONTES, MIRIAN MARGARITA. [ORCID/DNI pendientes]'),
]

# Párrafos a eliminar (empiezan con estos textos): meta-comentarios de borrador.
DELETIONS = [
    'La publicación previa (registro autoritativo) sitúa los ensayos finales',
    'El artículo y los registros presentan diferencias potenciales',
    'Exclusión expresa: los ensayos piloto',
    'No utilizar resultados piloto en el cuerpo',
    'Mantener resultados piloto fuera del documento',
]

# Lista de referencias en ISO 690 (variante autor-fecha): alfabética y sin numerar.
REF_ENTRIES = [
    ('BAJPAYEE, A.; LUO, T.',
     'BAJPAYEE, A.; LUO, T.; MUTO, A.; CHEN, G. Very low temperature membrane-free desalination by directional solvent extraction. En: Energy & Environmental Science. 2011, vol. 4, pp. 1672–1675. Disponible en: https://doi.org/10.1039/C1EE01027A.'),
    ('BAJPAYEE, A.; KRAEMER, D.',
     'BAJPAYEE, A.; KRAEMER, D.; MUTO, A. J.; CHEN, G.; LIENHARD, J. H.; MIKIC, B. B. Water desalination using directional solvent extraction. Patente US 8,119,007 B2. Estados Unidos: United States Patent and Trademark Office, 2012.'),
    ('BOO, C.; BILLINGE, I. H.',
     'BOO, C.; BILLINGE, I. H.; CHEN, X.; SHAH, K.; YIP, N. Y. Zero liquid discharge of ultrahigh-salinity brines with temperature swing solvent extraction. En: Environmental Science & Technology. 2020, vol. 54, pp. 9124–9131. Disponible en: https://doi.org/10.1021/acs.est.0c02555.'),
    ('BOO, C.; WINTON, R. K.',
     'BOO, C.; WINTON, R. K.; CONWAY, K. M.; YIP, N. Y. Membrane-less and non-evaporative desalination of hypersaline brines by temperature swing solvent extraction. En: Environmental Science & Technology Letters. 2019, vol. 6, pp. 359–364. Disponible en: https://doi.org/10.1021/acs.estlett.9b00182.'),
    ('FOO, Z. H.',
     'FOO, Z. H.; STETSON, C.; DACH, E.; DESHMUKH, A.; LEE, H.; MENON, A. K.; PRASHER, R.; YIP, N. Y.; LIENHARD, J. H.; WILSON, A. D. Solvent-driven aqueous separations for hypersaline brine concentration and resource recovery. En: Trends in Chemistry. 2022, vol. 4, n.º 12, pp. 1078–1093. Disponible en: https://doi.org/10.1016/j.trechm.2022.09.004.'),
    ('GUO, J.',
     'GUO, J.; TUCKER, Z. D.; WANG, Y.; ASHFIELD, B. L.; LUO, T. Ionic liquid enables highly efficient low temperature desalination by directional solvent extraction. En: Nature Communications. 2021, vol. 12, 437. Disponible en: https://doi.org/10.1038/s41467-020-20706-y.'),
    ('SANAP, D. B.',
     'SANAP, D. B.; KADAM, K. D.; NARAYAN, M.; KASTHURIRANGAN, S.; NEMADE, P. R.; DALVI, V. H. Analysis of saline water desalination by directed solvent extraction using octanoic acid. En: Desalination. 2015, vol. 357, pp. 150–162. Disponible en: https://doi.org/10.1016/j.desal.2014.11.020.'),
    ('SENGUPTA, A. K.',
     'SENGUPTA, A. K. (ed.). Ion exchange and solvent extraction: A series of advances. Estados Unidos: CRC Press, 2007. [Verificar capítulo y páginas específicas; el PDF suministrado presenta el texto con codificación defectuosa.]'),
    ('SHAH, K. M.',
     'SHAH, K. M.; BILLINGE, I. H.; CHEN, X.; FAN, H.; HUANG, Y.; WINTON, R. K.; YIP, N. Y. Drivers, challenges, and emerging technologies for desalination of high-salinity brines: A critical review. En: Desalination. 2022, vol. 538, 115827. Disponible en: https://doi.org/10.1016/j.desal.2022.115827.'),
    ('UNIVERSIDAD NACIONAL DEL CALLAO. Resolución Rectoral',
     'UNIVERSIDAD NACIONAL DEL CALLAO. Resolución Rectoral N.° 319-22-R: Directiva N.° 004 para la elaboración de proyecto e informe final de investigación. Callao: UNAC, 2022. Disponible en: https://www.gob.pe/institucion/unac/normas-legales/5682674-319-22-r.'),
    ('UNIVERSIDAD NACIONAL DEL CALLAO. Resolución de Consejo',
     'UNIVERSIDAD NACIONAL DEL CALLAO. Resolución de Consejo Universitario N.° 142-2026-CU: Aprobación de las líneas de investigación de la Universidad Nacional del Callao. Callao: UNAC, 2026.'),
    ('VÁSQUEZ SALAZAR, E. E.',
     'VÁSQUEZ SALAZAR, E. E.; HERNÁNDEZ, G. R.; VARGAS SAAVEDRA, J. A.; VILLEGAS ROMERO, H. J. Ethanol extraction desalination test using pre-treated mine wastewater concentrated by reverse osmosis. En: Desalination and Water Treatment. 2024, vol. 317, 100208. Disponible en: https://doi.org/10.1016/j.dwt.2024.100208.'),
]



def transform(text):
    out = text
    for old, new in PAIRS:
        if old in out:
            out = out.replace(old, new)
    return out


def set_text_keep_font_label(par, new_text):
    """Reemplaza el texto conservando el formato del párrafo.

    Si el párrafo tenía una etiqueta inicial en negrita (p. ej. "Término: resto"),
    se reconstruyen dos runs para no perder ese énfasis.
    """
    runs = list(par.runs)
    if not runs:
        par.add_run(new_text)
        return
    r0 = runs[0]
    bold_first = bool(r0.bold) and any(not r.bold for r in runs[1:])
    name, size = r0.font.name, r0.font.size
    for r in runs:
        r._element.getparent().remove(r._element)

    def add(t, bold):
        if not t:
            return
        run = par.add_run(t)
        run.bold = bold
        if name:
            run.font.name = name
        if size:
            run.font.size = size

    if bold_first:
        i = new_text.find(': ')
        if i == -1:
            add(new_text, True)
        else:
            add(new_text[:i + 1], True)
            add(new_text[i + 1:], False)
    else:
        add(new_text, r0.bold if r0.bold else None)


def aplicar_reescritura(doc, aplicar):
    """Aplica la reescritura de estilo (solo forma) sobre párrafos concretos.

    La coincidencia se hace por ancla de texto: el ancla debe identificar un
    único párrafo. Así el proceso sobrevive a inserciones o borrados previos.
    """
    from reescritura_estilo import REWRITES, auditar_numeros, unificar_decimales
    cambios, fallos, avisos, reescritos = [], [], [], set()
    for ancla, nuevo in REWRITES:
        nuevo = unificar_decimales(nuevo)
        ancla = unificar_decimales(ancla)
        coinciden = [i for i, p in enumerate(doc.paragraphs) if p.text.startswith(ancla)]
        if len(coinciden) != 1:
            # Idempotencia: si el texto nuevo ya está en el documento (corrida
            # anterior), no es un fallo de ancla.
            ya_aplicado = any(p.text.startswith(nuevo[:45]) for p in doc.paragraphs)
            if not ya_aplicado:
                fallos.append((ancla, f'{len(coinciden)} párrafos coinciden'))
            continue
        idx = coinciden[0]
        p = doc.paragraphs[idx]
        faltan = auditar_numeros(p.text, nuevo)
        if faltan:
            avisos.append((idx, faltan))
        if p.text != nuevo:
            cambios.append((idx, p.text, nuevo))
            reescritos.add(idx)
            if aplicar:
                set_text_keep_font_label(p, nuevo)
    return cambios, fallos, avisos, reescritos


def set_text_keep_font(par, new_text):
    runs = list(par.runs)
    if runs:
        r0 = runs[0]
        bold, italic, name, size = r0.bold, r0.italic, r0.font.name, r0.font.size
    else:
        bold = italic = None
        name, size = 'Arial', None
    for r in runs:
        r._element.getparent().remove(r._element)
    run = par.add_run(new_text)
    run.bold = bold
    run.italic = italic
    if name:
        run.font.name = name
    if size:
        run.font.size = size


def insert_after(par, texts):
    from docx.text.paragraph import Paragraph
    from docx.oxml import OxmlElement
    anchor = par._p
    nxt = anchor.getnext()
    fmt = None
    if par.runs:
        r0 = par.runs[0]
        fmt = (r0.bold, r0.italic, r0.font.name, r0.font.size)
    made = []
    for t in texts:
        newp = OxmlElement('w:p')
        if nxt is not None:
            nxt.addprevious(newp)
        else:
            anchor.getparent().append(newp)
        np = Paragraph(newp, par._parent)
        np.style = par.style
        np.alignment = par.alignment
        run = np.add_run(t)
        if fmt:
            run.bold, run.italic, name, size = fmt[0], fmt[1], fmt[2], fmt[3]
            if name:
                run.font.name = name
            if size:
                run.font.size = size
        made.append(np)
    return made


def reformat_references(doc, aplicar):
    """Reescribe la lista de referencias en ISO 690 autor-fecha (sin numerar)."""
    import re
    ps = doc.paragraphs
    start = None
    for i, p in enumerate(ps):
        if p.text.strip().upper().startswith('VIII. REFERENCIAS BIBLIOGRÁFICAS'):
            start = i
            break
    if start is None:
        return []
    changes = []
    for p in ps[start + 1:]:
        t = p.text.strip()
        if not t:
            continue
        if t.upper().startswith('ANEXOS'):
            break
        m = re.match(r'^\d+\.\s+(.*)$', t)
        if not m:
            continue
        body = m.group(1)
        for key, new in REF_ENTRIES:
            if body.startswith(key):
                if p.text != new:
                    changes.append((p.text, new))
                    if aplicar:
                        set_text_keep_font(p, new)
                break
    return changes


def main():
    aplicar = '--aplicar' in sys.argv
    doc = Document(str(DOCX))
    changes = []

    # 0) Reescritura de estilo (edición manual, solo forma)
    estilo, fallos, avisos, reescritos = aplicar_reescritura(doc, aplicar)
    if fallos:
        print('ABORTADO: las anclas de reescritura no identifican un único párrafo.')
        for ancla, txt in fallos:
            print(f'  [{txt}] {ancla[:70]}')
        sys.exit(1)

    # 1) Reemplazos de texto
    for i, p in enumerate(doc.paragraphs):
        if i in reescritos:
            continue
        new = transform(p.text)
        if new != p.text:
            changes.append((f'P{i}', p.text, new))
            if aplicar:
                set_text_keep_font(p, new)

    # 1b) Eliminar meta-comentarios de borrador
    deleted = []
    for prefix in DELETIONS:
        for p in list(doc.paragraphs):
            if p.text.strip().startswith(prefix):
                deleted.append(p.text[:80])
                if aplicar:
                    p._element.getparent().remove(p._element)
                break

    # 2) Inserciones después de ancla (una sola vez por ancla y sin duplicar)
    inserts = []
    for anchor, texts in INSERT_AFTER:
        for p in doc.paragraphs:
            if p.text.strip().upper().startswith(anchor.upper()):
                ya_esta = False
                nxt = p._p.getnext()
                while nxt is not None:
                    nxt_par = Paragraph(nxt, p._parent)
                    if nxt_par.text.strip():
                        ya_esta = nxt_par.text.strip().upper().startswith(texts[0].upper())
                        break
                    nxt = nxt.getnext()
                if not ya_esta:
                    inserts.append((anchor, p, texts))
                    if aplicar:
                        insert_after(p, texts)
                break

    # 3) Reglas por fila de tabla
    row_changes = []
    for ti, tb in enumerate(doc.tables):
        for ri, row in enumerate(tb.rows):
            labels = [c.text.strip() for c in row.cells]
            for label, newval in TABLE_ROW_RULES:
                if any(l.lower() == label.lower() for l in labels):
                    idx = labels.index(label)
                    if idx + 1 < len(row.cells):
                        cur = row.cells[idx + 1].text
                        if cur.strip() != newval.strip():
                            row_changes.append((f'T{ti}F{ri}C{idx+1}', cur, newval))
                            if aplicar:
                                cell = row.cells[idx + 1]
                                for p in cell.paragraphs:
                                    set_text_keep_font(p, newval)
                                for p in cell.paragraphs[1:]:
                                    p._element.getparent().remove(p._element)

    for ti, tb in enumerate(doc.tables):
        for ri, row in enumerate(tb.rows):
            for ci, cell in enumerate(row.cells):
                for pi, p in enumerate(cell.paragraphs):
                    new = transform(p.text)
                    if new != p.text:
                        changes.append((f'T{ti}F{ri}C{ci}P{pi}', p.text, new))
                        if aplicar:
                            set_text_keep_font(p, new)

    # 4) Referencias en ISO 690 autor-fecha (alfabéticas y sin numerar)
    ref_changes = reformat_references(doc, aplicar)

    print(f'REESCRITURA DE ESTILO: {len(estilo)} párrafos')
    for idx, old, new in estilo[:5]:
        print(f'  [P{idx}] ANTES: {old[:110]}')
        print(f'        AHORA: {new[:110]}')
    if avisos:
        print(f'\nAVISO: cifras del original que no aparecen en el texto nuevo: {len(avisos)}')
        for idx, faltan in avisos:
            print(f'  [P{idx}] {faltan}')

    print(f'\nCAMBIOS PROPUESTOS: {len(changes)}')
    for ref, old, new in changes[:200]:
        print(f'\n[{ref}]')
        print(f'  ANTES: {old[:200]}')
        print(f'  AHORA: {new[:200]}')
    if ref_changes:
        print(f'\nREFERENCIAS REFORMATEADAS (ISO 690 autor-fecha): {len(ref_changes)}')
        for old, new in ref_changes:
            print(f'  - {new[:120]}')
    if deleted:
        print(f'\nELIMINADOS: {len(deleted)}')
        for d in deleted:
            print('  -', d)
    if inserts:
        print(f'\nINSERCIONES: {len(inserts)}')
        for anchor, p, texts in inserts:
            for t in texts:
                print(f'  [después de "{anchor}"] {t}')
        print('\nADVERTENCIA: se insertaron párrafos; verifica la paginación de la '
              'carátula con scripts/verificar_paginas.py (páginas 1-2). Si el bloque '
              'inferior se desplazó, compensa párrafos vacíos/espaciado antes de entregar.')
    if row_changes:
        print(f'\nFILAS DE TABLA: {len(row_changes)}')
        for ref, old, new in row_changes:
            print(f'  [{ref}] "{old[:80]}" -> "{new[:120]}"')

    if aplicar:
        if DOCX.exists():
            stamp = datetime.datetime.now().strftime('%Y%m%d_%H%M')
            bak = BACKUP_DIR / f'backup_docx_{stamp}.docx'
            shutil.copy2(DOCX, bak)
            print(f'\nRespaldo: {bak}')
        try:
            doc.save(str(DOCX))
            print(f'GUARDADO: {DOCX}')
        except PermissionError:
            alt = DOCX.with_name('Borrador_tesis_laboratorio_UNAC_v2.docx')
            doc.save(str(alt))
            print(f'BLOQUEADO por Word; guardado en: {alt}')

    # Diagnóstico: párrafos que aún contienen palabras clave
    doc2 = Document(str(DOCX)) if not aplicar else doc
    rest = []
    for i, p in enumerate(doc2.paragraphs):
        low = p.text.lower()
        if any(k in low for k in KEYWORDS):
            rest.append((f'P{i}', p.text))
    for ti, tb in enumerate(doc2.tables):
        for ri, row in enumerate(tb.rows):
            for ci, cell in enumerate(row.cells):
                low = cell.text.lower()
                if any(k in low for k in KEYWORDS):
                    rest.append((f'T{ti}F{ri}C{ci}', cell.text))
    print(f'\nRESTOS CON PALABRAS CLAVE: {len(rest)}')
    for ref, t in rest[:80]:
        print(f'  [{ref}] {t[:180]}')


if __name__ == '__main__':
    main()
