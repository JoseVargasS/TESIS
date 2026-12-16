# -*- coding: utf-8 -*-
"""Reescritura de estilo (edición manual) del borrador de tesis.

Cada entrada es (ancla_de_verificación, texto_nuevo).
- Solo cambia la FORMA: se conservan cifras, unidades, citas, términos técnicos,
  nombres propios y el significado de cada afirmación.
- El ancla debe coincidir con el inicio de UN párrafo del documento; si coincide
  con ninguno o con más de uno, el editor aborta sin guardar.
- `auditar_numeros` comprueba que toda cifra del párrafo original siga presente
  en el nuevo antes de escribir.

Se aplica desde scripts/editar_docx.py (primer paso, antes de PAIRS).
"""

REWRITES = [
    # ---------------------------------------------------------------- preliminares
    ("Agradezco de manera especial a Edgar Vásquez",
     "Agradezco a Edgar Vásquez la confianza que puso en este trabajo, la gestión de los materiales "
     "y reactivos necesarios y su empeño para que las pruebas experimentales se realizaran en su "
     "totalidad. Ese respaldo fue decisivo para llevar la investigación hasta el cierre. Extiendo el "
     "agradecimiento a todas las personas que, desde su propio lugar, contribuyeron a completar este "
     "trabajo."),
    ("Contenido: Información básica; Hoja de jurado;",
     "Contenido: Información básica; Hoja de jurado; Dedicatoria; Agradecimientos; Índices; Resumen; "
     "Abstract; Introducción; I. Planteamiento del problema; II. Marco teórico; III. Hipótesis y "
     "variables; IV. Metodología; Resultados; V. Discusión de resultados; VI. Conclusiones; VII. "
     "Recomendaciones; VIII. Referencias bibliográficas; Anexos. [Actualizar la tabla de contenido "
     "automática en Word al cerrar la versión final.]"),
    ("Índice de tablas: completar tras actualizar",
     "[Completar el índice de tablas al actualizar los campos de Word.] Abarca información básica, "
     "variables, grupos experimentales de laboratorio, comparación térmica, comparación de relaciones "
     "de solvente, ciclos de etanol, calidad del agua producto y subestudios alcalinos de laboratorio."),
    ("Índice de figuras: actualizar con campos de Word",
     "[Actualizar el índice de figuras con los campos de Word tras incorporar los esquemas y "
     "fotografías de laboratorio verificados.] Cada figura llevará número, pie y fuente. No se "
     "incluyen figuras de terceros sin atribución y autorización."),
    # ---------------------------------------------------------------- resumen / abstract
    ("La presente investigación evalúa, a escala",
     "Se evaluó, a escala de laboratorio, la precipitación de sales y la calidad del agua obtenida al "
     "tratar concentrado de ósmosis inversa (RO1) con etanol y separar después por destilación. El "
     "análisis cubrió los ensayos exploratorios de relación 70:30 a 20, 40 y 55 °C, las comparaciones "
     "de proporción 70:30, 85:15 y 95:5, los ciclos de destilación fraccionada con reuso del etanol y, "
     "como subestudios separados, los pretratamientos de laboratorio con NaOH y Ca(OH)₂. En los "
     "ensayos 70:30 la sal precipitada fue 9.16 % a 20 °C, 7.81 % a 40 °C y 7.02 % a 55 °C. Las "
     "comparaciones de proporción, registradas a unos 50 °C, dan 12.54 % en 85:15 y 13.47 % en 95:5; "
     "la serie 70:30, en cambio, se documentó a 20, 40 y 55 °C. Todos esos valores corresponden al "
     "indicador interno %Psalt y arrastran diferencias de procedimiento y de base de cálculo. En la "
     "serie de recuperación, el resumen de ciclos reporta 13.31 % de sal precipitada en el ciclo 1 y "
     "12.44 % en el ciclo 3. El ensayo exploratorio con NaOH —una sola corrida— registra 15.31% de "
     "%Psalt y 200 mg/L de boro; no se suma a las otras series. El análisis articula la publicación "
     "previa de 2024 con los registros experimentales e identifica los datos faltantes. Las "
     "conclusiones son descriptivas: la validación de balances, métodos, informes analíticos y "
     "comparabilidad entre grupos sigue pendiente."),
    ("This thesis draft evaluates salt precipitation",
     "This study assessed salt precipitation and product-water quality at laboratory scale when "
     "reverse osmosis concentrate (RO1) is treated with ethanol and then separated by distillation. "
     "The analysis covered the exploratory 70:30 tests at 20, 40 and 55 °C, the ratio comparisons at "
     "70:30, 85:15 and 95:5, the fractional-distillation cycles with ethanol reuse and, as separate "
     "substudies, the laboratory pretreatments with NaOH and Ca(OH)₂. In the 70:30 tests salt "
     "precipitation was 9.16% at 20 °C, 7.81% at 40 °C and 7.02% at 55 °C. The ratio comparisons, "
     "recorded at about 50 °C, give 12.54% for 85:15 and 13.47% for 95:5; the 70:30 series, by "
     "contrast, was documented at 20, 40 and 55 °C. All these values come from the project’s internal "
     "%Psalt indicator and carry procedural and calculation-base differences. In the solvent-recovery "
     "series the cycle summary reports about 13.31% in cycle 1 and 12.44% in cycle 3. The single "
     "exploratory NaOH run records 15.31% %Psalt, pH 11.85, product conductivity 25.6 mS/cm and boron "
     "200 mg/L; it is not pooled with the main series. The discussion separates solvent effects from "
     "alkaline pretreatment and weighs precipitation, filtration, solvent recovery and product "
     "quality against one another. Results from the 2024 publication by Vásquez Salazar et al., in "
     "which one of the thesis authors took part, are presented together with the experimental "
     "records. Findings are descriptive: mass balances, methods and analytical reports still require "
     "validation."),
    # ---------------------------------------------------------------- introducción
    ("El tratamiento de corrientes concentradas de ósmosis inversa (RO) plantea",
     "Los concentrados de ósmosis inversa (RO) reúnen una carga alta de sólidos disueltos y una "
     "mezcla de iones con solubilidades y potencial de incrustación muy distintos. Las membranas y los "
     "procesos térmicos convencionales encuentran ahí su límite: salinidad elevada, presiones altas, "
     "incrustaciones y consumo energético. De ahí el interés por rutas complementarias de separación "
     "que precipiten sales, recuperen solvente o acondicionen la corriente para las etapas posteriores "
     "(Shah et al., 2022; Foo et al., 2022)."),
    ("El etanol se ha investigado como solvente miscible",
     "El etanol actúa como solvente miscible: altera la solubilidad de las sales en la mezcla acuosa y "
     "provoca precipitación. Vásquez Salazar et al. (2024) publicaron las pruebas de laboratorio con "
     "concentrado de agua de mina de ese mismo programa experimental, en el que participó uno de los "
     "tesistas: variación de temperatura a relación 70:30, pruebas de proporción etanol/concentrado, "
     "destilación fraccionada y ciclos de reuso. Los registros experimentales asociados y los datos "
     "complementarios de laboratorio permiten reconstruir los grupos y sus promedios con detalle."),
    ("Esta tesis se delimita exclusivamente a los ensayos",
     "El trabajo se limita a los ensayos de laboratorio. Primero se exploró la temperatura con mezcla "
     "70:30 y luego se compararon varias relaciones de mezcla. Vienen después la destilación fraccionada "
     "con recuperación y reuso del etanol y los registros exploratorios de alcalinización previa con NaOH "
     "y Ca(OH)₂, que se presentan aparte porque cambian la alimentación, la química y el número de "
     "corridas. Respecto de la publicación de 2024, esta tesis funciona como trabajo extendido: añade "
     "procedimientos detallados, corridas adicionales, ciclos de reuso documentados y los subestudios "
     "alcalinos que el artículo no incluye."),
    ("El objetivo es analizar las condiciones",
     "Conviene no confundir mecanismos. La extracción direccional (DSE) emplea solventes inmiscibles "
     "cuya capacidad de disolver agua depende de la temperatura; la cristalización fraccionada "
     "inducida por etanol responde a otra lógica, la de un solvente miscible que reduce la solubilidad "
     "de las sales. Los artículos sobre DSE, solventes direccionales y extracción por cambio térmico "
     "entran aquí como contexto tecnológico de contraste. Ninguno describe el mecanismo del ensayo con "
     "etanol."),
    # ---------------------------------------------------------------- I. planteamiento
    ("Los concentrados de RO pueden contener sales",
     "Los concentrados de RO pueden contener sales y especies disueltas en concentraciones que "
     "dificultan el tratamiento posterior. En sistemas multicomponentes, la conductividad o la masa "
     "precipitada no bastan para describir el desempeño: los iones se reparten de forma desigual entre "
     "sólido, refinado, extracto y agua producto. El ensayo con etanol exige, además, seguir la "
     "secuencia completa: contacto, precipitación, sedimentación, filtración, secado de sólidos y "
     "destilación del etanol."),
    ("El estudio previo de Vásquez Salazar et al. (2024)",
     "El estudio previo de Vásquez Salazar et al. (2024), en el que participó uno de los tesistas, "
     "describe ensayos preliminares a relación 70:30 y 20, 40 y 55 °C; después se eligieron condiciones "
     "de filtrabilidad y proporciones distintas. El proyecto añade repeticiones a 85:15 con etanol "
     "recuperado en ciclos sucesivos, pruebas exploratorias 95:5 y otros ensayos de composición y "
     "pretratamiento. Hay promedios para varias series, pero los filtros, las temperaturas, el tipo de "
     "destilación, la concentración de etanol y las muestras no coinciden. Los registros no admiten un "
     "promedio común ni una lectura de factorial uniforme."),
    ("El problema es establecer, con base en los datos",
     "Queda por establecer qué tendencias muestran la temperatura, la relación de solvente, los ciclos "
     "de recuperación y los pretratamientos alcalinos sobre la precipitación, la operabilidad de la "
     "separación y la calidad del agua. También hasta dónde llegan esas tendencias: qué conclusiones "
     "resisten los datos de laboratorio y sus límites de trazabilidad sin extrapolar a otra escala ni "
     "atribuir causalidad. La "
     "matriz principal la forman los ensayos de extracción sin alcalinización. Los registros de Ca(OH)₂ y "
     "NaOH cambian la química de la alimentación y se analizan como subestudios exploratorios "
     "independientes."),
    ("¿Cómo varía el porcentaje de sal precipitada",
     "¿Cómo varían el porcentaje de sal precipitada y la filtrabilidad observada en los ensayos 70:30 "
     "al cambiar la temperatura?"),
    ("¿Qué diferencias descriptivas se registran",
     "¿Qué diferencias se registran entre las relaciones etanol/concentrado ensayadas en las "
     "condiciones seleccionadas?"),
    ("¿Qué tendencias exploratorias muestran los ensayos",
     "¿Qué tendencias muestran los ensayos con alcalinización previa mediante NaOH o Ca(OH)₂, "
     "analizados aparte de los ensayos sin alcalinización?"),
    ("Objetivo general: Evaluar experimentalmente",
     "Objetivo general: evaluar, con los ensayos de laboratorio documentados, cómo varían la "
     "precipitación de sales, la separación sólido-líquido y las características del agua producto "
     "según la temperatura, la relación etanol/concentrado, la recuperación del etanol y los "
     "pretratamientos alcalinos del concentrado RO1."),
    ("Cuantificar descriptivamente los porcentajes",
     "Cuantificar los porcentajes de sal precipitada en los ensayos de temperatura 70:30 y en los "
     "grupos de relación etanol/concentrado metodológicamente comparables."),
    ("Describir por separado las condiciones",
     "Describir por separado las condiciones y respuestas de los ensayos exploratorios con "
     "alcalinización por NaOH y Ca(OH)₂, sin combinar ambos reactivos."),
    # ---------------------------------------------------------------- 1.4 justificación
    ("El estudio diferencia la cristalización",
     "La tesis separa la cristalización fraccionada inducida por etanol de la DSE y la TSSE, y explica "
     "cómo un solvente orgánico altera la solubilidad, el reparto de agua y sales y la formación de "
     "sólidos. Comparar con los estudios de solventes direccionales aclara qué comparten ambos campos "
     "en motivación y qué los distingue en termodinámica."),
    ("La sistematización de condiciones de laboratorio",
     "Ordenar las condiciones de laboratorio sirve para elegir temperatura y relación de solvente, y "
     "para ver los compromisos entre precipitación, filtrabilidad, recuperación alcohólica y calidad "
     "del producto antes de plantear cualquier evaluación a otra escala."),
    ("La tesis conserva la separación entre series",
     "El método mantiene separadas las series experimentales y las fuentes analíticas, deja constancia "
     "de incertidumbres y errores y no extrapola los ensayos de laboratorio a otra escala. Los "
     "promedios aparecen solo dentro de grupos con procedimiento identificable."),
    # ---------------------------------------------------------------- 1.5 delimitantes
    ("Subestudios exploratorios posibles:",
     "Subestudios exploratorios: el ensayo con NaOH y los ensayos con Ca(OH)₂, separados de las series "
     "principales y sujetos a confirmación de pertenencia y trazabilidad."),
    ("Lugar y fechas exactas: pendientes",
     "Lugar y fechas: [pendientes de confirmar en el cuaderno y las bitácoras]."),
    ("No se concluye potabilidad, cumplimiento",
     "No se concluye potabilidad, cumplimiento normativo, viabilidad económica ni rendimiento "
     "industrial con los datos recibidos."),
    # ---------------------------------------------------------------- 2.1 antecedentes
    ("La publicación previa de Vásquez Salazar et al. (2024) evaluó",
     "Vásquez Salazar et al. (2024) evaluaron el etanol como solvente para tratar concentrado de RO de "
     "agua de mina pretratada. El estudio pertenece al mismo programa experimental del que surge esta "
     "tesis, y uno de los tesistas participó en él; aquí se desarrolla, por ambos tesistas, como "
     "trabajo extendido. El artículo reportó un TDS inicial de 47 115,6 mg/L. Los ensayos preliminares "
     "70:30 se hicieron a 300 rpm durante 5 min, con 20 min de sedimentación, y cubrieron 20, 40 y "
     "55 °C; la sal precipitada fue 9,16 %, 7,81 % y 7,02 %, respectivamente. La temperatura más baja "
     "dejó el mayor porcentaje gravimétrico, aunque también cristales pequeños y filtración lenta. A "
     "40–55 °C la "
     "torta resultó más robusta y filtró mejor. Los ensayos posteriores compararon las proporciones "
     "70:30, 85:15 y 95:5; para 85:15 con etanol 96°GL en la serie de destilación fraccionada se "
     "reportó 13,31 %. La salinidad del agua producto bajó entre 44 y 48 % según el ciclo, con remoción "
     "elevada de sulfato y calcio; boro y litio quedaron como limitaciones. Los valores del artículo se "
     "citan como resultados publicados."),
    ("Bajpayee et al. (2011) describieron",
     "Bajpayee et al. (2011) describieron directional solvent extraction (DSE) con ácido decanoico: el "
     "solvente orgánico disuelve una parte del agua de la salmuera, rechaza los iones y libera el agua "
     "al enfriarse, aprovechando la dependencia térmica de la solubilidad. El artículo demuestra el "
     "concepto a baja temperatura y no analiza precipitación inducida por etanol. La patente US "
     "8,119,007 B2 (Bajpayee et al., 2012) detalla la secuencia de calentamiento, extracción y "
     "enfriamiento con precipitación de agua. Su carácter patentario la convierte en descripción de un "
     "procedimiento divulgado; no es validación independiente de desempeño."),
    ("Sanap et al. (2015) estudiaron",
     "Sanap et al. (2015) estudiaron la partición de agua en ácido octanoico y la modelaron con "
     "e-UNIQUAC. Para la configuración modelada reportaron un consumo eléctrico equivalente cercano a "
     "30 kWh/m³ de agua libre de sal, frente a 3–5 kWh/m³ de la RO, y un contactor severamente "
     "pinzado con alrededor de tres etapas teóricas efectivas. Son resultados de un proceso específico "
     "con ácido octanoico. No describen el proceso con etanol. El antecedente enseña que ninguna "
     "extracción con solventes es eficiente por definición: solvente, equilibrio, diseño del contacto, "
     "pérdidas y recuperación deciden la viabilidad."),
    ("Boo et al. (2019, 2020) describieron",
     "Boo et al. (2019, 2020) describieron la desalación de salmueras hipersalinas por extracción con "
     "solvente de cambio térmico (TSSE), sin membrana ni evaporación del agua, y la extendieron a "
     "salmueras de salinidad ultraalta en esquemas de descarga líquida cero. Trabajaron con soluciones "
     "de NaCl de alta salinidad y ciclos de extracción semicontinua. El mecanismo descansa en la "
     "dependencia térmica de la solubilidad y partición del agua en solventes amínicos. Forma una "
     "familia distinta de la DSE con ácidos grasos y de la cristalización inducida por etanol. Sus "
     "eficiencias no se trasladan a esta tesis; aportan contexto tecnológico."),
    ("Guo et al. (2021) informaron",
     "Guo et al. (2021) presentaron el líquido iónico [emim][Tf₂N] como solvente direccional, con mayor "
     "rendimiento de agua que el ácido decanoico en las condiciones estudiadas, y lo acompañaron con "
     "simulaciones moleculares y análisis energético. Foo et al. (2022) revisaron las separaciones "
     "acuosas impulsadas por solvente y distinguieron la extracción de agua de la cristalización "
     "fraccionada. Shah et al. (2022) revisaron las tecnologías para salmueras de alta salinidad, con "
     "sus desafíos de incrustación, energía y manejo. Las tres fuentes sitúan el experimento con "
     "etanol: la motivación es la separación de salmueras, pero el mecanismo de la publicación previa "
     "es una cristalización inducida por solvente miscible, no una extracción con solvente direccional "
     "del tipo DSE o TSSE."),
    ("El libro editado por Sengupta (2007)",
     "El libro editado por Sengupta (2007) reúne capítulos sobre resinas de intercambio iónico, "
     "extracción, sorción y procesos de separación. En el material textual extraído no aparece un "
     "capítulo dedicado a desalación de concentrados con etanol. Puede sostener conceptos generales de "
     "extracción o transferencia una vez citado el capítulo pertinente con autores y páginas; hasta "
     "entonces no se usa como autoridad sobre DSE o cristalización inducida por etanol."),
    # ---------------------------------------------------------------- 2.2 bases teóricas
    ("La extracción direccional con solvente (DSE) suele",
     "La DSE emplea un solvente orgánico de baja miscibilidad acuosa que disuelve agua de forma "
     "selectiva y rechaza sales; los cambios de temperatura cargan y descargan el agua. La TSSE usa "
     "solventes cuya solubilidad de agua cambia fuertemente con la temperatura y separa agua y solvente "
     "mediante ciclos térmicos, a menudo con aminas. La SDFC, en cambio, añade un solvente miscible que "
     "actúa como antisolvente, reduce la solubilidad de las sales y precipita sólidos. La publicación "
     "previa clasifica el proceso con etanol dentro de la SDFC. Algunos rótulos del proyecto conservan la "
     "expresión “extracción direccional”; se mantiene como nomenclatura histórica del registro, junto "
     "a la descripción precisa del mecanismo observado."),
    ("El etanol es miscible con agua y modifica",
     "El etanol es miscible con agua. Su adición modifica las interacciones del medio, la actividad del "
     "agua y el equilibrio de solubilidad de los electrolitos; la reducción de solubilidad lleva a "
     "sobresaturación, nucleación y crecimiento cristalino. La cantidad de precipitado y su separación "
     "dependen de la composición de la salmuera, la proporción de etanol, el °GL, la temperatura, la "
     "velocidad de adición, la intensidad de mezcla, el tiempo de contacto y la sedimentación. En un "
     "sistema multicomponente no cabe asignar el sólido a una sal concreta sin análisis mineralógico o "
     "químico del precipitado. Los sistemas miscibles como este se distinguen de los solventes "
     "direccionales no miscibles, y por eso los hallazgos DSE y TSSE entran como contexto comparativo "
     "y no como fundamento mecanístico."),
    ("La nucleación forma núcleos sólidos",
     "La nucleación forma núcleos sólidos en una solución sobresaturada y el soluto los hace crecer. La "
     "temperatura y la velocidad con que cambia la composición modifican la densidad de núcleos y la "
     "morfología. Una población grande de cristales finos retiene líquido, obstruye el medio y filtra "
     "despacio; las partículas agregadas y las tortas permeables facilitan la operación. Un porcentaje "
     "mayor de masa precipitada no garantiza mejor desempeño global: hay que leerlo junto con la masa "
     "recuperada, la turbidez y las observaciones, el volumen de refinado y los resultados de "
     "filtración."),
    ("La relación de solvente controla la cantidad",
     "La relación de solvente fija la cantidad de etanol frente al concentrado. En el proyecto, algunas "
     "series combinan relación nominal y volúmenes totales sobre bases distintas; cada grupo se analiza "
     "con sus volúmenes y etiquetas originales. La temperatura afecta solubilidad, velocidad de "
     "nucleación, crecimiento y viscosidad. La agitación (300 rpm en varios protocolos) promueve la "
     "mezcla, aunque no uniformiza por sí sola el historial térmico ni la velocidad de adición. Los "
     "tiempos reportados de contacto (5 min) y sedimentación (20 min) corresponden a cada ensayo y no "
     "se presumen en todos los grupos."),
    ("La sedimentación separa sólidos por gravedad",
     "La sedimentación separa sólidos por gravedad. El volumen de refinado no equivale a masa seca ni a "
     "eficiencia de recuperación si faltan densidad y composición. La filtración de laboratorio con "
     "papel o membrana —0,45 o 1 µm según el ensayo— depende del tamaño de partícula, la carga de "
     "torta, la presión de vacío, el área y las propiedades del filtro. Comparar caudales o número de "
     "filtros exige conservar el tipo de papel y el área. Las observaciones cualitativas no sustituyen "
     "mediciones replicadas."),
    ("La destilación separa componentes por su equilibrio",
     "La destilación separa por equilibrio vapor-líquido y volatilidad relativa. Una columna Vigreux "
     "aporta contacto vapor-líquido y permite la separación fraccionada, cuya eficiencia depende de la "
     "carga, el calentamiento, el reflujo, la geometría, las pérdidas y el control térmico. El °GL del "
     "destilado se refiere a temperatura estándar corregida. El balance de etanol exige volumen y "
     "grado alcohólico de alimentación, destilado, agua producto y pérdidas. Los ciclos de recuperación "
     "muestran etanol destilado próximo a 91,36°, 90,88° y 90,39°GL, en las series que el artículo "
     "vincula al reuso; los ciclos se presentan con la nomenclatura de la publicación previa."),
    ("La conductividad eléctrica es una medida agregada",
     "La conductividad eléctrica mide de forma agregada la movilidad y la cantidad de iones; no "
     "reemplaza el TDS ni la especiación individual. El pH es una escala logarítmica. La dureza "
     "representa sobre todo calcio y magnesio expresados sobre una base dada. Sulfatos, cloruros, "
     "metales, boro y otros analitos exigen procedimientos químicos específicos. Los reportes "
     "experimentales contienen concentraciones de agua producto, extracto, refinado y sales; algunos "
     "valores quedan bajo el límite de detección o arrastran unidades incompletas. El uso del agua "
     "depende del análisis completo y de la norma aplicable, no de una sola medida."),
    ("Porcentaje de sal precipitada (métrica interna",
     "Porcentaje de sal precipitada (métrica interna %Psalt): se conserva la fórmula y el denominador "
     "de cada serie. Llamarlo “remoción de TDS” exige demostrar equivalencia."),
    ("Reducción de analito: (C_feed",
     "Reducción de analito: (C_feed − C_producto)/C_feed × 100, aplicable cuando muestras, base, método "
     "y unidades son comparables."),
    ("Pérdida volumétrica de etanol: usar la fórmula",
     "Pérdida volumétrica de etanol: se usa la fórmula declarada en cada serie, con las entradas "
     "volumétricas y la corrección por temperatura verificadas."),
    ("Grado alcohólico recuperado: comparar",
     "Grado alcohólico recuperado: se compara el °GL corregido a temperatura de referencia y se "
     "distinguen alimentación, destilado y residuo."),
    ("Filtrabilidad: describir caudal",
     "Filtrabilidad: se describen caudal, turbidez y observaciones donde estén registrados; la "
     "permeabilidad exige presión, área y tiempo completos."),
    ("El etanol es inflamable y se manipula",
     "El etanol es inflamable y se calienta durante el proceso. Los protocolos describen solo las "
     "medidas de seguridad realmente implementadas; no se añaden ventilación, EPP, puesta a tierra, "
     "calibración, permisos ni disposición de residuos que no consten. La Directiva N.° 004 de la UNAC "
     "fija la responsabilidad de los autores sobre la información que emiten (Universidad Nacional del "
     "Callao, 2022). Los datos crudos, los promedios, los resultados de terceros y las afirmaciones "
     "interpretativas se presentan por separado."),
    # ---------------------------------------------------------------- 2.4 términos
    ("Antisolvente: Componente que al añadirse",
     "Antisolvente: componente que, al añadirse, disminuye la solubilidad de uno o más solutos en el "
     "medio."),
    ("Sobresaturación: Estado en el que la concentración",
     "Sobresaturación: estado en el que la concentración excede el equilibrio de solubilidad en las "
     "condiciones dadas."),
    ("Torta de filtración: Capa de sólidos",
     "Torta de filtración: capa de sólidos retenida y acumulada en el medio filtrante."),
    ("Agua producto: Corriente acuosa recogida",
     "Agua producto: corriente acuosa recogida tras la destilación, según el registro. El nombre no "
     "implica calidad para consumo."),
    ("Recuperación de etanol: Fracción del etanol",
     "Recuperación de etanol: fracción del etanol de alimentación recuperada como destilado, calculada con "
     "datos y base especificados."),
    # ---------------------------------------------------------------- III. hipótesis
    ("Hipótesis general de trabajo: En las series",
     "Hipótesis general de trabajo: en las series de laboratorio analizadas, la temperatura, la "
     "relación etanol/concentrado y el ciclo de recuperación del etanol se asocian con diferencias en "
     "el porcentaje de sal precipitada y en las características de separación y del agua producto."),
    ("Las hipótesis específicas se tratarán",
     "Las hipótesis específicas se contrastan como tendencias descriptivas. La lectura causal exigiría "
     "réplicas independientes, aleatorización y control de variables, condiciones que el diseño "
     "documentado no reúne. Si el asesor pide prueba inferencial, habrá que definir el diseño "
     "estadístico sobre datos crudos y un plan experimental comprobable."),
    # ---------------------------------------------------------------- IV. metodología
    ("Investigación aplicada, cuantitativa, experimental",
     "Investigación aplicada, cuantitativa, experimental de laboratorio, con análisis retrospectivo de "
     "series ya ejecutadas. El material se organiza por serie de ensayo, no como factorial global: "
     "entre series cambian la relación, la temperatura, el filtro y el régimen de destilación. La "
     "unidad de análisis es el ensayo individual cuando existen valores crudos y la serie o grupo "
     "cuando solo se conserva un promedio. Las réplicas técnicas no se cuentan como réplicas "
     "experimentales independientes."),
    ("Método analítico y comparativo",
     "Método analítico y comparativo. Se identifica la pregunta y los grupos, se extraen los datos "
     "crudos y las fórmulas, se verifican denominadores y unidades, se reconstruyen los promedios y se "
     "reporta la variabilidad cuando es posible."),
    ("Población conceptual: ensayos de laboratorio",
     "La población conceptual abarca los ensayos de laboratorio de desalación y cristalización de "
     "concentrado RO por contacto con etanol. La muestra documental reúne los ensayos de las series "
     "70:30 (20, 40 y 55 °C), 85:15 y 95:5, los ciclos de recuperación de etanol y los subestudios "
     "alcalinos. Los grupos con lechada de cal entran solo si se confirma que se ejecutaron dentro del "
     "mismo programa de laboratorio y que existe pregunta y objetivo que los incluyan."),
    ("Lugar: [completar según bitácora]",
     "Lugar: [completar según la bitácora]. Periodo: [verificar con los registros primarios; no inferir "
     "fechas por las marcas temporales de los archivos]."),
    ("Los registros experimentales consignan vasos",
     "Los registros experimentales consignan vasos de precipitado, prueba de jarras VELP JLT4, pera de "
     "decantación, filtros y kitasato con bomba de vacío, balanza analítica, estufa, conductímetro y "
     "sistema de destilación fraccionada con columna Vigreux. Marca, modelo, resolución, calibración y "
     "condición de uso se documentan solo cuando constan en los registros. Cada protocolo se "
     "reconstruye desde las instrucciones y anotaciones específicas, manteniendo la distinción entre "
     "ensayo exploratorio, serie de relaciones y ciclos de destilación."),
    ("Se mantendrán una tabla maestra",
     "Se mantienen una tabla maestra y una copia inalterada de los registros con serie/ensayo, grupo "
     "experimental, variables, unidad, fórmula original, valor recalculado, fuente analítica y "
     "comentario de calidad. Los promedios ya consignados se distinguen de los recalculados. Cuando una "
     "fórmula de promedio cubre solo un subconjunto de ensayos por datos faltantes, se reporta ese n y "
     "no se atribuye el promedio a todas las filas. No se aplican pruebas inferenciales sin diseño y "
     "datos apropiados."),
    ("Para 70:30, los resúmenes del proyecto",
     "Para 70:30, los resúmenes del proyecto reportan %Psalt de 9.162% a 20°C, 7.808% a 40°C y 7.016% "
     "a 55°C, valores que coinciden con los publicados. El número de ensayos por condición es "
     "desigual: una medición visible a 20°C, siete a 40°C y seis a 55°C. Los resultados se reportan "
     "como promedio registrado, con ese n y sin base para una inferencia estadística equilibrada."),
    ("En la serie 85:15 de destilación simple, los nueve",
     "En la serie 85:15 de destilación simple, los nueve ensayos dan una media recalculada de 12.54% "
     "(DE 0.58 puntos porcentuales), igual al promedio registrado (12.54%). En la serie 95:5, cinco "
     "ensayos producen una media de 13.47%, también coincidente con el promedio registrado. Las "
     "desviaciones describen la dispersión de los ensayos registrados; no son intervalos de confianza "
     "ni la variabilidad de un diseño de réplicas independientes confirmado."),
    ("Para los ciclos de la serie 85:15, el promedio",
     "En los ciclos de la serie 85:15 el promedio reportado es 13.31%; los diez ensayos con %Psalt "
     "numérico dan 13.31% (rango 12.78–15.15%). Se informan el n y el promedio publicado, sin haber "
     "verificado todavía si se trata de réplicas independientes o de corridas agrupadas."),
    ("Se conservarán trazabilidad y honestidad",
     "La trazabilidad y la honestidad científica se sostienen haciendo explícitas las inconsistencias. "
     "Los resultados se presentan como registros de laboratorio, sin extrapolar a otra escala ni "
     "declarar cumplimientos normativos no medidos. Los trabajos de terceros se citan, y sus figuras se "
     "reproducen solo cuando procede y con la atribución o el permiso correspondiente."),
    # ---------------------------------------------------------------- resultados
    ("El resumen de ciclos informa 96°GL",
     "El resumen de ciclos informa 96°GL para etanol virgen en el ciclo 0, y alrededor de 91.36°, "
     "90.88° y 90.39°GL en los ciclos 1–3; el detalle de la serie lista datos por ciclo y promedios. "
     "Aumentan los porcentajes de pérdida entre ciclos según las definiciones internas del proyecto. "
     "Cerrar el balance global exige definir si “pérdida de etanol” y “pérdida volumétrica” se "
     "calculan con volumen total o con etanol absoluto, y cómo se numera el ciclo inicial."),
    ("Los resultados de la publicación previa describen una remoción",
     "Los resultados de la publicación previa describen una remoción de TDS entre 43.94% y 48.03%, alta "
     "reducción de sulfato y calcio, y una concentración residual de boro cercana a 482–494 mg/L. La "
     "misma publicación informa TOC <1 mg/L para el producto. El agua producto no se presenta como "
     "potable ni apta para reúso sin la norma y los análisis completos."),
    ("Las eficiencias medias publicadas para el proceso SED",
     "Sostienen las conclusiones del artículo las eficiencias medias publicadas para el proceso SED "
     "(columna SED de la Tabla 9 de la publicación previa). Los iones que causan incrustación se "
     "retiran casi por completo: calcio 98.80% y sulfatos 92.99%. Arsénico y manganeso alcanzan 97.32% "
     "y 95.58%. Entre los monovalentes la remoción se modera: cloruros 13.01%, sodio 25.56% y potasio "
     "15.41%. Hierro (4.67%), litio (8.16%) y boro (11.03%) quedan como limitaciones, lo que motiva el "
     "post-tratamiento por membranas según el uso final del agua. La tesis extiende estos resultados "
     "con el detalle de corridas, los ciclos de reuso y los subestudios alcalinos del proyecto."),
    ("Como registro separado, el ensayo exploratorio con NaOH",
     "Como registro separado, el ensayo exploratorio con NaOH consigna una corrida de relación 85:15, "
     "etanol de 96°GL, pH del concentrado alcalinizado 11.85, %Psalt 15.31%, CE del producto 25.6 "
     "mS/cm, TDS 48 000 mg/L, boro 200 ppm y alcohol residual del agua producto 8.1°GL. Una sola "
     "corrida, sin control pareado ni réplicas independientes documentadas, describe una observación; "
     "no se combina con las condiciones de Ca(OH)₂ ni con la serie de etanol sin pretratamiento."),
    ("Los datos de temperatura de la serie 70:30 coinciden",
     "Los datos de temperatura de la serie 70:30 coinciden con los valores publicados (9,16 %, 7,81 % y "
     "7,02 %); el n por temperatura es desigual y la lectura es descriptiva."),
    ("El detalle de volúmenes de la publicación previa",
     "El detalle de volúmenes de la publicación previa (760 mL de etanol y 40 mL de concentrado) "
     "corresponde a la relación 95:5."),
    ("Las fórmulas de los registros deben auditarse.",
     "Las fórmulas de los registros deben auditarse."),
    # ---------------------------------------------------------------- V. discusión
    ("La serie 85:15 con etanol virgen reporta",
     "Reporta la serie 85:15 con etanol virgen 13.31% de %Psalt, frente a 7.81% de la serie 70:30 en la "
     "publicación previa; allí 95:5 se informa con 13.47%. Los ensayos 85:15 y 95:5 de destilación "
     "simple contienen respuestas distintas y no se mezclan con el resumen de ciclos, que resume una "
     "serie fraccionada y cíclica. Afirmar una relación óptima exige verificar que la base de cálculo, "
     "la muestra, la temperatura y el procedimiento sean equivalentes."),
    ("La publicación previa y el resumen de la serie 85:15 indican",
     "La publicación previa y el resumen de la serie 85:15 indican que el etanol recuperado conserva un "
     "grado alcohólico cercano a 90°GL en los ciclos posteriores, con un descenso leve de la fracción "
     "precipitada frente al etanol virgen. Eso respalda técnicamente el reuso a escala de laboratorio en "
     "esas corridas. Falta convertir en balance de etanol absoluto los volúmenes y las pérdidas "
     "consignados, para medir la recuperación con consistencia. Requiere método analítico el etanol "
     "residual en el producto: los grados alcohólicos del producto no equivalen a TOC."),
    ("Los documentos sobre ácido decanoico, ácido octanoico",
     "Estudian DSE y TSSE los documentos sobre ácido decanoico, ácido octanoico y líquidos iónicos, "
     "donde el agua se reparte a una fase orgánica y se recupera por temperatura. Los ensayos con "
     "etanol inducen precipitación de sales en medio miscible y separan después por filtración y "
     "destilación. Los estudios DSE y TSSE prometen operación a baja temperatura y muestran también sus "
     "límites: productividad, pinzamiento, consumo energético o económico y dependencia del solvente. "
     "Delimitan la literatura; no predicen el sistema con etanol."),
    ("Los registros del proyecto conservan promedios",
     "Los registros del proyecto conservan promedios y datos parciales. El número exacto y la "
     "naturaleza de las réplicas deben reconstruirse desde los datos crudos y las bitácoras."),
    ("Los subestudios con NaOH y Ca(OH)₂ cambian",
     "Los subestudios con NaOH y Ca(OH)₂ cambian la composición y el pH del feed; se reportan por "
     "separado y no como un único factor de “alcalinización”."),
    ("El libro de capítulo sobre intercambio iónico",
     "El capítulo sobre intercambio iónico y extracción de solventes no quedó extraído correctamente en "
     "varias páginas; no se usa para afirmaciones sin revisar el capítulo pertinente y su página."),
    ("No se dispone aún de todos los certificados",
     "No se dispone de todos los certificados o reportes analíticos originales, ni de información "
     "completa sobre incertidumbre, calibración y control de calidad."),
    ("Los subestudios con NaOH y Ca(OH)₂ cuentan con muy poca",
     "Los subestudios con NaOH y Ca(OH)₂ cuentan con muy poca replicación y un feed modificado. "
     "No estiman el efecto de alcalinizar."),
    # ---------------------------------------------------------------- VI. conclusiones
    ("En el grupo experimental 70:30, los valores",
     "En el grupo experimental 70:30 los valores resumidos de %Psalt son 9.16%, 7.81% y 7.02% a 20, 40 "
     "y 55°C. Coinciden con la tabla de la publicación previa; el n por temperatura es desigual y la "
     "lectura es descriptiva."),
    # ---------------------------------------------------------------- VII. recomendaciones
    ("Confirmar con el asesor si el subestudio",
     "Definir con el asesor si el subestudio de alcalinización de laboratorio (NaOH/Ca(OH)₂) formará "
     "parte del objetivo final. Si se incluye, mantenerlo separado de la serie principal sin "
     "pretratamiento."),
    ("Verificar con la bitácora qué corridas",
     "Verificar en la bitácora qué corridas componen cada ensayo de las series 85:15 y 95:5: las medias "
     "recalculadas coinciden con los promedios registrados, pero los n y las condiciones por ensayo "
     "siguen sin documentarse."),
    ("Solicitar reportes originales, unidades y métodos",
     "Solicitar los reportes originales con unidades y métodos de agua producto, sal precipitada y "
     "alimentación; comparar los datos internos y externos sin combinarlos de oficio."),
    ("Reconstruir las definiciones y ecuaciones",
     "Reconstruir las definiciones y ecuaciones de %Psalt, pérdida volumétrica y pérdida de etanol. "
     "Efectuar balances de masa por corrida y por ciclo."),
    ("Validar el título y la línea de investigación",
     "Validar el título, la línea de investigación vigente, el estilo bibliográfico y la estructura "
     "conforme al Anexo 05 de la Directiva UNAC (Universidad Nacional del Callao, 2022, 2026)."),
    # ---------------------------------------------------------------- Anexo 4
    ("Confirmar título final, autor, asesor",
     "Confirmar título final, autor, asesor, ORCID/DNI, laboratorio, periodo y línea de investigación "
     "oficiales; el tema OCDE ya está definido (2.04.01 – Ingeniería química)."),
    ("Confirmado: la tesis se orienta",
     "La tesis se orienta como trabajo extendido de la publicación previa. Se mantiene la citación "
     "explícita de la publicación del equipo y el alcance exclusivo de laboratorio."),
    ("Documentar el n por ensayo y la definición",
     "Documentar el n por ensayo y la definición del %Psalt en la serie 70:30 (20/40/55 °C)."),
    ("Recuperar reportes analíticos, métodos",
     "Recuperar reportes analíticos, métodos, límites de detección, fechas, número de muestras y cadena "
     "de custodia; separar los resultados internos de los externos."),
    ("Calcular masa de solvente recuperada",
     "Calcular la masa de solvente recuperada sobre etanol absoluto y cerrar los balances cuando las "
     "entradas y salidas sean compatibles."),
    ("Aplicar el estilo bibliográfico de la Facultad",
     "Aplicar el estilo bibliográfico de la Facultad: lista numerada en orden alfabético con elementos "
     "ISO 690 y citas autor-año en el texto, conforme a la tesis UNAC FIQ de 2018 usada como referencia "
     "de formato; actualizar la tabla de contenido y las páginas en Word."),
    # --------------------------------------------- ritmo: resumen e introducción
    ("Se evaluó, a escala de laboratorio, la precipitación",
     "Se evaluó, a escala de laboratorio, la precipitación de sales y la calidad del agua obtenida al "
     "tratar concentrado de ósmosis inversa (RO1) con etanol y separar después por destilación. El "
     "análisis cubrió los ensayos exploratorios de relación 70:30 a 20, 40 y 55 °C y las comparaciones "
     "de proporción 70:30, 85:15 y 95:5. Cubrió también los ciclos de destilación fraccionada con reuso "
     "del etanol. Como subestudios separados, incluyó los pretratamientos de laboratorio con NaOH y "
     "Ca(OH)₂. En los ensayos 70:30 la sal precipitada fue 9,16 % a 20 °C, 7,81 % a 40 °C y 7,02 % a "
     "55 °C. Las comparaciones de proporción, registradas a unos 50 °C, dan 12,54 % en 85:15 y 13,47 % "
     "en 95:5; la serie 70:30, en cambio, se documentó a 20, 40 y 55 °C. Todos esos valores corresponden "
     "al indicador interno %Psalt. Arrastran diferencias de procedimiento y de base de cálculo. En la "
     "serie de recuperación, el resumen de ciclos reporta 13,31 % de sal precipitada en el ciclo 1 y "
     "12,44 % en el ciclo 3. El ensayo exploratorio con NaOH —una sola corrida— registra 15,31 % de "
     "%Psalt y 200 mg/L de boro; no se suma a las otras series. El análisis articula la publicación "
     "previa de 2024 con los registros experimentales e identifica los datos faltantes. Las conclusiones "
     "son descriptivas: la validación de balances, métodos, informes analíticos y comparabilidad entre "
     "grupos sigue pendiente."),
    ("El etanol actúa como solvente miscible: altera la solubilidad de las sales en la mezcla acuosa y "
     "provoca precipitación. Vásquez Salazar et al. (2024)",
     "El etanol actúa como solvente miscible: altera la solubilidad de las sales en la mezcla acuosa y "
     "provoca precipitación. Vásquez Salazar et al. (2024) publicaron las pruebas de laboratorio con "
     "concentrado de agua de mina de ese mismo programa experimental, en el que participó uno de los "
     "tesistas. Cubrieron la variación de temperatura a relación 70:30, las pruebas de proporción "
     "etanol/concentrado, la destilación fraccionada y los ciclos de reuso. Los registros experimentales "
     "asociados y los datos complementarios de laboratorio permiten reconstruir los grupos y sus "
     "promedios con detalle."),
    # ------------------------------------------------------------- ritmo: resultados
    ("Constan en el cuadro de proporciones",
     "Constan en el cuadro de proporciones de la publicación previa 7,81 % para 70:30, 13,31 % para "
     "85:15 y 13,47 % para 95:5. En 85:15 con solvente virgen, el resumen de ciclos presenta 13,31 %. "
     "Esa serie emplea destilación fraccionada, con recuperación y varias corridas. El promedio de la "
     "serie 85:15 de destilación simple (12,54 %) no es ese resultado publicado y no debe presentarse "
     "como tal. Corresponden a la relación 95:5 los volúmenes de la publicación previa (760 mL de "
     "etanol y 40 mL de concentrado)."),
    ("Los ensayos con lechada de Ca(OH)₂",
     "Se realizaron los ensayos con lechada de Ca(OH)₂ en ratios y pH nominales distintos y se incluyen "
     "como subestudio exploratorio, aparte de la serie principal sin alcalinización. El pH medido y la "
     "respuesta no siempre acompañan al rótulo nominal; los resultados internos y externos también "
     "difieren. El cuadro siguiente reproduce los valores resumidos. No es una prueba causal."),
    # ------------------------------------------------------------- ritmo: discusión
    ("El resumen con Ca(OH)₂ ordena los ensayos",
     "Ordena el resumen con Ca(OH)₂ los ensayos a 85:15, 70:30 y 50:50 con etiquetas de pH 8,5, 10 y 12. "
     "En 85:15 los porcentajes de sal extraída son 16,90 %, 24,88 % y 28,14 %; la CE del agua producto, "
     "30,9, 29,3 y 30,1 mS/cm; el pH medido de producto, 8,26, 9,41 y 11,52. En 70:30 se reportan "
     "14,47 %, 25,14 % y 25,87 % de sal extraída. En 50:50, 8,88 %, 18,25 % y 23,63 %. Son valores del "
     "cuadro resumen. Hay inconsistencias analíticas visibles entre los datos internos y CERTIMIN. El pH "
     "real no siempre acompaña a la etiqueta. Se presentan como exploratorios y separados del núcleo sin "
     "alcalinización. No hay información suficiente para una comparación causal. El ensayo con NaOH es "
     "una sola corrida a pH 11,85, con %Psalt 15,31 %, CE de producto 25,6 mS/cm, TDS 48 000 mg/L, boro "
     "200 ppm y alcohol residual consignado 8,1°GL. Tampoco se compara directamente con las series de "
     "Ca(OH)₂ ni con las no alcalinizadas."),
    # ---------------------------------------------------------- ritmo: conclusiones
    ("En el grupo experimental 70:30 los valores resumidos",
     "En el grupo experimental 70:30 los valores resumidos de %Psalt son 9,16 %, 7,81 % y 7,02 % a 20, "
     "40 y 55 °C. Coinciden con la tabla de la publicación previa. El n por temperatura es desigual. La "
     "lectura es descriptiva."),
    ("La publicación previa y el resumen de ciclos reportan",
     "La publicación previa y el resumen de ciclos reportan 13,31 % para el ciclo 85:15 con etanol "
     "virgen en la serie fraccionada. Los ensayos 85:15 de destilación simple pertenecen a otra serie. "
     "Se mantienen separados."),
    ("Los ciclos sucesivos registran grados de etanol recuperado",
     "Los ciclos sucesivos registran grados de etanol recuperado próximos a 91,36°, 90,88° y 90,39°GL, "
     "y %Psalt del resumen de ciclos entre 13,31 % y 12,44 %. La recuperación exige el balance de etanol "
     "absoluto. Exige también la conciliación de ciclos."),
    ("La caracterización publicada del agua producto reporta",
     "La caracterización publicada del agua producto reporta TDS de aproximadamente 24,5–26,4 g/L y boro "
     "cercano a 482–494 mg/L. Con eso no se califica la corriente para consumo ni para otro uso. Falta "
     "un análisis normativo integral."),
    ("Los registros con Ca(OH)₂ muestran % de sal extraída",
     "Los registros con Ca(OH)₂ muestran % de sal extraída entre 8,88 % y 28,14 %. El pH de producto y "
     "el pH nominal no son homogéneos. Son subestudios exploratorios. El único registro con NaOH "
     "(15,31 % de %Psalt, pH 11,85) tampoco permite atribuir un efecto causal."),
    ("Los trabajos de DSE, TSSE y solventes iónicos comparten",
     "Los trabajos de DSE, TSSE y solventes iónicos comparten la motivación. Difieren en mecanismo. "
     "Sostienen el marco comparativo. No son resultados del proceso con etanol."),
    # ------------------------------------------------------- ritmo: recomendaciones
    ("Documentar qué corridas componen el 13,31 % del resumen 85:15 (16 ensayos, 10 valores numéricos "
     "de %Psalt).",
     "Precisar qué corridas componen el 13,31 % del resumen 85:15 (16 ensayos, 10 valores numéricos de "
     "%Psalt)."),
    ("Documentar número y tipo de ensayos independientes",
     "Registrar número y tipo de ensayos independientes, muestras compuestas y réplicas técnicas; "
     "acordar con el asesor la estadística descriptiva o inferencial que corresponda."),
    # -------------------------------------------- ritmo: arranques de Resultados
    ("Las observaciones de filtración cambian con la temperatura.",
     "Cambian las observaciones de filtración con la temperatura. A 20°C se anotó pasaje de cristales, "
     "obstrucción de filtros y necesidad de usar varios; a temperaturas mayores la torta se describe más "
     "compacta y la filtración mejora. La publicación previa consigna %Psalt de 9,16 %, 7,81 % y 7,02 % "
     "a 20, 40 y 55 °C, respectivamente. Desigual es el número de observaciones y la comparación se "
     "mantiene descriptiva."),
    ("La entrada aparece a veces como 800 mL",
     "Aparece la entrada a veces como 800 mL de premezcla y a veces como 750 mL tras la mezcla; la "
     "contracción de mezcla impide asumir equivalencia volumétrica."),
    ("Los ensayos mezclan destilación simple y fraccionada",
     "Mezclan los ensayos destilación simple y fraccionada, filtros de distinta porosidad y muestras de "
     "agua diferentes; se comparan por grupos y no en bloque."),
    # -------------------------------------------- ritmo: arranques de Discusión
    ("Los registros de laboratorio y la publicación previa marcan",
     "Marcan una diferencia los registros de laboratorio y la publicación previa entre maximizar la masa "
     "precipitada y obtener un sólido operable. En el ensayo 70:30 la menor temperatura acompaña al "
     "mayor %Psalt, mientras el registro cualitativo describe cristales finos, pasaje y dificultad de "
     "filtración; a 40–55°C las tortas son más compactas. Elegir condición exige mirar masa seca y "
     "separación a la vez. Una temperatura no se declara óptima por un solo indicador."),
    ("La comparación de los procesos DSE y TSSE con el etanol",
     "Es conceptual la comparación de los procesos DSE y TSSE con el etanol, no una comparación de "
     "rendimiento bajo condiciones comunes."),
    # ------------------------------------- ritmo: oraciones breves en recomendaciones
    ("Solicitar los reportes originales con unidades",
     "Solicitar los reportes originales con unidades y métodos de agua producto, sal precipitada y "
     "alimentación. Comparar los datos internos y externos sin combinarlos de oficio."),
]


import re

# No se tocan: DOIs/URL, código OCDE y número de patente.
PROTEGIDO = re.compile(r'(https?://\S+|2\.04\.01|8,119,007)')


def unificar_decimales(texto):
    """Punto decimal -> coma y espacio antes de «%», salvo lo protegido."""
    partes = PROTEGIDO.split(texto)
    for i in range(0, len(partes), 2):
        partes[i] = re.sub(r'(?<=\d)%', ' %',
                           re.sub(r'(?<=\d)\.(?=\d)', ',', partes[i]))
    return ''.join(partes)


def auditar_numeros(viejo, nuevo):
    """Devuelve las cifras del texto original que no aparecen en el nuevo.

    Compara con el separador decimal ya unificado, para que la auditoría no
    dependa de si el documento usa punto o coma.
    """
    viejo = unificar_decimales(viejo)
    nuevo = unificar_decimales(nuevo)
    tokens = re.findall(r'\d+(?:[.,]\d+)*', viejo)
    faltan = []
    for t in tokens:
        if t not in nuevo and t not in faltan:
            faltan.append(t)
    return faltan
