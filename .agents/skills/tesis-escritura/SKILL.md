---
name: tesis-escritura
description: Redacción y revisión académica en español latino. Optimiza la variación de ritmo (longitud de oración), reduce el hedging y elimina patrones de uniformidad estilística para mejorar la legibilidad académica, sin alterar datos, citas ni terminología técnica. Usar al redactar, reescribir, parafrasear o auditar capítulos, artículos y secciones de un trabajo académico.
---

# Escritura académica (español latino)

Criterio de redacción para trabajos académicos. La skill no ejecuta nada ni
accede a red: son reglas para escribir y revisar texto. Los comandos que se
citan se corren desde la raíz del repo. En el repo de la tesis, el documento
normativo completo es `GUIA_ESTILO.md`; esto es la versión operativa y
portable a otros trabajos.

## 1. Regla de oro

Se cambia la forma, nunca el fondo. No se alteran: cifras, porcentajes, unidades,
rangos, citas y autores, DOIs y URL, términos técnicos (DSE, TSSE, SDFC, %Psalt,
RO1, °GL, mS/cm, CE, TDS, TOC), nombres propios y de equipos (VELP JLT4,
Vigreux), citas textuales, el contenido de los `[corchetes]` ni el significado de
cada afirmación. Ante la duda, no se toca.

La regla operativa es una: **no añadir información nueva, no eliminar
información existente, solo cambiar la forma.** Si una mejora de ritmo exige una
idea que no está en el original, no se escribe: se deja la oración como está.

## 2. Bloqueo de invención

Toda reescritura está prohibida de:

- Añadir cifras, fechas, lugares, equipos, calibraciones, permisos o análisis que
  no figuren en el original o en la fuente citada.
- Sustituir un dato por un rango, un aproximado o una paráfrasis ("alrededor de
  13 %", "cerca de 90°GL") cuando el texto dice el valor exacto.
- Rellenar un vacío con una explicación plausible. Lo pendiente va entre
  `[corchetes]`, no resuelto por el redactor.
- Convertir una observación en causa, o un resultado descriptivo en inferencia
  estadística.
- Citar de memoria. Autor, año, DOI y páginas salen de la bibliografía
  verificada, nunca de la impresión de que "suena correcto".
- Atribuir a una autoridad vaga ("los expertos señalan", "diversos estudios
  coinciden") lo que no tiene fuente nombrada. Se nombra la fuente o se elimina
  la atribución.

## 3. Voz y registro

- Español académico latino, impersonal o tercera persona: "se evaluó", "los
  registros consignan".
- Dedicatoria y agradecimiento no se reescriben: son voz del autor y están
  aprobados. El agradecimiento no se amplía con contexto ajeno a su pedido.
- Una idea por párrafo; la primera oración anuncia el contenido, no lo repite.
- El registro no se relaja para "sonar natural": sin contracciones, sin primera
  persona, sin fragmentos sin verbo, sin signos de exclamación, sin
  coloquialismos ni guiños al lector.
- Los términos técnicos no se cambian por sinónimos de tesauro. Un mismo
  referente conserva su nombre exacto en todo el documento.

## 4. Diagnóstico previo (obligatorio antes de reescribir)

Ninguna reescritura de ritmo empieza sin medir. Hay dos puntos de entrada:

- Documento completo: `scripts/auditar_estilo.py` (cuerpo del DOCX).
- Sección o texto suelto: `scripts/medir_ritmo.py --texto seccion.txt`.

`medir_ritmo.py` entrega media, mediana, desviación, rango, banda media (10 a 22
palabras), porcentaje de oraciones cortas y largas, diversidad de arranques, y
las señales que se deben leer antes de tocar el texto:

| Señal de uniformidad | Cómo se reconoce |
|---|---|
| Ritmo plano sin cola larga | rango menor que 18 palabras o desviación menor que 5 |
| Metrónomo de banda media | 55 % o más de oraciones entre 10 y 22 palabras |
| Falta de frases breves | ninguna oración de 6 palabras o menos en 150 |
| Tres o más oraciones seguidas casi iguales | diferencia de 4 palabras o menos entre consecutivas |
| Arranques repetidos | menos del 60 % de primeras palabras distintas |
| Densidad alta de conectores | dos o más conectores de §9 en un párrafo, o tres oraciones seguidas abiertas con conector |
| Cautela repetida | la misma limitación aparece en dos secciones |
| Simetría de plantilla | ítems o párrafos consecutivos con la misma estructura sintáctica |

Revisión cualitativa, no medible por script:

- Párrafos enteros sin una cifra, una fecha, un nombre propio ni un dato
  concreto: comprobar si la afirmación se sostiene o si solo suena bien.
- Tres párrafos seguidos con el mismo cierre valorativo o la misma extensión.

Si el fragmento no muestra ninguna señal, no se reescribe por ritmo: solo se
corrige lo que el autor pidió. Reescribir texto ya variado lo vuelve artificial.

## 5. Reescritura con variación de ritmo

Umbrales del cuerpo del documento, medidos con `scripts/auditar_estilo.py`:

| Indicador | Límite |
|---|---|
| Oración media | ≤ 21 palabras |
| Oraciones ≥ 40 palabras | ≤ 4 % |
| Oraciones ≤ 12 palabras | ≥ 25 % |
| Oración más larga | ≤ 50 palabras |

Técnicas, aplicadas solo donde el diagnóstico marcó el problema:

1. Partir la oración de 40 palabras o más por su frontera natural (causa/efecto,
   condición/resultado), no por la mitad.
2. Intercalar frases de 8 a 12 palabras que aporten el dato, la condición o el
   contraste; nunca frases de relleno.
3. Abrir con el dato y no con la fórmula: "A 55 °C la extracción cayó a 7,02 %"
   antes que "En relación con la temperatura, se observa que…".
4. Alternar párrafos de 2 y de 5 oraciones.
5. Cerrar con una frase breve y concreta, sin coletilla valorativa ni moraleja.
6. Variar la entrada: sujeto técnico, condición, cifra o referencia. No abrir
   tres párrafos seguidos con la misma estructura.
7. Alternar la voz: activa cuando el actor importa ("se evaluó" es impersonal y
   correcto; "el equipo evaluó" cuando consta), pasiva o impersonal cuando el
   objeto es el tema. No forzar una sola voz en todo el capítulo.
8. Máximo dos pasadas de edición. Si a la segunda el texto queda entrecortado o
   telegráfico, se conserva la versión anterior: la legibilidad manda sobre la
   métrica.
9. No introducir recursos tipográficos nuevos: rayas, punto y coma decorativos,
   negritas ni cursivas que el original no tenía.

## 6. Cautelas (hedging)

- Cada limitación se dice **una vez**, en su lugar natural (la sección de
  limitaciones o el párrafo que la necesita). No se repite en resumen,
  metodología, resultados y conclusiones.
- Máximo una cautela por párrafo; si hay dos, se agrupan o se elige la relevante.
- Convertir el matiz en afirmación cuando el dato lo sostiene: "puede no compartir
  la base" → "la base de cálculo no es la misma".
- Se conservan las cautelas que son afirmaciones de método ("la interpretación es
  descriptiva", "el n es desigual", "no se extrapola a otra escala"). La
  incertidumbre real del dato no se disimula para ganar firmeza.
- Acumulación típica que se recorta: `podría`, `puede que`, `parece`,
  `cierto grado`, `relativamente`, `hasta cierto punto`, `en cierta medida`,
  `tiende a`, `resulta probable`, `cabe la posibilidad`, `de algún modo`. Uno por
  sección como máximo; el resto pasa a afirmación directa o se elimina.
- Revisión manual obligada: `parece`, `puede que` y `cierto grado` no están en
  la lista del auditor (`HEDGES`); hay que buscarlos a ojo, el script no los
  cuenta.
- Prohibido encadenar "no es… sino…", "no equivale a", "no reemplaza", "no basta"
  al cierre de párrafos seguidos.
- Nada de diplomacia de dos lados ("ambas opciones tienen mérito y depende del
  caso") cuando el dato permite decidir. Se declara la condición límite concreta.

## 7. Discurso meta: prohibido

El texto hace, no anuncia.

| No escribir | Escribir |
|---|---|
| "La tesis se delimita a los ensayos…" | "El trabajo se limita a los ensayos…" |
| "En este marco, la tesis constituye…" | "Esta tesis funciona como trabajo extendido: añade…" |
| "El objetivo es analizar las condiciones…" | "Conviene no confundir mecanismos. La DSE emplea…" |
| "Se reportarán tanto el n como el promedio" | "Se informan el n y el promedio" |
| "Se conservarán trazabilidad y honestidad" | "La trazabilidad se sostiene haciendo explícitas las inconsistencias" |

Excepciones: las plantillas formales que exige el formato institucional
("Problema general:", "Objetivo general:", "Hipótesis general de trabajo:") y las
decisiones de encuadre que el autor haya fijado.

## 8. Enumeraciones y simetría

- Las listas `(i)`, `(ii)`, `(iii)` en prosa se deshacen: pasan a oraciones con
  verbos conjugados y estructura distinta, no a incisos paralelos.
- Las listas que exige el formato institucional (problemas específicos,
  objetivos, métricas, limitaciones, conclusiones, recomendaciones, pendientes)
  conservan numeración, pero cada ítem se redacta con sintaxis y longitud propias;
  nada de seis ítems con la misma plantilla ("Documentar…", "Verificar…").
- Un ítem de una línea se deja así: no se infla para "dar ritmo".
- No forzar grupos de tres. Si el contenido tiene dos elementos o cinco, se
  escriben dos o cinco; la tríada decorativa ("preciso, reproducible y
  sostenible") se corta salvo que cada término se defina o se mida.
- Se prohíbe la lista de etiqueta en negrita con descripción (`**Ventaja:** …`)
  cuando el contenido es prosa continua; se usa solo si es realmente enumerable.
- Se prohíben las oraciones espejo ("unos miden el agua, otros miden el tiempo")
  y las simetrías antitéticas decorativas: se rompe la simetría gramatical.

## 9. Conectores y patrones de contraste

No usar, o usar una sola vez en todo el documento: `por tanto`, `por ello`,
`en consecuencia`, `sin embargo`, `no obstante`, `asimismo`, `en este sentido`,
`de manera especial`, `de una u otra manera`, `a buen término`, `cabe mencionar`,
`es importante destacar`, `en conclusión`, `en resumen`, `en síntesis`,
`en definitiva`, `no solo… sino también`, `de igual manera`, `por otro lado`,
`en el mundo actual`, `desempeña un papel`, `resulta evidente`, `sin lugar a dudas`.

Sustitutos: yuxtaponer ideas; nombrar el dato ("a 55 °C", "en esa serie");
empezar por el sujeto real; retomar el referente ("ese descenso", "esa serie").

Patrón "X no es Y, sino Z": afirmar directamente o separar en dos oraciones
("La DSE usa solventes inmiscibles. El etanol, en cambio, es miscible"). El
contraste se conserva solo si corrige una confusión real.

Guarda contra la convergencia secundaria: al borrar un conector no se reemplaza
por otro de la misma familia ("en ese sentido", "dicho esto", "ahora bien"). La
transición correcta suele ser ninguna.
- Cobertura parcial del auditor: `asimismo` y `en este sentido` no están en
  `CONECTORES`; la lista normativa es esta sección, no la del script.

## 10. Léxico, nominalización y variación

- Adjetivo solo si mide: "98,80 % de calcio", no "alta remoción de calcio".
- Sin tríadas decorativas ("rápido, eficiente y sostenible") salvo que cada
  término se defina o se mida.
- Fuera el relleno: "de manera desigual", "de forma agregada", "en su totalidad",
  "una serie de", "diversos".
- Verbos concretos: "se evaluó", "se anotó", "se filtró"; no "se procedió a
  realizar la evaluación de".
- Desnominalizar: "la implementación de la etapa de mezcla" → "al mezclar";
  "se realizó la determinación de la densidad" → "se determinó la densidad".
  No encadenar más de dos sustantivos abstractos seguidos.
- Preferir la cópula simple: "constituye", "representa", "se erige como" y
  "desempeña el papel de" se sustituyen por "es" o por el verbo concreto.
- Un solo término canónico por referente. No alternar sinónimos decorativos
  ("concentrado / efluente / corriente de rechazo") para evitar la repetición: en
  texto técnico la repetición exacta es preferible al sinónimo impreciso.
- Cortar la cola de gerundio que solo realza: "…, demostrando así la viabilidad
  del proceso" → se elimina, o se cambia por el dato que la sostiene.

## 11. Cifras y separadores

- Coma decimal en español, texto y tablas: `9,16 %`, `13,31 %`, `91,36°`.
- Miles con espacio cuando corresponde: `47 115,6 mg/L`, `48 000 mg/L`.
- El abstract o resumen en inglés conserva el punto decimal (`9.16%`): es
  correcto ahí.
- No se tocan: DOIs y URL (`10.1039/C1EE01027A`), código OCDE (`2.04.01`),
  patente (`US 8,119,007 B2`), numeración de secciones (`2.2.5`) ni pies de tabla
  (`Tabla 4.`).
- Los residuos de coma flotante de las tablas (`44000.00000000001`) se redondean
  al decimal de la columna y se agrupa el millar; el valor no cambia.

## 12. Parafraseo legítimo

1. Escribir en una línea la idea, con palabras propias.
2. Reordenar la progresión: causa → efecto, dato → interpretación.
3. Cambiar sujeto, voz y estructura sintáctica.
4. Incorporar el dato específico de la fuente (cifra, condición, unidad).
5. Comparar con el original: no deben quedar cadenas de seis o más palabras
   idénticas.

Los términos técnicos no se cambian. Cita textual entre comillas y con
referencia; máximo dos o tres por sección. Prohibido copiar el paper propio
(autoplagio) o cualquier fuente; si hace falta, se cita. No inventar citas, DOIs,
páginas ni resultados.

## 13. Citas y referencias

- **ISO 690, variante autor-fecha** como formato por defecto: citas autor-año en
  el texto ("Castrillón y De Los Ángeles, 2012") y lista final alfabética y sin
  numerar: "APELLIDO, N. Título. En: Revista. Año, vol. X, n.º Y, pp. A–B.
  Disponible en: URL."
- Si la institución exige **IEEE**, se numera por orden de aparición y se cita
  `[n]`; no se mezclan los dos sistemas en el mismo documento.
- Cita de segunda mano solo con "(citado en …)".
- Cada afirmación empírica se rastrea a una tabla, registro o publicación.
- El orden de autores de una cita publicada no se altera, aunque el autor del
  documento figure en ella.

## 14. Verificación post-reescritura

Comparar original y versión nueva antes de dar por cerrada la edición:

1. Inventariar, en el original, todas las cifras, porcentajes, unidades, citas
   (autor y año), DOI/URL, términos técnicos y contenidos entre `[corchetes]`.
2. Correr `scripts/verificar_reescritura.py --original orig.txt --reescrito
   nuevo.txt --terminos "…"` y confirmar que no hay hallazgos.
3. Revisar el sentido: cada oración reescrita debe decir lo mismo que la anterior.
   Si el matiz cambió (posibilidad → certeza, correlación → causa), se revierte.
4. Ejecutar `scripts/auditar_estilo.py` (documento) o `scripts/medir_ritmo.py`
   (sección) y confirmar que no quedan señales de uniformidad.
5. Si la edición se aplicó al documento, `editar_docx.py --dry-run` audita cifra
   por cifra cada par; si aborta, no se guarda nada.
6. Reportar en dos líneas qué se cambió de forma y confirmar que no se movió
   ningún dato.

## 15. Herramientas

Todas son de solo lectura salvo `editar_docx.py`, que escribe con respaldo.
Los scripts que imprimen `≤`, `≥` o `…` reconfiguran su salida a UTF-8: en
consola cp1252 (Windows) no abortan.

1. `scripts/medir_ritmo.py --texto seccion.txt`: diagnóstico de ritmo y
   uniformidad de un texto plano. Acepta `--json`.
2. `scripts/verificar_reescritura.py --original a.txt --reescrito b.txt
   [--terminos "t1,t2"] [--diff informe.md]`: integridad de cifras, citas, DOI,
   URL, términos y corchetes entre dos versiones. Devuelve 1 si hay hallazgos.
3. `scripts/probar_estilo.py`: autoprueba de las dos herramientas.
4. `scripts/detectar_lenguaje_proceso.py [--informe informe.md]`: marca los
   párrafos que hablan de archivos, hojas o pendientes en vez del objeto de
   estudio (solo lectura).
5. `scripts/auditar_estilo.py`: ritmo, cautelas, meta y conectores del DOCX;
   debe salir sin alertas.
6. `scripts/normalizar_decimales.py --dry-run|--aplicar`: coma decimal.
7. `scripts/editar_docx.py --dry-run|--aplicar`: aplica reescrituras con respaldo.
8. `scripts/reescritura_estilo.py`: entradas `(ancla, texto_nuevo)` de párrafo
   completo, auditadas cifra por cifra.
9. `scripts/verificar_paginas.py --pages '1,2'`: render de control tras tocar
   maquetación o preliminares.

## 16. Reglas del proyecto de tesis (solo en este repo)

- Solo ensayos de laboratorio; los ensayos y sus registros son la evidencia
  primaria y la publicación previa de 2024, del mismo equipo, es su referencia:
  se trata como trabajo del propio equipo, nunca como antecedente externo. Si
  los registros y la publicación discrepan, la diferencia se documenta y se
  consulta con el asesor; no se silencia ni se ajusta en silencio. El documento
  no menciona el piloto.
- No mencionar el archivo Excel, sus hojas ni celdas: "registros experimentales",
  "series", "ensayos".
- Terminología fijada por el autor: **"pre-ensayos"** (con guion) solo para las
  corridas preliminares de temperatura y relación 70:30; para 85:15 y 95:5 usar
  **"ensayos de relación 85:15"**, **"ensayos de relación 95:5"** o
  **"ensayos de relación 85:15 y 95:5"**, nunca "serie(s) de relación".
  Usar "comportamiento de filtración" en lugar de "filtrabilidad"
  ("el comportamiento de filtración observado"). Usar "concentración de etanol
  (°GL)" en lugar de "grado alcohólico" o "grados de etanol"; conservar
  "°GL, grados Gay-Lussac" únicamente como definición de la unidad. Evitar
  "especiación individual": usar "concentración de cada analito".
  Para NaOH o Ca(OH)₂ usar
  **"ensayos de alcalinización para la precipitación de sales"** en todo el
  documento, también en encabezados. No reintroducir "ensayos exploratorios",
  "registros exploratorios", "subestudios exploratorios", "subestudios
  alcalinos", "pre-ensayos de alcalinización" ni "Preensayos" sin guion.
  Prohibida cualquier forma del adjetivo "explorator-" (exploratorio,
  exploratoria, exploratorios, exploratorias, exploratory), incluidas "pruebas
  exploratorias"; auditar siempre con la raíz "explorator". El verbo "explorar"
  se conserva donde corresponda.
- La tesis se redacta como trabajo extendido de la publicación de 2024, en voz de
  continuidad; el orden de autores de la cita no se altera.
- El documento no incluye declaraciones sobre herramientas de escritura ni sobre
  cómo se produjo el texto.
- `GUIA_ESTILO.md` manda sobre esta skill dentro del repo; si cambian los
  umbrales, se actualizan los dos.

## 17. Checklist antes de entregar

- [ ] ¿Pasó el diagnóstico de §4 y solo se reescribió lo marcado?
- [ ] `auditar_estilo.py` sin alertas.
- [ ] Ninguna cautela repetida entre secciones; una por párrafo como máximo.
- [ ] Sin "La tesis se delimita", "El objetivo es", "Se reportarán".
- [ ] Sin listas `(i)/(ii)/(iii)` en prosa ni tríadas decorativas.
- [ ] Cifras con coma decimal; DOIs, URL y `2.04.01` intactos.
- [ ] Sin ninguna forma de «explorator-»: «pre-ensayos» solo para temperatura
      y relación; «ensayos de alcalinización para la precipitación de sales»
      para NaOH/Ca(OH)₂.
- [ ] `verificar_reescritura.py` sin hallazgos: ni una cifra o cita perdida, ni
      una añadida.
- [ ] Citas y referencias sin cambios.
- [ ] ¿Algún párrafo repite el paper propio? Parafrasear o citar.
- [ ] Carátula completa en la página 1 y página de respeto en la 2.
- [ ] Ninguna mención al Excel ni al piloto.
