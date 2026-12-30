# Guía de estilo del borrador (español latino)

Documento normativo para el autor y para cualquier agente que redacte, reescriba
o revise el borrador. Recoge las reglas aplicadas en la edición de estilo de
diciembre de 2026 y las decisiones que **no deben revertirse** sin pedido
explícito del autor.

Complementa a `AGENTS.md` (flujo del DOCX) y a la skill
`.agents/skills/tesis-escritura/SKILL.md`.

---

## 1. Regla de oro: se cambia la forma, no el fondo

Se puede reescribir cualquier oración. **No se puede** alterar:

- cifras, porcentajes, unidades, rangos y redondeos ya verificados;
- citas, autores, años, títulos, DOIs y URLs;
- términos técnicos (DSE, TSSE, SDFC, %Psalt, RO1, °GL, mS/cm, CE, TDS, TOC);
- nombres propios, instituciones y marcas de equipo (VELP JLT4, Vigreux);
- citas textuales entrecomilladas;
- el contenido de los corchetes `[…]` (son pendientes del autor);
- el significado exacto de cada afirmación, incluidas sus limitaciones reales.

Si al reescribir una frase hay duda sobre si cambia el significado, no se toca.
Estas reglas buscan prosa académica variada y honesta; no autorizan a cambiar el
sentido de una afirmación para ganar fluidez.

## 2. Cautelas: presupuesto y concentración

Problema corregido: la misma advertencia repetida en resumen, metodología,
resultados, discusión y conclusiones.

Reglas:

1. **Una limitación se dice una vez, en su lugar natural** (§6.6 Limitaciones o
   el párrafo que la necesita). No se repite en cada sección.
2. **Máximo una cautela por párrafo**; si hay dos, se agrupan o se elige la
   relevante.
3. Convertir el matiz en afirmación cuando el dato lo sostiene:
   `puede no compartir la base` → `la base de cálculo no es la misma`.
4. Prohibido el encadenado «no es… sino…», «no equivale a», «no reemplaza»,
   «no basta» al cierre de párrafos consecutivos.
5. Se conservan las cautelas que son **afirmaciones de método**, no de relleno:
   «la interpretación es descriptiva», «no se extrapola a otra escala»,
   «el n es desigual».

Antes → después (casos reales):

| Antes | Después |
|---|---|
| «…deben interpretarse con las diferencias de procedimiento y base de cálculo documentadas.» | «…arrastran diferencias de procedimiento y de base de cálculo.» |
| «No se debe usar el promedio de la serie 85:15 de destilación simple como si fuera el resultado publicado 13.31%.» | «El promedio de la serie 85:15 de destilación simple (12.54%) no es ese resultado publicado y no debe presentarse como tal.» (una sola vez, en 5.2) |
| «Al ser una sola corrida… no se combinan con las condiciones Ca(OH)₂ ni con la serie…» | «Una sola corrida, sin control pareado ni réplicas independientes documentadas, describe una observación.» |

## 3. Discurso meta: prohibido

El texto no habla de sí mismo ni anuncia lo que hará: lo hace.

| No escribir | Escribir |
|---|---|
| «La tesis se delimita a los ensayos de laboratorio» | «El trabajo se limita a los ensayos de laboratorio» (o directamente el contenido) |
| «En este marco, la tesis constituye el trabajo extendido…» | «Respecto de la publicación de 2024, esta tesis funciona como trabajo extendido: añade…» |
| «El objetivo es analizar las condiciones…» | «Conviene no confundir mecanismos. La DSE emplea…» |
| «Se reportarán tanto el n como el promedio publicado» | «Se informan el n y el promedio publicado» |
| «Se conservarán trazabilidad y honestidad científica» | «La trazabilidad se sostiene haciendo explícitas las inconsistencias» |

Excepciones legítimas: los enunciados formales del Anexo 05 («Objetivo
general:», «Hipótesis general de trabajo:», «Problema general:») y la mención
al trabajo extendido, que es una decisión de encuadre del proyecto
(`AGENTS.md` §2.3).

## 4. Enumeraciones

- Las listas `(i)`, `(ii)`, `(iii)` en prosa **se deshacen**: pasan a oraciones
  con verbos conjugados y estructuras distintas, no a tres incisos paralelos.
  Ejemplo: el antiguo párrafo de delimitación pasó a «Primero se exploró la
  temperatura… Vienen después la destilación fraccionada…».
- Las listas que exige el formato institucional, Anexo 05 (problemas
  específicos, objetivos, métricas, limitaciones, conclusiones, recomendaciones,
  pendientes), **se conservan numeradas**, pero se varía el arranque y la
  longitud de cada ítem: nada de seis ítems con la misma plantilla
  («Documentar…», «Verificar…»).
- Un ítem de una sola línea se deja como está: no se infla para «dar ritmo».

## 5. Ritmo

Objetivos medibles con `scripts/auditar_estilo.py` (cuerpo del documento):

| Indicador | Umbral | Estado actual |
|---|---|---|
| Oración media | ≤ 21 palabras | 18,1 |
| Oraciones ≥ 40 palabras | ≤ 4 % | 1,6 % |
| Oraciones ≤ 12 palabras | ≥ 25 % | 33,8 % |
| Oración más larga | ≤ 50 palabras | 47 |

Técnicas:

1. Partir la oración de 40–78 palabras en dos o tres.
2. Intercalar frases cortas de 8 a 12 palabras entre las largas.
3. Abrir un párrafo con el dato, no con la fórmula («A 20 °C se anotó pasaje de
   cristales…»).
4. Alternar párrafos de 2 y de 5 oraciones; no todos de cuatro.
5. Cerrar con una frase breve y concreta, sin coletilla valorativa.

### 5.1 Uniformidad de sección

Para una sección suelta, `scripts/medir_ritmo.py --texto seccion.txt` mide la
variación dentro del fragmento. Se marca el texto cuando aparezca cualquiera de
estas señales:

| Señal | Umbral |
|---|---|
| Rango de longitud (máx − mín) | ≥ 18 palabras |
| Desviación estándar | ≥ 5 palabras |
| Oraciones en banda media (10–22 palabras) | < 55 % |
| Frases de 6 palabras o menos en 150 | al menos una |
| Arranques distintos | ≥ 60 % |
| Tramos de tres oraciones casi iguales | diferencia > 4 palabras |

Máximo dos pasadas de edición: si la segunda deja el texto entrecortado, se
conserva la versión anterior. La legibilidad manda sobre la métrica.

## 6. Conectores y fórmulas: lista negra

No usar (o usar una sola vez en todo el documento):

`por tanto`, `por ello`, `en consecuencia`, `sin embargo`, `no obstante`,
`asimismo`, `en este sentido`, `de manera especial`, `de una u otra manera`,
`a buen término`, `cabe mencionar`, `es importante destacar`, `en conclusión`,
`en resumen`, `en síntesis`, `en definitiva`, `no solo… sino también`,
`de igual manera`, `por otro lado`, `en el mundo actual`, `desempeña un papel`,
`resulta evidente`, `sin lugar a dudas`.

Sustitutos: yuxtaponer las ideas; nombrar el dato; usar un adverbio específico
(«a 55 °C», «en esa serie», «con ese n»); empezar por el sujeto real.

## 7. Patrón «X no es Y, sino Z»

Se corrigió su repetición. Alternativas:

- afirmar directamente: «Los sistemas miscibles se distinguen de los solventes
  direccionales no miscibles»;
- separar en dos oraciones: «La DSE usa solventes inmiscibles. El etanol, en
  cambio, es miscible»;
- empezar por lo que la cosa es, no por lo que no es.

## 8. Léxico

- Adjetivo solo si mide: «98,80 % de calcio», no «alta remoción de calcio».
- Sin tríadas decorativas («rápido, eficiente y sostenible») salvo que cada
  término se defina o se mida.
- Fuera el relleno: «de manera desigual», «de forma agregada», «en su
  totalidad», «una serie de», «diversos», «Cabe destacar».
- Verbos concretos: «se evaluó», «se anotó», «se filtró», no «se procedió a
  realizar la evaluación de».
- **«Pre-ensayos»** (con guion) nombra las corridas preliminares de temperatura
  y relación (70:30). Para 85:15 y 95:5 usar **«ensayos de relación 85:15»**,
  **«ensayos de relación 95:5»** o **«ensayos de relación 85:15 y 95:5»**, sin
  «serie(s) de relación». Usar **«comportamiento de filtración»** en lugar de
  «filtrabilidad» (concordancia: «el comportamiento de filtración observado»).
  Usar **«concentración de etanol (°GL)»** en lugar de «grado alcohólico» o
  «grados de etanol»; «°GL, grados Gay-Lussac» queda solo como definición de
  la unidad. Evitar «especiación individual»: usar **«concentración de cada
  analito»** frente a las medidas agregadas (CE, TDS). Para NaOH y Ca(OH)₂ usar **«ensayos de alcalinización
  para la precipitación de sales»**, también en los encabezados. No usar «ensayos
  exploratorios», «registros exploratorios», «subestudios exploratorios»,
  «subestudios alcalinos» ni «pre-ensayos de alcalinización»; «Preensayos» sin
  guion tampoco. Prohibida cualquier forma de «explorator-» (*exploratorio*,
  *exploratoria*, *exploratorios*, *exploratorias*, *exploratory*), incluidas
  «pruebas exploratorias»; audit con la raíz `explorator`. El verbo «explorar»
  no se toca.

## 9. Cifras y separadores

- **Coma decimal** en español, en texto y tablas: `9,16 %`, `13,31 %`, `91,36°`.
- **Miles con espacio** cuando el número lo amerita: `47 115,6 mg/L`,
  `48 000 mg/L`.
- **El abstract en inglés conserva el punto decimal** (`9.16%`): es lo correcto
  en inglés. No «corregirlo».
- No se tocan: DOIs y URLs (`10.1039/C1EE01027A`), código OCDE (`2.04.01`),
  número de patente (`US 8,119,007 B2`), numeración de secciones (`2.2.5`) ni
  pies de tabla (`Tabla 4.`). La herramienta ya los protege.
- Los residuos de coma flotante de las tablas (`44000.00000000001`) se redondean
  al decimal que use la columna y se agrupa el millar; el valor no cambia. Ese
  ajuste se hace con pares explícitos en `PAIRS` y se documenta.
- Herramienta: `python scripts/normalizar_decimales.py --dry-run|--aplicar`.

## 10. Voz y bloques de autor

- Impersonal o tercera persona: «se evaluó», «los registros consignan».
- **Dedicatoria y agradecimiento no se reescriben**: son voz del autor y están
  aprobados (`AGENTS.md` §2.8). Solo se corrigen fórmulas vacías si el autor lo
  pide.
- El agradecimiento no se amplía con contexto de mina ni de laboratorio.

## 11. Flujo de trabajo

**Normativa de formato:** se aplica únicamente la Directiva N.° 004-2022-R (Anexo 1
carátula, Anexo 2 estructura del proyecto; Anexo 5 para el informe final). Ver `AGENTS.md` §7.

1. Editar el DOCX existente, nunca regenerarlo:
   `python scripts/editar_docx.py --dry-run` y luego `--aplicar` (respaldo
   automático en `extracciones/`).
2. Las reescrituras de párrafo completo van en `REWRITES` de
   `scripts/reescritura_estilo.py`, como `(ancla, texto_nuevo)`. El ancla debe
   identificar un solo párrafo o el script aborta sin guardar.
3. Cada entrada se audita: `auditar_numeros` verifica que toda cifra del original
   siga presente.
4. Comparación de versiones:
   `python scripts/verificar_reescritura.py --original orig.txt --reescrito nuevo.txt --terminos "%Psalt,°GL,TDS"`
   confirma que no se perdieron cifras, citas, DOI, URL, términos ni pendientes
   entre corchetes.
5. Verificar estilo: `python scripts/auditar_estilo.py` (documento) o
   `python scripts/medir_ritmo.py --texto seccion.txt` (sección).
   `python scripts/detectar_lenguaje_proceso.py --informe informe.md` marca los
   párrafos que hablan de archivos o de confirmaciones pendientes; esas
   preguntas se trasladan a `PENDIENTES_AUTOR.md`, no al texto de la tesis.
6. Si se tocó maquetación o preliminares:
   `python scripts/verificar_paginas.py --pages '1,2'` y revisar las imágenes.
   Los PNG van a `%TEMP%\tesis-render` (nunca al repo), se reemplazan en cada
   corrida y se borran con `--limpiar`.
7. El editor es idempotente: volver a correrlo no duplica ni rompe nada.

## 12. Checklist antes de entregar

- [ ] `auditar_estilo.py` sin alertas.
- [ ] `detectar_lenguaje_proceso.py` sin marcas nuevas (o con las preguntas ya
      trasladadas a `PENDIENTES_AUTOR.md`).
- [ ] `verificar_reescritura.py` sin hallazgos (cifras, citas, DOI, términos).
- [ ] Ninguna cautela nueva repetida entre secciones.
- [ ] Sin «La tesis se delimita», «El objetivo es», «Se reportarán».
- [ ] Sin listas `(i)/(ii)/(iii)` en prosa.
- [ ] Sin tríadas decorativas ni oraciones espejo.
- [ ] Sin ninguna forma de «explorator-» ni «subestudios alcalinos»:
      «pre-ensayos» solo para temperatura y relación; «ensayos de
      alcalinización para la precipitación de sales» para NaOH/Ca(OH)₂.
- [ ] Cifras con coma decimal; DOIs, URLs y `2.04.01` intactos.
- [ ] Citas y referencias sin cambios.
- [ ] Carátula completa en la página 1 y página de respeto en la 2.
- [ ] Ninguna mención al Excel ni al piloto.

## 13. Registro de la pasada (diciembre de 2026)

- Reescritura de estilo: 100 párrafos (de 249 totales); tablas y referencias
  intactas.
- Decimales: 127 bloques normalizados a coma; 9 celdas de TDS de la tabla de
  Ca(OH)₂ con redondeo a un decimal.
- Métricas (mismo auditor, cuerpo del documento):

| Indicador | Antes | Después |
|---|---|---|
| Palabras | 5 748 | 5 622 |
| Oraciones | 260 | 292 |
| Oración media | 22,1 | 19,3 |
| Máximo | 78 | 47 |
| ≤ 12 palabras | 20,4 % | 26,7 % |
| ≥ 40 palabras | 6,9 % | 2,4 % |
| Cautelas | 49 | 17 |
| Discurso meta | 10 | 0 |
| Conectores | 4 | 0 |
| Listas (i)/(ii) | 3 | 0 |

**No revertir** sin pedido del autor: la coma decimal, la desaparición del
discurso meta, la consolidación de limitaciones en §6.6 y la separación entre
los ensayos de relación 85:15 de destilación simple y el resumen de ciclos.

## 14. Registro de herramientas (diciembre de 2026)

- Guía de estilo en «español latino» y sin referencias cerradas a la institución.
- Herramientas nuevas: `medir_ritmo.py` (§5.1), `verificar_reescritura.py`,
  `probar_estilo.py` y `estilo_listas.py`; `auditar_estilo.py` usa las listas
  compartidas y conserva sus umbrales.
- El texto del documento no cambió: la pasada fue de reglas y herramientas.
- `verificar_paginas.py` renderiza en `%TEMP%\tesis-render`: ya no deja carpetas
  `.dsh-office-*` en el repo. Cada corrida reemplaza los PNG; `--limpiar` los
  elimina.
