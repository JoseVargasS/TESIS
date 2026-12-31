# AGENTS.md — Tesis UNAC: Desalinización de concentrado RO con etanol (laboratorio)

Guía de arranque rápido para agentes. Léela completa antes de tocar nada: resume
todo lo que se tardó varias sesiones en auditar, para que NO tengas que releer
los PDF ni re-extraer el Excel desde cero.

---

## 1. Qué es este repo

Borrador de tesis de pregrado (título profesional de Ingeniero Químico, UNAC –
Facultad de Ingeniería Química) sobre **desalinización de concentrado de ósmosis
inversa (RO1) mediante etanol a escala de LABORATORIO**. **El DOCX es la fuente
de verdad**: el autor lo edita en Word y cualquier cambio se aplica con
`scripts/editar_docx.py` sobre el documento existente. NUNCA se reconstruye
(regenerarlo borra las ediciones del autor).

- **Entregable:** `Borrador_tesis_laboratorio_UNAC.docx` (raíz).
- **Guía de estilo (obligatoria al redactar):** `GUIA_ESTILO.md`.
- **Editor (usar este):** `scripts/editar_docx.py` (edición quirúrgica + respaldo).
- **Generador inicial (NO usar):** `scripts/rewrite_lab_thesis.py` — bloqueado por
  guarda; solo corre con `--reconstruir` y advierte que pierde las ediciones.
- **Idioma del documento:** español (resumen + abstract en inglés).

## 2. Decisiones YA tomadas — no reabrirlas sin pedido explícito del autor

1. **Alcance: SOLO ensayos de laboratorio.** Las pestañas de piloto
   (`Piloto 7030`, `Piloto 6040`, `CuadroPiloto`, `Piloto 7030 frio`,
   `CuadroPiloto S.Ext`) están EXCLUIDAS de datos, resultados, hipótesis y
   conclusiones. **En el documento no se menciona el piloto** (ni siquiera para
   excluirlo): la tesis solo describe los ensayos de laboratorio.
2. **Los ensayos de laboratorio son la evidencia primaria.** Los registros
   experimentales del proyecto y la publicación previa describen el mismo
   programa; cuando discrepan (p. ej., rótulo 50 °C en las hojas vs 55 °C
   publicado), no se silencia la diferencia ni se ajusta un registro en
   silencio: se documenta con una nota breve y se consulta con el asesor qué
   versión va en cada tabla. Las fuentes de las tablas propias dicen "Fuente:
   elaboración propia."
3. **Autoría y evidencia: el trabajo es del autor.** El programa experimental y
   los registros del libro de cálculo (`fuentes/datos/ETANOL-CCRO1-TESIS.xlsx`) son
   propios, y la publicación previa es del equipo: el tesista es coautor de
   Vásquez Salazar et al. (2024) y su nombre completo figura en la entrada de la
   bibliografía. La tesis es un **trabajo extendido** sobre esos datos y esa
   publicación, no material de terceros: voz de continuidad ("nuestra publicación
   previa (Vásquez Salazar et al., 2024)…"), auto-citado explícito, y NO tratar el
   paper como antecedente externo.
4. **Orden de autores en citas: NO se altera.** Se cita "Vásquez Salazar et al.,
   2024" porque ese es el orden publicado; el nombre del tesista figura completo
   en la entrada de la bibliografía.
5. **Estilo de citación adoptado:** **ISO 690, variante autor-fecha** (una de las
   dos que la Directiva 004 exige para ingeniería; APA/Vancouver quedan solo para
   ciencias empresariales y de la salud). Citas autor-año en el texto
   ("Castrillón y De Los Ángeles, 2012") y lista final **alfabética y sin
   numerar**, con formato ISO: "APELLIDO, N. Título. En: Revista. Año, vol. X,
   n.º Y, pp. A–B. Disponible en: URL." Si la Facultad exige IEEE, la
   alternativa es numerar por orden de aparición y citar [n].
6. **Voz:** académica impersonal/técnica en tercera persona; prohibido inventar
   fechas, lugares, calibraciones, medidas de seguridad, permisos o análisis
   estadísticos no acreditados en las fuentes. Lo pendiente va entre [corchetes].
7. **Tratamiento estadístico:** solo descriptivo. No hay réplicas
   independientes balanceadas ni aleatorización documentadas: nada de ANOVA,
   pruebas de significancia ni atribuciones causales.
8. **Carátula y preliminares:** la carátula lleva el escudo UNAC
   (`assets/escudo_unac.jpeg`, extraído del DOCX modelo del tomate, como en esa
   carátula). El documento **NO lleva cabecera** (se eliminó la marca de
   borrador). Dedicatoria y agradecimiento ya están redactados y aprobados por
   el autor: el agradecimiento nombra a Edgar Vásquez por materiales, reactivos
   y gestión, y **no debe ampliarse con menciones a la mina ni al contexto
   laboral** (pedido expreso del autor).
9. **Sin referencias al Excel en el texto.** El libro de cálculo fue solo una
   herramienta interna para ordenar y registrar datos: el documento NO cita su
   nombre, hojas, pestañas ni celdas. Se habla de "registros experimentales",
   "series" y "ensayos". No reintroducir esas referencias.
10. **Estilo ya corregido (dic. 2026): no revertir.** El documento pasó por una
    edición de forma (100 párrafos) y una normalización de decimales (coma en
    español, tablas incluidas). Ver `GUIA_ESTILO.md` y §12. No devolver el
    discurso meta ("La tesis se delimita", "El objetivo es", "Se reportarán"),
    las listas "(i)/(ii)/(iii)" en prosa, las cautelas repetidas ni el punto
    decimal. El abstract en inglés conserva el punto: es correcto ahí.
11. **Terminología fijada (dic. 2026).** «pre-ensayos» (con guion) nombra solo
    las corridas preliminares de temperatura y relación 70:30; el autor lo
    escribió así en la página 4. Para 85:15 y 95:5 usar **«ensayos de relación
    85:15»**, **«ensayos de relación 95:5»** o **«ensayos de relación 85:15 y
    95:5»**, sin «serie(s) de relación». Usar **«comportamiento de filtración»**
    en lugar de «filtrabilidad» (concordancia: «el comportamiento de filtración
    observado»). Usar **«concentración de etanol (°GL)»** en lugar
    de «grado alcohólico», «grados de etanol» o «grado Gay-Lussac alcohólico»
    (se conserva «°GL, grados Gay-Lussac» solo como definición de la unidad).
    Evitar «especiación individual»: usar **«concentración de cada analito»**
    para lo que no reemplazan CE ni TDS.
    Para las corridas con NaOH o Ca(OH)₂ usar
    **«ensayos de alcalinización para la precipitación de sales»** en toda la
    tesis, incluidos los encabezados. No reintroducir «ensayos exploratorios»,
    «registros exploratorios», «subestudios exploratorios», «subestudios
    alcalinos», «pre-ensayos de alcalinización» ni «Preensayos» sin guion.
    Prohibida **cualquier forma del adjetivo «explorator-»** (exploratorio,
    exploratoria, exploratorios, exploratorias, *exploratory*), incluidas
    «pruebas exploratorias». Verificar siempre con la raíz `explorator`, no
    solo con el masculino. El verbo «explorar» y «exploración de temperatura»
    siguen siendo válidos.
12. **Normativa aplicable (dic. 2026).** Se aplica únicamente la
    **Directiva N.° 004-2022-R** (RR N.° 319-2022-R, 22/04/2022), vigente para
    el proyecto e informe final de investigación. La carátula y la estructura
    siguen el Anexo 1 y el Anexo 2 de la 004. La 004 no incluye «Página del
    título» ni «Esquema tentativo de la tesis»; en su lugar el proyecto incluye
    «Información básica» y «Propuesta de instrumentos de recolección de datos».
    Ver §7.

## 3. Mapa del repo

```
TESIS/
├── AGENTS.md                          ← este archivo
├── .gitignore                         ← excluye respaldos del DOCX y render temporal
├── .agents/skills/academic-writing/   ← skill académica del repo (se comparte por git)
├── .agents/skills/tesis-escritura/    ← skill propia de redacción/parafraseo (sin scripts)
├── skills-lock.json                   ← versión fijada de la skill (commit + hash)
├── Borrador_tesis_laboratorio_UNAC.docx  ← entregable (FUENTE DE VERDAD: editable)
├── GUIA_ESTILO.md                     ← reglas de redacción vigentes (§12) y registro de cambios
├── Proyecto_de_Tesis.docx             ← proyecto de tesis (independiente del borrador; generado por scripts/generar_proyecto_tesis.py)
├── assets/escudo_unac.jpeg            ← escudo UNAC de la carátula (extraído del DOCX modelo del tomate)
├── fuentes/
│   ├── paper/                         ← paper del equipo (2024, DWT 317:100208)
│   ├── datos/ETANOL-CCRO1-TESIS.xlsx  ← libro de trabajo vigente (14 hojas, sin macros; el maestro original de 30 hojas con macros quedó en respaldo externo del autor)
│   ├── normativa/                     ← Directiva 004 (RR 319-22-R) + RCU 142-2026-CU (líneas)
│   ├── teoria/                        ← 6 PDF de DSE/TSSE/solventes (ver §6)
│   └── formato_referencia/            ← tesis UNAC FIQ 2018 (modelo de citación) y
│                                         "MODELOO TESIS UNACC ABONO TOMATE.docx"
│                                         (otro modelo UNAC añadido por el autor; revisar
│                                         su uso exacto con él antes de citarlo)
├── extracciones/                      ← texto plano ya extraído (no re-extraer)
│   ├── paper_extract.txt              ← texto completo del paper
│   ├── <nombre_del_pdf>.txt (×7)      ← extracciones de los PDF de fuentes/teoria,
│   │                                     fuentes/paper y el libro de Sengupta
│   ├── directiva_web.txt / .pdf       ← Directiva 004 (texto)
│   ├── lineas_web.txt / .pdf          ← RCU 142-2026-CU (texto)
│   ├── tesis_referencia.txt           ← tesis modelo 2018 (texto)
│   ├── lab_sections.txt               ← extracto de pestañas de laboratorio
│   ├── lab_additional_review.txt      ← extracto NaOH + cal
│   ├── tesis_tomate_texto.txt         ← texto del DOCX modelo del tomate
│   ├── imagenes_tomate/               ← imágenes extraídas del DOCX modelo (incluye el escudo origen)
│   └── data_review.txt                ← extracto antiguo INCLUYE piloto (fuera de alcance)
└── scripts/
    ├── editar_docx.py                 ← EDITOR del DOCX (flujo actual: --dry-run / --aplicar)
    ├── generar_proyecto_tesis.py      ← genera Proyecto_de_Tesis.docx (Directiva 004; estilos del borrador)
    ├── reescritura_estilo.py          ← entradas de edición de estilo (ancla → texto nuevo)
    ├── normalizar_decimales.py        ← unifica el separador decimal (coma) y el espacio antes de «%»
    ├── auditar_estilo.py              ← mide ritmo, cautelas, meta y conectores (solo lectura)
    ├── medir_ritmo.py                 ← diagnóstico de ritmo y uniformidad de una sección (solo lectura)
    ├── detectar_lenguaje_proceso.py   ← marca párrafos que hablan de archivos o de pendientes (solo lectura)
    ├── verificar_reescritura.py       ← integridad de cifras, citas y términos entre dos versiones
    ├── probar_estilo.py               ← autoprueba de medir_ritmo, verificar_reescritura y del detector
    ├── estilo_listas.py               ← listas y umbrales compartidos por los auditores
    ├── verificar_paginas.py           ← render de control (paginación de carátula/preliminares; PNG en %TEMP%)
    ├── renumerar_listas.py            ← reinicia la numeración de cada lista en 1 (ISO/estilo)
    ├── fix_fonts.py                   ← fija Arial explícito donde había fuentes de tema (Calibri)
    ├── rewrite_lab_thesis.py          ← generador inicial (BLOQUEADO; solo con --reconstruir)
    ├── inspeccionar_docx.py           ← lista párrafos/menciones para auditar
    ├── comparar_estado.py             ← diff DOCX actual vs generador (diagnóstico)
    ├── analizar_modelos_docx.py       ← análisis del DOCX modelo del tomate (estructura/imágenes)
    └── legacy/                        ← scripts descontinuados (no usar)
```

## 4. Cómo modificar el DOCX (flujo obligatorio)

El DOCX es la fuente de verdad e incluye las ediciones del autor (por ejemplo,
el año 2027 en la carátula y ajustes de espaciado). **Nunca regenerar.** Los
cambios se definen como pares (texto viejo → texto nuevo) en `PAIRS` de
`scripts/editar_docx.py` y se aplican desde la raíz del repo:

```powershell
& 'C:\Users\JoseV\.dsh\dsh-runtimes\dsh-primary-runtime\dependencies\python\python.exe' 'scripts\editar_docx.py' --dry-run   # muestra qué cambiaría, no escribe
& 'C:\Users\JoseV\.dsh\dsh-runtimes\dsh-primary-runtime\dependencies\python\python.exe' 'scripts\editar_docx.py' --aplicar   # respaldo + guarda
```

- `--aplicar` copia el DOCX a `extracciones/backup_docx_<fecha>.docx` antes de
  tocar nada y guarda en el mismo archivo (preserva estilos, escudo y tablas).
  Los respaldos están en `.gitignore` (se conserva solo el último); el versionado
  real es el commit del DOCX.
- **Reescritura de párrafos completos (estilo):** las entradas van en
  `REWRITES` de `scripts/reescritura_estilo.py` como `(ancla, texto_nuevo)`;
  `editar_docx.py` las aplica antes de `PAIRS`. El ancla debe identificar **un
  solo** párrafo: si coincide con ninguno o con varios, el script aborta sin
  guardar. Cada entrada se audita con `auditar_numeros` (toda cifra del original
  debe seguir en el texto nuevo) y `set_text_keep_font_label` conserva negritas
  de etiqueta tipo "Término: resto". No editar tablas ni referencias desde ahí.
- **Separador decimal:** el documento usa coma en español, tablas incluidas; el
  abstract en inglés conserva el punto (es lo correcto en inglés). Para
  reaplicarlo: `python scripts/normalizar_decimales.py --dry-run|--aplicar`. No
  toca DOIs ni URL, numeración de secciones ("2.2.5"), "Tabla 4." ni el código
  OCDE "2.04.01".
- Si Word tiene el archivo abierto, el guardado falla con `PermissionError`: el
  script guarda `_v2` como respaldo; pedir al autor que cierre Word y reintentar.
- `scripts/rewrite_lab_thesis.py` está **bloqueado por guarda**: solo corre con
  `--reconstruir`, advierte que pierde las ediciones del autor y no debe usarse.

### 4.1 Verificación de paginación (obligatoria tras editar preliminares)

Hay bloques que deben quedar **completos en una misma hoja**: la carátula
(instituciones, escudo, título, autores, asesor, línea, CALLAO y año), la página
de respeto, la dedicatoria/agradecimiento y la hoja de jurado. Insertar o quitar
párrafos empuja el contenido: si la carátula se parte, es un error de maquetación.

Después de **cualquier** edición en esas páginas, renderizar y revisar:

```powershell
& 'C:\Users\JoseV\.dsh\dsh-runtimes\dsh-primary-runtime\dependencies\python\python.exe' 'scripts\verificar_paginas.py' --pages '1,2'
```

- Leer las imágenes: la página 1 debe contener **toda** la carátula; la 2, la
  página de respeto.
- Las imágenes se escriben en `%TEMP%\tesis-render`, **nunca en el repo**. Se
  reemplazan en cada corrida (no se acumulan) y quedan en disco para revisarlas;
  `verificar_paginas.py --limpiar` las borra de inmediato.
- Si algo se desbordó: **compensar** quitando párrafos vacíos o ajustando el
  espaciado, volver a renderizar y recién entonces entregar.
- **Nunca entregar un documento cuya carátula esté partida.**

## 5. Números ya verificados (usar tal cual, no re-auditar)

**Serie principal (sin alcalinización):**

| Serie | Resultado | Fuente |
|---|---|---|
| 70:30 a 20/40/55 °C | %Psalt 9.16% / 7.81% / 7.02% (n=1/7/6) | CCR70 filas PROM; = Tabla 2 del paper |
| 85:15 simple, 50 °C | 12.54% (9 ensayos, DE 0.58) | CCR85 fila PROM |
| 95:5 simple, 50 °C | 13.47% (5 celdas numéricas) | CCR95 fila PROM |
| Ciclos 85:15 fraccionada | %Psalt 13.31 / 12.51 / 12.44; °GL 91.36 / 90.88 / 90.39 (virgen 96°GL = ciclo 0) | CuadrosCC filas 11–13; = Tablas 5–6 del paper |
| 8515 1raD detalle | 16 filas de ensayo, 10 celdas numéricas de %Psalt; media 13.31%, DE 0.68 | hoja 8515 1raD |

**Ensayos de alcalinización de laboratorio (SIEMPRE separados de la serie principal):**

| Ensayo de alcalinización | Datos clave | Fuente |
|---|---|---|
| Ca(OH)₂ (CuadroL.Cal) — único ensayo de alcalinización que se reportará | % sal extraída 8.88–28.14% según ratio (85:15, 70:30, 50:50) y pH nominal 8.5/10/12; CE producto ~29.3–34.2 mS/cm; pH producto 8.26–12.11 | CuadroL.Cal fila 20 |

> NaOH: hubo una corrida exploratoria con soda cáustica (85:15; 15.31 %Psalt, pH concentrado 11.85, CE producto 25.6 mS/cm, TDS 48000, B 200 ppm, alcohol producto 8.1 °GL; hoja EnsayoNaOH fila 40 del libro maestro retirado). El autor decidió NO reportar NaOH y retiró esa hoja del libro de trabajo vigente; el registro queda en el respaldo externo y en el historial git.

**Producto y remociones (citados del paper):**

- Producto (paper Tabla 8): TDS 24 484–26 411 mg/L; reducción 43.94–48.03%;
  B 481.8–494.0 mg/L; TOC < 1 mg/L; ciclo 1: pH 8.12, CE 31 600 µS/cm.
- Remociones SED (paper Tabla 9): TDS 46.04; Ca 98.80; SO₄ 92.99; As 97.32;
  Mn 95.58; Mg 30.71; Cl 13.01; Na 25.56; K 15.41; Fe 4.67; Li 8.16; B 11.03 (%).
- Feed (paper Tabla 1): TDS 47 115.6 mg/L; CE 55 800 µS/cm; pH 7.10.

## 6. Libro de datos y pestañas vigentes

El libro de trabajo que se usa es `fuentes/datos/ETANOL-CCRO1-TESIS.xlsx`
(sin macros, 14 hojas visibles). El libro maestro anterior, con macros y 30
hojas, se retiró de la carpeta de trabajo por decisión del autor; su contenido
completo y las hojas que se quitaron quedan en el respaldo externo del autor y
en el historial git.

**Hojas vigentes (14):**
- Serie principal, destilación simple y ciclos (paper): CCR70, CCR85, CCR95,
  CuadrosDSimple, GráficasCC, CuadrosCC, 8515 1raD, 8515 2daD, 8515 3raD.
- Ensayos de alcalinización con lechada de cal Ca(OH)₂, siempre separados de la serie principal:
  8515 L.Cal, 7030 L.Cal, 5050 L.Cal, CuadroL.Cal.
- Equipos (materiales y equipo del ensayo): Equipos.

**Hojas retiradas del xlsx de trabajo** (su registro sigue en el respaldo
externo y en el historial git); reglas de alcance que se mantienen para la tesis:
- Piloto (Piloto 7030, Piloto 6040, CuadroPiloto, Piloto 7030 frio, CuadroPiloto
  S.Ext): datos EXCLUIDOS de la tesis; no usar ni mencionar en el DOCX (§2.1).
- Agua salada cruda (ASCR85 01/02/03.1D/03.2D/03.3D, CuadrosASC): no es el
  concentrado RO1; no entra al paper ni a la tesis.
- NaOH (EnsayoNaOH): el autor reporta solo cal como ensayo de alcalinización; no se
  usará NaOH (§5).
- Soporte de cálculo no citado como resultado (Redestilación, E.Térm.,
  DensidadEtanol, GLussac-T): fuera del xlsx; si se necesitan, en el respaldo.

**Quirks conocidos del libro/paper:**
- Auditar fórmulas antes de citar cualquier celda; el libro puede arrastrar
  errores de cálculo heredados (en el maestro había `#DIV/0!` en las hojas de
  piloto, ya retiradas del trabajo).
- Volúmenes: 800 mL premezcla vs 750 mL tras mezcla (contracción); no
  equipararlos.
- Filtros 0.45 µm y 1.0 µm según hoja; no mezclar ensayos con filtros distintos.
- Erratum del paper: "95:15" en el texto con volúmenes 760:40 mL (que es 95:5).
- Anomalía del paper: su Tabla 4 lista 70:30 = 7.81% (coincide con el valor de
  40 °C de su Tabla 2, no con el de 55 °C = 7.02%).
- Hojas 85:15/95:5 rotuladas a 50 °C vs 55 °C publicado → se documenta y se
  consulta con el asesor (§2.2).
- N desiguales por serie (20 °C tiene 1 solo ensayo visible): interpretación
  descriptiva, sin inferencia.

## 7. Formato UNAC (Directiva 004, Anexo 5 – enfoque cuantitativo)

- A4; **Arial 12** texto, **Arial 14 negrita** títulos de capítulo; márgenes
  izq. 3.5 / der. 2.5 / sup. 3.0 / inf. 3.0 cm; numeración de página inferior
  derecha; tablas/figuras numeradas correlativamente con denominación y fuente.
- Fuentes: Arial explícito en todos los estilos (Heading 1–3, Title, tablas).
  Word trae fuentes de tema (Calibri Light) en los estilos de título; si
  reaparecen, ejecutar `scripts/fix_fonts.py`.
- Estructura exacta: carátula → página de respeto → información básica → hoja
  de jurado → dedicatoria → (agradecimiento opcional) → índices → resumen →
  abstract → introducción → **I** Planteamiento → **II** Marco teórico →
  **III** Hipótesis y variables → **IV** Metodología → **Resultados** (sin
  numeral) → **V** Discusión → **VI** Conclusiones → **VII** Recomendaciones →
  **VIII** Referencias → Anexos (matriz de consistencia, base de datos…).
- Bibliografía: lista alfabética sin numerar + citas autor-año (ISO 690 autor-fecha; ver §2.5).

### 7.1 Comparación de las tesis modelo (para futuras referencias)
- **Almidón (2018, informe final FIQ):** romana I–X, SIN introducción como
  capítulo aparte, SIN presupuesto ni costos; referencias numeradas alfabéticas +
  autor-año en texto.
- **Tomate (2014, PROYECTO de tesis):** sin numerales, CON cronograma y
  presupuesto, referencias "REFERENCIALES" sin numerar, carátula con escudo.
- **Decisión económica:** el borrador sigue el Anexo 5 (informe final) y **no
  lleva capítulo económico** (la Directiva §4.8 solo lo pide para proyecto de
  inversión; el informe final del almidón tampoco lo tiene). Si el autor lo pide
  expresamente, máximo un párrafo citando el costo energético del paper
  (Fig. 12: tratar el agua SED por RO resulta ~11,69 veces menor en costo
  eléctrico que MVC); no inventar montos ni hacer VAN/TIR.

### 7.2 Normativa de formato (Directiva 004-2022-R)

Se aplica únicamente la **Directiva N.° 004-2022-R** (RR N.° 319-2022-R,
22/04/2022), vigente para el proyecto e informe final de investigación
(pregrado, posgrado, equipos, centros e institutos) y para el Informe de Trabajo
de Suficiencia Profesional.

- **Formato:** Arial 12 (texto) y Arial 14 negrita (títulos de capítulo),
  márgenes 3,5 / 2,5 / 3,0 / 3,0 cm, numeración inferior derecha, tablas con
  denominación, leyenda y fuente (Anexo 1/Anexo 5).
- **Estructura del proyecto:** Anexo 2 de la 004 (carátula, página de respeto,
  información básica, índice, introducción, I–IV, V cronograma, VI presupuesto,
  VII referencias, VIII anexos con matriz de consistencia y propuesta de
  instrumentos de recolección de datos).
- **Carátula del proyecto:** Anexo 1 de la 004 («PROYECTO DE INVESTIGACIÓN»,
  orden: título profesional, universidad/facultad/escuela, tipo, título, autores,
  asesor, línea de investigación, Callao/Perú/año).
- **Fuentes normativas en el repo:** `fuentes/normativa/` (Directiva 004 y RCU
  142-2026-CU de líneas) y `extracciones/directiva_web.txt` (004),
  `extracciones/lineas_web.txt` (RCU 142-2026-CU).

## 8. Bibliografía — metadatos ya verificados (con DOI)

Las 12 entradas del DOCX están verificadas (Crossref y los PDF locales). No
re-verificar salvo: **Sengupta (2007)** — PDF con texto corrupto, falta confirmar
capítulo/páginas antes de citar algo específico — y **RCU 142-2026-CU** — PDF
entregado por el tesista (15/04/2026, líneas UNAC; línea propuesta: "Medio
ambiente y cambio climático", eje "Contaminación ambiental y control de
emisiones"; confirmar con la Unidad de Investigación).

Contexto teórico ya digerido (en `fuentes/teoria/`):
- **Bajpayee 2011 (EES 4:1672) + patente US 8,119,007 B2 (2012):** DSE con
  ácido decanoico (solvente direccional, agua entra/sale por temperatura).
- **Boo 2019 (ESTL 6:359) y 2020 (EST 54:9124):** TSSE con aminas; el PDF de
  2019 es traducción automática — citar metadatos del original en inglés.
- **Guo 2021 (Nat Commun 12:437):** líquido iónico [emim][Tf₂N], ~10× rendimiento
  de agua vs decanoico.
- **Sanap 2015 (Desalination 357:150):** octanoico + e-UNIQUAC; ~30 kWh/m³ vs
  3–5 kWh/m³ RO; contactor "severamente pinzado" (≈3 etapas teóricas).
- **Foo 2022 (Trends Chem 4:1078) y Shah 2022 (Desalination 538:115827):**
  revisiones; distinción SDWE vs SDFC (el proceso con etanol es SDFC).
- **OJO conceptual:** DSE/TSSE ≠ mecanismo del etanol (SDFC, solvente miscible).
  Usarlos solo como contexto comparativo, nunca para atribuir rendimientos.

## 9. Pendientes del AUTOR (no del agente)

Autores ya consignados en carátula e información básica: **Vargas Saavedra, José
Antonio** y **Trujillo Montes, Mirian Margarita** (tesis en coautoría, permitida
por el Reglamento de Grados 286-CU-2024). Pendientes: asesor y ORCID/DNI,
laboratorio y periodo (de bitácoras), línea y tema OCDE
oficiales, informes analíticos originales (métodos, LD/LC, laboratorio interno
vs CERTIMIN), confirmación de los ensayos de alcalinización como objetivo formal, y
cierre de la tabla de contenido automática en Word.

## 10. Reglas de trabajo para agentes

1. Leer este archivo y el DOCX actual antes de proponer cambios de contenido.
2. No reintroducir datos piloto, no mencionar el piloto en el texto (ni para
   excluirlo), no inventar nada, mantener [corchetes] para lo pendiente.
3. Toda cifra nueva debe trazarse a hoja/celda del Excel o a página/tabla del
   paper, y validarse con herramienta antes de afirmarse (nada de "debería
   estar bien").
4. No cambiar el estilo de citación ni el framing del paper sin orden del autor.
5. Herramientas: PDF → `pymupdf gettext` (PyPDF/pdfminer NO están instalados);
   Excel → openpyxl `data_only=True` (cuidado con fórmulas); DOCX → python-docx
   del runtime indicado en §4. LibreOffice Kit disponible para render de control.
6. Nunca regenerar el DOCX: usar `scripts/editar_docx.py` (guarda el mismo
   archivo y copia respaldo automático). El generador solo corre con
   `--reconstruir` y borra las ediciones del autor.
7. Antes de entregar, renderizar los preliminares (`scripts/verificar_paginas.py`)
   y confirmar que la carátula y los bloques que deben ir juntos no se partieron.
   Si una inserción empuja contenido, compensar párrafos vacíos/espaciado.
8. **Proyecto_de_Tesis.docx también es fuente de verdad** (decisión del autor, dic. 2026):
   se edita en Word y la coautora también lo modifica; `scripts/generar_proyecto_tesis.py`
   es el andamio inicial y su contenido se mantiene sincronizado con el DOCX. No
   correrlo para sobrescribir el Word manual: sin `--reconstruir` se bloquea; para
   cambios puntuales usar `scripts/editar_proyecto.py`. Tras cambios estructurales
   hechos en Word, trasladarlos al generador.

## 11. Skills instaladas y reglas de uso

**Skills académicas (global + repo):**

1. `academic-writing` (jamditis/claude-skills-journalism; auditorías Gen/Socket/
   Snyk sin alertas). Diseño de investigación (FINER), búsqueda sistemática,
   estructura, convenciones, ética y ORCID. **Se le quitó localmente la sección
   sobre divulgación de IA** (pedido del autor); no ejecutar
   `npx skills update` porque la restauraría.
2. `tesis-escritura` (propia; sin scripts ni red). Voz, parafraseo legítimo,
   citas y coherencia del proyecto: solo laboratorio, sin mención al Excel ni al
   piloto, y sin declaraciones sobre herramientas de escritura.

- Global: `~\.agents\skills\...` (todos los agentes del usuario).
- Repo: `.agents\skills\...` (+ `.claude\skills` y `skills-lock.json` para
  academic-writing). Versionadas por commit; los colaboradores las obtienen con
  `git pull`.

**Locales ya disponibles (no instalar):** `office-docx`, `office-render`,
`office-xlsx`, `office-export-pdf`, `chart-visualization` (figuras de
Resultados), `peruvian-spanish` (tono), `verification-before-completion`.

**Reglas:**
1. Cargar `tesis-escritura` al redactar o reescribir capítulos;
   `academic-writing` para diseño, estructura, citas y ética.
2. No agregar al documento declaraciones sobre herramientas de escritura ni IA.
3. Las skills y herramientas de redacción se usan para mejorar la calidad del
   texto: fluidez, ritmo, claridad, eliminación de muletillas y fórmulas de
   plantilla, parafraseo y citas. En este trabajo el contenido, los datos y las
   ideas son del autor (§2.3): mejorar el estilo es edición legítima. El único
   límite de fondo es no hacer pasar ideas, datos ni texto ajenos por propios; lo
   que no sea del autor se cita o se deja entre [corchetes].
4. Tras editar maquetación: `verificar_paginas.py` + revisión visual.

## 12. Estilo de redacción (reglas vigentes)

`GUIA_ESTILO.md` es el documento normativo completo; aquí queda lo que no se
puede olvidar al escribir o editar texto.

**Se conserva siempre:** cifras, unidades, citas, DOIs y URL, términos técnicos,
nombres propios, citas textuales, el contenido de los `[corchetes]` y el
significado exacto de cada afirmación.

**Prohibido reintroducir** (todo esto se eliminó en la pasada de diciembre de
2026 y está verificado con `scripts/auditar_estilo.py`):

| Patrón | Estado |
|---|---|
| «La tesis se delimita…», «En este marco…», «El objetivo es analizar…», «Se reportarán…» | 0 |
| Listas «(i), (ii), (iii)» en prosa | 0 |
| «por tanto», «por ello», «sin embargo», «de manera especial», «de una u otra manera», «a buen término» | 0 |
| Cautelas repetidas entre secciones (cada limitación se dice una vez; §6.6 las agrupa) | 17 marcas |
| Encadenado «X no es Y, sino Z» al cierre de párrafos seguidos | 0 |
| Punto decimal en español, texto y tablas | 0 (el abstract en inglés lo conserva) |
| Cualquier forma de «explorator-» (incl. «pruebas exploratorias», «Preensayos») | 0 (usar «pre-ensayos» / «ensayos de alcalinización para la precipitación de sales») |
| «subestudios alcalinos», «pre-ensayos de alcalinización» | 0 (usar «ensayos de alcalinización para la precipitación de sales») |
| «serie(s) de relación 85:15 / 95:5» | 0 (usar «ensayos de relación 85:15 / 95:5») |
| «filtrabilidad» | 0 (usar «comportamiento de filtración») |
| «grado alcohólico», «grados de etanol» | 0 (usar «concentración de etanol (°GL)») |
| «especiación individual» | 0 (usar «concentración de cada analito») |

**Ritmo** (cuerpo del documento, umbrales de `auditar_estilo.py`): oración media
≤ 21 palabras; oraciones ≥ 40 palabras ≤ 4 %; oraciones ≤ 12 palabras ≥ 25 %;
ninguna oración de más de 50 palabras. Estado actual: 19,3 / 2,4 % / 26,7 % / 47.

**Listas:** las que exige el Anexo 05 (problemas, objetivos, conclusiones,
recomendaciones, pendientes) mantienen numeración, pero cada ítem se redacta con
sintaxis propia y longitud distinta; nada de seis ítems con la misma plantilla.

**Bloques de autor:** dedicatoria y agradecimiento no se reescriben (§2.8).

**Antes de cerrar cualquier edición de texto:** `python scripts/auditar_estilo.py`
sin alertas; si se tocó maquetación o preliminares,
`verificar_paginas.py --pages '1,2'`.
