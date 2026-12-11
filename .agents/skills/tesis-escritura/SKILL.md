---
name: tesis-escritura
description: Redacción académica de la tesis UNAC en español peruano. Usar al redactar, reescribir, parafrasear o revisar capítulos, para mantener el estilo ya corregido (sin discurso meta, sin cautelas repetidas, ritmo variado, coma decimal) y la trazabilidad de datos.
---

# Escritura de la tesis (UNAC, español peruano)

Criterio de redacción para el documento de la tesis. La skill no ejecuta nada ni
accede a red: son reglas para escribir y revisar texto. Los comandos que se citan
se corren desde la raíz del repo. El documento normativo completo es
`GUIA_ESTILO.md`; esto es la versión operativa.

## 1. Regla de oro

Se cambia la forma, nunca el fondo. No se alteran: cifras, porcentajes, unidades,
rangos, citas y autores, DOIs y URL, términos técnicos (DSE, TSSE, SDFC, %Psalt,
RO1, °GL, mS/cm, CE, TDS, TOC), nombres propios y de equipos (VELP JLT4,
Vigreux), citas textuales, el contenido de los `[corchetes]` ni el significado de
cada afirmación. Ante la duda, no se toca.

## 2. Voz

- Español académico peruano, impersonal o tercera persona: "se evaluó", "los
  registros consignan".
- Dedicatoria y agradecimiento no se reescriben: son voz del autor y están
  aprobados. El agradecimiento no se amplía con contexto de mina ni de laboratorio.
- Una idea por párrafo; la primera oración anuncia el contenido, no lo repite.

## 3. Ritmo (verificable)

Umbrales del cuerpo del documento, medidos con `scripts/auditar_estilo.py`:

| Indicador | Límite |
|---|---|
| Oración media | ≤ 21 palabras |
| Oraciones ≥ 40 palabras | ≤ 4 % |
| Oraciones ≤ 12 palabras | ≥ 25 % |
| Oración más larga | ≤ 50 palabras |

Técnicas: partir las oraciones de 40 palabras o más; intercalar frases de 8 a 12;
abrir con el dato y no con la fórmula; alternar párrafos de 2 y de 5 oraciones;
cerrar con una frase breve y concreta, sin coletilla valorativa.

## 4. Cautelas (hedging)

- Cada limitación se dice **una vez**, en su lugar natural (§6.6 Limitaciones o el
  párrafo que la necesita). No se repite en resumen, metodología, resultados y
  conclusiones.
- Máximo una cautela por párrafo; si hay dos, se agrupan o se elige la relevante.
- Convertir el matiz en afirmación cuando el dato lo sostiene: "puede no compartir
  la base" → "la base de cálculo no es la misma".
- Se conservan las cautelas que son afirmaciones de método ("la interpretación es
  descriptiva", "el n es desigual", "no se extrapola a otra escala").
- Prohibido encadenar "no es… sino…", "no equivale a", "no reemplaza", "no basta"
  al cierre de párrafos seguidos.

## 5. Discurso meta: prohibido

El texto hace, no anuncia.

| No escribir | Escribir |
|---|---|
| "La tesis se delimita a los ensayos…" | "El trabajo se limita a los ensayos…" |
| "En este marco, la tesis constituye…" | "Respecto de la publicación de 2024, esta tesis funciona como trabajo extendido: añade…" |
| "El objetivo es analizar las condiciones…" | "Conviene no confundir mecanismos. La DSE emplea…" |
| "Se reportarán tanto el n como el promedio" | "Se informan el n y el promedio" |
| "Se conservarán trazabilidad y honestidad" | "La trazabilidad se sostiene haciendo explícitas las inconsistencias" |

Excepciones del formato UNAC: "Problema general:", "Objetivo general:",
"Hipótesis general de trabajo:" y la mención al trabajo extendido (decisión de
encuadre del proyecto).

## 6. Enumeraciones

- Las listas `(i)`, `(ii)`, `(iii)` en prosa se deshacen: pasan a oraciones con
  verbos conjugados y estructura distinta, no a incisos paralelos.
- Las listas que exige el Anexo 05 (problemas específicos, objetivos, métricas,
  limitaciones, conclusiones, recomendaciones, pendientes) conservan numeración,
  pero cada ítem se redacta con sintaxis y longitud propias; nada de seis ítems
  con la misma plantilla ("Documentar…", "Verificar…").
- Un ítem de una línea se deja así: no se infla para "dar ritmo".

## 7. Conectores y fórmulas prohibidas

No usar, o usar una sola vez en todo el documento: `por tanto`, `por ello`,
`en consecuencia`, `sin embargo`, `no obstante`, `asimismo`, `en este sentido`,
`de manera especial`, `de una u otra manera`, `a buen término`, `cabe mencionar`,
`es importante destacar`, `en conclusión`, `en resumen`, `en síntesis`,
`en definitiva`, `no solo… sino también`, `de igual manera`, `por otro lado`,
`en el mundo actual`, `desempeña un papel`, `resulta evidente`, `sin lugar a dudas`.

Sustitutos: yuxtaponer ideas; nombrar el dato ("a 55 °C", "en esa serie");
empezar por el sujeto real.

Patrón "X no es Y, sino Z": afirmar directamente o separar en dos oraciones
("La DSE usa solventes inmiscibles. El etanol, en cambio, es miscible").

## 8. Léxico

- Adjetivo solo si mide: "98,80 % de calcio", no "alta remoción de calcio".
- Sin tríadas decorativas ("rápido, eficiente y sostenible") salvo que cada
  término se defina o se mida.
- Fuera el relleno: "de manera desigual", "de forma agregada", "en su totalidad",
  "una serie de", "diversos".
- Verbos concretos: "se evaluó", "se anotó", "se filtró"; no "se procedió a
  realizar la evaluación de".

## 9. Cifras y separadores

- Coma decimal en español, texto y tablas: `9,16 %`, `13,31 %`, `91,36°`.
- Miles con espacio cuando corresponde: `47 115,6 mg/L`, `48 000 mg/L`.
- El abstract en inglés conserva el punto decimal (`9.16%`): es correcto ahí.
- No se tocan: DOIs y URL (`10.1039/C1EE01027A`), código OCDE (`2.04.01`),
  patente (`US 8,119,007 B2`), numeración de secciones (`2.2.5`) ni pies de tabla
  (`Tabla 4.`).
- Los residuos de coma flotante de las tablas (`44000.00000000001`) se redondean
  al decimal de la columna y se agrupa el millar; el valor no cambia.

## 10. Parafraseo legítimo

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

## 11. Citas y referencias

- **ISO 690, variante autor-fecha** (la Directiva 004 exige ISO 690 o IEEE en
  ingeniería; APA/Vancouver quedan para ciencias empresariales y de la salud).
- Citas autor-año en el texto ("Castrillón y De Los Ángeles, 2012"); lista final
  alfabética y sin numerar: "APELLIDO, N. Título. En: Revista. Año, vol. X,
  n.º Y, pp. A–B. Disponible en: URL."
- Cita de segunda mano solo con "(citado en …)".
- Cada afirmación empírica se rastrea a una tabla, registro o publicación.

## 12. Coherencia con el proyecto

- Solo ensayos de laboratorio; el paper publicado es el registro autoritativo.
- No mencionar el archivo Excel, sus hojas ni celdas: "registros experimentales",
  "series", "ensayos".
- Sin resultados ni menciones de piloto.
- El documento no incluye declaraciones sobre herramientas de escritura ni IA.

## 13. Herramientas del repo

1. `scripts/editar_docx.py --dry-run|--aplicar`: aplica reescrituras con respaldo.
2. `scripts/reescritura_estilo.py`: entradas `(ancla, texto_nuevo)` de párrafo
   completo, auditadas cifra por cifra.
3. `scripts/normalizar_decimales.py --dry-run|--aplicar`: coma decimal.
4. `scripts/auditar_estilo.py`: mide ritmo, cautelas, meta y conectores; debe
   salir sin alertas.
5. `scripts/verificar_paginas.py --pages '1,2'`: render de control tras tocar
   maquetación o preliminares.

## 14. Checklist antes de entregar

- [ ] `auditar_estilo.py` sin alertas.
- [ ] Ninguna cautela repetida entre secciones.
- [ ] Sin "La tesis se delimita", "El objetivo es", "Se reportarán".
- [ ] Sin listas `(i)/(ii)/(iii)` en prosa.
- [ ] Cifras con coma decimal; DOIs, URL y `2.04.01` intactos.
- [ ] Citas y referencias sin cambios.
- [ ] ¿Algún párrafo repite el paper propio? Parafrasear o citar.
- [ ] Carátula completa en la página 1 y página de respeto en la 2.
- [ ] Ninguna mención al Excel ni al piloto.
