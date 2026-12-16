# -*- coding: utf-8 -*-
"""Genera el informe interno que cruza el paper 2024 con los registros del libro.

Uso (desde la raíz del repo):
    python scripts/informe_cruce_paper.py

Escribe CRUCE_paper_vs_registros.docx y .pdf en la raíz. El DOCX queda para que
el autor o el asesor lo anoten; el PDF es la versión de lectura.

Documento interno de trabajo: no forma parte de la tesis y no se inserta en el
DOCX del borrador (AGENTS.md §2.9).
"""
import subprocess
import tempfile
from pathlib import Path

from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor

NODE = (r'C:\Users\JoseV\AppData\Local\Programs\DeepSeek Harness\resources'
        r'\runtime\primary-runtime\dependencies\node\bin\node.exe')
CLI = (r'C:\Users\JoseV\AppData\Local\Programs\DeepSeek Harness\resources'
       r'\app.asar.unpacked\dsh\node_modules\@deepseek-ai\libreoffice-kit\lib\cli.js')
SALIDA = Path('CRUCE_paper_vs_registros')

# --------------------------------------------------------------------- contenido
TITULO = 'Cruce entre la publicación previa y los registros experimentales'
SUBTITULO = ('Desalinización de concentrado de ósmosis inversa con etanol a escala '
             'de laboratorio')
AVISO = ('Documento interno de trabajo. No forma parte de la tesis, no se inserta '
         'en el borrador y no cita el libro de cálculo en el texto (AGENTS.md §2.9). '
         'Las cifras provienen de las hojas del libro experimental y del artículo '
         'Vásquez Salazar et al. (2024), Desalination and Water Treatment 317:100208.')

BLOQUES = [
    ('h1', '1. Para qué sirve este documento'),
    ('p', 'Ordena en un solo lugar lo que el artículo publicado afirma y lo que los '
          'registros del proyecto consignan celda por celda. Sirve para responder dos '
          'preguntas antes de cerrar la tesis: cómo se hicieron realmente los ensayos y '
          'de dónde sale cada número de cada tabla.'),
    ('p', 'No reemplaza a la publicación ni a las bitácoras: las confronta. Donde hay '
          'diferencia, la diferencia queda escrita, no corregida en silencio.'),
    ('p', 'Fuentes usadas: el artículo completo (9 páginas, incluida su lista de 24 '
          'referencias) y las hojas del libro experimental en alcance: CCR70, CCR85, '
          'CCR95, CuadrosDSimple, CuadrosCC, 8515 1raD, 8515 2daD y 8515 3raD.'),

    ('h1', '2. Diseño experimental según la publicación'),
    ('p', 'El artículo organiza el trabajo en tres fases que se declaran por separado, '
          'aunque en los hechos la segunda y la tercera se solapan.'),
    ('table',
     ['Fase', 'Qué se varió', 'Qué quedó fijo', 'Ensayos', 'Resultado'],
     [
         ['1. Temperatura', '20, 40 y 55 °C a relación 70:30 (560 mL etanol : 240 mL concentrado)',
          '300 RPM, 5 min de agitación, 20 min de decantación', '1 / 7 / 6',
          '%Psalt de 9,16 / 7,81 / 7,02 %'],
         ['2. Relación etanol/concentrado', '70:30, 85:15 y 95:15 (760 mL : 40 mL) a la temperatura «óptima»',
          'Las mismas condiciones de mezcla', 'No lo indica',
          '%Psalt de 7,81 / 13,31 / 13,47 %'],
         ['3. Ciclos de etanol', 'Cuatro destilaciones fraccionadas con el etanol recuperado',
          'Relación 85:15', '16 / 12 / 11',
          '%Psalt de 13,31 / 12,51 / 12,44 %'],
     ],
     [3.8, 5.0, 4.2, 2.4, 4.2]),
    ('p', 'La fase 3 no es un experimento nuevo: es la repetición de la 85:15 con '
          'destilación fraccionada y recuperación del alcohol. Por eso la 85:15 de '
          'destilación simple (12,54 %) y la del primer ciclo (13,31 %) no son el mismo '
          'número y no deben presentarse como equivalentes.'),

    ('h1', '3. El procedimiento, paso a paso'),
    ('p', 'Material: concentrado de ósmosis inversa de agua de mina, recolectado como '
          'muestra compuesta después de siete días de operación continua de la planta, y '
          'etanol de 96 °GL como solvente de extracción.'),
    ('p', 'Las etapas que declara el artículo son cuatro: extracción líquido-líquido, '
          'separación del refinado, filtración del refinado y separación del agua producto '
          'respecto del solvente por destilación fraccionada.'),
    ('p', 'La secuencia registrada en el libro, que coincide con el artículo, es la siguiente:'),
    ('bullets', [
        'Mezcla en vaso de precipitado, con 800 mL totales (560 mL de etanol y 240 mL de '
        'concentrado en la relación 70:30).',
        'Calentamiento y agitación a 300 RPM durante 5 min en el equipo de prueba de jarras.',
        'Decantación de 20 min en pera de separación, con anotación de observaciones.',
        'Separación del refinado (sal precipitada más mezcla) y del extracto (mezcla '
        'etanol-agua).',
        'Filtración al vacío en kitasato, secado de la torta y cálculo del porcentaje de '
        'sal precipitada (%Psalt).',
        'Medición de volúmenes, conductividad eléctrica y densidad de ambos filtrados, que '
        'luego se juntan.',
        'Destilación del filtrado: simple en los preensayos, fraccionada con columna '
        'Vigreux en los ensayos finales.',
        'Corte de la destilación al llegar a unos 240 mL y reserva de la muestra hasta '
        'reunir 1 200 mL.',
    ]),
    ('p', 'Equipos que consigna el artículo: calentador Finezza FZ-202D3N, equipo de '
          'jarras VELP JLT4, pera de separación Isolab de 1 L, kitasato Isolab de 1 L, '
          'bomba de vacío Rocker 610, balanza analítica Henkel Bq 003, estufa Eurolab, '
          'manta calefactora con agitación Thermo Scientific Electrothermal 04641-45, '
          'equipo de destilación fraccionada con columna Vigreux, termómetro digital '
          'HANNA Hi 98501, conductímetro WTW cond 3210 y alcoholímetro Eurotech.'),
    ('p', 'Analítica: pH, sulfatos, dureza total, conductividad, sólidos disueltos totales, '
          'sólidos totales y cloruros por Standard Methods; carbono orgánico total por la '
          'norma UNE-EN 1484; arsénico, boro, calcio, hierro, potasio, litio, magnesio, '
          'manganeso y sodio por EPA 200.7 (espectrometría de emisión con plasma acoplado '
          'inductivamente).'),

    ('h1', '4. Cómo se eligió la relación etanol/concentrado'),
    ('p', 'El artículo no documenta el criterio con que se escogieron las relaciones. '
          'Declara que una serie de ensayos preliminares se hizo con mezcla 70:30 para '
          'determinar la temperatura óptima y el porcentaje de sal, y que después, «usando '
          'la temperatura de extracción óptima, los experimentos se replicaron a distintas '
          'relaciones volumétricas», con el objetivo de «determinar la relación óptima de '
          'extracción de sal».'),
    ('p', 'El criterio que aplica es la meseta: afirma que el porcentaje extraído «se '
          'equilibra con una relación de mezcla de 85:15 (v/v), presentando una tendencia '
          'asintótica a relaciones mayores», y de ahí concluye que 96 °GL alcanzó la máxima '
          'extracción de sal a 85:15. Las cifras que sostienen esa lectura son estas:'),
    ('table',
     ['Relación', 'Etanol en la mezcla', '%Psalt', 'Salto respecto de la anterior'],
     [
         ['70:30', '61,40 %', '7,81 %', '—'],
         ['85:15', '77,53 %', '13,31 %', '+5,50 puntos'],
         ['95:5', '89,01 %', '13,47 %', '+0,16 puntos'],
         ['85:15 con etanol de 91 °GL', '72,71 %', '12,51 %', '—'],
     ],
     [4.5, 4.5, 3.5, 6.0]),
    ('p', 'Pasar de 70:30 a 85:15 casi duplica la sal extraída; pasar de 85:15 a 95:5 '
          'solo agrega 0,16 puntos gastando 80 mL más de etanol por ensayo. Esa es la '
          'meseta que el artículo describe. No la cuantifica, no hace el balance de etanol '
          'y tampoco explica por qué el barrido empezó en 70:30.'),
    ('p', 'La temperatura se eligió por otro motivo. A 20 °C se extrae más sal (9,16 %), '
          'pero la filtración se cae a 7,53 mL/min y aparecen cristales en aguja que '
          'obstruyen el filtro; a 50 °C la velocidad sube a 15,58 mL/min y la torta sale '
          'compacta. La publicación fija 55 °C por filtrabilidad, no por masa precipitada.'),
    ('table',
     ['Temperatura', 'Volumen filtrado', 'Tiempo', 'Velocidad', '%Psalt de esa prueba'],
     [
         ['20 °C', '186 mL', '24,715 min', '7,53 mL/min', '8,90 %'],
         ['35 °C', '148 mL', '11,075 min', '13,36 mL/min', '8,58 %'],
         ['50 °C', '117 mL', '7,51 min', '15,58 mL/min', '8,21 %'],
     ],
     [3.5, 3.5, 3.5, 3.5, 4.5]),

    ('h1', '5. Trazabilidad: cada tabla del artículo y su origen'),
    ('p', 'La columna «Coincide» señala si el valor publicado se reproduce exactamente '
          'desde las celdas indicadas.'),
    ('table',
     ['Tabla del artículo', 'Hoja del libro', 'Celdas', 'Coincide'],
     [
         ['1. Concentrado de entrada', 'CuadrosCC, CuadrosDSimple', 'Fila 18; fila 11',
          'Parcial: siete elementos difieren'],
         ['2. Sal según temperatura', 'CCR70', 'R69 (20 °C), R39 (40 °C), T106 (55 °C)', 'Exacto'],
         ['3. Velocidad de filtración', 'CuadrosDSimple', 'E33:E35', 'Exacto'],
         ['4. Relación según sal', 'CCR95, 8515 1raD, 8515 2daD, CCR70',
          'U37; AD53; AC49; R39', 'Exacto, pero de cuatro hojas distintas'],
         ['5. Sal por ciclo', 'CuadrosCC (respaldo: 8515 1raD, 2daD, 3raD)',
          'R11:R13', 'Exacto'],
         ['6. Grado alcohólico por ciclo', 'CuadrosCC', 'M11:M13',
          'Exacto; el 96,00 °GL del etanol virgen no está en el libro'],
         ['7. Pérdida volumétrica de etanol', 'CuadrosCC', 'P11:P13', 'Exacto'],
         ['8. Calidad del agua producto', 'CuadrosCC', 'Filas 19, 21 y 23',
          'Parcial: pH, CE y TDS coinciden; los iones no están en el libro'],
         ['9. Eficiencias de remoción', 'Derivada de la Tabla 8', '—',
          'Promedio, salvo el manganeso'],
         ['10 y 11', 'No son del libro', '—', 'Adaptadas de Ferraro (2011) y Garciadiego (2021)'],
     ],
     [4.6, 4.6, 4.6, 4.7]),

    ('h1', '6. Diferencias encontradas al cruzar ambas fuentes'),
    ('table',
     ['#', 'Tema', 'Lo que publica el artículo', 'Lo que consta en los registros', 'Dónde'],
     [
         ['1', 'Temperatura de la comparación por relación',
          'Presenta las tres relaciones a 55 °C',
          'El 70:30 (7,81 %) es el bloque de 40 °C; el 85:15 y el 95:5 están rotulados a 50 °C',
          'CCR70 R39; CCR95 A27; 8515 1raD A31'],
         ['2', 'Series de temperatura',
          'Una sola serie preliminar de 20, 40 y 55 °C',
          'Hay dos series paralelas: sal a 20/40/55 °C y filtración a 20/35/50 °C, con %Psalt distinto',
          'CCR70; CuadrosDSimple A33:G35'],
         ['3', 'Relación 95:5',
          'Escribe «95:15» con volúmenes 760 mL : 40 mL',
          'La hoja la rotula como 95:5 y los volúmenes confirman 95:5',
          'CCR95 A26:A27'],
         ['4', 'Relación elegida',
          'Declara 85:15 como el máximo de extracción',
          '95:5 extrae más (13,47 %) que 85:15 (13,31 %); la elección se apoya en la meseta, no en el valor',
          'CCR95 U37; 8515 1raD AD53'],
         ['5', 'Composición del concentrado',
          'Arsénico 0,299; manganeso 0,181; hierro 0,050; potasio 806,34; sodio 13 972,57; litio 77,692; boro 548,296 mg/L',
          'Arsénico 0,277; manganeso 0,154; hierro 0,04; potasio 777,07; sodio 13 477,7; litio 67,872; boro 545,128 mg/L',
          'CuadrosDSimple fila 11; CuadrosCC fila 18'],
         ['6', 'Iones del agua producto',
          'Calcio 3,200; magnesio 49,825; boro 487,800; cloruros 16 620,15 mg/L',
          'El registro interno solo tiene calcio 49, magnesio 63 y boro 311 ppm, con cloruros sin dato',
          '8515 1raD M64:M74'],
         ['7', 'Manganeso en la Tabla 9', '95,58 %',
          'La media de 94,48; 97,24 y 94,48 es 95,40 %', 'Tabla 8 frente a Tabla 9'],
         ['8', 'Porosidad del filtro', '1,0 µm (Pall)',
          'El procedimiento registrado indica 0,45 µm', 'CCR70 A15 y A61'],
     ],
     [0.7, 3.0, 5.2, 6.0, 3.6]),
    ('p', 'Los puntos 5, 6 y 7 no implican error de cálculo: implican que el artículo '
          'publicó análisis de una fuente distinta a la que quedó transcrita en el libro. '
          'Mientras no aparezca el informe analítico original de esos ensayos, la tesis no '
          'puede afirmar que esas cifras se reproducen desde los registros.'),

    ('h1', '7. Hojas del libro que no alimentaron la publicación'),
    ('bullets', [
        'ASCR85 01, ASCR85 02, ASCR85 03.1D, 03.2D y 03.3D, junto con CuadrosASC: son '
        'ensayos con agua salada cruda (conductividad de 30,2 mS/cm), no con el concentrado '
        'de ósmosis inversa (55,8 mS/cm). Su porcentaje de sal va de 2,8 a 9,8 % y no '
        'aparecen en el artículo.',
        'Redestilación: recuperación del etanol que queda en el agua producto (90,5, 92,4 y '
        '93,3 °GL en dos pasadas). No está en el artículo.',
        'E.Térm., Equipos, DensidadEtanol y GLussac-T: soporte de cálculo y de propiedades, '
        'sin resultados.',
        'Las cinco hojas de piloto quedan fuera del alcance de la tesis y no se mencionan.',
    ]),

    ('h1', '8. Qué implica para la redacción de la tesis'),
    ('p', 'La afirmación «se ensayaron tres relaciones a 55 °C y se eligió 85:15» no se '
          'sostiene con los registros. Lo defendible es más preciso y también más útil: se '
          'ensayaron tres relaciones, la de 85:15 quedó en la meseta de rendimiento, y la '
          'comparación se apoyó en registros rotulados a 40 y 50 °C aunque la publicación '
          'consigne 55 °C.'),
    ('p', 'Las cuatro consultas que conviene llevar al asesor son: qué temperatura va en '
          'cada tabla; si la Tabla 4 se presenta como comparación a una sola temperatura o '
          'como lo que los registros muestran; de dónde salieron las concentraciones '
          'iónicas del agua producto; y si el subestudio alcalino se formaliza como '
          'objetivo.'),
]

# --------------------------------------------------------------------- generación
AZUL = RGBColor(0x1F, 0x3B, 0x57)


def sombrear(celda, hex_color='DCE6F1'):
    pr = celda._tc.get_or_add_tcPr()
    shd = OxmlElement('w:shd')
    shd.set(qn('w:val'), 'clear')
    shd.set(qn('w:fill'), hex_color)
    pr.append(shd)


def base(doc):
    for seccion in doc.sections:
        seccion.top_margin = Cm(2.5)
        seccion.bottom_margin = Cm(2.5)
        seccion.left_margin = Cm(2.5)
        seccion.right_margin = Cm(2.5)
    normal = doc.styles['Normal']
    normal.font.name = 'Arial'
    normal.font.size = Pt(10)
    normal.element.rPr.rFonts.set(qn('w:eastAsia'), 'Arial')
    normal.paragraph_format.space_after = Pt(6)
    normal.paragraph_format.line_spacing = 1.15


def parrafo(doc, texto, negrita=False, tam=10, color=None, alineacion=None,
            espacio_antes=0):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(espacio_antes)
    if alineacion is not None:
        p.alignment = alineacion
    run = p.add_run(texto)
    run.bold = negrita
    run.font.size = Pt(tam)
    run.font.name = 'Arial'
    if color is not None:
        run.font.color.rgb = color
    return p


def escribir_celda(celda, texto, negrita=False):
    """Texto en una celda, sin heredar el espaciado del estilo Normal."""
    p = celda.paragraphs[0]
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(0)
    p.paragraph_format.line_spacing = 1.0
    run = p.add_run(texto)
    run.bold = negrita
    run.font.size = Pt(8.5)
    run.font.name = 'Arial'


def tabla(doc, cabeceras, filas, anchos):
    t = doc.add_table(rows=1, cols=len(cabeceras))
    t.style = 'Table Grid'
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    t.autofit = False

    # Los anchos se reparten sobre 16 cm (A4 menos márgenes de 2,5 cm).
    escala = 16.0 / sum(anchos)
    anchos = [a * escala for a in anchos]
    for i, ancho in enumerate(anchos):
        t.columns[i].width = Cm(ancho)

    for i, texto in enumerate(cabeceras):
        celda = t.rows[0].cells[i]
        escribir_celda(celda, texto, negrita=True)
        sombrear(celda)
    # La fila de cabecera se repite si la tabla cruza de página.
    t.rows[0]._tr.get_or_add_trPr().append(OxmlElement('w:tblHeader'))

    for fila in filas:
        celdas = t.add_row().cells
        # Una fila no se parte entre dos páginas.
        celdas[0]._tc.getparent().get_or_add_trPr().append(OxmlElement('w:cantSplit'))
        for i, valor in enumerate(fila):
            escribir_celda(celdas[i], str(valor))

    for fila in t.rows:
        for i, ancho in enumerate(anchos):
            fila.cells[i].width = Cm(ancho)
    doc.add_paragraph().paragraph_format.space_after = Pt(2)


def numerar_paginas(doc):
    """Número de página centrado al pie (campo PAGE, lo resuelve el conversor)."""
    p = doc.sections[0].footer.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = p.add_run()
    run.font.size = Pt(8.5)
    run.font.name = 'Arial'
    inicio = OxmlElement('w:fldChar')
    inicio.set(qn('w:fldCharType'), 'begin')
    instruccion = OxmlElement('w:instrText')
    instruccion.set(qn('xml:space'), 'preserve')
    instruccion.text = 'PAGE'
    fin = OxmlElement('w:fldChar')
    fin.set(qn('w:fldCharType'), 'end')
    for nodo in (inicio, instruccion, fin):
        run._r.append(nodo)


def construir(destino):
    doc = Document()
    base(doc)
    numerar_paginas(doc)

    doc.core_properties.title = TITULO
    doc.core_properties.subject = SUBTITULO

    parrafo(doc, TITULO, negrita=True, tam=17, color=AZUL)
    parrafo(doc, SUBTITULO, tam=11.5, color=RGBColor(0x44, 0x44, 0x44))
    parrafo(doc, AVISO, tam=8.5, color=RGBColor(0x66, 0x66, 0x66),
            alineacion=WD_ALIGN_PARAGRAPH.JUSTIFY, espacio_antes=8)

    for bloque in BLOQUES:
        tipo = bloque[0]
        if tipo == 'h1':
            p = parrafo(doc, bloque[1], negrita=True, tam=12.5, color=AZUL,
                        espacio_antes=12)
            p.paragraph_format.keep_with_next = True
        elif tipo == 'p':
            parrafo(doc, bloque[1], alineacion=WD_ALIGN_PARAGRAPH.JUSTIFY)
        elif tipo == 'bullets':
            ultimo = None
            for item in bloque[1]:
                p = doc.add_paragraph(style='List Bullet')
                p.paragraph_format.space_after = Pt(3)
                run = p.add_run(item)
                run.font.size = Pt(10)
                run.font.name = 'Arial'
                ultimo = p
            ultimo.paragraph_format.space_after = Pt(9)
        elif tipo == 'table':
            tabla(doc, bloque[1], bloque[2], bloque[3])
        else:
            raise ValueError(f'bloque desconocido: {tipo}')

    doc.save(destino)


def convertir(docx, pdf):
    pdf.unlink(missing_ok=True)   # el convertidor no sobrescribe
    cmd = [NODE, CLI, 'convert', '--input', str(docx), '--output', str(pdf)]
    r = subprocess.run(cmd, capture_output=True, text=True)
    if r.returncode != 0 or not pdf.exists():
        print('ERROR al convertir a PDF:')
        print(r.stdout[-1500:])
        print(r.stderr[-1500:])
        raise SystemExit(1)


def main():
    docx = SALIDA.with_suffix('.docx')
    pdf = SALIDA.with_suffix('.pdf')
    construir(docx)
    temporal = Path(tempfile.gettempdir()) / docx.name
    temporal.write_bytes(docx.read_bytes())
    convertir(temporal, pdf)
    temporal.unlink(missing_ok=True)
    temporal.with_suffix('.pdf').unlink(missing_ok=True)
    print(f'DOCX: {docx} ({docx.stat().st_size // 1024} KB)')
    print(f'PDF : {pdf} ({pdf.stat().st_size // 1024} KB)')


if __name__ == '__main__':
    main()
