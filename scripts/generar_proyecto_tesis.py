# -*- coding: utf-8 -*-
"""Genera Proyecto_de_Tesis.docx (proyecto de investigación, UNAC).

Se aplica únicamente la Directiva N.° 004-2022-R (Anexo 1: carátula; Anexo 2:
estructura del proyecto de investigación). La carátula usa «PROYECTO DE
INVESTIGACIÓN» y conserva el escudo UNAC.

Reutiliza la plantilla de estilos del borrador (Arial 12, Arial 14 negrita en
títulos, A4, márgenes 3,5/2,5/3,0/3,0 cm, numeración inferior derecha) y
construye el documento desde cero. NO modifica el borrador de tesis.

Uso:
    python scripts/generar_proyecto_tesis.py
    python scripts/generar_proyecto_tesis.py --paginas paginas.json

El archivo JSON opcional asocia claves de sección con el número de página para
rellenar el índice; si no existe, el índice usa «00» como marcador.
"""
import copy
import sys
import json
from pathlib import Path

from docx import Document
from docx.shared import Cm, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_TAB_ALIGNMENT, WD_TAB_LEADER
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_CELL_VERTICAL_ALIGNMENT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

BASE = Path(__file__).resolve().parent.parent
TEMPLATE = BASE / 'Borrador_tesis_laboratorio_UNAC.docx'
OUT = BASE / 'Proyecto_de_Tesis.docx'
ESCUDO = BASE / 'assets' / 'escudo_unac.jpeg'

TITLE = ('Desalinización de concentrado de ósmosis inversa mediante etanol a escala de laboratorio: '
         'efecto de la temperatura, la relación etanol/concentrado, los ciclos de recuperación y la '
         'alcalinización')
AUTHORS = ['VARGAS SAAVEDRA, JOSÉ ANTONIO', 'TRUJILLO MONTES, MIRIAN MARGARITA']
YEAR = '2027'

TABLE_TITLES = {
    1: 'Información básica',
    2: 'Operacionalización de variable',
    3: 'Composición prevista de la muestra experimental',
    4: 'Técnicas e instrumentos de recolección de datos',
    5: 'Cronograma tentativo de actividades',
    6: 'Consumo estimado de reactivos principales',
    7: 'Presupuesto estimado del proyecto',
    8: 'Matriz de consistencia',
    9: 'Ficha de registro de ensayo',
}

INDEX_ENTRIES = [
    (0, 'INFORMACIÓN BÁSICA', 'infobasica'),
    (0, 'INTRODUCCIÓN', 'intro'),
    (0, 'I. PLANTEAMIENTO DEL PROBLEMA', 'cap1'),
    (1, '1.1 Descripción de la realidad problemática', 's11'),
    (1, '1.2 Formulación del problema', 's12'),
    (1, '1.3 Objetivos', 's13'),
    (1, '1.4 Justificación', 's14'),
    (1, '1.5 Delimitantes de la investigación', 's15'),
    (0, 'II. MARCO TEÓRICO', 'cap2'),
    (1, '2.1 Antecedentes de investigación', 's21'),
    (1, '2.2 Bases teóricas', 's22'),
    (1, '2.3 Marco conceptual', 's23'),
    (1, '2.4 Definición de términos básicos', 's24'),
    (0, 'III. HIPÓTESIS Y VARIABLES', 'cap3'),
    (1, '3.1 Hipótesis', 's31'),
    (1, '3.1.1 Operacionalización de variable', 's311'),
    (0, 'IV. METODOLOGÍA DEL PROYECTO', 'cap4'),
    (1, '4.1 Diseño metodológico', 's41'),
    (1, '4.2 Método de investigación', 's42'),
    (1, '4.3 Población y muestra', 's43'),
    (1, '4.4 Lugar de estudio y periodo desarrollado', 's44'),
    (1, '4.5 Técnicas e instrumentos para la recolección de la información', 's45'),
    (1, '4.6 Análisis y procesamiento de datos', 's46'),
    (1, '4.7 Aspectos éticos en investigación', 's47'),
    (0, 'V. CRONOGRAMA DE ACTIVIDADES', 'cap5'),
    (0, 'VI. PRESUPUESTO', 'cap6'),
    (0, 'VII. REFERENCIAS BIBLIOGRÁFICAS', 'cap7'),
    (0, 'VIII. ANEXOS', 'anexos'),
    (1, 'Anexo 1. Matriz de consistencia', 'anexo1'),
    (1, 'Anexo 2. Propuesta de instrumentos de recolección de datos', 'anexo2'),
]

INDEX_TABLES = [
    (1, 'tab1'),
    (2, 'tab2'),
    (3, 'tab3'),
    (4, 'tab4'),
    (5, 'tab5'),
    (6, 'tab6'),
    (7, 'tab7'),
    (8, 'tab8'),
    (9, 'tab9'),
]


# ---------------------------------------------------------------------------
# Utilidades de formato
# ---------------------------------------------------------------------------
def _set_arial_rfonts(rPr):
    rf = rPr.find(qn('w:rFonts'))
    if rf is None:
        rf = OxmlElement('w:rFonts')
        rPr.append(rf)
    for a in ['ascii', 'hAnsi', 'eastAsia', 'cs']:
        rf.set(qn('w:' + a), 'Arial')
    for a in ['asciiTheme', 'hAnsiTheme', 'eastAsiaTheme', 'cstheme']:
        if rf.get(qn('w:' + a)) is not None:
            del rf.attrib[qn('w:' + a)]


def preparar_estilos(doc):
    st = doc.styles['Normal']
    st.font.name = 'Arial'
    st.font.size = Pt(12)
    _set_arial_rfonts(st.element.get_or_add_rPr())
    pf = st.paragraph_format
    pf.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    pf.line_spacing = 1.5
    pf.space_after = Pt(6)

    for nm, size, before, after in [
        ('Heading 1', 14, 12, 6),
        ('Heading 2', 12, 10, 4),
        ('Heading 3', 12, 8, 4),
    ]:
        st = doc.styles[nm]
        st.font.name = 'Arial'
        st.font.size = Pt(size)
        st.font.bold = True
        st.font.color.rgb = RGBColor(0, 0, 0)
        _set_arial_rfonts(st.element.get_or_add_rPr())
        pf = st.paragraph_format
        pf.keep_with_next = True
        pf.space_before = Pt(before)
        pf.space_after = Pt(after)

    for nm in ['List Number', 'List Bullet']:
        st = doc.styles[nm]
        st.font.name = 'Arial'
        st.font.size = Pt(12)
        _set_arial_rfonts(st.element.get_or_add_rPr())


def set_run(run, bold=False, italic=False, size=None, name='Arial'):
    run.bold = bold
    run.italic = italic
    run.font.name = name
    if size is not None:
        run.font.size = Pt(size)


def par(text='', bold=False, italic=False, size=None, align=None,
        before=None, after=None, boldlead=None, keep_next=False,
        left_indent=None, first_line=None):
    p = doc.add_paragraph()
    if align is not None:
        p.alignment = align
    pf = p.paragraph_format
    if before is not None:
        pf.space_before = Pt(before)
    if after is not None:
        pf.space_after = Pt(after)
    if keep_next:
        pf.keep_with_next = True
    if left_indent is not None:
        pf.left_indent = Cm(left_indent)
    if first_line is not None:
        pf.first_line_indent = Cm(first_line)
    if boldlead and text.startswith(boldlead):
        r1 = p.add_run(boldlead)
        set_run(r1, bold=True, italic=italic, size=size)
        r2 = p.add_run(text[len(boldlead):])
        set_run(r2, bold=bold, italic=italic, size=size)
    else:
        r = p.add_run(text)
        set_run(r, bold=bold, italic=italic, size=size)
    return p


def center(text, bold=False, italic=False, size=12, before=None, after=None):
    return par(text, bold=bold, italic=italic, size=size,
               align=WD_ALIGN_PARAGRAPH.CENTER, before=before, after=after)


def h1(text, page_break=False):
    p = doc.add_heading(text, level=1)
    if page_break:
        p.paragraph_format.page_break_before = True
    return p


def h2(text):
    return doc.add_heading(text, level=2)


def h3(text):
    return doc.add_heading(text, level=3)


def numbered(items):
    for it in items:
        doc.add_paragraph(it, style='List Number')


def bullets(items):
    for it in items:
        doc.add_paragraph(it, style='List Bullet')


def shade_cell(cell, fill):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement('w:shd')
    shd.set(qn('w:val'), 'clear')
    shd.set(qn('w:color'), 'auto')
    shd.set(qn('w:fill'), fill)
    tcPr.append(shd)


def set_cell(cell, text, bold=False, size=8, align=WD_ALIGN_PARAGRAPH.LEFT):
    cell.text = ''
    lines = str(text).split('\n')
    for i, line in enumerate(lines):
        p = cell.paragraphs[0] if i == 0 else cell.add_paragraph()
        p.alignment = align
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        p.paragraph_format.line_spacing = 1.0
        r = p.add_run(line)
        set_run(r, bold=bold, size=size)
    cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER


TABLE_FONT_SIZE = {1: 11, 2: 10, 3: 11, 4: 11, 5: 9, 6: 9, 7: 9, 8: 9, 9: 11}


def add_table(idx, headers, rows, widths, fontsize=8, center_cols=None, source=None, header_size=None):
    fontsize = TABLE_FONT_SIZE.get(idx, fontsize)
    title = f'Tabla {idx}. {TABLE_TITLES[idx]}'
    tp = doc.add_paragraph()
    tp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    tp.paragraph_format.keep_with_next = True
    tp.paragraph_format.space_before = Pt(6)
    tp.paragraph_format.space_after = Pt(2)
    tr = tp.add_run(title)
    set_run(tr, bold=True, size=10)

    t = doc.add_table(rows=1, cols=len(headers))
    t.style = 'Table Grid'
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    t.autofit = False

    hdr = t.rows[0]
    trPr = hdr._tr.get_or_add_trPr()
    tblHeader = OxmlElement('w:tblHeader')
    tblHeader.set(qn('w:val'), 'true')
    trPr.append(tblHeader)
    for i, h in enumerate(headers):
        c = hdr.cells[i]
        set_cell(c, h, bold=True, size=(header_size or fontsize), align=WD_ALIGN_PARAGRAPH.CENTER)
        shade_cell(c, 'D9EAF7')

    for row in rows:
        cells = t.add_row().cells
        for i, val in enumerate(row):
            al = WD_ALIGN_PARAGRAPH.CENTER if (center_cols and i in center_cols) else WD_ALIGN_PARAGRAPH.LEFT
            set_cell(cells[i], val, bold=False, size=fontsize, align=al)

    for row in t.rows:
        for i, w in enumerate(widths):
            row.cells[i].width = Cm(w)
    for i, gc in enumerate(t._tbl.tblGrid.findall(qn('w:gridCol'))):
        gc.set(qn('w:w'), str(int(widths[i] * 567)))

    if source is None:
        source = 'Fuente: elaboración propia.'
    sp = doc.add_paragraph()
    sp.paragraph_format.space_before = Pt(2)
    sp.paragraph_format.space_after = Pt(8)
    sr = sp.add_run(source)
    set_run(sr, italic=True, size=9)
    return t


def add_reference(text):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    pf = p.paragraph_format
    pf.left_indent = Cm(1.27)
    pf.first_line_indent = Cm(-1.27)
    pf.line_spacing = 1.0
    pf.space_after = Pt(6)
    r = p.add_run(text)
    set_run(r, size=10)
    return p


def add_index_entry(text, page, level=0):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    pf = p.paragraph_format
    pf.line_spacing = 1.0
    pf.space_after = Pt(2)
    pf.left_indent = Cm(0.8 * level)
    pf.tab_stops.add_tab_stop(Cm(14.8), WD_TAB_ALIGNMENT.RIGHT, WD_TAB_LEADER.DOTS)
    r = p.add_run(text + '\t' + str(page))
    set_run(r, bold=(level == 0), size=11)
    return p


# ---------------------------------------------------------------------------
# Numeración: reinicia cada lista List Number en 1
# ---------------------------------------------------------------------------
def _get_abstract_id(numbering, num_id):
    for num in numbering.findall(qn('w:num')):
        if num.get(qn('w:numId')) == str(num_id):
            a = num.find(qn('w:abstractNumId'))
            return int(a.get(qn('w:val')))
    raise RuntimeError(f'numId {num_id} no encontrado')


def _build_num(numbering, num_id, abstract_id):
    num = OxmlElement('w:num')
    num.set(qn('w:numId'), str(num_id))
    a = OxmlElement('w:abstractNumId')
    a.set(qn('w:val'), str(abstract_id))
    num.append(a)
    ov = OxmlElement('w:lvlOverride')
    ov.set(qn('w:ilvl'), '0')
    start = OxmlElement('w:startOverride')
    start.set(qn('w:val'), '1')
    ov.append(start)
    num.append(ov)
    numbering.append(num)


def _assign_num(par, num_id):
    pPr = par._p.get_or_add_pPr()
    for el in pPr.findall(qn('w:numPr')):
        pPr.remove(el)
    numPr = OxmlElement('w:numPr')
    ilvl = OxmlElement('w:ilvl')
    ilvl.set(qn('w:val'), '0')
    numPr.append(ilvl)
    numId = OxmlElement('w:numId')
    numId.set(qn('w:val'), str(num_id))
    numPr.append(numId)
    ps = pPr.find(qn('w:pStyle'))
    if ps is not None:
        ps.addnext(numPr)
    else:
        pPr.insert(0, numPr)


def reiniciar_numeracion(doc):
    groups = []
    cur = None
    for p in doc.paragraphs:
        if p.style is not None and p.style.name == 'List Number':
            if cur is None:
                cur = []
                groups.append(cur)
            cur.append(p)
        else:
            cur = None
    numbering = doc.part.numbering_part.element
    base_num = int(doc.styles['List Number'].element.pPr.numPr.numId.val)
    abstract = _get_abstract_id(numbering, base_num)
    existing = [int(n.get(qn('w:numId'))) for n in numbering.findall(qn('w:num'))]
    next_id = max(existing) + 1
    for gi, g in enumerate(groups):
        new_id = next_id + gi
        _build_num(numbering, new_id, abstract)
        for p in g:
            _assign_num(p, new_id)


# ---------------------------------------------------------------------------
# Construcción del documento
# ---------------------------------------------------------------------------
doc = Document(str(TEMPLATE))


def limpiar_cuerpo(doc):
    body = doc.element.body
    for child in list(body):
        if child.tag != qn('w:sectPr'):
            body.remove(child)


def portada():
    center('UNIVERSIDAD NACIONAL DEL CALLAO', bold=True, size=12, after=0)
    center('FACULTAD DE INGENIERÍA QUÍMICA', bold=True, size=12, after=0)
    center('ESCUELA PROFESIONAL DE INGENIERÍA QUÍMICA', bold=True, size=12, after=20)

    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(8)
    p.paragraph_format.space_after = Pt(16)
    p.add_run().add_picture(str(ESCUDO), width=Cm(2.6))

    center('PROYECTO DE INVESTIGACIÓN', bold=True, size=14, before=8, after=16)
    center(TITLE.upper(), bold=True, size=12, after=26)
    center('AUTORES:', bold=True, size=12, after=2)
    center(AUTHORS[0], size=12, after=0)
    center(AUTHORS[1], size=12, after=26)
    center('ASESOR: [NOMBRES Y APELLIDOS DEL ASESOR]', size=12, before=4, after=16)
    center('LÍNEA DE INVESTIGACIÓN: Medio ambiente y cambio climático; eje temático: '
           'Contaminación ambiental y control de emisiones (RCU N.° 142-2026-CU)',
           size=10, before=4, after=30)
    center('Callao, 2027', bold=True, size=12, before=6, after=0)
    center('PERÚ', bold=True, size=12, after=0)


def _seccion_primera_sin_pie(par_ultimo):
    """Crea la sección 1 (carátula y respeto) sin pie de página numerado.

    El sectPr final del cuerpo define la última sección (de información básica
    en adelante) y conserva el pie con el campo PAGE. Se copia la configuración
    de página a un sectPr para la sección 1, se le quitan las referencias a
    cabecera/pie y se coloca en el último párrafo de esa sección (la página de
    respeto). El corte nextPage inicia la sección 2 en la hoja siguiente; la
    numeración es continua, por lo que esa hoja es la página 3 y muestra 3.
    La sección 1 usa márgenes horizontales simétricos (3,0 cm) para centrar
    ópticamente carátula y respeto; el cuerpo mantiene 3,5/2,5 de encuadernación.
    """
    body = doc.element.body
    sectPr_final = body.find(qn('w:sectPr'))
    sec1 = copy.deepcopy(sectPr_final)
    for tag in ('w:footerReference', 'w:headerReference'):
        for el in sec1.findall(qn(tag)):
            sec1.remove(el)
    tipo = OxmlElement('w:type')
    tipo.set(qn('w:val'), 'nextPage')
    pgSz = sec1.find(qn('w:pgSz'))
    if pgSz is not None:
        pgSz.addprevious(tipo)
    else:
        sec1.insert(0, tipo)
    pgMar = sec1.find(qn('w:pgMar'))
    if pgMar is not None:
        margen_3cm = pgMar.get(qn('w:top'))
        if margen_3cm:
            pgMar.set(qn('w:left'), margen_3cm)
            pgMar.set(qn('w:right'), margen_3cm)
    pPr = par_ultimo._p.get_or_add_pPr()
    pPr.append(sec1)


def pagina_respeto():
    p = center('PÁGINA DE RESPETO', bold=False, size=10, before=0, after=0)
    p.paragraph_format.page_break_before = True
    _seccion_primera_sin_pie(p)


def informacion_basica():
    # El corte de sección nextPage tras el respeto ya inicia esta hoja; sin
    # page_break_before aquí para no generar una hoja en blanco.
    h1('INFORMACIÓN BÁSICA', page_break=False)
    add_table(
        1,
        ['Campo', 'Información'],
        [
            ['Facultad', 'Facultad de Ingeniería Química.'],
            ['Unidad de investigación', '[Completar con la Unidad de Investigación de la FIQ].'],
            ['Título', TITLE],
            ['Autor(es) / Código ORCID / DNI',
             'VARGAS SAAVEDRA, JOSÉ ANTONIO; TRUJILLO MONTES, MIRIAN MARGARITA. '
             '[ORCID/DNI pendientes].'],
            ['Asesor y coasesor / Código ORCID / DNI', '[Completar].'],
            ['Lugar de ejecución', 'Laboratorio de la planta de tratamiento de agua de mina de una operación minera ubicada en zona interior del país (identidad reservada).'],
            ['Unidad de análisis',
             'Muestras de concentrado RO1, sólidos precipitados, filtrados y agua producto '
             'generados en ensayos de laboratorio.'],
            ['Tipo / enfoque / diseño de investigación',
             'Investigación aplicada, cuantitativa, experimental de laboratorio; diseño '
             'experimental con grupos de ensayo no completamente factoriales.'],
            ['Tema OCDE', '2.04.01 – Ingeniería química (Campos OCDE/FORD, CONCYTEC).'],
            ['Línea de investigación',
             'Medio ambiente y cambio climático; eje temático: Contaminación ambiental y control de '
             'emisiones (RCU N.° 142-2026-CU).'],
        ],
        widths=[5.0, 10.0],
        fontsize=8,
    )


def indice(index_pages):
    p = h1('ÍNDICE')
    p.paragraph_format.page_break_before = True
    for level, text, key in INDEX_ENTRIES:
        add_index_entry(text, index_pages.get(key, '00'), level=level)

    h2('ÍNDICE DE TABLAS')
    for idx, key in INDEX_TABLES:
        title = f'Tabla {idx}. {TABLE_TITLES[idx]}'
        add_index_entry(title, index_pages.get(key, '00'), level=0)


def introduccion():
    h1('INTRODUCCIÓN', page_break=True)
    par('Los concentrados de ósmosis inversa (RO) reúnen una carga alta de sólidos disueltos '
        'y una mezcla de iones con solubilidades y potencial de incrustación distintos. Las '
        'membranas y los procesos térmicos convencionales encuentran ahí su límite: salinidad '
        'elevada, presiones altas, incrustaciones y consumo energético. Este proyecto se orienta '
        'a evaluar una ruta complementaria de separación: la adición de etanol al concentrado '
        'RO1 para precipitar sales y separar después el sólido y el solvente (Shah et al., 2022; '
        'Foo et al., 2022).')
    par('El etanol actúa como solvente miscible: modifica la solubilidad de las sales en la mezcla '
        'acuosa y favorece su precipitación. La publicación previa del equipo de investigación '
        '(Vásquez Salazar et al., 2024) reportó ensayos de laboratorio con concentrado de agua de '
        'mina, variación de temperatura a relación 70:30, comparación de proporciones '
        'etanol/concentrado, destilación fraccionada y ciclos de reuso. Este proyecto retoma ese '
        'programa como trabajo extendido y plantea sistematizar los procedimientos, las condiciones '
        'y las mediciones de los ensayos de laboratorio.')
    par('El estudio se limitará a los ensayos de laboratorio. Considerará los pre-ensayos de '
        'temperatura a relación 70:30 (20, 40 y 55 °C), los ensayos de relación 85:15 y 95:5, los '
        'ciclos de recuperación de etanol y los ensayos de alcalinización para la precipitación de '
        'sales con NaOH y Ca(OH)₂, presentados por separado. La extracción direccional (DSE) y la '
        'extracción por cambio térmico (TSSE) se incorporarán como contexto tecnológico '
        'contrastante, no como el mecanismo del proceso con etanol. La cristalización fraccionada '
        'inducida por un solvente miscible (SDFC) constituye el marco de descripción del ensayo.')
    par('Se medirán el porcentaje de sal precipitada (%Psalt), el comportamiento de filtración, el '
        'volumen de refinado, la conductividad eléctrica, el pH, el TDS, la concentración de cada '
        'analito y la concentración de etanol (°GL) recuperada. El análisis será descriptivo y '
        'comparativo, con base en el número de ensayos disponibles y sin atribuir causalidad donde '
        'el diseño no la sostenga.')


def capitulo1():
    h1('I. PLANTEAMIENTO DEL PROBLEMA', page_break=True)
    h2('1.1 Descripción de la realidad problemática')
    par('Los sistemas de ósmosis inversa (RO) generan un concentrado con alta carga de sales '
        'disueltas. Esa corriente residual es difícil de manejar, en especial en plantas de '
        'tratamiento ubicadas tierra adentro, donde no existe la opción de descarga al mar. '
        'Una segunda etapa de ósmosis inversa puede reducir aún más el volumen, pero exige mayor '
        'presión osmótica, bombas de mayor presión y equipos y materiales más resistentes; el '
        'costo de tratamiento se incrementa y limita su aplicación.')
    par('Frente a esa restricción, la adición de etanol al concentrado RO1 se plantea como una '
        'alternativa de tratamiento: el solvente modifica la solubilidad de las sales y favorece '
        'su precipitación, con posibilidad de separar el sólido y recuperar una fase acuosa para '
        'su reúso en el proceso. La viabilidad técnica de esta ruta en concentrados reales de '
        'agua de mina, su eficiencia de separación y el efecto de las condiciones de operación '
        'requieren evaluación experimental controlada.')
    par('El problema de investigación se centra en determinar, a escala de laboratorio, la '
        'eficiencia con que el etanol precipita sales del concentrado RO1 y en qué medida las '
        'condiciones de operación influyen en la separación sólido-líquido y en la calidad del '
        'agua producto. La respuesta busca aportar evidencia para valorar esta alternativa frente '
        'al manejo convencional del concentrado en plantas de tratamiento de agua.')

    h2('1.2 Formulación del problema')
    par('Problema general: ¿Cómo se comportarán, a escala de laboratorio, la precipitación de '
        'sales, la separación sólido-líquido y las características del agua producto al variar la '
        'temperatura de extracción, la relación etanol/concentrado, el ciclo de recuperación del '
        'etanol y el tratamiento alcalino aplicado al concentrado RO1?')
    par('Problemas específicos:', bold=True, keep_next=True, after=2)
    numbered(['¿Cómo variará el porcentaje de sal precipitada y el comportamiento de filtración de los pre-ensayos de relación 70:30 al cambiar la temperatura de contacto?', '¿Cómo varía el porcentaje de sal precipitada con la temperatura en las relaciones 70:30 y 85:15, y qué diferencia se registra entre 85:15 y 95:5 a 50 °C?', '¿Cómo cambiarán los indicadores de precipitación y la concentración de etanol (°GL) recuperada durante los ciclos sucesivos de destilación fraccionada y reuso?', '¿Qué efecto tendrán los ensayos de alcalinización para la precipitación de sales con NaOH y Ca(OH)₂ sobre la concentración de boro y la sal precipitada, en comparación con los ensayos sin alcalinización?', '¿Qué limitaciones de procedimiento, medición, cálculo y registro condicionarán la interpretación de los resultados de laboratorio?'])

    h2('1.3 Objetivos')
    par('Objetivo general: Evaluar, a escala de laboratorio, cómo varían la precipitación de sales, '
        'la separación sólido-líquido y las características del agua producto según la temperatura, '
        'la relación etanol/concentrado, la recuperación del etanol y el tratamiento alcalino del concentrado RO1.')
    par('Objetivos específicos:', bold=True, keep_next=True, after=2)
    numbered(['Evaluar el efecto de la temperatura de contacto sobre el porcentaje de sal precipitada y el comportamiento de filtración en pre-ensayos de relación 70:30.', 'Analizar la variación del porcentaje de sal precipitada frente a la temperatura en las relaciones 70:30 y 85:15, y comparar descriptivamente 85:15 frente a 95:5 a la condición común de 50 °C.', 'Analizar la variación de los indicadores de precipitación y de la concentración de etanol (°GL) recuperada durante los ciclos de destilación fraccionada y reuso.', 'Determinar el efecto de los ensayos de alcalinización para la precipitación de sales con NaOH y Ca(OH)₂ sobre la concentración de boro y la sal precipitada, respecto de los ensayos sin alcalinización.', 'Identificar las limitaciones de procedimiento, medición, cálculo y registro que condicionen la interpretación de los resultados de laboratorio.'])

    h2('1.4 Justificación')
    h3('1.4.1 Teórica')
    par('El proyecto aportará evidencia de laboratorio sobre la cristalización fraccionada inducida '
        'por un solvente miscible (etanol) en concentrados de RO1, un mecanismo distinto de la '
        'extracción direccional con solventes (DSE) y de la extracción por cambio térmico (TSSE). '
        'Los resultados permitirán describir cómo la temperatura, la proporción de solvente y la '
        'alcalinización modifican la precipitación de sales y la calidad del agua producto, y '
        'delimitar el alcance de ese mecanismo frente a las tecnologías con solventes inmiscibles '
        'reportadas en la literatura.')
    h3('1.4.2 Práctica')
    par('Ordenar las condiciones de laboratorio servirá para seleccionar temperatura y relación de '
        'solvente, y para reconocer los equilibrios entre precipitación de sales, comportamiento '
        'de filtración, recuperación de etanol y calidad del producto antes de plantear cualquier '
        'evaluación a otra escala.')
    h3('1.4.3 Metodológica')
    par('El método mantendrá separados los grupos de ensayo y las fuentes analíticas, dejará '
        'constancia de incertidumbres y errores y no extrapolará los ensayos de laboratorio a otra '
        'escala. Los promedios se calcularán solo dentro de grupos con procedimiento identificable.')

    h2('1.5 Delimitantes de la investigación')
    bullets([
        'Teórica: cristalización inducida por solvente miscible, precipitación de sales, '
        'sedimentación y filtración, destilación y recuperación de etanol, y calidad del agua de '
        'proceso.',
        'Temporal: el trabajo experimental se desarrollará en un periodo aproximado de dos años, '
        'según las bitácoras del proyecto.',
        'Espacial: laboratorio de la planta de tratamiento de agua de mina de una operación minera '
        'ubicada en zona interior del país; se reserva la identificación de la operación.',
        'Experimental: ensayos de laboratorio a escala de banco para evaluar el tratamiento del '
        'concentrado RO1 con etanol, considerando la temperatura de contacto, la relación '
        'etanol/concentrado, la recuperación del solvente y la alcalinización (NaOH o Ca(OH)₂) como '
        'ensayos independientes; el alcance se limita a resultados de laboratorio.',
        'No se concluirá potabilidad, cumplimiento normativo, viabilidad económica ni rendimiento '
        'industrial con los datos de laboratorio.',
    ])


def capitulo2():
    h1('II. MARCO TEÓRICO', page_break=True)
    h2('2.1 Antecedentes de investigación')
    h3('2.1.1 Antecedentes internacionales')
    par('Bajpayee et al. (2011) describieron directional solvent extraction (DSE) con ácido '
        'decanoico: el solvente orgánico disuelve una parte del agua de la salmuera, rechaza los '
        'iones y libera el agua al enfriarse, aprovechando la dependencia térmica de la solubilidad. '
        'El artículo demuestra el concepto a baja temperatura y no analiza precipitación inducida '
        'por etanol. La patente US 8,119,007 B2 (Bajpayee et al., 2012) detalla la secuencia de '
        'calentamiento, extracción y enfriamiento con precipitación de agua. Su carácter patentario '
        'la convierte en descripción de un procedimiento divulgado; no es validación independiente '
        'de desempeño.')
    par('Sanap et al. (2015) estudiaron la partición de agua en ácido octanoico y la modelaron con '
        'e-UNIQUAC. Para la configuración modelada reportaron un consumo eléctrico equivalente '
        'cercano a 30 kWh/m³ de agua libre de sal, frente a 3–5 kWh/m³ de la RO, y un contactor '
        'severamente pinzado con alrededor de tres etapas teóricas efectivas. Son resultados de un '
        'proceso específico con ácido octanoico. No describen el proceso con etanol. El antecedente '
        'enseña que ninguna extracción con solventes es eficiente por definición: solvente, '
        'equilibrio, diseño del contacto, pérdidas y recuperación deciden la viabilidad.')
    par('Boo et al. (2019, 2020) describieron la desalación de salmueras hipersalinas por extracción '
        'con solvente de cambio térmico (TSSE), sin membrana ni evaporación del agua, y la '
        'extendieron a salmueras de salinidad ultraalta en esquemas de descarga líquida cero. '
        'Trabajaron con soluciones de NaCl de alta salinidad y ciclos de extracción semicontinua. '
        'El mecanismo descansa en la dependencia térmica de la solubilidad y partición del agua en '
        'solventes amínicos. Forma una familia distinta de la DSE con ácidos grasos y de la '
        'cristalización inducida por etanol. Sus eficiencias no se trasladan a esta tesis; aportan '
        'contexto tecnológico.')
    par('Guo et al. (2021) presentaron el líquido iónico [emim][Tf₂N] como solvente direccional, '
        'con mayor rendimiento de agua que el ácido decanoico en las condiciones estudiadas, y lo '
        'acompañaron con simulaciones moleculares y análisis energético. Foo et al. (2022) '
        'revisaron las separaciones acuosas impulsadas por solvente y distinguieron la extracción '
        'de agua de la cristalización fraccionada. Shah et al. (2022) revisaron las tecnologías '
        'para salmueras de alta salinidad, con sus desafíos de incrustación, energía y manejo. Las '
        'tres fuentes sitúan el experimento con etanol: la motivación es la separación de salmueras, '
        'pero el mecanismo de la publicación previa es una cristalización inducida por solvente '
        'miscible, no una extracción con solvente direccional del tipo DSE o TSSE.')

    h3('2.1.2 Antecedentes nacionales')
    par('Vásquez Salazar et al. (2024), publicación del equipo de investigación en la que participó '
        'uno de los tesistas, evaluaron el etanol como solvente para tratar concentrado de RO de '
        'agua de mina pretratada. El estudio pertenece al mismo programa experimental del que surge '
        'este proyecto. El artículo reportó un TDS inicial de 47 115,6 mg/L. Los pre-ensayos de '
        'relación 70:30 se hicieron a 300 rpm durante 5 min, con 20 min de sedimentación, y '
        'cubrieron 20, 40 y 55 °C; la sal precipitada fue 9,16 %, 7,81 % y 7,02 %, respectivamente. '
        'La temperatura más baja dejó el mayor porcentaje gravimétrico, aunque también cristales '
        'pequeños y filtración lenta. A 40–55 °C la torta resultó más robusta y filtró mejor. Los '
        'ensayos posteriores compararon las proporciones 70:30, 85:15 y 95:5; para 85:15 con '
        'etanol 96°GL en los ensayos de destilación fraccionada se reportó 13,31 %. La salinidad del '
        'agua producto bajó entre 44 y 48 % según el ciclo, con remoción elevada de sulfato y '
        'calcio; boro y litio quedaron como limitaciones. Los valores del artículo se citan como '
        'resultados publicados y sirven de antecedente del presente proyecto.')
    par('Los antecedentes nacionales directos se concentran en la publicación del equipo. No se '
        'identificaron otros estudios peruanos sobre desalinización de concentrado RO1 con etanol '
        'a escala de laboratorio en el material consultado.')

    h2('2.2 Bases teóricas')
    h3('2.2.1 Diferencia entre DSE, TSSE y SDFC')
    par('La DSE emplea un solvente orgánico de baja miscibilidad acuosa que disuelve agua de forma '
        'selectiva y rechaza sales; los cambios de temperatura cargan y descargan el agua. La TSSE '
        'usa solventes cuya solubilidad de agua cambia fuertemente con la temperatura y separa agua '
        'y solvente mediante ciclos térmicos, a menudo con aminas. La SDFC, en cambio, añade un '
        'solvente miscible que actúa como antisolvente, reduce la solubilidad de las sales y '
        'precipita sólidos. La publicación previa clasifica el proceso con etanol dentro de la SDFC. '
        'Algunos rótulos del proyecto conservan la expresión «extracción direccional»; se mantiene '
        'como nomenclatura histórica del registro, junto a la descripción precisa del mecanismo '
        'observado.')
    h3('2.2.2 Etanol como antisolvente y precipitación de sales')
    par('El etanol es miscible con agua. Su adición modifica las interacciones del medio, la '
        'actividad del agua y el equilibrio de solubilidad de los electrolitos; la reducción de '
        'solubilidad lleva a sobresaturación, nucleación y crecimiento cristalino. La cantidad de '
        'precipitado y su separación dependen de la composición de la salmuera, la proporción de '
        'etanol, la concentración de etanol (°GL), la temperatura, la velocidad de adición, la '
        'intensidad de mezcla, el tiempo de contacto y la sedimentación. En un sistema '
        'multicomponente no cabe asignar el sólido a una sal concreta sin análisis mineralógico o '
        'químico del precipitado. Los sistemas miscibles como este se distinguen de los solventes '
        'direccionales no miscibles, y por eso los hallazgos DSE y TSSE entran como contexto '
        'comparativo y no como fundamento mecanístico.')
    h3('2.2.3 Nucleación, crecimiento, aglomeración y comportamiento de filtración')
    par('La nucleación forma núcleos sólidos en una solución sobresaturada y el soluto los hace '
        'crecer. La temperatura y la velocidad con que cambia la composición modifican la densidad '
        'de núcleos y la morfología. Una población grande de cristales finos retiene líquido, '
        'obstruye el medio y filtra despacio; las partículas agregadas y las tortas permeables '
        'facilitan la operación. Un porcentaje mayor de masa precipitada no garantiza mejor '
        'desempeño global: hay que leerlo junto con la masa recuperada, la turbidez y las '
        'observaciones, el volumen de refinado y los resultados de filtración.')
    h3('2.2.4 Variables de proceso a escala de laboratorio')
    par('La relación de solvente fija la cantidad de etanol frente al concentrado. En el programa '
        'experimental, algunos grupos combinan relación nominal y volúmenes totales sobre bases '
        'distintas; cada grupo se analiza con sus volúmenes y etiquetas originales. La temperatura '
        'afecta solubilidad, velocidad de nucleación, crecimiento y viscosidad. La agitación '
        '(300 rpm en varios protocolos) promueve la mezcla, aunque no uniformiza por sí sola el '
        'historial térmico ni la velocidad de adición. Los tiempos reportados de contacto (5 min) '
        'y sedimentación (20 min) corresponden a cada ensayo y no se presumen en todos los grupos.')
    h3('2.2.5 Sedimentación y filtración al vacío')
    par('La sedimentación separa sólidos por gravedad. El volumen de refinado no equivale a masa '
        'seca ni a eficiencia de recuperación si faltan densidad y composición. La filtración de '
        'laboratorio con papel o membrana —0,45 o 1 µm según el ensayo— depende del tamaño de '
        'partícula, la carga de torta, la presión de vacío, el área y las propiedades del filtro. '
        'Comparar caudales o número de filtros exige conservar el tipo de papel y el área. Las '
        'observaciones cualitativas no sustituyen mediciones replicadas.')
    h3('2.2.6 Destilación simple y fraccionada; recuperación de etanol')
    par('La destilación separa por equilibrio vapor-líquido y volatilidad relativa. Una columna '
        'Vigreux aporta contacto vapor-líquido y permite la separación fraccionada, cuya eficiencia '
        'depende de la carga, el calentamiento, el reflujo, la geometría, las pérdidas y el control '
        'térmico. El destilado se caracterizará por su concentración de etanol (°GL) y su volumen; '
        'el balance de etanol exigirá el volumen y la concentración de etanol de alimentación, '
        'destilado, agua producto y pérdidas, con la corrección por temperatura correspondiente.')
    h3('2.2.7 Calidad del agua producto')
    par('La conductividad eléctrica es una medida conjunta de la movilidad y la cantidad de iones; '
        'no reemplaza el TDS ni la concentración de cada analito. El pH es una escala logarítmica. '
        'La dureza representa sobre todo calcio y magnesio expresados sobre una base dada. '
        'Sulfatos, cloruros, metales, boro y otros analitos exigen procedimientos químicos '
        'específicos. Los reportes experimentales contienen concentraciones de agua producto, '
        'extracto, refinado y sales; algunos valores quedan bajo el límite de detección o arrastran '
        'unidades incompletas. El uso del agua depende del análisis completo y de la norma '
        'aplicable, no de una sola medida.')
    h3('2.2.8 Métricas de desempeño')
    bullets([
        'Porcentaje de sal precipitada (métrica interna %Psalt): se conserva la fórmula y el '
        'denominador definido. Llamarlo «remoción de TDS» exige demostrar equivalencia.',
        'Reducción de analito: (C_feed − C_producto)/C_feed × 100, aplicable cuando muestras, '
        'base, método y unidades son comparables.',
        'Pérdida volumétrica de etanol: se usa la fórmula declarada en cada caso, con las '
        'entradas volumétricas y la corrección por temperatura verificadas.',
        'Concentración de etanol recuperada: se compara el °GL corregido a temperatura de '
        'referencia y se distinguen alimentación, destilado y residuo.',
        'Comportamiento de filtración: se describen caudal, turbidez y observaciones donde estén '
        'registrados; la permeabilidad exige presión, área y tiempo completos.',
    ])
    h3('2.2.9 Seguridad y ética')
    par('El etanol es inflamable y se calienta durante el proceso. Los protocolos describen solo '
        'las medidas de seguridad realmente implementadas; no se añaden ventilación, EPP, puesta '
        'a tierra, calibración, permisos ni disposición de residuos que no consten. La Directiva '
        'N.° 004 de la UNAC fija la responsabilidad de los autores sobre la información que emiten '
        '(Universidad Nacional del Callao, 2022). Los datos crudos, los promedios, los resultados '
        'de terceros y las afirmaciones interpretativas se presentan por separado.')

    h2('2.3 Marco conceptual')
    for term, definition in [
        ('Concentrado RO1', 'corriente de rechazo de ósmosis inversa utilizada como alimentación de '
         'los ensayos de laboratorio.'),
        ('SDFC', 'cristalización fraccionada inducida por solvente; describe el efecto del etanol '
         'miscible sobre la precipitación.'),
        ('DSE', 'extracción direccional de agua a una fase rica en solvente direccional; se discute '
         'como tecnología relacionada pero distinta.'),
        ('Refinado / residuo', 'corriente que contiene la mayor parte del sólido precipitado en la '
         'nomenclatura experimental.'),
        ('Extracto', 'corriente superior o clarificada de la nomenclatura de los ensayos.'),
        ('%Psalt', 'indicador interno de sal precipitada de cada caso; su fórmula y base se cotejan '
         'antes de comparar grupos.'),
        ('°GL', 'concentración de etanol en grados Gay-Lussac, corregida a temperatura de '
         'referencia según el alcoholímetro y el procedimiento documentado.'),
    ]:
        par(f'{term}: {definition}', boldlead=term + ':')

    h2('2.4 Definición de términos básicos')
    for term, definition in [
        ('Antisolvente', 'componente que, al añadirse, disminuye la solubilidad de uno o más '
         'solutos en el medio.'),
        ('Sobresaturación', 'estado en el que la concentración excede el equilibrio de solubilidad '
         'en las condiciones dadas.'),
        ('Torta de filtración', 'capa de sólidos retenida y acumulada en el medio filtrante.'),
        ('Agua producto', 'corriente acuosa recogida tras la destilación, según el registro. El '
         'nombre no implica calidad para consumo.'),
        ('Recuperación de etanol', 'fracción del etanol de alimentación recuperada como destilado, '
         'calculada con datos y base especificados.'),
    ]:
        par(f'{term}: {definition}', boldlead=term + ':')


def capitulo3():
    h1('III. HIPÓTESIS Y VARIABLES', page_break=True)
    h2('3.1 Hipótesis')
    par('Hipótesis general de trabajo: En los ensayos de laboratorio, la temperatura, la relación '
        'etanol/concentrado, el ciclo de recuperación del etanol y el tratamiento alcalino se asociarán con diferencias en '
        'el porcentaje de sal precipitada y en las características de separación y del agua '
        'producto.')
    par('Hipótesis específicas:', bold=True, keep_next=True, after=2)
    numbered(['A menor temperatura de contacto (20 °C) se obtendrá un mayor porcentaje de sal precipitada en los pre-ensayos de relación 70:30, aunque con filtración más lenta (menor velocidad de filtración) que a 40 y 55 °C.', 'El porcentaje de sal precipitada variará con la temperatura según la relación en 70:30 y 85:15, y la comparación a 50 °C entre 85:15 y 95:5 permitirá apreciar el efecto del mayor contenido de etanol sin variar la temperatura.', 'La concentración de etanol (°GL) recuperada y el porcentaje de sal precipitada variarán ligeramente a lo largo de los ciclos de destilación fraccionada y reuso.', 'Los ensayos de alcalinización para la precipitación de sales con NaOH y Ca(OH)₂ modificarán la concentración de boro y la sal precipitada respecto de los ensayos sin alcalinización, con respuestas distintas según el reactivo y el pH.'])
    par('Las hipótesis específicas se contrastarán como tendencias descriptivas. La lectura causal '
        'exigiría réplicas independientes, aleatorización y control de variables; si el asesor '
        'solicita prueba inferencial, se definirá el diseño estadístico sobre datos crudos y un '
        'plan experimental comprobable.')

    h2('3.1.1 Operacionalización de variable')
    add_table(
        2,
        ['Variable', 'Tipo', 'Definición / indicadores', 'Unidad', 'Fuente / método'],
        [
            ['Temperatura de extracción', 'Independiente',
             'Condición térmica del contacto etanol/concentrado; 20, 40, 55 °C en los pre-ensayos '
             'de relación 70:30 y valores específicos por grupo.', '°C',
             'Termómetro; registros de ensayo.'],
            ['Relación etanol/concentrado', 'Independiente',
             'Volúmenes y proporción nominal de cada ensayo (70:30, 85:15, 95:5).', 'V/V',
             'Protocolos; registros de ensayo.'],
            ['Ciclo de recuperación; concentración de etanol (°GL)', 'Independiente',
             'Etanol virgen o recuperado; número de ciclo y concentración de etanol (°GL) '
             'corregida.', 'Ciclo; °GL', 'Alcoholímetro; registros de ensayo.'],
            ['Condición de alcalinización (agente, dosis y pH medido)', 'Independiente',
             'Uso de NaOH o lechada de Ca(OH)₂; agente, dosis y pH medido.', 'Tipo; mL; pH',
             'Registros de ensayo; no combinar reactivos.'],
            ['Precipitación de sales', 'Dependiente',
             'Masa seca y %Psalt según la fórmula definida.', 'g; %',
             'Balanza analítica; gravimetría.'],
            ['Separación sólido-líquido', 'Dependiente',
             'Volumen de refinado, velocidad de filtración, turbidez y observaciones.',
             'mL; mL/min; NTU', 'Probetas; cronómetro; turbidímetro; registros.'],
            ['Calidad del agua producto', 'Dependiente',
             'CE, pH, TDS, sulfatos, cloruros, boro y otros analitos.',
             'mS/cm; mg/L; ppm', 'Conductímetro; pH-metro; análisis externo.'],
        ],
        widths=[3.2, 2.6, 4.5, 1.6, 3.1],
        fontsize=8,
        center_cols={1, 3},
    )


def capitulo4():
    h1('IV. METODOLOGÍA DEL PROYECTO', page_break=True)
    h2('4.1 Diseño metodológico')
    par('El proyecto se desarrollará como una investigación aplicada, cuantitativa y experimental '
        'de laboratorio. El diseño será experimental, con grupos de ensayo no completamente factoriales: '
        'entre grupos cambian la relación etanol/concentrado, la temperatura, el filtro y el régimen '
        'de destilación. La unidad de análisis será el ensayo individual cuando existan valores '
        'crudos y el grupo cuando solo se conserve un promedio. Las réplicas técnicas no se '
        'contarán como réplicas experimentales independientes.')
    h2('4.2 Método de investigación')
    par('El método será experimental-descriptivo. Se ejecutarán ensayos controlados de contacto '
        'etanol/concentrado, sedimentación, filtración, destilación y alcalinización, y se registrarán '
        'las condiciones y mediciones de cada ensayo. La comparación se realizará de forma descriptiva '
        'dentro de grupos con procedimiento identificable, sin combinar ensayos con protocolos '
        'distintos.')
    h2('4.3 Población y muestra')
    par('La población estará constituida por los ensayos de laboratorio de desalinización y '
        'cristalización de concentrado RO1 por contacto con etanol. La muestra comprenderá los '
        'pre-ensayos de temperatura a relación 70:30 (20, 40 y 55 °C), los ensayos de relación '
        '85:15 y 95:5, los ciclos de recuperación de etanol y los ensayos de alcalinización para la '
        'precipitación de sales con Ca(OH)₂ y NaOH. La composición prevista se presenta en la '
        'Tabla 3.')
    add_table(
        3,
        ['Grupo de ensayo', 'Condición', 'N.º de ensayos'],
        [
            ['Pre-ensayos de temperatura 70:30', '20 °C (1), 40 °C (7), 55 °C (6)', '14'],
            ['Ensayos de relación 85:15, destilación simple', '50 °C', '9'],
            ['Ensayos de relación 85:15, destilación fraccionada', '25 °C', '1'],
            ['Ensayos de relación 95:5, destilación simple', '50 °C', '5'],
            ['Ciclos de recuperación 85:15', '1.ª (16), 2.ª (12), 3.ª (11)', '39'],
            ['Ensayos de alcalinización con Ca(OH)₂',
             '85:15 (26), 70:30 (13), 50:50 (9); pH 8,5 / 10 / 12', '48'],
            ['Ensayo de alcalinización con NaOH', '85:15; pH ≈ 11,8', '1'],
            ['Total', '', '117'],
        ],
        widths=[8.5, 4.5, 2.0],
        fontsize=8,
        center_cols={2},
        source='Fuente: elaboración propia a partir del programa experimental.',
    )

    h2('4.4 Lugar de estudio y periodo desarrollado')
    par('Los ensayos se desarrollarán en el laboratorio de la planta de tratamiento de agua de '
        'mina de una operación minera ubicada en zona interior del país. Se reserva la '
        'identificación de la operación. El periodo de ejecución será de aproximadamente dos años, '
        'según las bitácoras del proyecto.')

    h2('4.5 Técnicas e instrumentos para la recolección de la información')
    par('La recolección combinará observación directa, medición instrumental y registro en '
        'bitácora. Se aplicarán técnicas gravimétricas, volumétricas, conductimétricas, '
        'potenciométricas y de destilación. Los ensayos se ejecutarán con el equipo y material '
        'disponible en el laboratorio: prueba de jarras VELP JLT4, pera de decantación, kitasato '
        'con bomba de vacío, filtros de 0,45 µm y 1 µm, balanza analítica, estufa, conductímetro, '
        'pH-metro, fotómetro, alcoholímetro y sistema de destilación fraccionada con columna '
        'Vigreux. La Tabla 4 resume técnicas, instrumentos y variables.')
    add_table(
        4,
        ['Variable / técnica', 'Instrumento o material', 'Registro / producto'],
        [
            ['Temperatura de contacto',
             'Termómetro Hanna HI98501 / HI145-00; prueba de jarras VELP JLT4',
             'Temperatura de mezcla (°C).'],
            ['Relación etanol/concentrado',
             'Probeta Borosil 1000 mL; probetas Eurolab 100 y 250 mL; fiola Normax 250 mL',
             'Volúmenes (mL).'],
            ['Separación sólido-líquido',
             'Pera de decantación Kyntell 1000 mL; kitasato Isolab 1000 mL; bomba de vacío Rocker '
             '610; filtros Pall 47 mm de 0,45 y 1 µm',
             'Volumen de refinado (mL); tiempo (min); turbidez (NTU).'],
            ['Precipitación de sales',
             'Balanza analítica Henkel Bq003 (0,001 g); estufa Eurolab',
             'Masa seca (g); %Psalt.'],
            ['Destilación y recuperación',
             'Balón de 3 bocas Biohall 1000 mL; manta calefactora Thermo Scientific Electrothermal; '
             'columna Vigreux; alcoholímetro Eurotech',
             'Volumen destilado (mL); °GL; pérdidas (%).'],
            ['Calidad del agua producto',
             'Conductímetro WTW cond 3210; pH-metro; fotómetro Water-I.D. Primelab 2.0; análisis '
             'externo',
             'CE (mS/cm); pH; TDS (mg/L); concentración de cada analito.'],
        ],
        widths=[3.5, 6.5, 5.0],
        fontsize=8,
    )
    par('Las marcas, modelos, resoluciones y condiciones de calibración se registrarán cuando '
        'consten en las bitácoras. Las muestras para análisis externo se preservarán y se remitirán '
        'a un laboratorio acreditado (CERTIMIN) según los métodos correspondientes.')

    h2('4.6 Análisis y procesamiento de datos')
    par('El análisis será descriptivo y comparativo. Se construirá una base de datos con el grupo, '
        'el ensayo, las variables, la unidad, la fórmula y la fuente analítica. Se calcularán '
        'medias, desviaciones estándar, rangos y tamaños de muestra por grupo cuando existan '
        'valores crudos. Los promedios se presentarán solo dentro de grupos con procedimiento '
        'identificable. No se aplicarán pruebas inferenciales ni modelos de significancia: el '
        'diseño no cuenta con réplicas independientes balanceadas ni con aleatorización '
        'documentada. Las comparaciones entre grupos se harán de forma descriptiva y se señalará '
        'el n desigual.')
    par('Se distinguirán los valores promedio ya consignados en los registros de los promedios '
        'recalculados a partir de los ensayos. Cuando una fórmula cubra solo un subconjunto de '
        'ensayos por datos faltantes, se consignará ese n y no se atribuirá el promedio a todas las '
        'filas. Los resultados se presentarán en tablas y figuras con número, título, leyenda y '
        'fuente.')

    h2('4.7 Aspectos éticos en investigación')
    par('El estudio se regirá por los principios de trazabilidad, honestidad científica y uso '
        'responsable de la información. Los datos crudos, los promedios, los resultados de terceros '
        'y las afirmaciones interpretativas se presentarán por separado. Los trabajos de terceros se '
        'citarán y sus figuras se reproducirán solo cuando proceda, con atribución o permiso. La '
        'Directiva N.° 004-2022-R de la UNAC fija la responsabilidad de los autores sobre la '
        'información que emiten (Universidad Nacional del Callao, 2022).')


def capitulo5():
    h1('V. CRONOGRAMA DE ACTIVIDADES', page_break=True)
    par('El cronograma tentativo se desarrollará en cuatro meses. Las actividades se organizarán '
        'por etapas y podrán ajustarse según la disponibilidad del laboratorio y de los servicios '
        'analíticos.')
    add_table(
        5,
        ['N.º', 'Actividad', 'Mes 1', 'Mes 2', 'Mes 3', 'Mes 4'],
        [
            ['1', 'Revisión bibliográfica y actualización del marco teórico', 'X', '', '', ''],
            ['2', 'Diseño y validación del protocolo experimental; preparación de soluciones y '
             'calibración de equipos', 'X', 'X', '', ''],
            ['3', 'Pre-ensayos de temperatura a relación 70:30 (20, 40 y 55 °C)', '', 'X', '', ''],
            ['4', 'Ensayos de relación 85:15 y 95:5 (destilación simple)', '', 'X', '', ''],
            ['5', 'Ciclos de destilación fraccionada y reuso de etanol', '', '', 'X', ''],
            ['6', 'Ensayos de alcalinización para la precipitación de sales con Ca(OH)₂ y NaOH',
             '', '', 'X', ''],
            ['7', 'Análisis fisicoquímico de muestras y procesamiento de datos', '', '', 'X', 'X'],
            ['8', 'Redacción del informe y revisión con el asesor', '', '', '', 'X'],
            ['9', 'Sustentación del proyecto', '', '', '', 'X'],
        ],
        widths=[1.0, 7.0, 1.75, 1.75, 1.75, 1.75],
        fontsize=8,
        center_cols={0, 2, 3, 4, 5},
    )


def capitulo6():
    h1('VI. PRESUPUESTO', page_break=True)
    par('El presupuesto se estimó a partir del consumo de reactivos del programa experimental y de '
        'precios referenciales de mercado consultados en diciembre de 2026. Los costos no incluyen '
        'la inversión en equipos, que se considera disponible en el laboratorio.')
    h2('6.1 Consumo estimado de reactivos')
    add_table(
        6,
        ['Grupo de ensayos', 'N.º', 'Etanol por ensayo (mL)', 'Etanol total (L)',
         'Solución de Ca(OH)₂ al 10 % (mL)', 'Ca(OH)₂ (g)'],
        [
            ['Pre-ensayos 70:30 a 20 °C', '1', '560', '0,56', '—', '—'],
            ['Pre-ensayos 70:30 a 40 °C', '7', '560', '3,92', '—', '—'],
            ['Pre-ensayos 70:30 a 55 °C', '6', '560', '3,36', '—', '—'],
            ['Ensayos de relación 85:15, destilación simple', '9', '680', '6,12', '—', '—'],
            ['Ensayos de relación 85:15, destilación fraccionada', '1', '680', '0,68', '—', '—'],
            ['Ensayos de relación 95:5, destilación simple', '5', '760', '3,80', '—', '—'],
            ['Ciclos 85:15, 1.ª destilación', '16', '680', '10,88', '—', '—'],
            ['Ciclos 85:15, 2.ª destilación', '12', '680', '8,16', '—', '—'],
            ['Ciclos 85:15, 3.ª destilación', '11', '680', '7,48', '—', '—'],
            ['Alcalinización con Ca(OH)₂, 85:15', '26', '680', '17,68', '71,75', '7,18'],
            ['Alcalinización con Ca(OH)₂, 70:30', '13', '595', '7,74', '55,65', '5,57'],
            ['Alcalinización con Ca(OH)₂, 50:50', '9', '350', '3,15', '57,45', '5,75'],
            ['Alcalinización con NaOH', '1', '680', '0,68', '—', '—'],
            ['Total', '117', '—', '74,20', '184,85', '18,49'],
        ],
        widths=[6.0, 1.0, 2.2, 1.8, 2.2, 1.8],
        fontsize=8,
        center_cols={1, 2, 3, 4, 5},
        source='Fuente: elaboración propia a partir del programa experimental. El consumo bruto de '
               'etanol asciende a 74,20 L. Con el reuso del etanol recuperado en los ciclos de '
               'destilación fraccionada, la demanda neta de etanol fresco se estima en 59,85 L; '
               'para el presupuesto se consideran 80 L (cuatro tambores de 20 L).',
    )
    h2('6.2 Presupuesto estimado')
    add_table(
        7,
        ['N.º', 'Rubro / ítem', 'Unidad', 'Cantidad', 'Precio unitario (S/)', 'Total (S/)'],
        [
            ['1', 'Etanol 96°GL (tambor de 20 L)', 'tambor', '4', '290,00', '1 160,00'],
            ['2', 'Hidróxido de calcio, Ca(OH)₂ (reactivo)', 'kg', '1', '25,00', '25,00'],
            ['3', 'Hidróxido de sodio, NaOH (escamas)', 'kg', '1', '13,00', '13,00'],
            ['4', 'Agua destilada / desionizada', 'L', '20', '4,00', '80,00'],
            ['5', 'Filtros de membrana 0,45 µm, 47 mm (caja ×100)', 'caja', '1', '185,00', '185,00'],
            ['6', 'Filtros de fibra de vidrio 1 µm, 47 mm (caja ×100)', 'caja', '2', '95,00', '190,00'],
            ['7', 'Frascos de muestra, etiquetas y material de embalaje', 'lote', '1', '150,00',
             '150,00'],
            ['8', 'Insumos de protección personal (guantes, gafas, mascarillas)', 'lote', '1',
             '150,00', '150,00'],
            ['9', 'Reactivos auxiliares y patrones de calibración', 'lote', '1', '250,00', '250,00'],
            ['10', 'Servicios de análisis fisicoquímico externo (CERTIMIN: ICP, aniones, TOC; '
             '~20 muestras)', 'servicio', '1', '4 000,00', '4 000,00'],
            ['11', 'Calibración y verificación de equipos', 'servicio', '1', '300,00', '300,00'],
            ['12', 'Materiales de escritorio, impresión y empastado', 'lote', '1', '150,00', '150,00'],
            ['', 'Subtotal', '', '', '', '6 653,00'],
            ['', 'Imprevistos (5 %)', '', '', '', '332,65'],
            ['', 'Total estimado', '', '', '', '6 985,65'],
        ],
        widths=[1.0, 5.2, 1.5, 1.8, 2.6, 2.9],
        fontsize=8,
        center_cols={0, 2, 3, 4, 5},
        source='Fuente: elaboración propia. Precios referenciales de mercado consultados en '
               'diciembre de 2026: etanol 96°GL S/ 290,00/tambor de 20 L; filtros de membrana '
               '0,45 µm S/ 185,00/caja ×100; filtros de fibra de vidrio 1 µm S/ 95,00/caja ×100; '
               'NaOH S/ 13,00/kg. Los servicios analíticos y los insumos menores son estimaciones '
               'que deben cotizarse.',
    )


def referencias():
    h1('VII. REFERENCIAS BIBLIOGRÁFICAS', page_break=True)
    refs = [
        'BAJPAYEE, A.; LUO, T.; MUTO, A.; CHEN, G. Very low temperature membrane-free desalination '
        'by directional solvent extraction. En: Energy & Environmental Science. 2011, vol. 4, '
        'pp. 1672–1675. Disponible en: https://doi.org/10.1039/C1EE01027A.',
        'BAJPAYEE, A.; KRAEMER, D.; MUTO, A. J.; CHEN, G.; LIENHARD, J. H.; MIKIC, B. B. Water '
        'desalination using directional solvent extraction. Patente US 8,119,007 B2. Estados Unidos: '
        'United States Patent and Trademark Office, 2012.',
        'BOO, C.; WINTON, R. K.; CONWAY, K. M.; YIP, N. Y. Membrane-less and non-evaporative '
        'desalination of hypersaline brines by temperature swing solvent extraction. En: '
        'Environmental Science & Technology Letters. 2019, vol. 6, pp. 359–364. Disponible en: '
        'https://doi.org/10.1021/acs.estlett.9b00182.',
        'BOO, C.; BILLINGE, I. H.; CHEN, X.; SHAH, K.; YIP, N. Y. Zero liquid discharge of '
        'ultrahigh-salinity brines with temperature swing solvent extraction. En: Environmental '
        'Science & Technology. 2020, vol. 54, pp. 9124–9131. Disponible en: '
        'https://doi.org/10.1021/acs.est.0c02555.',
        'FOO, Z. H.; STETSON, C.; DACH, E.; DESHMUKH, A.; LEE, H.; MENON, A. K.; PRASHER, R.; '
        'YIP, N. Y.; LIENHARD, J. H.; WILSON, A. D. Solvent-driven aqueous separations for '
        'hypersaline brine concentration and resource recovery. En: Trends in Chemistry. 2022, '
        'vol. 4, n.º 12, pp. 1078–1093. Disponible en: https://doi.org/10.1016/j.trechm.2022.09.004.',
        'GUO, J.; TUCKER, Z. D.; WANG, Y.; ASHFIELD, B. L.; LUO, T. Ionic liquid enables highly '
        'efficient low temperature desalination by directional solvent extraction. En: Nature '
        'Communications. 2021, vol. 12, 437. Disponible en: '
        'https://doi.org/10.1038/s41467-020-20706-y.',
        'SANAP, D. B.; KADAM, K. D.; NARAYAN, M.; KASTHURIRANGAN, S.; NEMADE, P. R.; DALVI, V. H. '
        'Analysis of saline water desalination by directed solvent extraction using octanoic acid. '
        'En: Desalination. 2015, vol. 357, pp. 150–162. Disponible en: '
        'https://doi.org/10.1016/j.desal.2014.11.020.',
        'SENGUPTA, A. K. (ed.). Ion exchange and solvent extraction: A series of advances. Estados '
        'Unidos: CRC Press, 2007. [Verificar capítulo y páginas específicas; el PDF suministrado '
        'presenta el texto con codificación defectuosa.]',
        'SHAH, K. M.; BILLINGE, I. H.; CHEN, X.; FAN, H.; HUANG, Y.; WINTON, R. K.; YIP, N. Y. '
        'Drivers, challenges, and emerging technologies for desalination of high-salinity brines: '
        'A critical review. En: Desalination. 2022, vol. 538, 115827. Disponible en: '
        'https://doi.org/10.1016/j.desal.2022.115827.',
        'UNIVERSIDAD NACIONAL DEL CALLAO. Directiva N.° 004-2022-R: Directiva para la elaboración '
        'de proyecto e informe final de investigación de pregrado, posgrado, equipos, centros e '
        'institutos de investigación. Aprobada por Resolución Rectoral N.° 319-2022-R. Callao: UNAC, '
        '2022. Disponible en: https://www.gob.pe/institucion/unac/normas-legales/5682674-319-22-r.',
        'UNIVERSIDAD NACIONAL DEL CALLAO. Resolución de Consejo Universitario N.° 142-2026-CU: '
        'Aprobación de las líneas de investigación de la Universidad Nacional del Callao. Callao: '
        'UNAC, 2026.',
        'VÁSQUEZ SALAZAR, E. E.; HERNÁNDEZ, G. R.; VARGAS SAAVEDRA, J. A.; VILLEGAS ROMERO, H. J. '
        'Ethanol extraction desalination test using pre-treated mine wastewater concentrated by '
        'reverse osmosis. En: Desalination and Water Treatment. 2024, vol. 317, 100208. Disponible '
        'en: https://doi.org/10.1016/j.dwt.2024.100208.',
    ]
    for r in refs:
        add_reference(r)


def anexos():
    h1('VIII. ANEXOS', page_break=True)
    h2('Anexo 1. Matriz de consistencia')
    par('La matriz relaciona el problema, los objetivos, las hipótesis, las variables y la '
       'metodología del proyecto.', after=4)
    # Matriz de consistencia (Anexo 1): contenido sincronizado con el DOCX autoritativo.
    _matriz_header = ['Problema', 'Objetivo', 'Hipótesis', 'Variables/indicadores', 'Método']
    _matriz_rows = [['¿Cómo se comportarán, a escala de laboratorio, la precipitación de sales, la separación sólido-líquido y las características del agua producto al variar la temperatura de extracción, la relación etanol/concentrado, el ciclo de recuperación del etanol y el tratamiento alcalino aplicado al concentrado RO1?', 'Evaluar, a escala de laboratorio, cómo varían la precipitación de sales, la separación sólido-líquido y las características del agua producto según la temperatura, la relación etanol/concentrado, la recuperación del etanol y el tratamiento alcalino del concentrado RO1.', 'En los ensayos de laboratorio, la temperatura, la relación etanol/concentrado, el ciclo de recuperación del etanol y el tratamiento alcalino se asociarán con diferencias en el porcentaje de sal precipitada y en las características de separación y del agua producto.', 'Independientes: temperatura de extracción (°C); relación etanol/concentrado (V/V); ciclo de recuperación del etanol; concentración de etanol (°GL); condición de alcalinización (agente, dosis y pH medido; NaOH o Ca(OH)₂). Dependientes: precipitación de sales (masa seca, %Psalt); separación sólido-líquido (volumen de refinado, velocidad de filtración, turbidez); calidad del agua producto (CE, pH, TDS, concentración de cada analito).', 'Investigación aplicada, cuantitativa y experimental de laboratorio; diseño experimental con grupos de ensayo no completamente factoriales. Método experimental-descriptivo: ensayos controlados de contacto, sedimentación, filtración, destilación y alcalinización, con comparación descriptiva por grupos de procedimiento identificable.'], ['1. ¿Cómo variará el porcentaje de sal precipitada y el comportamiento de filtración de los pre-ensayos de relación 70:30 al cambiar la temperatura de contacto?', '1. Evaluar el efecto de la temperatura de contacto sobre el porcentaje de sal precipitada y el comportamiento de filtración en pre-ensayos de relación 70:30.', '1. A menor temperatura de contacto (20 °C) se obtendrá un mayor porcentaje de sal precipitada en los pre-ensayos de relación 70:30, aunque con filtración más lenta (menor velocidad de filtración) que a 40 y 55 °C.', 'Temperatura de contacto (°C: 20, 40 y 55); porcentaje de sal precipitada (%Psalt); comportamiento de filtración (volumen de refinado, velocidad de filtración, turbidez).', 'Pre-ensayos de relación 70:30 a 20, 40 y 55 °C; comparación descriptiva de la tendencia temperatura–%Psalt y del comportamiento de filtración (Tabla 3).'], ['2. ¿Cómo varía el porcentaje de sal precipitada con la temperatura en las relaciones 70:30 y 85:15, y qué diferencia se registra entre 85:15 y 95:5 a 50 °C?', '2. Analizar la variación del porcentaje de sal precipitada frente a la temperatura en las relaciones 70:30 y 85:15, y comparar descriptivamente 85:15 frente a 95:5 a la condición común de 50 °C.', '2. El porcentaje de sal precipitada variará con la temperatura según la relación en 70:30 y 85:15, y la comparación a 50 °C entre 85:15 y 95:5 permitirá apreciar el efecto del mayor contenido de etanol sin variar la temperatura.', 'Relación etanol/concentrado (70:30, 85:15 y 95:5, V/V); temperatura (°C); porcentaje de sal precipitada (%Psalt).', 'Análisis descriptivo de la relación temperatura–%Psalt en 70:30 y 85:15, y comparación puntual a 50 °C entre 85:15 y 95:5; esta última no se extendió a otras temperaturas por el consumo de etanol y su costo.'], ['3. ¿Cómo cambiarán los indicadores de precipitación y la concentración de etanol (°GL) recuperada durante los ciclos sucesivos de destilación fraccionada y reuso?', '3. Analizar la variación de los indicadores de precipitación y de la concentración de etanol (°GL) recuperada durante los ciclos de destilación fraccionada y reuso.', '3. La concentración de etanol (°GL) recuperada y el porcentaje de sal precipitada variarán ligeramente a lo largo de los ciclos de destilación fraccionada y reuso.', 'Ciclo de recuperación del etanol; concentración de etanol (°GL) destilado; porcentaje de sal precipitada (%Psalt); pérdidas de etanol.', 'Ciclos sucesivos de destilación fraccionada con columna Vigreux y reuso del etanol recuperado; comparación descriptiva por ciclo (Tabla 3).'], ['4. ¿Qué efecto tendrán los ensayos de alcalinización para la precipitación de sales con NaOH y Ca(OH)₂ sobre la concentración de boro y la sal precipitada, en comparación con los ensayos sin alcalinización?', '4. Determinar el efecto de los ensayos de alcalinización para la precipitación de sales con NaOH y Ca(OH)₂ sobre la concentración de boro y la sal precipitada, respecto de los ensayos sin alcalinización.', '4. Los ensayos de alcalinización para la precipitación de sales con NaOH y Ca(OH)₂ modificarán la concentración de boro y la sal precipitada respecto de los ensayos sin alcalinización, con respuestas distintas según el reactivo y el pH.', 'Condición de alcalinización (agente: NaOH o Ca(OH)₂, dosis y pH medido); concentración de boro (ppm); sal precipitada (%Psalt).', 'Ensayos de alcalinización para la precipitación de sales con NaOH y Ca(OH)₂ a distintos niveles de pH, contrastados de forma descriptiva con los ensayos sin alcalinización (Tabla 3).'], ['5. ¿Qué limitaciones de procedimiento, medición, cálculo y registro condicionarán la interpretación de los resultados de laboratorio?', '5. Identificar las limitaciones de procedimiento, medición, cálculo y registro que condicionen la interpretación de los resultados de laboratorio.', 'No aplica: las limitaciones metodológicas no se plantean como hipótesis.', '—', 'Estadística descriptiva (media, desviación estándar, rango y n) por grupo; comparación descriptiva entre grupos; sin pruebas inferenciales por falta de réplicas independientes balanceadas y aleatorización documentada. Las limitaciones de procedimiento, medición, cálculo y registro condicionan la comparación entre ensayos y la atribución causal; se declaran la trazabilidad, la honestidad científica y el uso responsable de la información.']]
    _mt = add_table(8, _matriz_header, _matriz_rows,
                      widths=[2.857, 2.963, 3.139, 2.557, 3.483],
                      fontsize=8, header_size=8.5)
    for _ri, _fill in ((2, 'F2F7FC'), (4, 'F2F7FC'), (6, 'F2F2F2')):
        for _cell in _mt.rows[_ri].cells:
            shade_cell(_cell, _fill)
    par('Población y muestra: Población: ensayos de laboratorio de desalinización y cristalización de concentrado RO1 por contacto con etanol. Muestra: 117 ensayos documentados (Tabla 3), entre pre-ensayos de temperatura a relación 70:30 (20, 40 y 55 °C), ensayos de relación 85:15 y 95:5, ciclos de recuperación de etanol y ensayos de alcalinización para la precipitación de sales con Ca(OH)₂ y NaOH.', boldlead='Población y muestra:')
    par('Lugar de estudio y periodo desarrollado: Laboratorio de la planta de tratamiento de agua de mina de una operación minera ubicada en zona interior del país; identidad reservada. Periodo aproximado: dos años, según bitácoras.', boldlead='Lugar de estudio y periodo desarrollado:')
    par('Técnicas e instrumentos para la recolección de la información: Observación directa, medición instrumental y registro en bitácora. Técnicas gravimétricas, volumétricas, conductimétricas, potenciométricas y de destilación. Equipos y materiales: prueba de jarras VELP JLT4, pera de decantación, kitasato con bomba de vacío, filtros de 0,45 y 1 µm, balanza analítica, estufa, conductímetro, pH-metro, fotómetro, alcoholímetro y columna Vigreux (Tabla 4).', boldlead='Técnicas e instrumentos para la recolección de la información:')
    par('Aspectos éticos en investigación: Trazabilidad, honestidad científica y uso responsable de la información; separación de datos crudos, promedios, resultados de terceros y afirmaciones interpretativas; citación y atribución de fuentes.', boldlead='Aspectos éticos en investigación:')

    h2('Anexo 2. Propuesta de instrumentos de recolección de datos')
    par('La ficha siguiente registrará las condiciones y mediciones de cada ensayo de laboratorio. '
        'Se completará una ficha por ensayo o repetición.', after=4)
    add_table(
        9,
        ['Campo', 'Registro previsto'],
        [
            ['Código de ensayo / fecha', '[Código] / [DD-MM-AAAA]'],
            ['Grupo y condición', '70:30 / 85:15 / 95:5; temperatura; ciclo; alcalinización (NaOH o Ca(OH)₂).'],
            ['Volumen de concentrado RO1 (mL)', '[Valor]'],
            ['Volumen y concentración de etanol (mL, °GL)', '[Valor]'],
            ['Agente alcalinizante / dosis / pH', '[No aplica / NaOH / Ca(OH)₂]; [mL]; [pH]'],
            ['Tiempo de mezcla / sedimentación (min)', '[Valor]'],
            ['Volumen de refinado / extracto (mL)', '[Valor]'],
            ['Masa de sólidos / %Psalt (g, %)', '[Valor]'],
            ['Condiciones de filtración', 'Filtro [0,45/1 µm]; tiempo [min]; observaciones.'],
            ['Destilación / recuperación', 'Volumen destilado [mL]; °GL [valor]; pérdidas [%].'],
            ['Calidad del agua producto', 'CE [mS/cm]; pH; TDS [mg/L]; analitos [según informe].'],
            ['Observaciones / incidencias', '[Texto]'],
        ],
        widths=[6.0, 9.0],
        fontsize=8,
        source='Fuente: elaboración propia.',
    )


def construir(index_pages):
    limpiar_cuerpo(doc)
    preparar_estilos(doc)
    cp = doc.core_properties
    cp.title = 'Proyecto de investigación — ' + TITLE
    cp.subject = ('Proyecto de investigación: desalinización de concentrado RO1 mediante etanol a '
                  'escala de laboratorio')
    cp.author = '; '.join(AUTHORS)
    cp.keywords = 'RO1; etanol; SDFC; %Psalt; Ca(OH)2; NaOH; laboratorio'
    cp.comments = 'Documento independiente del borrador de tesis; no incluye resultados.'

    portada()
    pagina_respeto()
    informacion_basica()
    indice(index_pages)
    introduccion()
    capitulo1()
    capitulo2()
    capitulo3()
    capitulo4()
    capitulo5()
    capitulo6()
    referencias()
    anexos()
    reiniciar_numeracion(doc)
    doc.save(str(OUT))
    return doc


def main():
    index_pages = {}
    if '--paginas' in sys.argv:
        i = sys.argv.index('--paginas')
        if i + 1 < len(sys.argv):
            p = Path(sys.argv[i + 1])
            if p.exists():
                index_pages = json.loads(p.read_text(encoding='utf-8'))
    if '--reconstruir' not in sys.argv and OUT.exists():
        print('BLOQUEADO: Proyecto_de_Tesis.docx es la fuente de verdad (se edita en Word).')
        print('Usa scripts/editar_proyecto.py para cambios puntuales. Si vas a reconstruir')
        print('desde el generador, sincroniza antes el contenido con el DOCX y ejecuta:')
        print('  python scripts/generar_proyecto_tesis.py --reconstruir [--paginas mapa.json]')
        sys.exit(0)
    doc = construir(index_pages)
    print(f'GUARDADO: {OUT}')
    print(f'Párrafos: {len(doc.paragraphs)} | Tablas: {len(doc.tables)}')


if __name__ == '__main__':
    main()
