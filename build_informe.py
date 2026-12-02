# -*- coding: utf-8 -*-
"""Genera el informe del Laboratorio N.° 7 (Tema 7) en formato DOCX."""

from __future__ import annotations

from pathlib import Path

from docx import Document
from docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_BREAK, WD_TAB_ALIGNMENT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor

BASE = Path(__file__).resolve().parent.parent
SALIDA_DOCX = BASE / "informe" / "TEMA7_INFORME_UAIN1288.docx"

NAVY = RGBColor(0x00, 0x00, 0x00)
NAVY_HEX = "000000"
AMBER_HEX = "808080"
GREY_HEX = "D9D9D9"
GREY = RGBColor(0x80, 0x80, 0x80)
WHITE = RGBColor(0xFF, 0xFF, 0xFF)
JUST = WD_ALIGN_PARAGRAPH.JUSTIFY
CTR = WD_ALIGN_PARAGRAPH.CENTER
LEFT = WD_ALIGN_PARAGRAPH.LEFT

FIG = [0]
TAB = [0]
LIST = [0]

CURSO = "Lenguajes de Programación (UAIN1288P)"
CARRERA = "Ingeniería de Software"
FECHA = "1 de diciembre de 2026"

# ---------------------------------------------------------------- utilities
def shade(cell, color):
    tc_pr = cell._tc.get_or_add_tcPr()
    sombra = OxmlElement("w:shd"); sombra.set(qn("w:val"), "clear")
    sombra.set(qn("w:color"), "auto"); sombra.set(qn("w:fill"), color)
    tc_pr.append(sombra)

def set_borders(tabla, color="C9D2DC", size=4):
    tbl_pr = tabla._tbl.tblPr; borders = OxmlElement("w:tblBorders")
    for borde in ("top", "left", "bottom", "right", "insideH", "insideV"):
        elemento = OxmlElement(f"w:{borde}"); elemento.set(qn("w:val"), "single")
        elemento.set(qn("w:sz"), str(size)); elemento.set(qn("w:space"), "0")
        elemento.set(qn("w:color"), color); borders.append(elemento)
    tbl_pr.append(borders)

def cell_margins(cell, top=50, bottom=50, left=80, right=80):
    tc_pr = cell._tc.get_or_add_tcPr(); margenes = OxmlElement("w:tcMar")
    for nombre, valor in (("top", top), ("bottom", bottom), ("left", left), ("right", right)):
        elemento = OxmlElement(f"w:{nombre}"); elemento.set(qn("w:w"), str(valor))
        elemento.set(qn("w:type"), "dxa"); margenes.append(elemento)
    tc_pr.append(margenes)

def no_split(row):
    row._tr.get_or_add_trPr().append(OxmlElement("w:cantSplit"))

def repeat_header(row):
    tr_pr = row._tr.get_or_add_trPr(); el = OxmlElement("w:tblHeader")
    el.set(qn("w:val"), "true"); tr_pr.append(el)

def set_font(run, fuente="Calibri", size=None, color=None, bold=None, italic=None):
    run.font.name = fuente
    r_pr = run._element.get_or_add_rPr(); r_fonts = r_pr.find(qn("w:rFonts"))
    if r_fonts is None:
        r_fonts = OxmlElement("w:rFonts"); r_pr.append(r_fonts)
    for attr in ("w:ascii", "w:hAnsi", "w:cs", "w:eastAsia"):
        r_fonts.set(qn(attr), fuente)
    if size is not None: run.font.size = Pt(size)
    if color is not None: run.font.color.rgb = color
    if bold is not None: run.bold = bold
    if italic is not None: run.italic = italic

def P(doc, texto, size=10.5, align=JUST, after=6, before=0, italic=False, bold=False, color=None, indent=0, line=1.2):
    p = doc.add_paragraph(); p.alignment = align
    pf = p.paragraph_format; pf.space_after = Pt(after); pf.space_before = Pt(before)
    pf.line_spacing = line; pf.left_indent = Cm(indent)
    run = p.add_run(texto); set_font(run, size=size, italic=italic, bold=bold, color=color)
    return p

def BUL(doc, texto, size=10.5):
    p = doc.add_paragraph(style="List Bullet"); p.alignment = JUST
    p.paragraph_format.space_after = Pt(3); p.paragraph_format.line_spacing = 1.18
    p.paragraph_format.left_indent = Cm(0.8)
    run = p.add_run(texto); set_font(run, size=size); return p

def NUM(doc, numero, texto, size=10.5):
    p = doc.add_paragraph(); p.alignment = JUST
    pf = p.paragraph_format; pf.space_after = Pt(4); pf.line_spacing = 1.2
    pf.left_indent = Cm(0.75); pf.first_line_indent = Cm(-0.75)
    run = p.add_run(f"{numero}. "); set_font(run, size=size, bold=True, color=NAVY)
    run = p.add_run(texto); set_font(run, size=size); return p

def H(doc, texto, nivel=1, before=None, after=None):
    estilos = {1: "Heading 1", 2: "Heading 2", 3: "Heading 3"}
    p = doc.add_paragraph(style=estilos[nivel]); pf = p.paragraph_format
    pf.space_before = Pt(before if before is not None else (16 if nivel == 1 else 10))
    pf.space_after = Pt(after if after is not None else (6 if nivel == 1 else 4))
    pf.keep_with_next = True
    run = p.add_run(texto); set_font(run, size={1: 15, 2: 12.5, 3: 11}[nivel], bold=True, color=NAVY)
    return p

def CAP(doc, texto, size=9.2, before=8, after=3):
    p = doc.add_paragraph(); p.alignment = LEFT
    p.paragraph_format.space_before = Pt(before); p.paragraph_format.space_after = Pt(after)
    p.paragraph_format.keep_with_next = True
    run = p.add_run(texto); set_font(run, size=size, bold=True, color=NAVY); return p

def NOTE(doc, texto, size=8.2):
    p = doc.add_paragraph(); p.alignment = LEFT
    p.paragraph_format.space_after = Pt(8); p.paragraph_format.line_spacing = 1.0
    run = p.add_run(texto); set_font(run, size=size, color=GREY, italic=True); return p

def tabla(doc, headers, rows, widths, caption=None, size=8.7, center_cols=None, note=None):
    if caption:
        TAB[0] += 1; CAP(doc, f"Tabla {TAB[0]}. {caption}")
    t = doc.add_table(rows=1, cols=len(headers)); t.alignment = WD_TABLE_ALIGNMENT.CENTER
    t.autofit = False; set_borders(t)
    cabecera = t.rows[0]; repeat_header(cabecera); no_split(cabecera)
    for i, titulo in enumerate(headers):
        celda = cabecera.cells[i]; celda.width = Cm(widths[i]); shade(celda, NAVY_HEX)
        cell_margins(celda); celda.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p = celda.paragraphs[0]; p.alignment = CTR
        p.paragraph_format.space_after = Pt(1); p.paragraph_format.space_before = Pt(1)
        run = p.add_run(titulo); set_font(run, size=size, bold=True, color=WHITE)
    for indice, fila in enumerate(rows):
        celdas = t.add_row().cells; no_split(t.rows[-1])
        for i, valor in enumerate(fila):
            celda = celdas[i]; celda.width = Cm(widths[i]); cell_margins(celda)
            celda.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            if indice % 2 == 1: shade(celda, GREY_HEX)
            p = celda.paragraphs[0]
            p.paragraph_format.space_after = Pt(1); p.paragraph_format.space_before = Pt(1)
            p.paragraph_format.line_spacing = 1.05
            p.alignment = CTR if (center_cols and i in center_cols) else LEFT
            run = p.add_run(str(valor)); set_font(run, size=size)
    if note: NOTE(doc, note)
    return t

def code_block(doc, texto, size=7.7):
    t = doc.add_table(rows=1, cols=1); t.alignment = WD_TABLE_ALIGNMENT.CENTER
    t.autofit = False
    celda = t.cell(0, 0); celda.width = Cm(16.4); shade(celda, "F2F2F2")
    cell_margins(celda, top=90, bottom=90, left=140, right=100)
    tc_pr = celda._tc.get_or_add_tcPr(); bordes = OxmlElement("w:tcBorders")
    for lado, sz, color in (("top", 4, "808080"), ("bottom", 4, "808080"), ("left", 18, "000000"), ("right", 4, "808080")):
        elemento = OxmlElement(f"w:{lado}"); elemento.set(qn("w:val"), "single")
        elemento.set(qn("w:sz"), str(sz)); elemento.set(qn("w:color"), color); bordes.append(elemento)
    tc_pr.append(bordes)
    p = celda.paragraphs[0]; p.alignment = LEFT
    p.paragraph_format.space_after = Pt(0); p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.line_spacing = 1.0
    lineas = texto.rstrip("\n").split("\n")
    for i, linea in enumerate(lineas):
        run = p.add_run(linea if linea else " ")
        set_font(run, fuente="Consolas", size=size)
        if i < len(lineas) - 1: run.add_break()

def listing(doc, ruta, caption, size=7.7):
    LIST[0] += 1; CAP(doc, f"Listado {LIST[0]}. {caption}")
    code_block(doc, (BASE / ruta).read_text(encoding="utf-8").strip(), size=size)
    P(doc, "", after=2)

def listing_texto(doc, texto, caption, size=7.7):
    LIST[0] += 1; CAP(doc, f"Listado {LIST[0]}. {caption}")
    code_block(doc, texto.strip(), size=size); P(doc, "", after=2)

def page_break(doc):
    doc.add_paragraph().add_run().add_break(WD_BREAK.PAGE)

def field(paragraph, instruccion, texto_visible=""):
    run = paragraph.add_run(); inicio = OxmlElement("w:fldChar"); inicio.set(qn("w:fldCharType"), "begin")
    run._r.append(inicio)
    run = paragraph.add_run(); instr = OxmlElement("w:instrText"); instr.set(qn("xml:space"), "preserve")
    instr.text = instruccion; run._r.append(instr)
    run = paragraph.add_run(); separador = OxmlElement("w:fldChar"); separador.set(qn("w:fldCharType"), "separate")
    run._r.append(separador)
    if texto_visible:
        run = paragraph.add_run(texto_visible); set_font(run, size=9, color=GREY)
    run = paragraph.add_run(); fin = OxmlElement("w:fldChar"); fin.set(qn("w:fldCharType"), "end")
    run._r.append(fin)

def borde_inferior(paragraph, color=AMBER_HEX, size=12):
    p_pr = paragraph._p.get_or_add_pPr(); p_bdr = OxmlElement("w:pBdr")
    bottom = OxmlElement("w:bottom"); bottom.set(qn("w:val"), "single")
    bottom.set(qn("w:sz"), str(size)); bottom.set(qn("w:space"), "4"); bottom.set(qn("w:color"), color)
    p_bdr.append(bottom); p_pr.append(p_bdr)

# ---------------------------------------------------------------- doc setup
def configurar_documento(doc):
    seccion = doc.sections[0]
    seccion.page_width = Cm(21); seccion.page_height = Cm(29.7)
    seccion.top_margin = Cm(2.2); seccion.bottom_margin = Cm(2.0)
    seccion.left_margin = Cm(2.2); seccion.right_margin = Cm(2.2)
    seccion.header_distance = Cm(1.0); seccion.footer_distance = Cm(0.9)
    seccion.different_first_page_header_footer = True
    normal = doc.styles["Normal"]; normal.font.name = "Calibri"; normal.font.size = Pt(10.5)
    for nombre in ("Heading 1", "Heading 2", "Heading 3"):
        estilo = doc.styles[nombre]; estilo.font.name = "Calibri"
        estilo.font.color.rgb = NAVY; estilo.font.bold = True
    encabezado = seccion.header; p = encabezado.paragraphs[0]; p.alignment = LEFT
    p.paragraph_format.space_after = Pt(2)
    p.paragraph_format.tab_stops.add_tab_stop(Cm(16.4), WD_TAB_ALIGNMENT.RIGHT)
    run = p.add_run(); run.add_picture(str(BASE / "informe" / "logo_upn.png"), width=Cm(1.3))
    run = p.add_run("\tLenguajes de Programación  ·  Laboratorio N.° 7")
    set_font(run, size=8.2, color=GREY)
    run = p.add_run("\tTema 7: tópicos avanzados y calidad de código")
    set_font(run, size=8.2, color=GREY)
    borde_inferior(p, color="808080", size=6)
    pie = seccion.footer; p = pie.paragraphs[0]
    p.paragraph_format.tab_stops.add_tab_stop(Cm(16.4), WD_TAB_ALIGNMENT.RIGHT)
    run = p.add_run("Universidad Privada del Norte  ·  2026-2")
    set_font(run, size=8, color=GREY)
    run = p.add_run("\t\tPágina "); set_font(run, size=8.2, color=GREY)
    field(p, "PAGE", "2")

def portada(doc):
    P(doc, "", after=0)
    p = doc.add_paragraph(); p.alignment = CTR; p.paragraph_format.space_after = Pt(6)
    p.add_run().add_picture(str(BASE / "informe" / "logo_upn.png"), width=Cm(3.5))
    p = doc.add_paragraph(); p.alignment = CTR; p.paragraph_format.space_before = Pt(8)
    p.paragraph_format.space_after = Pt(4)
    run = p.add_run("UNIVERSIDAD PRIVADA DEL NORTE"); set_font(run, size=15, bold=True, color=NAVY)
    for texto in ("Facultad de Ingeniería", f"Carrera de {CARRERA}"):
        p = doc.add_paragraph(); p.alignment = CTR; p.paragraph_format.space_after = Pt(2)
        run = p.add_run(texto); set_font(run, size=10, color=GREY)
    p = doc.add_paragraph(); p.alignment = CTR; p.paragraph_format.space_before = Pt(28)
    p.paragraph_format.space_after = Pt(10)
    run = p.add_run("INFORME DE LABORATORIO N.° 7"); set_font(run, size=10.5, bold=True, color=NAVY)
    p = doc.add_paragraph(); p.alignment = CTR; p.paragraph_format.space_after = Pt(14)
    p.paragraph_format.line_spacing = 1.05
    run = p.add_run("Tópicos avanzados\ny calidad de código"); set_font(run, size=26, bold=True, color=NAVY)
    p = doc.add_paragraph(); p.alignment = CTR; p.paragraph_format.space_after = Pt(4)
    run = p.add_run("Tema 7: Git, código limpio, TDD y principios SOLID")
    set_font(run, size=12.5, color=GREY)
    p = doc.add_paragraph(); p.alignment = CTR; p.paragraph_format.space_after = Pt(4)
    borde_inferior(p, color="808080", size=18)
    P(doc, "", after=0); P(doc, "", after=0)
    datos = [("Curso", CURSO),
             ("Experiencia", "Aplicación de control de versiones, calidad y desarrollo guiado por pruebas"),
             ("Autor", "Estefano Luciano Quevedo Esquivel"),
             ("Docente", "Segundo Jose Castillo Zamuran"),
             ("Periodo académico", "2026-2"),
             ("Fecha de entrega", FECHA)]
    t = doc.add_table(rows=0, cols=2); t.alignment = WD_TABLE_ALIGNMENT.CENTER; t.autofit = False
    for etiqueta, valor in datos:
        celdas = t.add_row().cells
        celdas[0].width = Cm(4.6); celdas[1].width = Cm(10.2)
        for celda in celdas: cell_margins(celda)
        p = celdas[0].paragraphs[0]; p.paragraph_format.space_after = Pt(2)
        run = p.add_run(etiqueta); set_font(run, size=9.6, bold=True, color=NAVY)
        p = celdas[1].paragraphs[0]; p.paragraph_format.space_after = Pt(2)
        run = p.add_run(valor); set_font(run, size=9.6)
    p = doc.add_paragraph(); p.alignment = CTR; p.paragraph_format.space_before = Pt(12)
    run = p.add_run("TRUJILLO – PERÚ"); set_font(run, size=10, color=GREY)
    p = doc.add_paragraph(); p.alignment = CTR; p.paragraph_format.space_before = Pt(90)
    run = p.add_run("2026"); set_font(run, size=10, color=GREY)

def indice(doc):
    p = doc.add_paragraph(); p.paragraph_format.space_after = Pt(10)
    run = p.add_run("Índice de contenidos"); set_font(run, size=16, bold=True, color=NAVY)
    borde_inferior(p, color="808080", size=10)
    p = doc.add_paragraph(); p.paragraph_format.space_before = Pt(4)
    field(p, 'TOC \\o "1-2" \\h \\z \\u', "El índice se actualiza automáticamente al abrir el documento (F9).")
    P(doc, "", after=0)
    NOTE(doc, "Sugerencia: si el índice aparece desactualizado, haga clic derecho sobre él y seleccione «Actualizar campo».")

def contenido(doc):
    resumen(doc)
    page_break(doc)
    informacion_general(doc)
    objetivos(doc)
    marco_teorico(doc)
    recursos(doc)
    metodologia(doc)
    page_break(doc)
    desarrollo(doc)
    page_break(doc)
    registros(doc)
    page_break(doc)
    analisis(doc)
    conclusiones(doc)
    recomendaciones(doc)
    referencias(doc)
    anexos(doc)

def resumen(doc):
    p = doc.add_paragraph(); p.paragraph_format.page_break_before = True
    p.paragraph_format.space_after = Pt(10)
    run = p.add_run("Resumen"); set_font(run, size=16, bold=True, color=NAVY)
    borde_inferior(p, color="808080", size=10)
    P(doc, "Se aplicaron control de versiones con Git (init, commit, branch, merge), "
           "refactorización de código (antes y después), desarrollo guiado por pruebas "
           "(TDD con pytest) y principios SOLID (SRP, OCP) en Python. Se documentaron "
           "los comandos de Git y los resultados de las pruebas unitarias.")
    P(doc, "La experiencia permitió comprender cómo el control de versiones, la "
           "refactorización continua y los principios de diseño mejoran la "
           "mantenibilidad y escalabilidad del software.")
    P(doc, "Palabras clave: Git, GitHub, código limpio, refactorización, TDD, SOLID, "
           "Python.", size=9.8, italic=True, after=4)

def informacion_general(doc):
    H(doc, "1. Información general")
    filas = [("Institución", "Universidad Privada del Norte"),
             ("Facultad / carrera", f"Ingeniería / {CARRERA}"),
             ("Curso", CURSO),
             ("Tema", "Tópicos avanzados y calidad de código"),
             ("Experiencia", "Aplicación de control de versiones, principios de calidad y desarrollo guiado por pruebas"),
             ("Autor", "Estefano Luciano Quevedo Esquivel"),
             ("Docente", "Segundo Jose Castillo Zamuran"),
             ("Periodo académico", "2026-2"),
             ("Fecha de entrega", FECHA),
             ("Entorno", "Windows 10, Git 2.56, Python 3.14, pytest 9.2, VS Code")]
    tabla(doc, ["Dato", "Detalle"], filas, [4.2, 12.2], size=9.2,
          caption="Información general de la experiencia de laboratorio")
    P(doc, "La experiencia generó un repositorio Git local con commits, ramas y merge, "
           "código refactorizado, pruebas unitarias y este informe.", before=4)

def objetivos(doc):
    H(doc, "2. Objetivos")
    H(doc, "2.1 Objetivo general", nivel=2)
    P(doc, "Aplicar el uso de sistemas de control de versiones (Git/GitHub), implementar "
           "principios de código limpio mediante refactorización, comprender y aplicar TDD "
           "y aplicar los principios SOLID en el diseño del código.")
    H(doc, "2.2 Objetivos específicos", nivel=2)
    for i, texto in enumerate([
        "Crear un repositorio local, realizar commits, crear una rama y hacer merge.",
        "Refactorizar un programa aplicando nombres claros y modularidad.",
        "Implementar una función siguiendo el ciclo TDD (Red, Green, Refactor).",
        "Aplicar SRP y OCP en un diseño de figuras geométricas.",
    ], start=1):
        NUM(doc, i, texto)

def marco_teorico(doc):
    H(doc, "3. Marco teórico")
    H(doc, "3.1 Control de versiones (Git/GitHub)", nivel=2)
    P(doc, "Permite gestionar cambios en el código fuente, trabajar en equipo y mantener "
           "un historial de versiones. Conceptos básicos: repositorios, commits, ramas "
           "(branches), fusiones (merge), remotos (push/pull).")
    H(doc, "3.2 Código limpio y refactorización", nivel=2)
    P(doc, "Código limpio: legible, sencillo y con nombres significativos. "
           "Refactorización continua: mejora incremental del código sin cambiar su "
           "comportamiento.")
    H(doc, "3.3 Test Driven Development (TDD)", nivel=2)
    P(doc, "Ciclo Red → Green → Refactor: escribir un test que falle, escribir el código "
           "mínimo para que pase, refactorizar manteniendo el test exitoso. Favorece la "
           "detección temprana de errores.")
    H(doc, "3.4 Principios SOLID", nivel=2)
    tabla(doc, ["Principio", "Descripción"], [
        ("S - SRP", "Una clase debe tener una sola responsabilidad."),
        ("O - OCP", "Abierto a extensión, cerrado a modificación."),
        ("L - LSP", "Las clases hijas sustituyen a las padre."),
        ("I - ISP", "Interfaces específicas en lugar de una general."),
        ("D - DIP", "Depender de abstracciones, no de implementaciones.")],
        [3.0, 13.4], size=8.5, caption="Principios SOLID")

def recursos(doc):
    H(doc, "4. Herramientas y recursos")
    tabla(doc, ["N.°", "Recurso", "Uso"], [
        ("1", "Git", "Control de versiones"),
        ("2", "GitHub", "Repositorios remotos y trabajo colaborativo"),
        ("3", "VS Code", "Gestión de ramas, commits y merges"),
        ("4", "pytest", "Implementación de pruebas unitarias"),
        ("5", "Python", "Implementación del código y las pruebas")],
        [1.0, 4.4, 11.0], size=8.4, caption="Herramientas utilizadas")

def metodologia(doc):
    H(doc, "5. Metodología")
    H(doc, "5.1 Diseño de la solución", nivel=2)
    P(doc, "Se creó un repositorio Git local. Se implementó un programa de figuras "
           "geométricas, se refactorizó, se aplicó TDD a una función es_primo y se "
           "rediseñó con principios SOLID.")
    H(doc, "5.2 Procedimiento", nivel=2)
    pasos = ["Crear repositorio local con git init, realizar commits.",
             "Crear una rama, realizar cambios y hacer merge.",
             "Escribir un programa de áreas (código antes de refactorizar).",
             "Refactorizar aplicando nombres claros y modularidad.",
             "Implementar es_primo siguiendo el ciclo TDD (Red, Green, Refactor).",
             "Aplicar SRP y OCP en figuras geométricas.",
             "Documentar los resultados."]
    for i, texto in enumerate(pasos, start=1): NUM(doc, i, texto)

def desarrollo(doc):
    H(doc, "6. Desarrollo de la solución")

    H(doc, "6.1 Control de versiones con Git", nivel=2)
    P(doc, "Se creó un repositorio local, se realizaron commits, se creó una rama "
           "feature-multiply, se hicieron cambios y se hizo merge a main. El registro "
           "completo de comandos se muestra a continuación.")
    listing_texto(doc, (BASE / "pruebas" / "salidas" / "git_operaciones.txt").read_text(encoding="utf-8"),
                  "Registro de operaciones Git (init, commit, branch, merge)", size=7.2)
    listing_texto(doc, (BASE / "pruebas" / "salidas" / "git_push.txt").read_text(encoding="utf-8"),
                  "Push del repositorio a GitHub", size=7.2)

    H(doc, "6.2 Refactorización y código limpio", nivel=2)
    P(doc, "Código antes (nombres crípticos, sin modularidad):")
    listing(doc, "src/python/figuras_antes.py", "Código antes de la refactorización", size=7.5)
    P(doc, "Código después (nombres claros, funciones modulares):")
    listing(doc, "src/python/figuras_despues.py", "Código después de la refactorización", size=7.5)

    H(doc, "6.3 Test Driven Development (TDD)", nivel=2)
    P(doc, "Se implementó es_primo siguiendo el ciclo TDD: primero los tests, luego el "
           "código. Las 5 pruebas pasaron correctamente.")
    listing(doc, "src/python/es_primo.py", "Función es_primo (Python)", size=7.5)
    listing(doc, "tests/test_primo.py", "Pruebas unitarias (pytest)", size=7.5)
    P(doc, "Resultado de pytest: 5 passed in 0.02s.")

    H(doc, "6.4 Aplicación de principios SOLID", nivel=2)
    P(doc, "Se diseñó una jerarquía de figuras con una clase abstracta Figura y una "
           "CalculadoraArea. Agregar una nueva figura (Pentagono) no requiere modificar "
           "el código existente (OCP). Cada clase tiene una sola responsabilidad (SRP).")
    listing(doc, "src/python/solid_figuras.py", "Figuras geométricas con SOLID", size=7.4)
    P(doc, "Salida: Area total: 77.27; Area total con pentagono: 120.28.")

def registros(doc):
    H(doc, "7. Registros de ejecución")
    P(doc, "El repositorio Git se creó localmente. Se realizaron 3 commits, se creó una "
           "rama feature-multiply y se hizo merge a main. El repositorio se subió a GitHub "
           "(https://github.com/Stefanoquevedo07/tema7-calidad-codigo). Las pruebas "
           "unitarias (5) pasaron correctamente.")

def analisis(doc):
    H(doc, "8. Análisis de resultados")
    H(doc, "8.1 Importancia del control de versiones", nivel=2)
    P(doc, "Git permite gestionar cambios, trabajar en ramas y fusionar código. En "
           "proyectos colaborativos es esencial para evitar conflictos y mantener "
           "historial.")
    H(doc, "8.2 TDD y calidad del código", nivel=2)
    P(doc, "Escribir tests antes del código (Red-Green-Refactor) asegura que la función "
           "cumpla los requisitos y facilita la detección temprana de errores.")
    H(doc, "8.3 Refactorización y SOLID", nivel=2)
    P(doc, "La refactorización mejora la legibilidad sin cambiar el comportamiento. Los "
           "principios SOLID (SRP, OCP) permiten extender el código sin modificarlo, "
           "mejorando la mantenibilidad.")

def conclusiones(doc):
    H(doc, "9. Conclusiones")
    textos = ["El uso de sistemas de control de versiones como Git es esencial para el "
              "trabajo colaborativo y la gestión de proyectos de software.",
              "La refactorización continua y el uso de principios de código limpio aseguran "
              "programas más claros, mantenibles y escalables.",
              "TDD y los principios SOLID permiten desarrollar software robusto, "
              "reduciendo errores y mejorando la calidad del producto final."]
    for i, texto in enumerate(textos, start=1): NUM(doc, i, texto)

def recomendaciones(doc):
    H(doc, "10. Recomendaciones")
    for texto in ["Usar Git desde el inicio del proyecto, incluso para trabajo individual.",
                  "Aplicar refactorización continua en cada iteración.",
                  "Escribir tests antes del código (TDD) para funciones críticas.",
                  "Aplicar los principios SOLID para mantener el código extensible.",
                  "Documentar los commits con mensajes claros y descriptivos.",
                  "Integrar pruebas unitarias en el flujo de desarrollo."]:
        BUL(doc, texto)

def referencias(doc):
    H(doc, "11. Referencias")
    for entrada in ["Chacon, S., & Straub, B. (2014). Pro Git (2nd ed.). Apress.",
                    "Martin, R. C. (2008). Clean code. Prentice Hall.",
                    "Martin, R. C. (2017). Clean architecture. Prentice Hall.",
                    "Beck, K. (2002). Test driven development: By example. Addison-Wesley.",
                    "Python Software Foundation. (2026). pytest. https://docs.pytest.org",
                    "Git. (2026). Git documentation. https://git-scm.com/doc"]:
        p = doc.add_paragraph(); p.alignment = JUST
        p.paragraph_format.space_after = Pt(4); p.paragraph_format.line_spacing = 1.15
        p.paragraph_format.left_indent = Cm(0.9); p.paragraph_format.first_line_indent = Cm(-0.9)
        run = p.add_run(entrada); set_font(run, size=9.8)

def anexos(doc):
    H(doc, "Anexos")
    H(doc, "Anexo A. Estructura del proyecto", nivel=2)
    arbol = """TEMA7_LAB_UAIN1288/
├── src/python/      (figuras_antes, figuras_despues, es_primo, solid_figuras)
├── tests/           (test_primo.py)
├── git_demo/        (repositorio Git local)
├── pruebas/         (salidas/git_operaciones.txt)
└── informe/         (build_informe.py, exportar_pdf.py, DOCX, PDF, logo)"""
    code_block(doc, arbol, size=7.3)
    P(doc, "Repositorio GitHub: https://github.com/Stefanoquevedo07/tema7-calidad-codigo", before=4)
    H(doc, "Anexo B. Reproducción rápida", nivel=2)
    comandos = r"""python src\python\figuras_antes.py
python src\python\figuras_despues.py
python -m pytest tests/ -q
python src\python\solid_figuras.py
python informe\build_informe.py
python informe\exportar_pdf.py"""
    code_block(doc, comandos, size=7.3)
    P(doc, "Las capturas de Git se generan ejecutando los comandos en terminal. El "
           "registro completo se encuentra en pruebas/salidas/git_operaciones.txt.", before=4)

def main():
    doc = Document()
    configurar_documento(doc)
    portada(doc)
    page_break(doc)
    indice(doc)
    contenido(doc)
    propiedades = doc.core_properties
    propiedades.title = "Tópicos avanzados y calidad de código"
    propiedades.subject = "Laboratorio N.° 7 - Lenguajes de Programación (UAIN1288P)"
    propiedades.author = "Estefano Luciano Quevedo Esquivel"
    propiedades.keywords = "Git, código limpio, TDD, SOLID, refactorización, Python"
    propiedades.comments = "Informe generado a partir de los artefactos del proyecto."
    SALIDA_DOCX.parent.mkdir(parents=True, exist_ok=True)
    doc.save(SALIDA_DOCX)
    print("DOCX generado:", SALIDA_DOCX)
    print("Tamano:", SALIDA_DOCX.stat().st_size, "bytes")

if __name__ == "__main__":
    main()
