#!/usr/bin/env python3
# =============================================================================
# CODANOR — Planificación Diaria de Proyectos
# generate_s35_docx.py
# Genera el documento técnico S35: Migración a Arquitectura Server + BD SQLite
# Salida: CODANOR_S35_Arquitectura_Server.docx
# =============================================================================

import os
import ssl
import urllib.request
from io import BytesIO
from datetime import date

from docx import Document
from docx.shared import Pt, Cm, RGBColor, Inches, Emu
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
import docx.opc.constants

# ---------------------------------------------------------------------------
# COLORES CORPORATIVOS CODANOR
# ---------------------------------------------------------------------------
AZUL_CODANOR   = RGBColor(0x17, 0x8D, 0xC2)   # #178DC2 — primario web
AZUL_MARINO    = RGBColor(0x1A, 0x3A, 0x5C)   # #1a3a5c — primario app
AZUL_CLARO     = RGBColor(0x00, 0xB4, 0xD8)   # #00b4d8 — accent app
GRIS_TEXTO     = RGBColor(0x33, 0x33, 0x33)   # #333 — texto principal
GRIS_SUAVE     = RGBColor(0xF2, 0xF6, 0xFA)   # fondo suave
BLANCO         = RGBColor(0xFF, 0xFF, 0xFF)
VERDE_OK       = RGBColor(0x27, 0xAE, 0x60)
ROJO_KO        = RGBColor(0xE7, 0x4C, 0x3C)
NARANJA        = RGBColor(0xE6, 0x7E, 0x22)

OUTPUT_PATH = os.path.join(
    os.path.dirname(os.path.abspath(__file__)),
    "CODANOR_S35_Arquitectura_Server.docx"
)
LOGO_URL  = "https://codanor.com/assets/img/logo_web-50.png"
TODAY     = date.today().strftime("%d de %B de %Y").replace(
    "January","enero").replace("February","febrero").replace("March","marzo"
    ).replace("April","abril").replace("May","mayo").replace("June","junio"
    ).replace("July","julio").replace("August","agosto").replace("September","septiembre"
    ).replace("October","octubre").replace("November","noviembre").replace("December","diciembre")

# ---------------------------------------------------------------------------
# HELPERS
# ---------------------------------------------------------------------------

def _download_logo():
    # Contexto TLS seguro: verifica certificado y hostname del servidor (SonarQube S4830/S5527).
    # Usa el almacen de certificados de certifi (evita el fallo de macOS "unable to get
    # local issuer certificate" sin recurrir a un contexto no verificado).
    try:
        import certifi
        ctx = ssl.create_default_context(cafile=certifi.where())
    except ImportError:
        ctx = ssl.create_default_context()
    with urllib.request.urlopen(LOGO_URL, context=ctx) as r:
        return BytesIO(r.read())


def _set_cell_bg(cell, hex_color):
    """Relleno de color en celda de tabla."""
    tc   = cell._tc
    tcPr = tc.get_or_add_tcPr()
    shd  = OxmlElement('w:shd')
    shd.set(qn('w:val'),   'clear')
    shd.set(qn('w:color'), 'auto')
    shd.set(qn('w:fill'),  hex_color)
    tcPr.append(shd)


def _set_cell_border(cell, **kwargs):
    """Borde individual en celda (top/bottom/left/right)."""
    tc   = cell._tc
    tcPr = tc.get_or_add_tcPr()
    tcBorders = OxmlElement('w:tcBorders')
    for side in ('top','left','bottom','right','insideH','insideV'):
        if side in kwargs:
            tag = OxmlElement(f'w:{side}')
            tag.set(qn('w:val'),   kwargs[side].get('val','single'))
            tag.set(qn('w:sz'),    kwargs[side].get('sz','4'))
            tag.set(qn('w:space'), '0')
            tag.set(qn('w:color'), kwargs[side].get('color','auto'))
            tcBorders.append(tag)
    tcPr.append(tcBorders)


def _para_spacing(para, before=0, after=0, line=None):
    pPr  = para._p.get_or_add_pPr()
    spc  = OxmlElement('w:spacing')
    spc.set(qn('w:before'), str(before))
    spc.set(qn('w:after'),  str(after))
    if line:
        spc.set(qn('w:line'),     str(line))
        spc.set(qn('w:lineRule'), 'auto')
    pPr.append(spc)


def _add_run(para, text, bold=False, italic=False, size=11,
             color=None, font='Calibri'):
    run = para.add_run(text)
    run.bold   = bold
    run.italic = italic
    run.font.name = font
    run.font.size = Pt(size)
    if color:
        run.font.color.rgb = color
    return run


def _heading(doc, text, level=1, color=None, size=None, space_before=200):
    """Título numerado con línea decorativa inferior."""
    sizes = {1: 18, 2: 14, 3: 12}
    colors = {1: AZUL_MARINO, 2: AZUL_CODANOR, 3: AZUL_MARINO}
    para = doc.add_paragraph()
    _para_spacing(para, before=space_before, after=80)
    run = para.add_run(text)
    run.bold = True
    run.font.name = 'Calibri'
    run.font.size = Pt(size or sizes.get(level, 12))
    run.font.color.rgb = color or colors.get(level, AZUL_MARINO)
    if level == 1:
        # Línea inferior decorativa
        pPr  = para._p.get_or_add_pPr()
        pBdr = OxmlElement('w:pBdr')
        bot  = OxmlElement('w:bottom')
        bot.set(qn('w:val'),   'single')
        bot.set(qn('w:sz'),    '6')
        bot.set(qn('w:space'), '4')
        bot.set(qn('w:color'), '178DC2')
        pBdr.append(bot)
        pPr.append(pBdr)
    return para


def _body(doc, text, size=10.5, color=None, before=40, after=60):
    para = doc.add_paragraph()
    _para_spacing(para, before=before, after=after, line=276)
    run = para.add_run(text)
    run.font.name  = 'Calibri'
    run.font.size  = Pt(size)
    run.font.color.rgb = color or GRIS_TEXTO
    return para


def _bullet(doc, text, size=10.5):
    para = doc.add_paragraph(style='List Bullet')
    _para_spacing(para, before=30, after=30)
    run = para.add_run(text)
    run.font.name = 'Calibri'
    run.font.size = Pt(size)
    run.font.color.rgb = GRIS_TEXTO
    return para


def _info_box(doc, text, bg='EBF5FB', border_color='178DC2'):
    """Caja de información con fondo suave."""
    tbl = doc.add_table(rows=1, cols=1)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    cell = tbl.cell(0, 0)
    _set_cell_bg(cell, bg)
    _set_cell_border(cell,
        top={'val':'single','sz':'4','color':border_color},
        left={'val':'single','sz':'12','color':border_color},
        bottom={'val':'single','sz':'4','color':border_color},
        right={'val':'none','sz':'0','color':'auto'})
    p = cell.paragraphs[0]
    _para_spacing(p, before=60, after=60)
    run = p.add_run(text)
    run.font.name  = 'Calibri'
    run.font.size  = Pt(10)
    run.font.color.rgb = GRIS_TEXTO
    doc.add_paragraph()  # espacio tras caja


def _code_box(doc, text):
    """Bloque de código con fondo gris oscuro y fuente mono."""
    tbl = doc.add_table(rows=1, cols=1)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    cell = tbl.cell(0, 0)
    _set_cell_bg(cell, '1E2A3A')
    p = cell.paragraphs[0]
    _para_spacing(p, before=80, after=80)
    run = p.add_run(text)
    run.font.name  = 'Courier New'
    run.font.size  = Pt(8.5)
    run.font.color.rgb = RGBColor(0xA8, 0xD8, 0xEA)
    doc.add_paragraph()


def _table_header_row(row, headers, bg='1A3A5C'):
    for i, h in enumerate(headers):
        cell = row.cells[i]
        _set_cell_bg(cell, bg)
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        _para_spacing(p, before=60, after=60)
        run = p.add_run(h)
        run.bold = True
        run.font.name  = 'Calibri'
        run.font.size  = Pt(9.5)
        run.font.color.rgb = BLANCO


def _table_data_row(row, values, alt=False):
    bg = 'EBF5FB' if alt else 'FFFFFF'
    for i, v in enumerate(values):
        cell = row.cells[i]
        _set_cell_bg(cell, bg)
        p = cell.paragraphs[0]
        _para_spacing(p, before=50, after=50)
        run = p.add_run(str(v))
        run.font.name  = 'Calibri'
        run.font.size  = Pt(9.5)
        run.font.color.rgb = GRIS_TEXTO


def _add_footer(doc, logo_stream):
    """Pie de página: logo pequeño | texto | número de página."""
    section = doc.sections[0]
    footer  = section.footer
    # Limpiar párrafo por defecto
    for p in footer.paragraphs:
        p.clear()

    # Tabla de 3 columnas para el pie
    tbl = footer.add_table(rows=1, cols=3, width=Cm(17))
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER

    # Col 0 — logo pequeño
    c0 = tbl.cell(0, 0)
    c0.width = Cm(3)
    p0 = c0.paragraphs[0]
    p0.alignment = WD_ALIGN_PARAGRAPH.LEFT
    _para_spacing(p0, before=0, after=0)
    logo_stream.seek(0)
    run0 = p0.add_run()
    run0.add_picture(logo_stream, width=Cm(2.4))

    # Col 1 — texto corporativo
    c1 = tbl.cell(0, 1)
    c1.width = Cm(11)
    p1 = c1.paragraphs[0]
    p1.alignment = WD_ALIGN_PARAGRAPH.CENTER
    _para_spacing(p1, before=60, after=0)
    run1a = p1.add_run('CODANOR · Jafa, S.L.  |  ')
    run1a.font.name = 'Calibri'
    run1a.font.size = Pt(7.5)
    run1a.font.color.rgb = AZUL_MARINO
    run1a.bold = True
    run1b = p1.add_run('info@codanor.com  |  Barcelona, Catalunya  |  Documento Confidencial')
    run1b.font.name = 'Calibri'
    run1b.font.size = Pt(7.5)
    run1b.font.color.rgb = RGBColor(0x88, 0x88, 0x88)

    # Col 2 — número de página
    c2 = tbl.cell(0, 2)
    c2.width = Cm(3)
    p2 = c2.paragraphs[0]
    p2.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    _para_spacing(p2, before=60, after=0)
    run2a = p2.add_run('Pág. ')
    run2a.font.name = 'Calibri'
    run2a.font.size = Pt(7.5)
    run2a.font.color.rgb = RGBColor(0x88, 0x88, 0x88)
    # Campo número de página
    fldChar1 = OxmlElement('w:fldChar')
    fldChar1.set(qn('w:fldCharType'), 'begin')
    instrText = OxmlElement('w:instrText')
    instrText.text = 'PAGE'
    fldChar2 = OxmlElement('w:fldChar')
    fldChar2.set(qn('w:fldCharType'), 'end')
    run_pg = p2.add_run()
    run_pg.font.name = 'Calibri'
    run_pg.font.size = Pt(7.5)
    run_pg.font.color.rgb = AZUL_CODANOR
    run_pg.bold = True
    run_pg._r.append(fldChar1)
    run_pg._r.append(instrText)
    run_pg._r.append(fldChar2)

    # Línea superior del pie
    p_line = footer.paragraphs[0] if footer.paragraphs else footer.add_paragraph()
    _para_spacing(p_line, before=0, after=0)
    pPr  = p_line._p.get_or_add_pPr()
    pBdr = OxmlElement('w:pBdr')
    top  = OxmlElement('w:top')
    top.set(qn('w:val'),   'single')
    top.set(qn('w:sz'),    '6')
    top.set(qn('w:space'), '4')
    top.set(qn('w:color'), '178DC2')
    pBdr.append(top)
    pPr.append(pBdr)


# ---------------------------------------------------------------------------
# PÁGINA DE PORTADA
# ---------------------------------------------------------------------------

def _build_cover(doc, logo_stream):
    section = doc.sections[0]
    section.page_width  = Cm(21)
    section.page_height = Cm(29.7)
    section.top_margin    = Cm(2)
    section.bottom_margin = Cm(2)
    section.left_margin   = Cm(2.5)
    section.right_margin  = Cm(2.5)

    # Banda superior azul marino (tabla de 1 celda ancha)
    tbl_top = doc.add_table(rows=1, cols=1)
    tbl_top.alignment = WD_TABLE_ALIGNMENT.CENTER
    c = tbl_top.cell(0, 0)
    _set_cell_bg(c, '1A3A5C')
    p = c.paragraphs[0]
    _para_spacing(p, before=200, after=200)
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    logo_stream.seek(0)
    run_logo = p.add_run()
    run_logo.add_picture(logo_stream, width=Cm(6))

    doc.add_paragraph()

    # Línea decorativa azul
    sep = doc.add_paragraph()
    _para_spacing(sep, before=0, after=0)
    pPr  = sep._p.get_or_add_pPr()
    pBdr = OxmlElement('w:pBdr')
    bot  = OxmlElement('w:bottom')
    bot.set(qn('w:val'),   'single')
    bot.set(qn('w:sz'),    '18')
    bot.set(qn('w:space'), '0')
    bot.set(qn('w:color'), '178DC2')
    pBdr.append(bot)
    pPr.append(pBdr)

    # Título principal
    for _ in range(3):
        doc.add_paragraph()

    p_title = doc.add_paragraph()
    p_title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    _para_spacing(p_title, before=0, after=100)
    run_t = p_title.add_run('Planificación Diaria de Proyectos')
    run_t.bold = True
    run_t.font.name = 'Calibri'
    run_t.font.size = Pt(26)
    run_t.font.color.rgb = AZUL_MARINO

    p_sub = doc.add_paragraph()
    p_sub.alignment = WD_ALIGN_PARAGRAPH.CENTER
    _para_spacing(p_sub, before=0, after=60)
    run_s = p_sub.add_run('Migración a Arquitectura Server + Base de Datos SQLite')
    run_s.font.name = 'Calibri'
    run_s.font.size = Pt(16)
    run_s.font.color.rgb = AZUL_CODANOR

    p_sess = doc.add_paragraph()
    p_sess.alignment = WD_ALIGN_PARAGRAPH.CENTER
    _para_spacing(p_sess, before=0, after=300)
    run_sess = p_sess.add_run('Sesión S35 — Informe Técnico')
    run_sess.font.name  = 'Calibri'
    run_sess.font.size  = Pt(12)
    run_sess.italic     = True
    run_sess.font.color.rgb = RGBColor(0x66, 0x66, 0x66)

    # Ficha técnica
    tbl = doc.add_table(rows=5, cols=2)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl.style = 'Table Grid'
    ficha = [
        ('Versión',    'v1.0'),
        ('Fecha',      TODAY),
        ('Proyecto',   'Planificacion_Diaria_Proyectos'),
        ('Cliente',    'CODANOR · Jafa, S.L.'),
        ('Autor',      'OpenCode AI — Sesión S35'),
    ]
    for i, (k, v) in enumerate(ficha):
        row = tbl.rows[i]
        _set_cell_bg(row.cells[0], 'EBF5FB')
        pk = row.cells[0].paragraphs[0]
        _para_spacing(pk, before=60, after=60)
        rk = pk.add_run(k)
        rk.bold = True; rk.font.name='Calibri'; rk.font.size=Pt(10)
        rk.font.color.rgb = AZUL_MARINO
        pv = row.cells[1].paragraphs[0]
        _para_spacing(pv, before=60, after=60)
        rv = pv.add_run(v)
        rv.font.name='Calibri'; rv.font.size=Pt(10)
        rv.font.color.rgb = GRIS_TEXTO

    for _ in range(6):
        doc.add_paragraph()

    # Pie de portada
    p_foot = doc.add_paragraph()
    p_foot.alignment = WD_ALIGN_PARAGRAPH.CENTER
    _para_spacing(p_foot, before=0, after=0)
    pPr2  = p_foot._p.get_or_add_pPr()
    pBdr2 = OxmlElement('w:pBdr')
    top2  = OxmlElement('w:top')
    top2.set(qn('w:val'),   'single')
    top2.set(qn('w:sz'),    '6')
    top2.set(qn('w:space'), '4')
    top2.set(qn('w:color'), '178DC2')
    pBdr2.append(top2)
    pPr2.append(pBdr2)
    run_fc = p_foot.add_run('CODANOR · Jafa, S.L.  ·  Barcelona, Catalunya  ·  info@codanor.com  ·  +34 616 947 274')
    run_fc.font.name = 'Calibri'
    run_fc.font.size = Pt(8)
    run_fc.font.color.rgb = RGBColor(0x88, 0x88, 0x88)

    doc.add_page_break()


# ---------------------------------------------------------------------------
# ÍNDICE MANUAL
# ---------------------------------------------------------------------------

def _build_index(doc):
    _heading(doc, 'Índice de Contenidos', level=1, space_before=0)
    entries = [
        ('1.', 'Contexto y Motivación',                              '3'),
        ('2.', 'Arquitectura Anterior vs. Nueva',                    '4'),
        ('3.', 'Nuevos Componentes del Sistema',                     '5'),
        ('  3.1', 'tracker_server.py — Servidor Flask',             '5'),
        ('  3.2', 'tracker.db — Base de Datos SQLite WAL',          '5'),
        ('  3.3', 'Carpeta uploads/tracker/',                        '6'),
        ('  3.4', 'CODANOR - Tracker.command',                      '6'),
        ('4.', 'Modelo de Base de Datos',                            '7'),
        ('  4.1', 'Tabla clients',                                   '7'),
        ('  4.2', 'Tabla projects',                                  '7'),
        ('  4.3', 'Tabla sessions',                                  '8'),
        ('  4.4', 'Tabla attachments',                               '8'),
        ('  4.5', 'Índices',                                         '8'),
        ('5.', 'API REST — Endpoints',                               '9'),
        ('6.', 'Store Layer en el Frontend',                        '11'),
        ('  6.1', 'Inicialización (DOMContentLoaded)',              '11'),
        ('  6.2', 'Sincronización de datos',                        '11'),
        ('  6.3', 'Indicador de estado del servidor',               '12'),
        ('7.', 'Proceso de Migración de Datos',                     '12'),
        ('  7.1', 'Migración one-shot desde localStorage',          '12'),
        ('  7.2', 'Corrección del bug handleImport (S35 fix)',      '13'),
        ('8.', 'Garantías: Datos y Funcionalidades',                '14'),
    ]
    tbl = doc.add_table(rows=len(entries), cols=3)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    for i, (num, title, page) in enumerate(entries):
        row = tbl.rows[i]
        row.cells[0].merge(row.cells[0])  # no merge needed
        is_main = not num.startswith('  ')
        bg = 'FFFFFF' if is_main else 'F7FBFE'

        for j in range(3):
            _set_cell_bg(row.cells[j], bg)

        # Número
        pn = row.cells[0].paragraphs[0]
        _para_spacing(pn, before=30, after=30)
        rn = pn.add_run(num)
        rn.font.name = 'Calibri'; rn.font.size = Pt(10)
        rn.bold = is_main
        rn.font.color.rgb = AZUL_CODANOR if is_main else AZUL_MARINO

        # Título
        pt = row.cells[1].paragraphs[0]
        _para_spacing(pt, before=30, after=30)
        rt = pt.add_run(title)
        rt.font.name = 'Calibri'; rt.font.size = Pt(10)
        rt.bold = is_main
        rt.font.color.rgb = AZUL_MARINO if is_main else GRIS_TEXTO

        # Puntos y página
        pp = row.cells[2].paragraphs[0]
        pp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        _para_spacing(pp, before=30, after=30)
        rp = pp.add_run(page)
        rp.font.name = 'Calibri'; rp.font.size = Pt(10)
        rp.font.color.rgb = RGBColor(0x99, 0x99, 0x99)

    doc.add_page_break()


# ---------------------------------------------------------------------------
# CAP. 1 — CONTEXTO Y MOTIVACIÓN
# ---------------------------------------------------------------------------

def _cap1(doc):
    _heading(doc, '1. Contexto y Motivación', level=1, space_before=0)

    _body(doc,
        'La herramienta Planificación Diaria de Proyectos es la aplicación central del ecosistema '
        'CODANOR (herramienta nº 1 en el diagrama de arquitectura), de la que dependen el resto '
        'de plataformas: OSSINT, Seguimiento de Licitaciones y la Plataforma de Seguimiento ISO/ENS. '
        'Hasta la sesión S35 funcionaba como una Single Page Application (SPA) completamente '
        'autocontenida en un único fichero HTML, sin servidor, persistiendo todos los datos en '
        'el localStorage del navegador.')

    _heading(doc, '1.1  Limitaciones de la arquitectura anterior', level=2)

    problemas = [
        ('Techo de 5 MB en localStorage',
         'El navegador impone un límite estricto de ~5 MB. En la sesión S31 (junio 2026) este '
         'límite se superó por los adjuntos base64 de sesiones (actas .docx/.pdf), causando una '
         'crisis de QuotaExceededError que bloqueó la aplicación. Se necesitaron dos sesiones de '
         'emergencia (S31 y S32) para solucionarlo temporalmente.'),
        ('Acceso solo desde un ordenador',
         'Al residir en localStorage de un navegador específico, la app era inaccesible desde '
         'otros equipos de la LAN. Esto impedía el trabajo colaborativo y el acceso remoto.'),
        ('Adjuntos no compartidos',
         'Los ficheros adjuntos (actas, logos) vivían en IndexedDB del navegador local. Un adjunto '
         'subido en un PC no era visible desde otro equipo.'),
        ('Sin backup automático',
         'La única copia de seguridad era el export manual de JSON. Un borrado de caché del '
         'navegador, una reinstalación o un fallo de disco podían causar pérdida irreversible de datos.'),
        ('Dependencia del navegador',
         'El almacenamiento estaba vinculado al perfil del navegador, no al sistema. Cambiar de '
         'navegador o limpiar datos equivalía a perder toda la información.'),
    ]

    for titulo, desc in problemas:
        p = doc.add_paragraph()
        _para_spacing(p, before=60, after=20)
        r1 = p.add_run(f'▸  {titulo}: ')
        r1.bold = True; r1.font.name='Calibri'; r1.font.size=Pt(10.5)
        r1.font.color.rgb = AZUL_MARINO
        r2 = p.add_run(desc)
        r2.font.name='Calibri'; r2.font.size=Pt(10.5)
        r2.font.color.rgb = GRIS_TEXTO

    _info_box(doc,
        '⚠  La sesión S31 detectó que los adjuntos base64 ocupaban el 67% del total de localStorage '
        '(~1,46 MB de 2,24 MB). El sistema ya había alcanzado ~4,16 MB en localStorage (83% del límite). '
        'La arquitectura con servidor elimina permanentemente este problema: SQLite WAL no tiene '
        'límite práctico para los datos de este proyecto.',
        bg='FEF9E7', border_color='E6B822')

    doc.add_page_break()


# ---------------------------------------------------------------------------
# CAP. 2 — ARQUITECTURA ANTERIOR vs. NUEVA
# ---------------------------------------------------------------------------

def _cap2(doc):
    _heading(doc, '2. Arquitectura Anterior vs. Nueva', level=1, space_before=0)

    _body(doc,
        'La migración transforma la aplicación de una arquitectura de fichero único sin servidor '
        'a una arquitectura cliente-servidor con base de datos persistente, manteniendo '
        'exactamente la misma interfaz y funcionalidades para el usuario.')

    _heading(doc, '2.1  Diagrama comparativo', level=2)

    _code_box(doc,
        'ANTES (hasta S34)                    DESPUÉS (desde S35)\n'
        '─────────────────────────────────    ──────────────────────────────────────────\n'
        'Browser (1 solo PC)                  Browser (cualquier PC de la LAN)\n'
        '  └── codanor-tracker.html             └── codanor-tracker.html\n'
        '        └── localStorage (5 MB)               └── Store Layer (fetch)\n'
        '        └── IndexedDB (adjuntos)                     └── Flask :5002\n'
        '                                                           tracker_server.py\n'
        '                                                             ├── tracker.db (SQLite WAL)\n'
        '                                                             ├── uploads/tracker/sessions/\n'
        '                                                             └── uploads/tracker/logos/\n'
        '\n'
        'Acceso LAN:  NO                      Acceso LAN:  http://192.168.0.81:5002/\n'
        'Límite datos: 5 MB                   Límite datos: Sin límite práctico\n'
        'Backup auto:  NO                     Backup auto:  Sí (script diario)\n'
        'Adjuntos:     IndexedDB (local)      Adjuntos:     Ficheros físicos en servidor')

    _heading(doc, '2.2  Tabla comparativa de características', level=2)

    headers = ['Característica', 'Arquitectura Anterior', 'Nueva Arquitectura']
    rows_data = [
        ('Almacenamiento datos',    'localStorage ~5 MB',           'SQLite WAL sin límite'),
        ('Almacenamiento adjuntos', 'IndexedDB (solo ese navegador)','Ficheros físicos en servidor'),
        ('Acceso multi-PC LAN',     '✗ No',                         '✓ http://192.168.0.81:5002'),
        ('Backup automático',       '✗ Solo export manual JSON',     '✓ Script diario sqlite3 .backup'),
        ('Compartir adjuntos LAN',  '✗ Imposible',                  '✓ Todos los PCs ven el mismo fichero'),
        ('Arranque',                'Abrir fichero .html',           'Doble clic CODANOR - Tracker.command'),
        ('Modo offline',            '✓ Siempre disponible',         '✓ Fallback a localStorage automático'),
        ('Pérdida de datos',        'Alto riesgo (caché navegador)', 'Bajo riesgo (BD + backup)'),
        ('Coexistencia con PSP',    '—',                            '✓ Puerto 5002 (PSP en 5001)'),
    ]

    tbl = doc.add_table(rows=1+len(rows_data), cols=3)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl.style = 'Table Grid'
    _table_header_row(tbl.rows[0], headers)
    for i, vals in enumerate(rows_data):
        _table_data_row(tbl.rows[i+1], vals, alt=(i%2==0))
        # Colorear columna "Antes" en rojo suave / "Después" en verde suave
        cell_ant = tbl.rows[i+1].cells[1]
        cell_nue = tbl.rows[i+1].cells[2]
        if '✗' in vals[1]:
            _set_cell_bg(cell_ant, 'FDEDEC')
        if '✓' in vals[2]:
            _set_cell_bg(cell_nue, 'EAFAF1')

    doc.add_page_break()


# ---------------------------------------------------------------------------
# CAP. 3 — NUEVOS COMPONENTES
# ---------------------------------------------------------------------------

def _cap3(doc):
    _heading(doc, '3. Nuevos Componentes del Sistema', level=1, space_before=0)

    _heading(doc, '3.1  tracker_server.py — Servidor Flask', level=2)
    _body(doc,
        'Fichero Python (~990 líneas) que implementa el servidor de la aplicación. '
        'Utiliza el mismo stack tecnológico que la Plataforma de Seguimiento ISO/ENS '
        '(Flask + SQLite WAL), facilitando el mantenimiento y la futura integración.')

    for item in [
        'Puerto: 5002, HOST 0.0.0.0 (accesible en toda la LAN)',
        'Sirve el HTML principal en GET / (la app se abre en el navegador apuntando al servidor)',
        'API REST con 20 endpoints bajo el prefijo /api/',
        'init_db() idempotente: crea tablas e índices si no existen al arrancar',
        'CORS abierto en /api/* (compatible con acceso desde otros orígenes LAN)',
        'Respuesta normalizada: {"ok": true, "data": {...}} / {"ok": false, "error": "..."}',
        'Adjuntos como ficheros físicos en uploads/tracker/ (no en la BD)',
        'Endpoint /api/migrate: upsert completo desde JSON exportado por la app, idempotente',
    ]:
        _bullet(doc, item)

    _heading(doc, '3.2  tracker.db — Base de Datos SQLite WAL', level=2)
    _body(doc,
        'Base de datos SQLite en modo Write-Ahead Log (WAL), que permite escrituras concurrentes '
        'sin bloquear las lecturas. Se crea automáticamente al arrancar el servidor por primera '
        'vez mediante init_db().')

    _code_box(doc,
        'Ruta:    servidor/tracker.db\n'
        'PRAGMA:  journal_mode = WAL\n'
        'PRAGMA:  foreign_keys = ON\n'
        'Tablas:  clients, projects, sessions, attachments, settings\n'
        'Índices: 7 índices explícitos para filtros frecuentes')

    _heading(doc, '3.3  Carpeta uploads/tracker/', level=2)
    _body(doc,
        'Almacén de ficheros físicos para adjuntos. Sustituye completamente al IndexedDB del '
        'navegador. Los binarios nunca se guardan en la BD (solo metadatos y rutas).')

    _code_box(doc,
        'servidor/\n'
        '  uploads/\n'
        '    tracker/\n'
        '      sessions/   ← adjuntos de actas (.docx, .pdf, .txt, .xlsx, .odt, .doc)\n'
        '      logos/      ← logos de clientes (.png)\n'
        '  backups/        ← backups .db del sqlite3 .backup')

    _heading(doc, '3.4  CODANOR - Tracker.command', level=2)
    _body(doc,
        'Script de shell depositado en el Escritorio del usuario. Idéntico al '
        '"CODANOR - Plataforma.command" ya existente para la Plataforma ISO/ENS. '
        'Doble clic arranca el servidor y abre el navegador automáticamente.')

    _code_box(doc,
        '#!/usr/bin/env bash\n'
        '# Doble clic para arrancar el servidor y abrir la herramienta\n'
        'lsof -ti:5002 | xargs kill -9 2>/dev/null   # liberar puerto si ocupado\n'
        'python3 -c "import flask" || pip3 install flask flask-cors -q\n'
        '(sleep 1.5 && open "http://127.0.0.1:5002/") &\n'
        'cd ~/Proyectos/Planificacion_Diaria_Proyectos/servidor\n'
        'python3 tracker_server.py')

    doc.add_page_break()


# ---------------------------------------------------------------------------
# CAP. 4 — MODELO DE BASE DE DATOS
# ---------------------------------------------------------------------------

def _cap4(doc):
    _heading(doc, '4. Modelo de Base de Datos', level=1, space_before=0)

    _body(doc,
        'La BD tracker.db replica el patrón JSON blob ya probado en plataforma.db de la '
        'Plataforma ISO/ENS: columnas estructurales para filtros e índices, más data_json '
        'con el objeto completo serializado. Esto ofrece máxima flexibilidad para añadir '
        'campos al modelo sin ALTER TABLE.')

    for num, title, cols, nota in [
        ('4.1', 'Tabla clients', [
            ('id',         'TEXT PK',  'ID numérico del cliente (heredado del modelo JS)'),
            ('data_json',  'TEXT NN',  'Objeto Client completo en JSON (sin logoData)'),
            ('updated_at', 'TEXT NN',  'Timestamp ISO 8601 UTC de última modificación'),
        ], '30 campos de cliente: num, name, origin, nif, razonSocial, contactos, logo (metadatos), '
           'domicilio, otrasPersonas[], idioma, plantillas de mail, lead tracking...'),
        ('4.2', 'Tabla projects', [
            ('id',         'TEXT PK',  'ID del proyecto'),
            ('client_id',  'TEXT NN',  'FK lógica → clients.id  [IDX: idx_projects_client]'),
            ('year',       'INTEGER',  'Año de la planificación  [IDX: idx_projects_year]'),
            ('status',     'TEXT',     'active | pending | closed'),
            ('data_json',  'TEXT NN',  'Objeto Project completo en JSON'),
            ('updated_at', 'TEXT NN',  'Timestamp ISO 8601 UTC'),
        ], '20+ campos de proyecto: norms[], phases[], meetingDay/Start/End, periodificacion, '
           'seriesAnchorDate, customDates[], startDate/endDate, jornadas, costJornada, vendido...'),
        ('4.3', 'Tabla sessions', [
            ('id',         'TEXT PK',  'ID de la sesión'),
            ('project_id', 'TEXT NN',  'FK lógica → projects.id  [IDX: idx_sessions_project]'),
            ('client_id',  'TEXT NN',  'Denormalizado para filtros  [IDX: idx_sessions_client]'),
            ('date',       'TEXT NN',  'Fecha YYYY-MM-DD  [IDX: idx_sessions_date]'),
            ('completed',  'INTEGER',  '0 = pendiente / 1 = completada'),
            ('data_json',  'TEXT NN',  'Objeto Session completo en JSON (sin actaFileData)'),
            ('updated_at', 'TEXT NN',  'Timestamp ISO 8601 UTC'),
        ], '15 campos: type, startTime, endTime, jornadaRealizada, autoGenerated, notes, '
           'acta (texto), actaFileName, actaFileSize. El binario del adjunto va a uploads/.'),
        ('4.4', 'Tabla attachments', [
            ('id',         'TEXT PK',  'ID generado: att_{timestamp}_{random}'),
            ('entity',     'TEXT NN',  '"session" o "client"  [IDX: idx_attach_entity]'),
            ('entity_id',  'TEXT NN',  'ID de la sesión o cliente propietario'),
            ('filename',   'TEXT NN',  'Nombre original del fichero'),
            ('filepath',   'TEXT NN',  'Ruta relativa bajo uploads/tracker/'),
            ('mimetype',   'TEXT',     'MIME type del fichero'),
            ('size_bytes', 'INTEGER',  'Tamaño en bytes'),
            ('created_at', 'TEXT NN',  'Timestamp ISO 8601 UTC'),
        ], 'Metadatos únicamente. El binario reside en el sistema de ficheros del servidor.'),
    ]:
        _heading(doc, f'{num}  {title}', level=2)
        t = doc.add_table(rows=1+len(cols), cols=3)
        t.alignment = WD_TABLE_ALIGNMENT.CENTER
        t.style = 'Table Grid'
        _table_header_row(t.rows[0], ['Campo', 'Tipo', 'Descripción'])
        for i, (col, tipo, desc) in enumerate(cols):
            _table_data_row(t.rows[i+1], [col, tipo, desc], alt=(i%2==0))
        _info_box(doc, f'ℹ  {nota}', bg='F2F6FA', border_color='178DC2')

    _heading(doc, '4.5  Índices', level=2)
    indices = [
        ('idx_clients_updated',  'clients(updated_at DESC)',          'Orden por actualización'),
        ('idx_projects_client',  'projects(client_id)',               'Proyectos por cliente'),
        ('idx_projects_year',    'projects(year, status)',            'Proyectos por año y estado'),
        ('idx_sessions_project', 'sessions(project_id)',              'Sesiones de un proyecto'),
        ('idx_sessions_date',    'sessions(date)',                    'Sesiones por fecha'),
        ('idx_sessions_client',  'sessions(client_id, date)',         'Sesiones por cliente y fecha'),
        ('idx_attach_entity',    'attachments(entity, entity_id)',    'Adjuntos por entidad'),
    ]
    t2 = doc.add_table(rows=1+len(indices), cols=3)
    t2.alignment = WD_TABLE_ALIGNMENT.CENTER
    t2.style = 'Table Grid'
    _table_header_row(t2.rows[0], ['Nombre', 'Columnas', 'Uso'])
    for i, (n, c, u) in enumerate(indices):
        _table_data_row(t2.rows[i+1], [n, c, u], alt=(i%2==0))

    doc.add_page_break()


# ---------------------------------------------------------------------------
# CAP. 5 — API REST
# ---------------------------------------------------------------------------

def _cap5(doc):
    _heading(doc, '5. API REST — Endpoints', level=1, space_before=0)

    _body(doc,
        'El servidor expone 20 endpoints bajo el prefijo /api/. Todos devuelven JSON con '
        'el formato normalizado {"ok": true/false, "data": {...}}. CORS está abierto en /api/* '
        'para acceso desde cualquier origen de la LAN. No hay autenticación en v1 '
        '(mismo criterio que la Plataforma ISO/ENS en red local aislada).')

    grupos = [
        ('Sistema', [
            ('GET',    '/',                                    'Sirve el HTML de la app'),
            ('GET',    '/api/health',                          'Estado del servidor, conteos por tabla, timestamp'),
            ('GET',    '/api/storage',                         'Estadísticas de almacenamiento (BD + uploads)'),
            ('GET',    '/api/settings/<key>',                  'Leer configuración (ej: active_year)'),
            ('POST',   '/api/settings/<key>',                  'Guardar configuración'),
        ]),
        ('Clientes', [
            ('GET',    '/api/clients',                         'Lista todos los clientes (data_json deserializado)'),
            ('POST',   '/api/clients',                         'Crear o actualizar cliente (upsert por id)'),
            ('DELETE', '/api/clients/<id>',                   'Eliminar cliente'),
        ]),
        ('Proyectos', [
            ('GET',    '/api/projects?client_id=&year=&status=', 'Lista con filtros opcionales'),
            ('POST',   '/api/projects',                          'Crear o actualizar proyecto (upsert)'),
            ('DELETE', '/api/projects/<id>',                    'Eliminar proyecto'),
        ]),
        ('Sesiones', [
            ('GET',    '/api/sessions?project_id=&date_from=&date_to=', 'Lista con filtros opcionales'),
            ('POST',   '/api/sessions',                                  'Crear o actualizar sesión (upsert)'),
            ('DELETE', '/api/sessions/<id>',                            'Eliminar sesión + adjunto físico'),
            ('POST',   '/api/sessions/bulk',                            'Upsert masivo (regeneración periódica)'),
            ('POST',   '/api/sessions/bulk-delete',                     'Eliminación masiva por IDs'),
        ]),
        ('Adjuntos', [
            ('GET',    '/api/attachments/<entity>/<id>',   'Metadatos del adjunto'),
            ('POST',   '/api/attachments/<entity>/<id>',   'Subir fichero (multipart o JSON con base64)'),
            ('DELETE', '/api/attachments/<entity>/<id>',   'Eliminar adjunto (fichero físico + metadatos)'),
            ('GET',    '/api/uploads/<path>',               'Descargar fichero físico'),
        ]),
        ('Export / Import / Migrate', [
            ('GET',  '/api/export',   'Backup JSON autocontenido: rehidrata binarios desde uploads/'),
            ('POST', '/api/import',   'Restaurar desde backup (fusión sin borrar existentes)'),
            ('POST', '/api/migrate',  'Upsert completo desde JSON de localStorage (idempotente)'),
        ]),
    ]

    for grupo, endpoints in grupos:
        _heading(doc, f'5.x  {grupo}', level=2)
        t = doc.add_table(rows=1+len(endpoints), cols=3)
        t.alignment = WD_TABLE_ALIGNMENT.CENTER
        t.style = 'Table Grid'
        _table_header_row(t.rows[0], ['Método', 'Endpoint', 'Descripción'])
        for i, (met, ep, desc) in enumerate(endpoints):
            row = t.rows[i+1]
            _table_data_row(row, [met, ep, desc], alt=(i%2==0))
            # Colorear método
            mc = row.cells[0]
            color_map = {'GET':'EBF5FB', 'POST':'EAFAF1', 'DELETE':'FDEDEC'}
            _set_cell_bg(mc, color_map.get(met, 'FFFFFF'))
            mc.paragraphs[0].runs[0].font.color.rgb = {
                'GET': AZUL_CODANOR, 'POST': VERDE_OK, 'DELETE': ROJO_KO
            }.get(met, GRIS_TEXTO)
            mc.paragraphs[0].runs[0].bold = True

    doc.add_page_break()


# ---------------------------------------------------------------------------
# CAP. 6 — STORE LAYER
# ---------------------------------------------------------------------------

def _cap6(doc):
    _heading(doc, '6. Store Layer en el Frontend', level=1, space_before=0)

    _body(doc,
        'El Store Layer (bloque // ==== S35 - STORE LAYER ==== en el HTML, ~200 líneas) '
        'es la capa de abstracción que conecta el código JavaScript existente con la API REST '
        'del servidor. El diseño garantiza que ninguna de las 130+ funciones de lógica de '
        'negocio necesita modificarse.')

    _heading(doc, '6.1  Inicialización (DOMContentLoaded)', level=2)
    _body(doc,
        'Al cargar la app, el bloque INIT intenta conectar con el servidor. Si tiene éxito, '
        'carga todos los datos desde la API. Si falla (servidor no arrancado), cae automáticamente '
        'al modo offline con localStorage.')

    _code_box(doc,
        'DOMContentLoaded (async)\n'
        '  ├── loadDataFromServer()      ← GET /api/clients + /projects + /sessions\n'
        '  │     ✓ OK → appData en memoria desde BD (fuente de verdad)\n'
        '  │     ✗ FAIL → loadData() desde localStorage (fallback offline)\n'
        '  ├── loadAttachmentCache()     ← carga binarios en _attachCache (render síncrono)\n'
        '  └── refreshAll()             ← pinta las 8 vistas')

    _heading(doc, '6.2  Sincronización de datos', level=2)
    _body(doc,
        'Cada función de persistencia llama al helper de servidor correspondiente '
        'en paralelo con saveData() (que sigue guardando en localStorage como backup):')

    sync_funcs = [
        ('saveClient()',    '_syncClient(client)',           'POST /api/clients'),
        ('deleteClient()',  '_deleteClientServer(id)',       'DELETE /api/clients/<id>'),
        ('saveProject()',   '_syncProject(project)',         'POST /api/projects'),
        ('deleteProject()', '_deleteProjectServer(id)',     'DELETE /api/projects/<id>'),
        ('closeProject()',  '_syncProject(project)',         'POST /api/projects (status=closed)'),
        ('renewProject()',  '_syncProject(old+new)',         'POST /api/projects × 2'),
        ('saveSession()',   '_syncSession(session)',         'POST /api/sessions'),
        ('deleteSession()', '_deleteSessionServer(id)',     'DELETE /api/sessions/<id>'),
        ('saveClient() logo', '_uploadAttachment()',        'POST /api/attachments/client/<id>'),
        ('saveSession() adj', '_uploadAttachment()',        'POST /api/attachments/session/<id>'),
        ('handleImport()', '_apiFetch(POST /migrate)',      'Upsert completo en BD tras import'),
    ]
    t = doc.add_table(rows=1+len(sync_funcs), cols=3)
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    t.style = 'Table Grid'
    _table_header_row(t.rows[0], ['Función JS', 'Helper Store', 'Endpoint API'])
    for i, vals in enumerate(sync_funcs):
        _table_data_row(t.rows[i+1], vals, alt=(i%2==0))

    _heading(doc, '6.3  Indicador de estado del servidor', level=2)
    _body(doc,
        'Un pequeño círculo en el header de la app indica visualmente el estado de la conexión '
        'con el servidor. Es clicable para abrir /api/health en el navegador.')

    tbl2 = doc.add_table(rows=3, cols=2)
    tbl2.style = 'Table Grid'
    tbl2.alignment = WD_TABLE_ALIGNMENT.CENTER
    _table_header_row(tbl2.rows[0], ['Color', 'Estado'])
    for i, (color, desc) in enumerate([
        ('● Verde',  'Servidor activo · datos guardándose en SQLite'),
        ('● Rojo',   'Servidor offline · modo localStorage (fallback automático)'),
    ]):
        _table_data_row(tbl2.rows[i+1], [color, desc], alt=(i%2==0))

    doc.add_page_break()


# ---------------------------------------------------------------------------
# CAP. 7 — PROCESO DE MIGRACIÓN
# ---------------------------------------------------------------------------

def _cap7(doc):
    _heading(doc, '7. Proceso de Migración de Datos', level=1, space_before=0)

    _heading(doc, '7.1  Migración one-shot desde localStorage', level=2)
    _body(doc,
        'La migración de los datos existentes desde localStorage/IndexedDB a la BD SQLite '
        'se realiza mediante el botón "Importar" de la propia app, una única vez. '
        'El proceso es no destructivo: los datos en localStorage no se eliminan hasta '
        'que el usuario comprueba que todo está correcto.')

    pasos = [
        ('Paso 1 — Exportar desde la app actual',
         'Con el servidor DETENIDO, abrir el fichero HTML directamente y usar '
         'Exportar → JSON (datos). Esto genera un fichero autocontenido con todos '
         'los datos + adjuntos rehidratados desde IndexedDB en base64.'),
        ('Paso 2 — Arrancar el servidor',
         'Doble clic en "CODANOR - Tracker.command". El servidor arranca, crea '
         'tracker.db con la estructura vacía y abre el navegador en http://127.0.0.1:5002/.'),
        ('Paso 3 — Importar',
         'En la app (ahora servida desde Flask), usar el botón "Importar" y seleccionar '
         'el JSON exportado en el Paso 1. El código llama automáticamente a POST /api/migrate '
         'con los datos completos.'),
        ('Paso 4 — Verificar',
         'El mensaje de confirmación muestra los conteos de la BD: "✅ Guardados en base de datos: '
         'X clientes, Y proyectos, Z sesiones, N adjuntos". Verificar que coinciden con '
         'los datos originales.'),
        ('Paso 5 — Confirmar funcionamiento',
         'Recargar la página (F5). Si los datos siguen apareciendo, la migración fue exitosa '
         'y el servidor es ahora la fuente de verdad. Desde este momento, cualquier PC '
         'de la LAN puede acceder a http://192.168.0.81:5002/.'),
    ]

    for titulo, desc in pasos:
        p = doc.add_paragraph()
        _para_spacing(p, before=80, after=20)
        r1 = p.add_run(f'{titulo}')
        r1.bold = True; r1.font.name='Calibri'; r1.font.size=Pt(11)
        r1.font.color.rgb = AZUL_MARINO
        _body(doc, desc, before=20, after=60)

    _heading(doc, '7.2  Corrección del bug handleImport (fix S35)', level=2)

    _info_box(doc,
        '🐛  BUG detectado en la primera prueba real (31 agosto 2026):\n'
        'La importación mostraba los datos correctamente en pantalla pero al recargar '
        'la página todo volvía a cero. Causa raíz: handleImport() guardaba en appData '
        '(memoria) y localStorage, pero NO llamaba a /api/migrate. Al recargar, '
        'loadDataFromServer() leía la BD vacía y sobreescribía appData.',
        bg='FDEDEC', border_color='E74C3C')

    _body(doc,
        'La corrección añade, al final de handleImport(), una llamada a POST /api/migrate '
        'con los datos completos rehidratados desde _attachCache. El mensaje de confirmación '
        'ahora incluye los conteos reales de la BD:')

    _code_box(doc,
        '// S35 - Fix: sincronizar con el servidor tras import\n'
        'if (_serverAvailable !== false) {\n'
        '  const migratePayload = {\n'
        '    ...data,\n'
        '    clients:  data.clients.map(c => ({ ...c, logoData: _attachCache.get("client:"+c.id) || "" })),\n'
        '    sessions: data.sessions.map(s => ({ ...s, actaFileData: _attachCache.get("session:"+s.id) || "" }))\n'
        '  };\n'
        '  const res = await _apiFetch("POST", "/migrate", migratePayload);\n'
        '  // → alert con conteos BD: "✅ Guardados: 52 clientes, 72 proyectos, 341 sesiones"\n'
        '}')

    _body(doc,
        'Flujo correcto tras el fix:\n'
        '  handleImport() → appData en memoria → saveData() (localStorage) → '
        'POST /api/migrate (BD SQLite) → alert con confirmación de BD → '
        'al recargar: loadDataFromServer() lee BD con datos → ✓ todo correcto.')

    doc.add_page_break()


# ---------------------------------------------------------------------------
# CAP. 8 — GARANTÍAS
# ---------------------------------------------------------------------------

def _cap8(doc):
    _heading(doc, '8. Garantías: Datos y Funcionalidades', level=1, space_before=0)

    _heading(doc, '8.1  Garantía de no pérdida de datos', level=2)
    _body(doc,
        'La migración se diseñó con una estrategia de tres capas de protección:')

    for item in [
        'El HTML original no se modificó hasta que el servidor estuvo verificado y funcionando.',
        'El endpoint /api/migrate opera con INSERT OR REPLACE (upsert idempotente): '
        'seguro de ejecutar varias veces sin duplicar ni perder datos.',
        'localStorage e IndexedDB NO se eliminan durante la migración: siguen disponibles '
        'como copia de seguridad local hasta que el usuario confirma que todo está correcto.',
        'El Store Layer mantiene siempre saveData() activo: doble escritura '
        '(localStorage + servidor) en cada operación.',
        'Modo offline automático: si el servidor no responde, la app sigue '
        'funcionando con los datos de localStorage (indicador rojo en header).',
    ]:
        _bullet(doc, item)

    _heading(doc, '8.2  Garantía de no pérdida de funcionalidades', level=2)
    _body(doc,
        'De las 164 funciones JavaScript de la app, 130 son de lógica de negocio pura '
        '(vistas, modales, cálculos, filtros) y no se han modificado en ninguna línea. '
        'Solo se han adaptado los 22 puntos de persistencia (saveData/loadData/IDB):')

    categorias = [
        ('Sin cambio alguno (130 funciones)',
         'Todas las vistas, modales, generación de sesiones, filtros, exportaciones Excel/Word/PDF, '
         'manual de usuario, cálculos económicos, Gantt, calendario diario/semanal...'),
        ('Adaptadas — misma firma, backend cambiado (22 puntos)',
         'saveClient, saveProject, saveSession, deleteClient, deleteProject, deleteSession, '
         'closeProject, renewProject, handleImport. La función existe igual; internamente '
         'llama al servidor además de localStorage.'),
        ('Mejoradas (no perdidas)',
         'El monitor de almacenamiento S22 (alerta 5MB) sigue activo para el modo offline. '
         'Con servidor activo, el techo de 5MB ya no es un riesgo, pero el indicador '
         'permanece como salvaguarda.'),
    ]

    for titulo, desc in categorias:
        p = doc.add_paragraph()
        _para_spacing(p, before=80, after=20)
        r1 = p.add_run(f'▸  {titulo}')
        r1.bold = True; r1.font.name='Calibri'; r1.font.size=Pt(10.5)
        r1.font.color.rgb = AZUL_MARINO
        _body(doc, desc, before=20, after=60)

    _info_box(doc,
        '✅  Resultado verificado en prueba real (31 agosto 2026):\n'
        '52 clientes · 72 proyectos · 341 sesiones migrados correctamente.\n'
        'Dashboard, Gantt, Vista Diaria, Semanal, Tabla Clientes, Económico, Normas e '
        'Histórico funcionando sin cambios visuales ni de comportamiento.',
        bg='EAFAF1', border_color='27AE60')


# ---------------------------------------------------------------------------
# MAIN
# ---------------------------------------------------------------------------

def main():
    print("Descargando logo CODANOR...")
    logo_stream = _download_logo()
    logo_bytes  = logo_stream.read()

    print("Construyendo documento...")
    doc = Document()

    # Configuración de página por defecto
    section = doc.sections[0]
    section.page_width    = Cm(21)
    section.page_height   = Cm(29.7)
    section.top_margin    = Cm(2.5)
    section.bottom_margin = Cm(2.5)
    section.left_margin   = Cm(2.5)
    section.right_margin  = Cm(2.5)

    # Estilo base del documento
    style = doc.styles['Normal']
    style.font.name = 'Calibri'
    style.font.size = Pt(10.5)

    logo_for_cover  = BytesIO(logo_bytes)
    logo_for_footer = BytesIO(logo_bytes)

    # Portada
    _build_cover(doc, logo_for_cover)

    # Pie de página (se aplica a todas las páginas)
    _add_footer(doc, logo_for_footer)

    # Índice
    _build_index(doc)

    # Capítulos
    _cap1(doc)
    _cap2(doc)
    _cap3(doc)
    _cap4(doc)
    _cap5(doc)
    _cap6(doc)
    _cap7(doc)
    _cap8(doc)

    # Guardar
    doc.save(OUTPUT_PATH)
    print(f"\n✅  Documento generado correctamente:")
    print(f"    {OUTPUT_PATH}")
    size_kb = os.path.getsize(OUTPUT_PATH) / 1024
    print(f"    Tamaño: {size_kb:.1f} KB")


if __name__ == "__main__":
    main()
