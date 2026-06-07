#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Genera CODANOR_Manual_Plataforma.docx
Manual de usuario de la plataforma CODANOR Project Tracker.

Imagen corporativa CODANOR:
  - Primary: #1a3a5c (azul oscuro)
  - Accent:  #00b4d8 (cyan)
"""

import os
from datetime import date
from docx import Document
from docx.shared import Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml.ns import qn, nsdecls
from docx.oxml import parse_xml

# ── Colores corporativos ──────────────────────────────────────────────
PRIMARY   = RGBColor(0x1a, 0x3a, 0x5c)
PRIMARY_L = RGBColor(0x2a, 0x5a, 0x8c)
ACCENT    = RGBColor(0x00, 0xb4, 0xd8)
WHITE     = RGBColor(0xff, 0xff, 0xff)
GRAY      = RGBColor(0x7f, 0x8c, 0x8d)
TEXT_CLR  = RGBColor(0x2c, 0x3e, 0x50)
LIGHT_BG  = 'F4F6F9'
RED       = RGBColor(0xe7, 0x4c, 0x3c)
GREEN     = RGBColor(0x2e, 0xcc, 0x71)

OUTPUT = os.path.join(os.path.dirname(__file__),
                      'CODANOR_Manual_Plataforma.docx')


# ── Helpers ───────────────────────────────────────────────────────────
def set_cell_shading(cell, color_hex):
    shading = parse_xml(
        f'<w:shd {nsdecls("w")} w:fill="{color_hex}" w:val="clear"/>')
    cell._tc.get_or_add_tcPr().append(shading)


def styled_table(doc, headers, rows, col_widths=None):
    t = doc.add_table(rows=1 + len(rows), cols=len(headers))
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    t.style = 'Table Grid'
    for i, h in enumerate(headers):
        cell = t.rows[0].cells[i]
        cell.text = ''
        p = cell.paragraphs[0]
        run = p.add_run(h)
        run.bold = True
        run.font.size = Pt(9)
        run.font.color.rgb = WHITE
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        set_cell_shading(cell, '1A3A5C')
    for ri, row in enumerate(rows):
        for ci, val in enumerate(row):
            cell = t.rows[ri + 1].cells[ci]
            cell.text = ''
            p = cell.paragraphs[0]
            run = p.add_run(str(val))
            run.font.size = Pt(8.5)
            run.font.color.rgb = TEXT_CLR
            if ri % 2 == 1:
                set_cell_shading(cell, LIGHT_BG)
    if col_widths:
        for i, w in enumerate(col_widths):
            for row in t.rows:
                row.cells[i].width = Cm(w)
    for row in t.rows:
        for cell in row.cells:
            for p in cell.paragraphs:
                pf = p.paragraph_format
                pf.space_before = Pt(1)
                pf.space_after = Pt(1)
    return t


def h1(doc, text):
    p = doc.add_heading(text, level=1)
    for run in p.runs:
        run.font.color.rgb = PRIMARY
        run.font.size = Pt(16)
    return p


def h2(doc, text):
    p = doc.add_heading(text, level=2)
    for run in p.runs:
        run.font.color.rgb = ACCENT
        run.font.size = Pt(13)
    return p


def h3(doc, text):
    p = doc.add_heading(text, level=3)
    for run in p.runs:
        run.font.color.rgb = PRIMARY_L
        run.font.size = Pt(11)
    return p


def para(doc, text, bold=False, italic=False, size=10, color=None):
    p = doc.add_paragraph()
    run = p.add_run(text)
    run.font.size = Pt(size)
    run.bold = bold
    run.italic = italic
    run.font.color.rgb = color if color else TEXT_CLR
    p.paragraph_format.space_after = Pt(4)
    return p


def bullet(doc, text, level=0):
    p = doc.add_paragraph(style='List Bullet')
    p.clear()
    run = p.add_run(text)
    run.font.size = Pt(9.5)
    run.font.color.rgb = TEXT_CLR
    if level > 0:
        p.paragraph_format.left_indent = Cm(1.2 * level)
    return p


def bullet_bold(doc, label, value, level=0):
    p = doc.add_paragraph(style='List Bullet')
    p.clear()
    r1 = p.add_run(label + ': ')
    r1.bold = True
    r1.font.size = Pt(9.5)
    r1.font.color.rgb = TEXT_CLR
    r2 = p.add_run(value)
    r2.font.size = Pt(9.5)
    r2.font.color.rgb = TEXT_CLR
    if level > 0:
        p.paragraph_format.left_indent = Cm(1.2 * level)
    return p


def tip_box(doc, text):
    """Parrafo con fondo cyan claro para consejos."""
    p = doc.add_paragraph()
    pPr = p._p.get_or_add_pPr()
    shading = parse_xml(
        f'<w:shd {nsdecls("w")} w:fill="E8F8FC" w:val="clear"/>')
    pPr.append(shading)
    pBdr = parse_xml(
        f'<w:pBdr {nsdecls("w")}>'
        f'  <w:left w:val="single" w:sz="12" w:space="4" w:color="00B4D8"/>'
        f'</w:pBdr>')
    pPr.append(pBdr)
    r1 = p.add_run('CONSEJO: ')
    r1.bold = True
    r1.font.size = Pt(9)
    r1.font.color.rgb = ACCENT
    r2 = p.add_run(text)
    r2.font.size = Pt(9)
    r2.font.color.rgb = TEXT_CLR
    p.paragraph_format.space_before = Pt(6)
    p.paragraph_format.space_after = Pt(6)
    p.paragraph_format.left_indent = Cm(0.5)
    p.paragraph_format.right_indent = Cm(0.5)
    return p


def warning_box(doc, text):
    """Parrafo con fondo naranja claro para advertencias."""
    p = doc.add_paragraph()
    pPr = p._p.get_or_add_pPr()
    shading = parse_xml(
        f'<w:shd {nsdecls("w")} w:fill="FEF5E7" w:val="clear"/>')
    pPr.append(shading)
    pBdr = parse_xml(
        f'<w:pBdr {nsdecls("w")}>'
        f'  <w:left w:val="single" w:sz="12" w:space="4" w:color="F39C12"/>'
        f'</w:pBdr>')
    pPr.append(pBdr)
    r1 = p.add_run('IMPORTANTE: ')
    r1.bold = True
    r1.font.size = Pt(9)
    r1.font.color.rgb = RGBColor(0xf3, 0x9c, 0x12)
    r2 = p.add_run(text)
    r2.font.size = Pt(9)
    r2.font.color.rgb = TEXT_CLR
    p.paragraph_format.space_before = Pt(6)
    p.paragraph_format.space_after = Pt(6)
    p.paragraph_format.left_indent = Cm(0.5)
    p.paragraph_format.right_indent = Cm(0.5)
    return p


def separator(doc):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = p.add_run('━' * 50)
    run.font.color.rgb = RGBColor(0xdc, 0xe1, 0xe8)
    run.font.size = Pt(8)
    p.paragraph_format.space_before = Pt(4)
    p.paragraph_format.space_after = Pt(4)


# ── Construccion del documento ────────────────────────────────────────
def build():
    doc = Document()

    # ── Estilos base ──
    style = doc.styles['Normal']
    style.font.name = 'Calibri'
    style.font.size = Pt(10)
    style.font.color.rgb = TEXT_CLR

    # ── Margenes ──
    for section in doc.sections:
        section.top_margin = Cm(2.5)
        section.bottom_margin = Cm(2)
        section.left_margin = Cm(2.5)
        section.right_margin = Cm(2)

    # ═══════════════════════════════════════════════════════════════════
    # PORTADA
    # ═══════════════════════════════════════════════════════════════════
    for _ in range(5):
        doc.add_paragraph()

    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = p.add_run('CODANOR')
    run.bold = True
    run.font.size = Pt(42)
    run.font.color.rgb = ACCENT

    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = p.add_run('Project Tracker')
    run.font.size = Pt(24)
    run.font.color.rgb = PRIMARY

    doc.add_paragraph()

    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = p.add_run('━' * 40)
    run.font.color.rgb = ACCENT
    run.font.size = Pt(14)

    doc.add_paragraph()

    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = p.add_run('Manual de Usuario')
    run.bold = True
    run.font.size = Pt(22)
    run.font.color.rgb = PRIMARY

    doc.add_paragraph()

    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = p.add_run(
        'Guia completa para la utilizacion de la plataforma\n'
        'de planificacion diaria y seguimiento de proyectos\n'
        'de consultoria normativa')
    run.font.size = Pt(11)
    run.font.color.rgb = GRAY

    doc.add_paragraph()
    doc.add_paragraph()

    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = p.add_run(
        f'JAFA, S.L. (CODANOR)  ·  Barcelona  ·  '
        f'{date.today().strftime("%d/%m/%Y")}')
    run.font.size = Pt(10)
    run.font.color.rgb = GRAY

    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = p.add_run('www.codanor.com')
    run.font.size = Pt(10)
    run.font.color.rgb = ACCENT
    run.underline = True

    doc.add_page_break()

    # ═══════════════════════════════════════════════════════════════════
    # INDICE (campo TOC)
    # ═══════════════════════════════════════════════════════════════════
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = p.add_run('INDICE DE CONTENIDOS')
    run.bold = True
    run.font.size = Pt(16)
    run.font.color.rgb = PRIMARY

    doc.add_paragraph()

    p = doc.add_paragraph()
    run = p.add_run()
    run._r.append(parse_xml(
        f'<w:fldChar {nsdecls("w")} w:fldCharType="begin"/>'))
    run2 = p.add_run()
    run2._r.append(parse_xml(
        f'<w:instrText {nsdecls("w")} xml:space="preserve"> '
        f'TOC \\o "1-3" \\h \\z \\u </w:instrText>'))
    run3 = p.add_run()
    run3._r.append(parse_xml(
        f'<w:fldChar {nsdecls("w")} w:fldCharType="separate"/>'))
    run4 = p.add_run(
        '[Actualizar tabla de contenido: clic derecho > Actualizar campo]')
    run4.font.color.rgb = GRAY
    run4.font.size = Pt(9)
    run4.italic = True
    run5 = p.add_run()
    run5._r.append(parse_xml(
        f'<w:fldChar {nsdecls("w")} w:fldCharType="end"/>'))

    doc.add_page_break()

    # ═══════════════════════════════════════════════════════════════════
    # CABECERA Y PIE DE PAGINA
    # ═══════════════════════════════════════════════════════════════════
    section = doc.sections[0]
    section.different_first_page_header_footer = True

    # Cabecera
    header = section.header
    ht = header.paragraphs[0] if header.paragraphs else header.add_paragraph()
    ht.clear()
    run_h = ht.add_run('CODANOR')
    run_h.bold = True
    run_h.font.size = Pt(9)
    run_h.font.color.rgb = ACCENT
    run_h2 = ht.add_run('  ·  Manual de Usuario  ·  Project Tracker')
    run_h2.font.size = Pt(8)
    run_h2.font.color.rgb = GRAY
    pPr = ht._p.get_or_add_pPr()
    pPr.append(parse_xml(
        f'<w:pBdr {nsdecls("w")}>'
        f'  <w:bottom w:val="single" w:sz="4" w:space="1" '
        f'w:color="00B4D8"/>'
        f'</w:pBdr>'))

    # Pie de pagina
    footer = section.footer
    fp = footer.paragraphs[0] if footer.paragraphs else footer.add_paragraph()
    fp.clear()
    fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pPr_f = fp._p.get_or_add_pPr()
    pPr_f.append(parse_xml(
        f'<w:pBdr {nsdecls("w")}>'
        f'  <w:top w:val="single" w:sz="4" w:space="4" '
        f'w:color="DCE1E8"/>'
        f'</w:pBdr>'))
    run_f1 = fp.add_run('CODANOR / JAFA, S.L.  ·  Barcelona  ·  ')
    run_f1.font.size = Pt(8)
    run_f1.font.color.rgb = GRAY
    run_f2 = fp.add_run('www.codanor.com')
    run_f2.font.size = Pt(8)
    run_f2.font.color.rgb = ACCENT
    run_f3 = fp.add_run('  ·  Pagina ')
    run_f3.font.size = Pt(8)
    run_f3.font.color.rgb = GRAY
    # Numero de pagina
    run_pg = fp.add_run()
    run_pg._r.append(parse_xml(
        f'<w:fldChar {nsdecls("w")} w:fldCharType="begin"/>'))
    run_pg2 = fp.add_run()
    run_pg2._r.append(parse_xml(
        f'<w:instrText {nsdecls("w")} xml:space="preserve"> PAGE '
        f'</w:instrText>'))
    run_pg3 = fp.add_run()
    run_pg3._r.append(parse_xml(
        f'<w:fldChar {nsdecls("w")} w:fldCharType="separate"/>'))
    run_pg4 = fp.add_run('1')
    run_pg4.font.size = Pt(8)
    run_pg4.font.color.rgb = GRAY
    run_pg5 = fp.add_run()
    run_pg5._r.append(parse_xml(
        f'<w:fldChar {nsdecls("w")} w:fldCharType="end"/>'))

    # ═══════════════════════════════════════════════════════════════════
    # CONTENIDO DEL MANUAL
    # ═══════════════════════════════════════════════════════════════════

    # ──────────────────────────────────────────────────────────────────
    # 1. INTRODUCCION
    # ──────────────────────────────────────────────────────────────────
    h1(doc, '1. Introduccion')

    h2(doc, '1.1 Que es CODANOR Project Tracker')

    para(doc,
         'CODANOR Project Tracker es una plataforma web de planificacion '
         'diaria y seguimiento de proyectos de consultoria normativa, '
         'desarrollada para CODANOR (marca comercial de JAFA, S.L.), '
         'consultoria organizativa y legal con sede en Barcelona.')

    para(doc,
         'La herramienta sustituye la hoja de calculo Excel tradicional '
         'por una aplicacion interactiva que permite gestionar clientes, '
         'proyectos, sesiones de trabajo, control economico y '
         'exportaciones automatizadas, todo desde el navegador web.')

    h2(doc, '1.2 Caracteristicas principales')

    bullet(doc, '8 vistas especializadas: Dashboard, Gantt Anual, Vista '
           'Diaria, Vista Semanal, Clientes, Economico, Normas e Historico')
    bullet(doc, 'Gestion completa de clientes, proyectos anuales y '
           'sesiones de trabajo')
    bullet(doc, 'Generacion automatica de sesiones periodicas y '
           'por fechas arbitrarias')
    bullet(doc, 'Control economico con calculos de coste, margen '
           'y rentabilidad')
    bullet(doc, 'Deteccion automatica de solapamientos horarios')
    bullet(doc, 'Exportacion a JSON (backup), Excel (.xlsx) y Word (.docx)')
    bullet(doc, 'Importacion de datos con validacion y migracion automatica')
    bullet(doc, 'Filtrado avanzado por normativa, origen y estado')
    bullet(doc, 'Sin necesidad de servidor ni instalacion: se abre '
           'directamente en el navegador')

    h2(doc, '1.3 Requisitos')

    bullet_bold(doc, 'Navegador', 'Google Chrome, Microsoft Edge o Safari '
                '(versiones actuales)')
    bullet_bold(doc, 'Servidor', 'No necesario. La aplicacion funciona '
                'abriendo el fichero HTML directamente (file://)')
    bullet_bold(doc, 'Conexion a internet', 'No necesaria para el '
                'funcionamiento. Los datos se almacenan localmente')

    warning_box(doc,
                'Los datos se guardan en el almacenamiento local del '
                'navegador (localStorage). Si se borran los datos del '
                'navegador o se cambia de equipo, se perderan. '
                'Realice copias de seguridad regularmente mediante '
                'la exportacion JSON.')

    h2(doc, '1.4 Primer uso')

    para(doc,
         'Al abrir la aplicacion por primera vez, se cargaran '
         'automaticamente datos de ejemplo (~29 clientes y ~163 sesiones) '
         'para que pueda explorar todas las funcionalidades. Puede '
         'eliminar estos datos importando su propio fichero JSON o '
         'eliminando los clientes de ejemplo uno a uno.')

    doc.add_page_break()

    # ──────────────────────────────────────────────────────────────────
    # 2. CONCEPTOS CLAVE
    # ──────────────────────────────────────────────────────────────────
    h1(doc, '2. Conceptos Clave')

    h2(doc, '2.1 Modelo de datos: Cliente, Proyecto y Sesion')

    para(doc,
         'La plataforma organiza la informacion en tres niveles jerarquicos:')

    styled_table(doc,
                 ['Entidad', 'Descripcion', 'Relacion'],
                 [
                     ['Cliente', 'Entidad permanente que representa la '
                      'empresa/organizacion cliente.', '1 cliente puede '
                      'tener N proyectos'],
                     ['Proyecto', 'Ciclo anual de trabajo con un cliente. '
                      'Contiene normativas, fases, fechas, economia.',
                      '1 proyecto tiene N sesiones'],
                     ['Sesion', 'Reunion o actividad concreta con fecha, '
                      'hora, tipo y jornada realizada.',
                      'Pertenece a 1 proyecto'],
                 ],
                 col_widths=[2.5, 7, 4.5])

    doc.add_paragraph()
    para(doc,
         'Esta separacion permite que un mismo cliente tenga proyectos '
         'en diferentes anos (renovaciones), manteniendo el historial '
         'completo sin duplicar la ficha del cliente.')

    h2(doc, '2.2 Normativas gestionadas')

    para(doc,
         'La plataforma gestiona 8 normativas, cada una con un color '
         'identificativo:')

    styled_table(doc,
                 ['Normativa', 'Ambito', 'Color'],
                 [
                     ['RGPD-LOPD', 'Proteccion de Datos / Privacidad',
                      'Rojo (#e74c3c)'],
                     ['ISO 9001', 'Gestion de Calidad',
                      'Verde (#2ecc71)'],
                     ['ISO 14001', 'Gestion Ambiental',
                      'Verde oscuro (#27ae60)'],
                     ['ISO 27001', 'Seguridad de la Informacion',
                      'Azul (#3498db)'],
                     ['ISO 27701', 'Gestion de Privacidad',
                      'Purpura (#9b59b6)'],
                     ['ENS', 'Esquema Nacional de Seguridad',
                      'Naranja (#f39c12)'],
                     ['TISAX', 'Seguridad en Automocion',
                      'Naranja oscuro (#e67e22)'],
                     ['NIS2', 'Seguridad de Redes y Sistemas (UE)',
                      'Turquesa (#1abc9c)'],
                 ],
                 col_widths=[3, 6, 4])

    h2(doc, '2.3 Tipos de servicio (fases)')

    styled_table(doc,
                 ['Fase', 'Descripcion', 'Duracion tipica', 'Color'],
                 [
                     ['Consultoria / Adecuacion', 'Implantacion del sistema '
                      'de gestion', '7-8 meses, quincenal',
                      'Cyan (#00b4d8)'],
                     ['Mantenimiento', 'Seguimiento anual post-certificacion',
                      'Anual, segun necesidad', 'Verde (#2ecc71)'],
                     ['Formacion', 'Sesiones formativas al equipo del '
                      'cliente', 'Puntual (1 hora)',
                      'Purpura (#9b59b6)'],
                     ['Auditoria Interna', 'Revision previa a la '
                      'certificacion', '3 jornadas consecutivas',
                      'Naranja (#f39c12)'],
                     ['Auditoria de Certificacion', 'Acompanamiento en '
                      'auditoria externa', '3 jornadas consecutivas',
                      'Rojo (#e74c3c)'],
                 ],
                 col_widths=[3.5, 5, 3, 3])

    h2(doc, '2.4 Regla del factor 0.5 (jornadas)')

    para(doc,
         'La plataforma aplica un factor de ajuste de 0.5 para el '
         'calculo de costes. Esto refleja que una sesion tipica de '
         'consultoria (preparacion + reunion + cierre) equivale a '
         'media jornada laboral (4 horas de las 8 que tiene una '
         'jornada completa).')

    para(doc, 'Formulas economicas:', bold=True)
    bullet(doc, 'Coste Previsto = Jornadas previstas x 0.5 x '
           'Coste por jornada')
    bullet(doc, 'Margen (%) = (Vendido - Coste) / Vendido x 100')
    bullet(doc, 'Diferencia = Vendido - Coste')

    tip_box(doc,
            'Si un proyecto tiene 26 jornadas previstas y el coste '
            'por jornada es de 400 EUR, el coste previsto sera: '
            '26 x 0.5 x 400 = 5.200 EUR. '
            'Si el precio vendido es 7.000 EUR, el margen sera: '
            '(7.000 - 5.200) / 7.000 x 100 = 25,7%.')

    h2(doc, '2.5 Estados de un proyecto')

    styled_table(doc,
                 ['Estado', 'Significado', 'Indicador visual'],
                 [
                     ['Activo', 'Proyecto en curso con sesiones '
                      'planificadas', 'Punto verde'],
                     ['Pendiente', 'Oferta presentada, esperando '
                      'aceptacion o asignacion de fechas', 'Punto amarillo'],
                     ['Cerrado', 'Proyecto finalizado (completado, '
                      'cancelado o renovado)', 'Punto gris'],
                 ],
                 col_widths=[2.5, 8, 3.5])

    doc.add_page_break()

    # ──────────────────────────────────────────────────────────────────
    # 3. INTERFAZ GENERAL
    # ──────────────────────────────────────────────────────────────────
    h1(doc, '3. Interfaz General')

    h2(doc, '3.1 Estructura de la pantalla')

    para(doc,
         'La aplicacion se divide en tres zonas principales:')

    bullet_bold(doc, 'Barra superior (Header)',
                'Fija en la parte superior. Contiene el logo CODANOR, '
                'los botones de navegacion entre vistas, el indicador '
                'del ano en curso, y los botones de exportacion e '
                'importacion.')

    bullet_bold(doc, 'Panel lateral (Sidebar)',
                'Panel fijo en el lado izquierdo (280px). Contiene los '
                'filtros por normativa, origen y estado, asi como la '
                'lista de clientes y el boton de crear nuevo cliente.')

    bullet_bold(doc, 'Area principal',
                'Zona central donde se muestra la vista activa. Cambia '
                'segun la pestana seleccionada en el header.')

    h2(doc, '3.2 Navegacion entre vistas')

    para(doc,
         'La barra superior contiene 8 botones de navegacion. Al pulsar '
         'uno, la vista correspondiente se activa y el boton se resalta '
         'en color cyan. Las 8 vistas son:')

    styled_table(doc,
                 ['Boton', 'Vista', 'Funcion principal'],
                 [
                     ['Dashboard', 'Panel de control',
                      'KPIs, alertas, proximas actividades'],
                     ['Gantt Semanal', 'Planificacion Gantt Anual',
                      'Calendario anual dia a dia por cliente'],
                     ['Vista Diaria', 'Agenda del dia',
                      'Linea temporal de 07:00 a 19:00'],
                     ['Vista Semanal', 'Agenda semanal',
                      'Lunes a viernes con sesiones'],
                     ['Clientes', 'Tabla de gestion',
                      'Listado completo con datos y acciones'],
                     ['Economico', 'Resumen economico',
                      'KPIs financieros, costes, margenes'],
                     ['Normas', 'Vista por normativas',
                      'Distribucion de proyectos por normativa'],
                     ['Historico', 'Historial de proyectos',
                      'Todos los proyectos de todos los anos'],
                 ],
                 col_widths=[3, 4, 7])

    h2(doc, '3.3 Panel lateral: Filtros')

    para(doc,
         'Los filtros del sidebar afectan a TODAS las vistas '
         'simultaneamente (Dashboard, Gantt, Vista Diaria, Vista Semanal, '
         'Tabla Clientes, Economico, Normas, Historico). Hay tres '
         'grupos de filtros:')

    h3(doc, 'Filtro por normativa')
    para(doc,
         'Ocho casillas de verificacion, una por cada normativa. '
         'Todas activas por defecto. Al desmarcar una normativa, '
         'se ocultan los clientes cuyo proyecto activo solo contenga '
         'normativas desmarcadas. Los clientes con al menos una '
         'normativa marcada permanecen visibles. En la Vista Normas, '
         'ademas, las tarjetas de normativas desmarcadas desaparecen.')

    h3(doc, 'Filtro por origen')
    para(doc,
         'Dos casillas: CODANOR (captacion directa) y GOVERTIS (partner). '
         'Ambas activas por defecto. Permite ver solo los clientes de '
         'un canal de captacion determinado.')

    h3(doc, 'Filtro por estado')
    para(doc,
         'Tres casillas: Activos, Pendientes y Cerrados. Por defecto, '
         'Activos y Pendientes estan marcados y Cerrados desmarcado. '
         'Active "Cerrados" para ver proyectos finalizados (utiles para '
         'planificar renovaciones).')

    h3(doc, 'Ayudas de manipulacion rapida')

    para(doc,
         'Cada grupo dispone de dos botones discretos justo debajo del '
         'titulo:')
    bullet_bold(doc, 'Todos',
                'Marca todas las casillas del grupo de una vez. En el '
                'grupo Estado, marca tambien Cerrados.')
    bullet_bold(doc, 'Ninguno',
                'Desmarca todas las casillas del grupo. Util para empezar '
                'a construir un filtro selectivo (ej. "solo ISO 27001").')

    h3(doc, 'Badges contadores y boton Resetear')

    para(doc,
         'Junto al titulo de cada grupo aparece un badge "n/total" '
         '(por ejemplo "3/8") cuando hay al menos una casilla desmarcada. '
         'Si todas estan marcadas, el badge desaparece para no '
         'ensuciar la vista.')

    para(doc,
         'En la parte superior del sidebar aparece un boton "Resetear '
         'filtros" cuando cualquier grupo difiere del estado por defecto. '
         'Al pulsarlo, se restauran los valores iniciales: todas las '
         'normativas marcadas, ambos origenes marcados, Activos+Pendientes '
         'marcados, Cerrados desmarcado.')

    tip_box(doc,
            'Para identificar rapidamente clientes candidatos a renovacion, '
            'active el filtro "Cerrados" y desactive "Activos" y '
            '"Pendientes". Vera solo los proyectos finalizados que '
            'pueden necesitar un nuevo ciclo. Cuando termine, use '
            '"Resetear filtros" para volver al estado normal.')

    tip_box(doc,
            'Para enfocarse en una sola normativa (ej. preparar un '
            'informe ISO 27001), pulse "Ninguno" en el grupo Normativa '
            'y luego marque solo la casilla "ISO 27001". Todas las '
            'vistas mostraran solo los clientes con esa normativa.')

    h2(doc, '3.4 Panel lateral: Lista de clientes')

    para(doc,
         'Debajo de los filtros aparece la lista de clientes filtrados '
         'con el formato "numero - nombre" y un indicador de estado '
         '(punto de color) y origen (badge C o G).')

    bullet_bold(doc, 'Ordenacion',
                'Use el desplegable junto al titulo "Clientes (N)" para '
                'alternar entre ordenar por numero de cliente (Num) o '
                'alfabeticamente (A-Z).')
    bullet_bold(doc, 'Acceso al cliente',
                'Haga clic sobre cualquier cliente de la lista para '
                'abrir su ficha completa en el modal de edicion.')
    bullet_bold(doc, 'Nuevo cliente',
                'Pulse el boton "+ Nuevo Cliente" en la parte inferior '
                'de la lista.')

    doc.add_page_break()

    # ──────────────────────────────────────────────────────────────────
    # 4. VISTAS EN DETALLE
    # ──────────────────────────────────────────────────────────────────
    h1(doc, '4. Las 8 Vistas en Detalle')

    # 4.1 Dashboard
    h2(doc, '4.1 Dashboard (Panel de Control)')

    para(doc,
         'Es la vista por defecto al abrir la aplicacion. Ofrece una '
         'vision general del estado de todos los proyectos.')

    h3(doc, 'Tarjetas KPI')
    para(doc,
         'Cuatro tarjetas en la parte superior con indicadores clave:')

    styled_table(doc,
                 ['Indicador', 'Que muestra', 'Detalle adicional'],
                 [
                     ['Clientes Activos', 'Numero de clientes con '
                      'proyecto en estado "Activo"',
                      'Muestra tambien el numero de pendientes'],
                     ['Sesiones este mes', 'Sesiones programadas en el '
                      'mes actual',
                      'Indica cuantas ya se han completado'],
                     ['Total Vendido', 'Suma del importe vendido de '
                      'todos los clientes activos',
                      'Formato en euros (EUR)'],
                     ['Jornadas Previstas', 'Suma de jornadas planificadas '
                      'de clientes activos',
                      'Muestra jornadas realizadas y porcentaje de avance'],
                 ],
                 col_widths=[3, 5.5, 5.5])

    h3(doc, 'Panel de alertas y avisos')
    para(doc,
         'Debajo de los KPIs, el sistema genera alertas automaticas:')

    bullet_bold(doc, 'Informacion (azul)',
                'Indica cuantas sesiones tiene programadas hoy.')
    bullet_bold(doc, 'Peligro (rojo)',
                'Detecta solapamientos horarios: dos sesiones en el '
                'mismo dia cuyas franjas horarias se superponen. Solo '
                'para fechas iguales o posteriores a hoy.')
    bullet_bold(doc, 'Advertencia (naranja)',
                'Clientes pendientes sin fecha de inicio asignada. '
                'Proyectos activos cuya fecha de fin esta a menos de '
                '14 dias.')
    bullet_bold(doc, 'Peligro (rojo)',
                'Proyectos activos cuya fecha de fin ya ha pasado.')

    warning_box(doc,
                'Revise el panel de alertas CADA DIA antes de iniciar su '
                'jornada. Los solapamientos pueden causar conflictos '
                'graves con clientes.')

    h3(doc, 'Proximas actividades (7 dias)')
    para(doc,
         'Tabla con todas las sesiones programadas en los proximos 7 dias, '
         'mostrando fecha, hora, cliente, tipo de sesion y notas. '
         'Util para planificar la semana sin cambiar de vista.')

    h3(doc, 'Resumen por normativa')
    para(doc,
         'Fila visual con una tarjeta por normativa mostrando cuantos '
         'clientes activos tienen cada una. Permite identificar '
         'rapidamente la distribucion de la cartera.')

    separator(doc)

    # 4.2 Gantt Anual
    h2(doc, '4.2 Planificacion Gantt Anual')

    para(doc,
         'Vista de calendario anual que muestra todas las sesiones '
         'planificadas por cliente y dia. Es la vista mas utilizada '
         'para la planificacion a medio y largo plazo.')

    h3(doc, 'Barra de herramientas')
    bullet_bold(doc, 'Zoom (-/+)',
                'Ajusta el tamano del calendario entre 60% y 200%. '
                'Util para ver el ano completo en una pantalla (60%) '
                'o para trabajar con detalle en un periodo concreto (200%).')
    bullet_bold(doc, 'Filtro de mes',
                'Desplegable para mostrar todo el ano o filtrar por un '
                'mes concreto. Reduce la carga visual y facilita la '
                'navegacion.')
    bullet_bold(doc, 'Ordenacion',
                'Desplegable para ordenar los clientes por numero (N. Cliente) '
                'o alfabeticamente (A-Z).')

    h3(doc, 'Leyenda de colores')
    para(doc,
         'Banda de colores bajo la barra de herramientas que indica '
         'el significado de cada color de celda:')
    bullet(doc, 'Cyan = Consultoria')
    bullet(doc, 'Verde = Mantenimiento')
    bullet(doc, 'Purpura = Formacion')
    bullet(doc, 'Naranja = Auditoria Interna')
    bullet(doc, 'Rojo = Auditoria de Certificacion')
    bullet(doc, 'Azul oscuro = FIN (marcador de fin de proyecto)')

    h3(doc, 'Tabla del calendario')
    para(doc,
         'Cada fila representa un cliente (solo activos y cerrados, '
         'no pendientes). La primera columna muestra:')
    bullet(doc, 'Numero y nombre del cliente (truncado)')
    bullet(doc, 'Badges de normativas aplicables')
    bullet(doc, 'Barra de progreso de jornadas (realizadas / previstas)')

    para(doc,
         'Las columnas representan los dias laborables (lunes a viernes, '
         'excluyendo fines de semana). El dia actual se resalta en rojo.')

    h3(doc, 'Interaccion con las celdas')
    bullet_bold(doc, 'Celda coloreada',
                'Indica una o mas sesiones. Haga clic para abrir la '
                'sesion y editarla.')
    bullet_bold(doc, 'Celda vacia',
                'Haga clic para crear una nueva sesion en esa fecha '
                'para ese cliente.')
    bullet_bold(doc, 'Nombre del cliente',
                'Haga clic para abrir la ficha del cliente.')

    tip_box(doc,
            'Use el zoom al 60% y el filtro "Todo el ano" para obtener '
            'una vision general completa. Ideal para reuniones de '
            'planificacion o para enviar como captura de pantalla.')

    separator(doc)

    # 4.3 Vista Diaria
    h2(doc, '4.3 Vista Diaria')

    para(doc,
         'Muestra la agenda de un dia concreto en formato de linea '
         'temporal vertical, con franjas horarias de 07:00 a 19:00.')

    h3(doc, 'Navegacion')
    bullet_bold(doc, 'Flechas < >',
                'Permiten avanzar o retroceder un dia laborable '
                '(salta automaticamente los fines de semana).')
    bullet_bold(doc, 'Boton "Hoy"',
                'Vuelve a la fecha actual.')

    h3(doc, 'Bloques de sesion')
    para(doc,
         'Cada sesion aparece como un bloque posicionado en la franja '
         'horaria correspondiente. El bloque muestra:')
    bullet(doc, 'Nombre del cliente (en negrita)')
    bullet(doc, 'Tipo de sesion y horario')
    bullet(doc, 'Notas (si las hay)')
    bullet(doc, 'Color de fondo segun el tipo de servicio')

    para(doc,
         'Haga clic en cualquier bloque para abrir y editar la sesion.')

    tip_box(doc,
            'Use esta vista como "agenda del dia" antes de cada jornada. '
            'Le permite ver de un vistazo la carga de trabajo y los '
            'huecos disponibles.')

    separator(doc)

    # 4.4 Vista Semanal
    h2(doc, '4.4 Vista Semanal')

    para(doc,
         'Muestra la agenda completa de lunes a viernes en un formato '
         'de 5 columnas.')

    h3(doc, 'Navegacion')
    bullet_bold(doc, 'Botones "Semana anterior" / "Semana siguiente"',
                'Permiten desplazarse entre semanas.')
    bullet_bold(doc, 'Boton "Esta semana"',
                'Vuelve a la semana actual.')
    para(doc,
         'El titulo indica el numero de semana y el rango de fechas.')

    h3(doc, 'Columnas de dia')
    para(doc,
         'Cada columna (Lunes a Viernes) muestra:')
    bullet(doc, 'Cabecera con nombre del dia y fecha (resaltada en '
           'cyan si es hoy)')
    bullet(doc, 'Lista de sesiones con horario, cliente, tipo, '
           'normativas y notas')
    bullet(doc, 'Boton "+ Sesion" al final de cada dia para crear '
           'sesiones rapidamente')
    bullet(doc, 'Mensaje "Sin actividad" si el dia esta libre')

    para(doc,
         'Haga clic en cualquier sesion para editarla.')

    tip_box(doc,
            'La vista semanal es la mas practica para la gestion diaria. '
            'El boton "+ Sesion" en cada dia permite anadir reuniones '
            'rapidas sin tener que navegar a ningun otro sitio.')

    separator(doc)

    # 4.5 Tabla de Clientes
    h2(doc, '4.5 Gestion de Clientes (Tabla)')

    para(doc,
         'Vista tabulada con toda la informacion de clientes y sus '
         'proyectos activos. Es la vista mas completa para revision '
         'de datos.')

    h3(doc, 'Columnas de la tabla')

    styled_table(doc,
                 ['Columna', 'Contenido'],
                 [
                     ['Estado', 'Indicador visual (punto de color) + texto'],
                     ['Origen', 'Badge CODANOR (azul oscuro) o '
                      'GOVERTIS (cyan)'],
                     ['Num.', 'Numero identificativo del cliente'],
                     ['Cliente', 'Nombre del cliente (en negrita)'],
                     ['Normativas', 'Badges de color de cada normativa'],
                     ['Dia/Hora', 'Dia de reunion habitual + franja horaria'],
                     ['Fases', 'Badges de las fases activas del proyecto'],
                     ['Jornadas', 'Jornadas previstas (globales y '
                      'ajustadas x0.5)'],
                     ['Realizadas', 'Suma de jornadas efectivamente '
                      'realizadas'],
                     ['Coste', 'Jornadas x 0.5 x Coste/jornada'],
                     ['Vendido', 'Importe vendido al cliente'],
                     ['Margen', 'Porcentaje de margen (verde si positivo, '
                      'rojo si negativo)'],
                     ['Acciones', 'Botones "Editar" y "+ Sesion"'],
                 ],
                 col_widths=[2.5, 11.5])

    h3(doc, 'Acciones disponibles')
    bullet_bold(doc, 'Editar',
                'Abre la ficha completa del cliente con todos sus '
                'proyectos y datos.')
    bullet_bold(doc, '+ Sesion',
                'Crea una nueva sesion vinculada al proyecto activo '
                'del cliente, con el horario habitual pre-rellenado.')
    bullet_bold(doc, '+ Nuevo Cliente',
                'Boton en la cabecera para crear un cliente nuevo.')

    separator(doc)

    # 4.6 Resumen Economico
    h2(doc, '4.6 Resumen Economico')

    para(doc,
         'Vista dedicada al control financiero de los proyectos. '
         'Excluye automaticamente los proyectos en estado "Pendiente".')

    h3(doc, 'Tarjetas resumen')

    styled_table(doc,
                 ['Indicador', 'Que muestra'],
                 [
                     ['Jornadas Previstas',
                      'Suma de todas las jornadas planificadas'],
                     ['Jornadas Realizadas',
                      'Suma de jornadas efectivamente completadas'],
                     ['Coste Real',
                      'Realizadas x Coste/jornada (por cliente), sumado'],
                     ['Total Vendido',
                      'Suma de todos los importes vendidos'],
                 ],
                 col_widths=[4, 10])

    h3(doc, 'Tabla de detalle economico')
    para(doc,
         'Tabla por cliente con las siguientes columnas:')
    bullet(doc, 'Jornadas Previstas y Jornadas Realizadas')
    bullet(doc, 'Coste Previsto (jornadas x 0.5 x coste/jornada)')
    bullet(doc, 'Coste Real (realizadas x coste/jornada)')
    bullet(doc, 'Vendido, Diferencia (vendido - coste previsto)')
    bullet(doc, 'Margen % (verde si positivo, rojo si negativo)')
    bullet(doc, 'Barra de avance de jornadas')

    para(doc,
         'La fila TOTAL al final suma todas las columnas numericas.')

    tip_box(doc,
            'Use esta vista para preparar informes mensuales de '
            'rentabilidad. Los clientes con margen negativo (en rojo) '
            'requieren atencion inmediata para renegociar condiciones '
            'o ajustar la dedicacion.')

    separator(doc)

    # 4.7 Vista Normas
    h2(doc, '4.7 Vista por Normativas')

    para(doc,
         'Muestra la distribucion de proyectos agrupados por normativa. '
         'Solo aparecen normativas con al menos un proyecto asociado.')

    h3(doc, 'Tarjetas de normativa')
    para(doc,
         'Cada tarjeta muestra:')
    bullet(doc, 'Badge de la normativa con su color identificativo')
    bullet(doc, 'Numero total de proyectos y cuantos estan activos')
    bullet(doc, 'Jornadas totales acumuladas')
    bullet(doc, 'Total vendido y margen porcentual')

    h3(doc, 'Panel de detalle')
    para(doc,
         'Haga clic en una tarjeta para desplegar una tabla con el '
         'detalle de todos los proyectos de esa normativa. La tabla '
         'muestra ano, cliente, estado, jornadas, vendido y margen. '
         'Pulse de nuevo la tarjeta o el boton "X" para cerrar el '
         'detalle.')

    tip_box(doc,
            'Esta vista es ideal para analizar la concentracion de '
            'servicios. Si la mayoria de ingresos proviene de una '
            'sola normativa, considere diversificar la cartera.')

    separator(doc)

    # 4.8 Historico
    h2(doc, '4.8 Historico de Proyectos')

    para(doc,
         'Muestra TODOS los proyectos de todos los clientes, incluyendo '
         'proyectos de anos anteriores y proyectos cerrados.')

    h3(doc, 'Filtros del historico')
    bullet_bold(doc, 'Ano',
                'Desplegable para filtrar por ano especifico o ver todos.')
    bullet_bold(doc, 'Estado',
                'Desplegable para filtrar por Activos, Pendientes, '
                'Cerrados o todos.')

    h3(doc, 'Columnas de la tabla')
    para(doc,
         'La tabla muestra: Ano, Cliente, Estado, Normativas, '
         'Jornadas Previstas, Jornadas Realizadas, Vendido, Margen %, '
         'Fecha de Cierre, Motivo de Cierre (Completado/Cancelado/Renovado) '
         'y numero de sesiones (completadas/total).')

    tip_box(doc,
            'Use el historico para identificar patrones: clientes con '
            'renovaciones consecutivas, proyectos que se cancelaron '
            'y las razones. Filtre por "Cerrados" y motivo "Completado" '
            'para detectar candidatos a renovacion para el proximo ano.')

    doc.add_page_break()

    # ──────────────────────────────────────────────────────────────────
    # 5. GESTION DE CLIENTES
    # ──────────────────────────────────────────────────────────────────
    h1(doc, '5. Gestion de Clientes')

    h2(doc, '5.1 Crear un nuevo cliente')

    para(doc, 'Existen dos formas de crear un nuevo cliente:')
    bullet(doc, 'Pulsar "+ Nuevo Cliente" en el panel lateral (sidebar)')
    bullet(doc, 'Pulsar "+ Nuevo Cliente" en la cabecera de la vista '
           '"Clientes"')

    para(doc,
         'Se abrira el formulario de cliente con los siguientes campos:')

    h3(doc, 'Campos del formulario')

    styled_table(doc,
                 ['Campo', 'Obligatorio', 'Descripcion'],
                 [
                     ['Numero de Cliente', 'Si',
                      'Identificador unico (ej: "871"). No puede '
                      'repetirse entre clientes.'],
                     ['Origen', 'Si',
                      'CODANOR (captacion directa) o GOVERTIS (partner)'],
                     ['Nombre del Cliente', 'Si',
                      'Nombre comercial de la empresa'],
                     ['NIF', 'No',
                      'Numero de Identificacion Fiscal'],
                     ['Razon Social', 'No',
                      'Denominacion legal de la empresa'],
                     ['Email', 'No',
                      'Correo electronico del contacto principal'],
                     ['Persona de Contacto', 'No',
                      'Nombre y apellidos del interlocutor'],
                     ['Web', 'No',
                      'Sitio web del cliente'],
                     ['Notas generales', 'No',
                      'Observaciones permanentes sobre el cliente'],
                 ],
                 col_widths=[3.5, 2, 8.5])

    doc.add_paragraph()
    para(doc,
         'Al guardar un nuevo cliente, el sistema crea automaticamente '
         'un proyecto en estado "Activo" para el ano en curso.')

    warning_box(doc,
                'El numero de cliente es obligatorio y unico. Si intenta '
                'guardar un numero que ya existe, el sistema le mostrara '
                'una alerta indicando que cliente tiene ese numero.')

    h2(doc, '5.2 Editar un cliente')

    para(doc, 'Formas de acceder a la edicion de un cliente:')
    bullet(doc, 'Clic en el nombre del cliente en el panel lateral')
    bullet(doc, 'Clic en "Editar" en la tabla de Clientes')
    bullet(doc, 'Clic en el nombre del cliente en el Gantt Anual')

    para(doc,
         'El formulario de edicion muestra los mismos campos de creacion '
         'mas la seccion "Timeline de Proyectos" (ver seccion 6).')

    h2(doc, '5.3 Eliminar un cliente')

    para(doc,
         'En el formulario de edicion, pulse el boton rojo "Eliminar" '
         'en la parte inferior. El sistema pedira confirmacion antes de '
         'proceder.')

    warning_box(doc,
                'Al eliminar un cliente se eliminan TODOS sus proyectos '
                'y TODAS las sesiones asociadas. Esta accion no se puede '
                'deshacer. Asegurese de exportar un backup JSON antes de '
                'eliminar clientes con historico.')

    doc.add_page_break()

    # ──────────────────────────────────────────────────────────────────
    # 6. GESTION DE PROYECTOS
    # ──────────────────────────────────────────────────────────────────
    h1(doc, '6. Gestion de Proyectos')

    h2(doc, '6.1 Acceder al proyecto')

    para(doc,
         'Los proyectos se gestionan desde el modal del cliente. '
         'Al abrir la ficha de un cliente, en la parte inferior '
         'aparece el "Timeline de Proyectos" con todos los proyectos '
         'ordenados por ano (mas reciente primero). Haga clic en '
         'cualquier proyecto para abrirlo.')

    para(doc,
         'Tambien puede crear un nuevo proyecto pulsando '
         '"+ Nuevo Proyecto" dentro de la ficha del cliente.')

    h2(doc, '6.2 Campos del proyecto')

    styled_table(doc,
                 ['Seccion', 'Campos', 'Descripcion'],
                 [
                     ['Datos basicos', 'Ano, Estado',
                      'Ano del ciclo del proyecto. Estado: Activo, '
                      'Pendiente o Cerrado.'],
                     ['Normativas', '8 casillas de verificacion',
                      'Seleccione las normativas aplicables al proyecto. '
                      'Puede marcar varias.'],
                     ['Reunion habitual', 'Dia, Hora inicio, Hora fin',
                      'Dia de la semana (Lunes-Viernes) y franja horaria '
                      'para las reuniones periodicas.'],
                     ['Periodificacion', 'Frecuencia',
                      'Semanal, Cada 2 semanas, Cada 3 semanas, '
                      'Mensual o Sin periodificar.'],
                     ['Fases', '5 casillas de verificacion',
                      'Fases activas: Adecuacion, Mantenimiento, '
                      'Formacion, Audit. Interna, Audit. Certificacion.'],
                     ['Fechas', 'Inicio, Fin prevista',
                      'Rango temporal del proyecto.'],
                     ['Economia', 'Jornadas, Vendido, Coste/jornada',
                      'Datos para el calculo economico. El resumen se '
                      'actualiza en tiempo real.'],
                     ['Notas', 'Texto libre',
                      'Observaciones especificas del proyecto.'],
                 ],
                 col_widths=[2.5, 4.5, 7])

    h2(doc, '6.3 Generacion de sesiones periodicas')

    para(doc,
         'Si el proyecto tiene configurada una periodificacion '
         '(diferente de "Sin periodificar"), un dia de reunion y '
         'fechas de inicio/fin, puede generar automaticamente todas '
         'las sesiones del periodo.')

    para(doc, 'Pasos:', bold=True)
    bullet(doc, '1. Configure el dia de reunion (ej: Miercoles)')
    bullet(doc, '2. Establezca la hora de inicio y fin '
           '(ej: 09:00 - 10:00)')
    bullet(doc, '3. Seleccione la periodificacion (ej: Cada 2 semanas)')
    bullet(doc, '4. Guarde el proyecto')
    bullet(doc, '5. Pulse el boton "Generar sesiones periodicas"')

    para(doc,
         'El sistema calculara todas las fechas que correspondan al '
         'dia de reunion dentro del rango inicio-fin, con la frecuencia '
         'indicada. Le mostrara cuantas sesiones se van a crear y '
         'pedira confirmacion.')

    warning_box(doc,
                'Al regenerar sesiones periodicas, el sistema ELIMINA '
                'las sesiones auto-generadas anteriores de tipo '
                '"Consultoria" y crea nuevas. Las sesiones manuales '
                '(creadas a mano) NO se eliminan.')

    h2(doc, '6.4 Fechas arbitrarias (personalizadas)')

    para(doc,
         'Si el proyecto tiene periodificacion "Sin periodificar", '
         'puede definir fechas individuales con horarios independientes.')

    para(doc, 'Pasos:', bold=True)
    bullet(doc, '1. Establezca la periodificacion como "Sin periodificar"')
    bullet(doc, '2. Guarde el proyecto')
    bullet(doc, '3. En la seccion "Fechas arbitrarias", seleccione '
           'una fecha, hora de inicio y hora de fin')
    bullet(doc, '4. Pulse "+ Anadir" para cada fecha')
    bullet(doc, '5. Repita para todas las fechas deseadas')
    bullet(doc, '6. Pulse "Generar sesiones para N fechas"')

    tip_box(doc,
            'Las fechas arbitrarias son ideales para clientes con '
            'agendas irregulares. Puede mezclar diferentes horarios '
            'para diferentes dias, algo que la periodificacion regular '
            'no permite.')

    h2(doc, '6.5 Resumen economico en tiempo real')

    para(doc,
         'En la parte inferior del formulario del proyecto, el panel '
         '"Resumen Economico" se actualiza automaticamente cada vez '
         'que modifica las jornadas, el vendido o el coste por jornada. '
         'Muestra:')

    bullet_bold(doc, 'Coste del Proyecto',
                'Jornadas x 0.5 x Coste/jornada')
    bullet_bold(doc, 'Jornadas Realizadas',
                'Suma de las jornadas de sesiones completadas, '
                'con barra de progreso')
    bullet_bold(doc, 'Margen',
                'Porcentaje y diferencia absoluta. Verde si positivo, '
                'rojo si negativo.')

    h2(doc, '6.6 Cerrar un proyecto')

    para(doc, 'Para cerrar un proyecto:')
    bullet(doc, '1. Abra el proyecto desde la ficha del cliente')
    bullet(doc, '2. Cambie el Estado a "Cerrado"')
    bullet(doc, '3. Aparecera la seccion de cierre con:')
    bullet(doc, '   - Fecha de cierre', level=1)
    bullet(doc, '   - Motivo: Completado, Cancelado o Renovado', level=1)
    bullet(doc, '   - Casilla "Crear proyecto renovado automaticamente '
           'para el siguiente ano"', level=1)
    bullet(doc, '4. Si marca la casilla de renovacion, al guardar se '
           'creara un nuevo proyecto para el ano siguiente heredando '
           'normativas, dia de reunion, coste por jornada y '
           'periodificacion.')

    h2(doc, '6.7 Renovar un proyecto')

    para(doc,
         'Ademas del cierre con renovacion automatica, puede usar el '
         'boton verde "Renovar" en el formulario del proyecto. Este '
         'boton:')
    bullet(doc, 'Cierra el proyecto actual con motivo "Renovado"')
    bullet(doc, 'Crea un nuevo proyecto para el ano siguiente')
    bullet(doc, 'Hereda la configuracion principal del proyecto anterior')

    doc.add_page_break()

    # ──────────────────────────────────────────────────────────────────
    # 7. GESTION DE SESIONES
    # ──────────────────────────────────────────────────────────────────
    h1(doc, '7. Gestion de Sesiones')

    h2(doc, '7.1 Crear una sesion')

    para(doc, 'Existen multiples formas de crear una sesion:')

    styled_table(doc,
                 ['Desde', 'Como', 'Pre-rellena'],
                 [
                     ['Gantt Anual', 'Clic en una celda vacia',
                      'Proyecto del cliente + fecha del dia clicado'],
                     ['Vista Semanal', 'Boton "+ Sesion" en un dia',
                      'Fecha del dia seleccionado'],
                     ['Tabla de Clientes', 'Boton "+ Sesion"',
                      'Proyecto activo del cliente + horario habitual'],
                     ['Modal Editar Proyecto',
                      'Boton "+ Anyadir reunion extra" en cabecera del '
                      'Historial de Sesiones',
                      'Proyecto actual (resto en blanco)'],
                     ['Cualquier vista', 'Menu o acceso directo',
                      'Sin pre-relleno'],
                 ],
                 col_widths=[3, 4.5, 6.5])

    tip_box(doc,
            'La opcion "+ Anyadir reunion extra" del modal Editar Proyecto '
            'es la via recomendada cuando el cliente pide una reunion fuera '
            'de la planificacion periodica ya generada. La sesion se crea '
            'como MANUAL (protegida del regenerador periodico) y, tras '
            'guardar, se vuelve automaticamente al modal del proyecto con '
            'la nueva sesion visible en el Historial (icono de candado). '
            'Es repetible: puedes anyadir varias reuniones extra seguidas.')

    h2(doc, '7.2 Campos de la sesion')

    styled_table(doc,
                 ['Campo', 'Descripcion', 'Valor por defecto'],
                 [
                     ['Proyecto', 'Desplegable con todos los proyectos '
                      'no cerrados. Formato: "Num - Cliente (Ano)"',
                      'Proyecto activo del cliente'],
                     ['Tipo de sesion', 'Consultoria, Mantenimiento, '
                      'Formacion, Audit. Interna o Audit. Certificacion',
                      'Consultoria'],
                     ['Fecha', 'Fecha de la sesion (obligatorio)',
                      'Fecha actual o fecha seleccionada'],
                     ['Hora inicio', 'Hora de inicio de la sesion',
                      '09:00 o la hora habitual del proyecto'],
                     ['Hora fin', 'Hora de finalizacion',
                      '11:00 o la hora habitual del proyecto'],
                     ['Jornada realizada', 'Jornadas efectivas consumidas. '
                      'Ajustable en incrementos de 0.25',
                      '0.5 (media jornada)'],
                     ['Notas', 'Texto libre para apuntar la tematica, '
                      'entregas, etc.',
                      'Vacio'],
                 ],
                 col_widths=[3, 6.5, 4.5])

    h2(doc, '7.3 Jornada realizada')

    para(doc,
         'El campo "Jornada realizada" permite registrar cuanto '
         'tiempo efectivo se ha dedicado a la sesion:')

    styled_table(doc,
                 ['Valor', 'Equivalencia', 'Uso tipico'],
                 [
                     ['0.25', '2 horas', 'Sesion corta, consulta rapida'],
                     ['0.50', '4 horas', 'Sesion estandar de consultoria'],
                     ['0.75', '6 horas', 'Sesion extendida'],
                     ['1.00', '8 horas (jornada completa)',
                      'Auditoria, formacion intensiva'],
                 ],
                 col_widths=[2, 3.5, 8.5])

    h2(doc, '7.4 Deteccion de solapamientos')

    para(doc,
         'Al guardar una sesion, el sistema comprueba si hay otras '
         'sesiones en la misma fecha cuya franja horaria se superponga. '
         'Si detecta un conflicto:')
    bullet(doc, 'Muestra un aviso indicando el cliente y horario '
           'conflictivo')
    bullet(doc, 'Permite forzar el guardado (aceptar el solapamiento) '
           'o cancelar')

    warning_box(doc,
                'Aunque el sistema permite forzar solapamientos, es '
                'recomendable resolver los conflictos antes de guardar. '
                'Los solapamientos tambien aparecen como alerta en el '
                'Dashboard.')

    h2(doc, '7.5 Sesiones auto-generadas vs. manuales')

    para(doc,
         'Las sesiones creadas por la generacion periodica o por '
         'fechas arbitrarias llevan una marca interna "auto-generada". '
         'Esto es importante porque:')
    bullet(doc, 'Al regenerar sesiones periodicas, SOLO se eliminan las '
           'auto-generadas de tipo "Consultoria"')
    bullet(doc, 'Las sesiones manuales (creadas a mano desde Vista '
           'Semanal/Diaria/Clientes o desde "+ Anyadir reunion extra" '
           'en el Historial del modal Editar Proyecto) NUNCA se eliminan '
           'automaticamente al regenerar')
    bullet(doc, 'En el titulo del formulario, las sesiones auto-generadas '
           'se identifican con "(auto-generada)"')
    bullet(doc, 'En el Historial del modal Editar Proyecto, las sesiones '
           'preservadas (manuales, con acta/adjunto, con notas o de fecha '
           'pasada) se marcan con un icono de candado')

    h2(doc, '7.6 Sincronizacion Sesiones <-> Fechas Arbitrarias')

    para(doc,
         'Para proyectos en modo "Sin periodificar", la lista "Fechas '
         'Arbitrarias de Sesion" del modal Editar Proyecto se mantiene '
         'sincronizada automaticamente con las sesiones manuales reales:')
    bullet(doc, 'Al crear una sesion manual desde Vista Semanal/Diaria/'
           'Clientes/Reunion extra, su fecha aparece automaticamente en '
           '"Fechas Arbitrarias" la proxima vez que abras el modal del '
           'proyecto')
    bullet(doc, 'Al editar la fecha/horario de una sesion manual, la '
           'entrada se actualiza en "Fechas Arbitrarias"')
    bullet(doc, 'Al cambiar una sesion de proyecto (mover de Cliente A a '
           'Cliente B), la fecha sale del proyecto origen y entra en el '
           'proyecto destino')
    bullet(doc, 'Al eliminar una sesion manual, su fecha desaparece de '
           '"Fechas Arbitrarias"')

    tip_box(doc,
            'La sincronizacion solo aplica a proyectos en modo "Sin '
            'periodificar". En modos periodicos (Semanal, Quincenal, '
            'etc.) la seccion "Fechas Arbitrarias" no es visible y las '
            'sesiones manuales fuera de la pauta siguen apareciendo en '
            'el Historial pero no se registran en "Fechas Arbitrarias".')

    h2(doc, '7.7 Estado "completada"')

    para(doc,
         'Una sesion se marca automaticamente como "completada" cuando '
         'su fecha es anterior a la fecha actual, y esto ocurre solo '
         'en el momento de guardar. Es decir:')
    bullet(doc, 'Si crea hoy una sesion con fecha de ayer, se '
           'marcara como completada')
    bullet(doc, 'Si crea hoy una sesion para manana, permanecera '
           'como no completada hasta que la edite despues de la fecha')

    doc.add_page_break()

    # ──────────────────────────────────────────────────────────────────
    # 8. EXPORTACION E IMPORTACION
    # ──────────────────────────────────────────────────────────────────
    h1(doc, '8. Exportacion e Importacion')

    h2(doc, '8.1 Exportar datos (backup JSON)')

    para(doc,
         'El formato JSON es la copia de seguridad completa de todos '
         'los datos. Para exportar:')
    bullet(doc, '1. Pulse el boton "Exportar" en la barra superior')
    bullet(doc, '2. Seleccione "JSON (datos)"')
    bullet(doc, '3. Se descargara un fichero con nombre: '
           'codanor_tracker_AAAA_AAAA-MM-DD.json')

    warning_box(doc,
                'Exporte regularmente a JSON. Es la unica forma de '
                'proteger sus datos contra perdida accidental '
                '(borrado del navegador, cambio de equipo, etc.). '
                'Se recomienda como minimo una exportacion semanal. '
                'La aplicacion registra la fecha de la ultima exportacion '
                'y mostrara avisos visuales cuando el uso del '
                'almacenamiento supere los umbrales (vease capitulo '
                '"Almacenamiento del navegador").')

    h2(doc, '8.2 Importar datos')

    para(doc, 'Para restaurar o cargar datos:')
    bullet(doc, '1. Pulse el boton "Importar" en la barra superior')
    bullet(doc, '2. Seleccione un fichero .json (maximo 10 MB)')
    bullet(doc, '3. El sistema validara la estructura del fichero')
    bullet(doc, '4. Si el formato es correcto, reemplazara TODOS '
           'los datos actuales')

    para(doc,
         'El sistema acepta tanto ficheros en formato v1 (modelo '
         'antiguo sin separacion cliente/proyecto) como v2 (modelo '
         'actual). Los ficheros v1 se migran automaticamente.')

    warning_box(doc,
                'La importacion REEMPLAZA todos los datos actuales. '
                'Asegurese de exportar una copia de seguridad antes '
                'de importar si no quiere perder informacion.')

    h2(doc, '8.3 Exportar a Excel (.xlsx)')

    para(doc,
         'Genera un fichero Excel con 4 hojas, ideal para informes '
         'y analisis fuera de la plataforma.')

    styled_table(doc,
                 ['Hoja', 'Contenido', 'Uso recomendado'],
                 [
                     ['Clientes', 'Datos completos de todos los clientes '
                      'con calculos economicos y fila de totales',
                      'Revision general, informes de gestion'],
                     ['Sesiones', 'Todas las sesiones en orden '
                      'cronologico con cliente, tipo y notas',
                      'Control de dedicacion, facturacion'],
                     ['Resumen Mensual', 'Desglose mes a mes por tipo '
                      'de sesion + clientes distintos',
                      'Evolucion mensual, planificacion'],
                     ['Planificacion Semanal', 'Agenda semanal (52 '
                      'semanas) con sesiones por dia',
                      'Impresion de agendas, compartir'],
                 ],
                 col_widths=[3.5, 5.5, 5])

    tip_box(doc,
            'La hoja "Planificacion Semanal" es ideal para imprimir '
            'y llevar encima como agenda fisica. La hoja "Sesiones" '
            'es la base para la facturacion mensual a clientes.')

    h2(doc, '8.4 Exportar a Word (.docx)')

    para(doc,
         'Genera un informe profesional con imagen corporativa CODANOR, '
         'listo para presentar a direccion o enviar a clientes.')

    para(doc, 'Secciones del informe:', bold=True)
    bullet(doc, 'Portada con logo y fecha')
    bullet(doc, 'Resumen Ejecutivo: KPIs globales')
    bullet(doc, 'Distribucion por Normativa: tabla resumen')
    bullet(doc, 'Clientes Activos: tabla detallada')
    bullet(doc, 'Clientes Pendientes: si existen')
    bullet(doc, 'Clientes Cerrados — Proponer Renovacion: si existen')
    bullet(doc, 'Detalle Economico: tabla con totales')
    bullet(doc, 'Resumen Mensual de Sesiones: tabla 12 meses')

    tip_box(doc,
            'Use la exportacion Word para las reuniones mensuales de '
            'seguimiento con direccion. El informe incluye toda la '
            'informacion economica y operativa necesaria.')

    doc.add_page_break()

    # ──────────────────────────────────────────────────────────────────
    # 9. FLUJOS DE TRABAJO RECOMENDADOS
    # ──────────────────────────────────────────────────────────────────
    h1(doc, '9. Flujos de Trabajo Recomendados')

    para(doc,
         'Esta seccion describe los procedimientos optimos para '
         'aprovechar al maximo la plataforma.')

    h2(doc, '9.1 Rutina diaria')

    para(doc, 'Al inicio de cada jornada laboral:', bold=True)
    bullet(doc, '1. Abra la aplicacion y revise el Dashboard')
    bullet(doc, '2. Compruebe las alertas: resuelva solapamientos '
           'si los hay')
    bullet(doc, '3. Revise las "Proximas Actividades" para los '
           'proximos 7 dias')
    bullet(doc, '4. Cambie a la Vista Diaria para ver su agenda del dia')
    bullet(doc, '5. Al finalizar cada sesion, editela para actualizar '
           'notas y confirmar la jornada realizada')

    h2(doc, '9.2 Planificacion semanal')

    para(doc, 'Al inicio de cada semana:', bold=True)
    bullet(doc, '1. Use la Vista Semanal para revisar la carga '
           'de trabajo')
    bullet(doc, '2. Identifique dias con huecos usando la Vista '
           'Diaria')
    bullet(doc, '3. Reprograme sesiones si es necesario')
    bullet(doc, '4. Anada sesiones ad-hoc con el boton "+ Sesion" '
           'de la Vista Semanal')

    h2(doc, '9.3 Alta de nuevo cliente')

    para(doc, 'Procedimiento completo:', bold=True)
    bullet(doc, '1. Cree el cliente: "+ Nuevo Cliente" > rellenar '
           'datos > Guardar')
    bullet(doc, '2. Abra la ficha del cliente recien creado')
    bullet(doc, '3. Acceda al proyecto creado automaticamente')
    bullet(doc, '4. Configure normativas, dia de reunion, fechas, '
           'periodificacion y datos economicos')
    bullet(doc, '5. Guarde el proyecto')
    bullet(doc, '6. Genere las sesiones periodicas (o anada fechas '
           'arbitrarias)')
    bullet(doc, '7. Verifique en el Gantt que las sesiones se han '
           'creado correctamente')

    h2(doc, '9.4 Cierre de ejercicio y renovaciones')

    para(doc, 'Al final del ano o ciclo:', bold=True)
    bullet(doc, '1. Revise la vista Historico filtrando por el ano actual')
    bullet(doc, '2. Identifique proyectos activos que deberian cerrarse')
    bullet(doc, '3. Para cada proyecto a renovar:')
    bullet(doc, '   a) Abra el proyecto desde la ficha del cliente',
           level=1)
    bullet(doc, '   b) Use el boton "Renovar" o cierre manualmente '
           'con motivo "Renovado"', level=1)
    bullet(doc, '   c) Configure el nuevo proyecto del siguiente ano',
           level=1)
    bullet(doc, '   d) Genere las sesiones periodicas para el nuevo ciclo',
           level=1)
    bullet(doc, '4. Exporte un backup JSON del ano completo antes '
           'de continuar')

    h2(doc, '9.5 Revision economica mensual')

    para(doc, 'Procedimiento:', bold=True)
    bullet(doc, '1. Acceda a la vista "Economico"')
    bullet(doc, '2. Revise los KPIs globales: jornadas realizadas '
           'vs previstas')
    bullet(doc, '3. Identifique clientes con margen negativo (en rojo)')
    bullet(doc, '4. Para cada cliente problematico, revise:')
    bullet(doc, '   - Jornadas realizadas vs previstas '
           '(posible sobredededicacion)', level=1)
    bullet(doc, '   - Coste real vs coste previsto', level=1)
    bullet(doc, '   - Precio vendido (posible infraventa)', level=1)
    bullet(doc, '5. Exporte el informe Word para la reunion de seguimiento')
    bullet(doc, '6. Exporte el Excel para analisis detallado en '
           'hoja de calculo')

    h2(doc, '9.6 Backup y seguridad de datos')

    para(doc, 'Procedimiento recomendado:', bold=True)
    bullet(doc, 'Frecuencia minima: exportacion JSON semanal')
    bullet(doc, 'Almacene las copias en una carpeta con estructura '
           'por fecha (ej: backups/2025/2025-06-15.json)')
    bullet(doc, 'Antes de cualquier operacion masiva (eliminar clientes, '
           'importar datos), exporte una copia de seguridad')
    bullet(doc, 'Si cambia de navegador o equipo, importe el ultimo '
           'backup JSON')

    warning_box(doc,
                'Los datos residen UNICAMENTE en el localStorage del '
                'navegador. No hay sincronizacion en la nube ni servidor '
                'de respaldo. La exportacion JSON es su unica proteccion '
                'contra la perdida de datos.')

    doc.add_page_break()

    # ──────────────────────────────────────────────────────────────────
    # 10. ALMACENAMIENTO DEL NAVEGADOR
    # ──────────────────────────────────────────────────────────────────
    h1(doc, '10. Almacenamiento del Navegador')

    para(doc,
         'La aplicacion guarda todos los datos (clientes, proyectos, '
         'sesiones, actas, adjuntos) en el localStorage del navegador. '
         'El navegador impone un limite tipico de 5 MB. Para evitar '
         'sorpresas, la app dispone de un sistema de aviso progresivo '
         'que te informa del uso y te invita a exportar copia de '
         'seguridad antes de llegar al limite.')

    h2(doc, '10.1 Niveles de aviso')

    styled_table(doc,
                 ['Nivel', 'Umbral', 'Comportamiento'],
                 [
                     ['Normal', '< 3 MB (< 60%)',
                      'Indicador discreto en el pie del sidebar.'],
                     ['Aviso', '3 a 4 MB (60-80%)',
                      'Indicador en naranja. Recomendacion de exportar pronto.'],
                     ['Critico', '>= 4 MB (>= 80%)',
                      'Indicador en rojo + banner persistente arriba '
                      'con boton "Exportar JSON ahora".'],
                     ['Lleno (fatal)', 'El guardado falla',
                      'Modal bloqueante: solo se cierra exportando JSON. '
                      'Tu ultimo cambio no se ha guardado en localStorage.'],
                 ],
                 col_widths=[2.5, 3.5, 8])

    h2(doc, '10.2 Indicador en el sidebar')

    para(doc,
         'En el pie del panel lateral hay un indicador permanente con:')
    bullet(doc, 'Barra horizontal con el porcentaje de uso')
    bullet(doc, 'Texto con tamano en MB y porcentaje exacto '
           '(ej. "1.4 MB / 5 MB (28%)")')
    bullet(doc, 'Cambio de color segun nivel (gris/naranja/rojo)')
    bullet(doc, 'Es clickeable: abre el modal de detalle')

    h2(doc, '10.3 Modal de detalle')

    para(doc,
         'Al pulsar el indicador o el boton "Ver detalle" del banner '
         'critico se abre un modal con:')
    bullet(doc, 'Uso total con nivel (NORMAL / AVISO / CRITICO)')
    bullet(doc, 'Desglose por categoria: Clientes, Proyectos, '
           'Sesiones (sin adjuntos), Adjuntos a actas')
    bullet(doc, 'Fecha y hora de la ultima exportacion JSON')
    bullet(doc, 'Tabla "Adjuntos mas pesados (top 20)" ordenada por '
           'tamano descendente. Cada fila tiene un boton "Ir a sesion" '
           'para abrir esa sesion concreta y poder revisar o borrar '
           'su adjunto')
    bullet(doc, 'Boton "Exportar JSON ahora" para descargar copia '
           'de seguridad sin salir del modal')

    h2(doc, '10.4 Banner critico')

    para(doc,
         'Cuando el uso supera el 80% aparece un banner rojo '
         'debajo de la cabecera de la app con tres botones:')
    bullet_bold(doc, 'Exportar JSON ahora',
                'Descarga la copia de seguridad inmediatamente.')
    bullet_bold(doc, 'Ver detalle',
                'Abre el modal con desglose de uso.')
    bullet_bold(doc, 'Recordar en 1 dia',
                'Oculta el banner durante 24 horas. Reaparece tras ese '
                'plazo si el uso sigue critico.')

    h2(doc, '10.5 Modal "ULTIMO CAMBIO NO GUARDADO"')

    para(doc,
         'Si en algun momento el navegador no puede guardar tu cambio '
         'por almacenamiento lleno, aparece un modal bloqueante rojo '
         'que NO se puede cerrar con la X. Tu ultimo cambio sigue en '
         'memoria pero NO se ha persistido en localStorage.')

    para(doc, 'Para recuperar la situacion:', bold=True)
    bullet(doc, '1. Pulse "Exportar JSON ahora" en el propio modal. '
           'Esto descarga TODOS los datos (incluido lo no guardado) '
           'a un fichero')
    bullet(doc, '2. Abra el modal "Ver detalle" y elimine adjuntos '
           'pesados desde la tabla top-20')
    bullet(doc, '3. Recargue la app: si el flag "no guardado" sigue '
           'pendiente, el modal reaparecera hasta que exporte')

    warning_box(doc,
                'Si cierra el navegador antes de exportar tras un fallo '
                'de guardado, perdera el ultimo cambio definitivamente. '
                'La exportacion es la unica forma de no perder datos en '
                'esta situacion.')

    h2(doc, '10.6 Auto-snapshot al cargar la app')

    para(doc,
         'Si al abrir la aplicacion el almacenamiento esta en nivel '
         'critico Y la ultima exportacion JSON tiene mas de 7 dias, '
         'la app mostrara un dialogo de confirmacion ofreciendo '
         'descargar una copia de seguridad inmediatamente. Pulse '
         '"Aceptar" para descargar o "Cancelar" para posponerlo.')

    h2(doc, '10.7 Como liberar espacio')

    para(doc, 'En orden de eficacia:', bold=True)
    bullet(doc, '1. Exporte un backup JSON y archivelo fuera del '
           'navegador (carpeta de Descargas + sincronizacion en la nube)')
    bullet(doc, '2. Abra el modal de detalle y use la tabla "Adjuntos '
           'mas pesados". Los adjuntos PDF en base64 suelen ser el '
           'grueso del consumo (un PDF de 500 KB ocupa ~700 KB '
           'codificado)')
    bullet(doc, '3. Pulse "Ir a sesion" en los adjuntos mas grandes '
           'que ya no necesite, y elimine el adjunto desde la sesion '
           'o sustituyalo por una referencia externa')
    bullet(doc, '4. Cierre proyectos finalizados (no elimina sesiones '
           'pero permite filtrarlos en el sidebar y enfocarse en los '
           'que importan)')

    tip_box(doc,
            'No es necesario llegar al 100% para empezar a actuar. '
            'En cuanto vea el indicador naranja (60%), planifique una '
            'sesion de limpieza: 30 minutos eliminando adjuntos antiguos '
            'pueden devolver 1-2 MB de margen.')

    doc.add_page_break()

    # ──────────────────────────────────────────────────────────────────
    # 11. RESOLUCION DE PROBLEMAS
    # ──────────────────────────────────────────────────────────────────
    h1(doc, '11. Resolucion de Problemas')

    h2(doc, '11.1 Problemas frecuentes')

    styled_table(doc,
                 ['Problema', 'Causa posible', 'Solucion'],
                 [
                     ['Los datos han desaparecido',
                      'Se han borrado los datos del navegador, '
                      'o se ha cambiado de navegador/equipo',
                      'Importe el ultimo backup JSON. Si no tiene '
                      'backup, los datos no se pueden recuperar.'],
                     ['Aparecen los datos de ejemplo',
                      'No habia datos guardados en localStorage',
                      'Importe su fichero JSON de backup para '
                      'reemplazar los datos de ejemplo.'],
                     ['No puedo guardar un cliente: '
                      '"Numero ya existe"',
                      'Otro cliente ya tiene el mismo numero',
                      'Use un numero diferente o edite el '
                      'cliente existente.'],
                     ['Las sesiones periodicas no aparecen',
                      'Falta configuracion en el proyecto',
                      'Verifique: dia de reunion asignado, '
                      'periodificacion != Sin periodificar, '
                      'fechas inicio/fin definidas, proyecto guardado.'],
                     ['El margen aparece como "-"',
                      'El campo "Vendido" es 0',
                      'Establezca un importe en "Precio vendido" '
                      'en el proyecto.'],
                     ['Las sesiones no se marcan '
                      'como completadas',
                      'El flag "completada" solo se establece '
                      'al guardar si la fecha < hoy',
                      'Abra y guarde la sesion de nuevo. El estado '
                      'se actualizara al guardar.'],
                     ['El Gantt no muestra un cliente',
                      'El proyecto esta en estado "Pendiente"',
                      'El Gantt excluye clientes pendientes. Cambie '
                      'el estado a "Activo" o revise los filtros.'],
                     ['La exportacion no se descarga',
                      'El navegador bloquea descargas',
                      'Permita las descargas en la configuracion '
                      'del navegador.'],
                     ['Aparece modal "ULTIMO CAMBIO NO GUARDADO"',
                      'localStorage del navegador lleno (~5 MB). '
                      'saveData() ha fallado.',
                      'Pulse "Exportar JSON ahora" en el modal. Tras '
                      'descargar, abra "Ver detalle" y elimine adjuntos '
                      'pesados (vease capitulo 10).'],
                     ['Banner rojo persistente arriba',
                      'Uso de almacenamiento >= 80% (4 MB)',
                      'Exporte JSON, abra el modal de detalle desde el '
                      'banner, y elimine adjuntos pesados desde la tabla '
                      'top-20. Use "Recordar en 1 dia" solo de forma '
                      'temporal.'],
                     ['Indicador del sidebar naranja',
                      'Uso de almacenamiento >= 60% (3 MB)',
                      'No es urgente, pero conviene planificar limpieza. '
                      'Click sobre el indicador para ver detalle.'],
                 ],
                 col_widths=[3.5, 4, 6.5])

    h2(doc, '11.2 Limitaciones conocidas')

    bullet(doc, 'No se gestionan festivos espanoles ni catalanes: el '
           'Gantt y las vistas saltan fines de semana pero no festivos.')
    bullet(doc, 'El estado "completada" de las sesiones no se '
           'recalcula automaticamente al pasar de dia.')
    bullet(doc, 'No hay sincronizacion entre navegadores ni equipos. '
           'Use la exportacion/importacion JSON para transferir datos.')
    bullet(doc, 'El tamano maximo de datos en localStorage es '
           'aproximadamente 5 MB (limitacion del navegador).')
    bullet(doc, 'No hay funcion de "deshacer". Las eliminaciones son '
           'permanentes.')

    doc.add_page_break()

    # ──────────────────────────────────────────────────────────────────
    # 11. REFERENCIA RAPIDA
    # ──────────────────────────────────────────────────────────────────
    h1(doc, '12. Referencia Rapida')

    h2(doc, '12.1 Atajos y accesos directos')

    styled_table(doc,
                 ['Accion', 'Desde donde', 'Como'],
                 [
                     ['Crear cliente', 'Sidebar o vista Clientes',
                      '"+ Nuevo Cliente"'],
                     ['Editar cliente', 'Sidebar, Clientes, Gantt',
                      'Clic en el nombre del cliente'],
                     ['Crear sesion', 'Gantt, Semanal, Clientes',
                      'Clic en celda vacia (Gantt), '
                      '"+ Sesion" (Semanal/Clientes)'],
                     ['Editar sesion', 'Diaria, Semanal, Gantt',
                      'Clic en el bloque/tarjeta de la sesion'],
                     ['Ver proyecto', 'Ficha del cliente',
                      'Clic en el proyecto del timeline'],
                     ['Renovar proyecto', 'Modal del proyecto',
                      'Boton verde "Renovar"'],
                     ['Exportar JSON', 'Header',
                      '"Exportar" > "JSON (datos)"'],
                     ['Exportar Excel', 'Header',
                      '"Exportar" > "Excel (.xlsx)"'],
                     ['Exportar Word', 'Header',
                      '"Exportar" > "Word (.docx)"'],
                     ['Importar datos', 'Header',
                      '"Importar" > seleccionar .json'],
                     ['Filtrar por normativa', 'Sidebar',
                      'Marcar/desmarcar casillas de normativa'],
                     ['Marcar/desmarcar grupo', 'Sidebar',
                      'Botones "Todos / Ninguno" bajo el titulo del grupo'],
                     ['Resetear filtros', 'Sidebar',
                      'Boton "Resetear filtros" arriba del sidebar '
                      '(visible cuando hay filtros aplicados)'],
                     ['Anyadir reunion extra', 'Modal Editar Proyecto',
                      'Boton azul "+ Anyadir reunion extra" en cabecera '
                      'del Historial de Sesiones'],
                     ['Ver uso de almacenamiento', 'Sidebar (pie)',
                      'Clic en el indicador con barra de progreso'],
                     ['Ordenar Gantt', 'Toolbar del Gantt',
                      'Desplegable: N. Cliente o A-Z'],
                     ['Zoom Gantt', 'Toolbar del Gantt',
                      'Botones - / +'],
                 ],
                 col_widths=[3.5, 4, 6.5])

    h2(doc, '12.2 Formulas economicas')

    styled_table(doc,
                 ['Concepto', 'Formula'],
                 [
                     ['Coste Previsto',
                      'Jornadas previstas x 0.5 x Coste/jornada'],
                     ['Coste Real',
                      'Jornadas realizadas x Coste/jornada'],
                     ['Margen (%)',
                      '(Vendido - Coste Previsto) / Vendido x 100'],
                     ['Diferencia',
                      'Vendido - Coste Previsto'],
                     ['Avance (%)',
                      'Jornadas realizadas / Jornadas previstas x 100'],
                 ],
                 col_widths=[4, 10])

    h2(doc, '12.3 Codigos de color')

    h3(doc, 'Normativas')
    styled_table(doc,
                 ['Normativa', 'Color'],
                 [
                     ['RGPD-LOPD', 'Rojo'],
                     ['ISO 9001', 'Verde'],
                     ['ISO 14001', 'Verde oscuro'],
                     ['ISO 27001', 'Azul'],
                     ['ISO 27701', 'Purpura'],
                     ['ENS', 'Naranja'],
                     ['TISAX', 'Naranja oscuro'],
                     ['NIS2', 'Turquesa'],
                 ],
                 col_widths=[5, 5])

    doc.add_paragraph()

    h3(doc, 'Tipos de servicio')
    styled_table(doc,
                 ['Servicio', 'Color en calendario'],
                 [
                     ['Consultoria / Adecuacion', 'Cyan'],
                     ['Mantenimiento', 'Verde'],
                     ['Formacion', 'Purpura'],
                     ['Auditoria Interna', 'Naranja'],
                     ['Auditoria de Certificacion', 'Rojo'],
                 ],
                 col_widths=[5, 5])

    doc.add_paragraph()

    h3(doc, 'Estados')
    styled_table(doc,
                 ['Estado', 'Indicador'],
                 [
                     ['Activo', 'Punto verde'],
                     ['Pendiente', 'Punto amarillo'],
                     ['Cerrado', 'Punto gris'],
                 ],
                 col_widths=[5, 5])

    # ── Pagina final ──
    doc.add_page_break()

    for _ in range(8):
        doc.add_paragraph()

    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = p.add_run('CODANOR')
    run.bold = True
    run.font.size = Pt(28)
    run.font.color.rgb = ACCENT

    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = p.add_run('Project Tracker — Manual de Usuario')
    run.font.size = Pt(14)
    run.font.color.rgb = PRIMARY

    doc.add_paragraph()

    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = p.add_run('━' * 30)
    run.font.color.rgb = ACCENT
    run.font.size = Pt(10)

    doc.add_paragraph()

    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = p.add_run(
        f'Documento generado el {date.today().strftime("%d/%m/%Y")}\n'
        'JAFA, S.L. (CODANOR) · Barcelona\n'
        'www.codanor.com · info@codanor.com\n'
        'Tel: (+34) 616 947 274')
    run.font.size = Pt(9)
    run.font.color.rgb = GRAY

    # ── Guardar ──
    doc.save(OUTPUT)
    print(f'Generado: {OUTPUT}')
    print(f'Tamano: {os.path.getsize(OUTPUT) / 1024:.1f} KB')


if __name__ == '__main__':
    build()
