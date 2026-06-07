#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Genera CODANOR_Prompt_Especificacion.docx
Documento Word con el prompt completo para reproducir la plataforma
CODANOR Project Tracker desde cero.

Imagen corporativa CODANOR:
  - Primary: #1a3a5c (azul oscuro)
  - Accent:  #00b4d8 (cyan)
"""

import os
from datetime import date
from docx import Document
from docx.shared import Pt, Cm, Inches, RGBColor, Emu
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.section import WD_ORIENT
from docx.oxml.ns import qn, nsdecls
from docx.oxml import parse_xml

# ── Colores corporativos ──────────────────────────────────────────────
PRIMARY   = RGBColor(0x1a, 0x3a, 0x5c)
PRIMARY_L = RGBColor(0x2a, 0x5a, 0x8c)
ACCENT    = RGBColor(0x00, 0xb4, 0xd8)
WHITE     = RGBColor(0xff, 0xff, 0xff)
GRAY      = RGBColor(0x7f, 0x8c, 0x8d)
TEXT_CLR  = RGBColor(0x2c, 0x3e, 0x50)
BG_LIGHT  = RGBColor(0xf4, 0xf6, 0xf9)

OUTPUT = os.path.join(os.path.dirname(__file__),
                      'CODANOR_Prompt_Especificacion.docx')


# ── Helpers ───────────────────────────────────────────────────────────
def set_cell_shading(cell, color_hex):
    """Aplica color de fondo a una celda."""
    shading = parse_xml(
        f'<w:shd {nsdecls("w")} w:fill="{color_hex}" w:val="clear"/>')
    cell._tc.get_or_add_tcPr().append(shading)


def styled_table(doc, headers, rows, col_widths=None):
    """Crea una tabla con cabecera corporativa CODANOR."""
    t = doc.add_table(rows=1 + len(rows), cols=len(headers))
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    t.style = 'Table Grid'

    # Cabecera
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

    # Datos
    for ri, row in enumerate(rows):
        for ci, val in enumerate(row):
            cell = t.rows[ri + 1].cells[ci]
            cell.text = ''
            p = cell.paragraphs[0]
            run = p.add_run(str(val))
            run.font.size = Pt(8.5)
            run.font.color.rgb = TEXT_CLR
            if ri % 2 == 1:
                set_cell_shading(cell, 'F4F6F9')

    # Anchos de columna
    if col_widths:
        for i, w in enumerate(col_widths):
            for row in t.rows:
                row.cells[i].width = Cm(w)

    # Reducir espaciado en celdas
    for row in t.rows:
        for cell in row.cells:
            for p in cell.paragraphs:
                pf = p.paragraph_format
                pf.space_before = Pt(1)
                pf.space_after = Pt(1)

    return t


def add_code_block(doc, code, language=''):
    """Anade un bloque de codigo con fondo gris."""
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(4)
    p.paragraph_format.space_after = Pt(4)
    # Fondo via shading en el parrafo
    pPr = p._p.get_or_add_pPr()
    shading = parse_xml(
        f'<w:shd {nsdecls("w")} w:fill="F0F0F0" w:val="clear"/>')
    pPr.append(shading)
    run = p.add_run(code)
    run.font.size = Pt(8)
    run.font.name = 'Consolas'
    run.font.color.rgb = TEXT_CLR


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
    if color:
        run.font.color.rgb = color
    else:
        run.font.color.rgb = TEXT_CLR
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


def bullet_bold_value(doc, label, value, level=0):
    """Bullet con label en negrita y valor normal."""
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
    for _ in range(6):
        doc.add_paragraph()

    # Logo textual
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

    # Linea decorativa
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = p.add_run('━' * 40)
    run.font.color.rgb = ACCENT
    run.font.size = Pt(14)

    doc.add_paragraph()

    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = p.add_run('Prompt de Especificacion Completo')
    run.bold = True
    run.font.size = Pt(18)
    run.font.color.rgb = PRIMARY

    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = p.add_run(
        'Documento para la reproduccion integral de la plataforma\n'
        'de planificacion diaria y seguimiento de proyectos')
    run.font.size = Pt(11)
    run.font.color.rgb = GRAY

    doc.add_paragraph()
    doc.add_paragraph()

    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = p.add_run(f'JAFA, S.L. (CODANOR)  ·  Barcelona  ·  {date.today().strftime("%d/%m/%Y")}')
    run.font.size = Pt(10)
    run.font.color.rgb = GRAY

    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = p.add_run('www.codanor.com')
    run.font.size = Pt(10)
    run.font.color.rgb = ACCENT
    run.underline = True

    # ── Salto de pagina ──
    doc.add_page_break()

    # ═══════════════════════════════════════════════════════════════════
    # INDICE (campo TOC - se actualiza al abrir en Word)
    # ═══════════════════════════════════════════════════════════════════
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = p.add_run('INDICE DE CONTENIDOS')
    run.bold = True
    run.font.size = Pt(16)
    run.font.color.rgb = PRIMARY

    doc.add_paragraph()

    # Campo TOC (requiere actualizar campos en Word/LibreOffice)
    p = doc.add_paragraph()
    run = p.add_run()
    fldChar1 = parse_xml(f'<w:fldChar {nsdecls("w")} w:fldCharType="begin"/>')
    run._r.append(fldChar1)
    run2 = p.add_run()
    instrText = parse_xml(
        f'<w:instrText {nsdecls("w")} xml:space="preserve"> '
        f'TOC \\o "1-3" \\h \\z \\u </w:instrText>')
    run2._r.append(instrText)
    run3 = p.add_run()
    fldChar2 = parse_xml(f'<w:fldChar {nsdecls("w")} w:fldCharType="separate"/>')
    run3._r.append(fldChar2)
    run4 = p.add_run('[Actualizar tabla de contenido: clic derecho > Actualizar campo]')
    run4.font.color.rgb = GRAY
    run4.font.size = Pt(9)
    run4.italic = True
    run5 = p.add_run()
    fldChar3 = parse_xml(f'<w:fldChar {nsdecls("w")} w:fldCharType="end"/>')
    run5._r.append(fldChar3)

    doc.add_page_break()

    # ═══════════════════════════════════════════════════════════════════
    # CABECERA Y PIE DE PAGINA
    # ═══════════════════════════════════════════════════════════════════
    section = doc.sections[0]
    section.different_first_page_header_footer = True

    # Cabecera (paginas normales)
    header = section.header
    ht = header.paragraphs[0] if header.paragraphs else header.add_paragraph()
    ht.clear()
    run_h = ht.add_run('CODANOR')
    run_h.bold = True
    run_h.font.size = Pt(9)
    run_h.font.color.rgb = ACCENT
    run_h2 = ht.add_run('  ·  Prompt de Especificacion  ·  Project Tracker')
    run_h2.font.size = Pt(8)
    run_h2.font.color.rgb = GRAY
    # Linea bajo cabecera
    pPr = ht._p.get_or_add_pPr()
    pBdr = parse_xml(
        f'<w:pBdr {nsdecls("w")}>'
        f'  <w:bottom w:val="single" w:sz="4" w:space="1" w:color="00B4D8"/>'
        f'</w:pBdr>')
    pPr.append(pBdr)

    # Pie de pagina (paginas normales)
    footer = section.footer
    fp = footer.paragraphs[0] if footer.paragraphs else footer.add_paragraph()
    fp.clear()
    fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    # Linea sobre pie
    pPr_f = fp._p.get_or_add_pPr()
    pBdr_f = parse_xml(
        f'<w:pBdr {nsdecls("w")}>'
        f'  <w:top w:val="single" w:sz="4" w:space="4" w:color="DCE1E8"/>'
        f'</w:pBdr>')
    pPr_f.append(pBdr_f)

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
    fldChar_pg1 = parse_xml(f'<w:fldChar {nsdecls("w")} w:fldCharType="begin"/>')
    run_pg = fp.add_run()
    run_pg._r.append(fldChar_pg1)
    run_pg2 = fp.add_run()
    instrPg = parse_xml(
        f'<w:instrText {nsdecls("w")} xml:space="preserve"> PAGE </w:instrText>')
    run_pg2._r.append(instrPg)
    run_pg3 = fp.add_run()
    fldChar_pg2 = parse_xml(f'<w:fldChar {nsdecls("w")} w:fldCharType="separate"/>')
    run_pg3._r.append(fldChar_pg2)
    run_pg4 = fp.add_run('1')
    run_pg4.font.size = Pt(8)
    run_pg4.font.color.rgb = GRAY
    run_pg5 = fp.add_run()
    fldChar_pg3 = parse_xml(f'<w:fldChar {nsdecls("w")} w:fldCharType="end"/>')
    run_pg5._r.append(fldChar_pg3)

    # ═══════════════════════════════════════════════════════════════════
    # CONTENIDO: EL PROMPT
    # ═══════════════════════════════════════════════════════════════════

    # ── SECCION 1: CONTEXTO Y OBJETIVO ────────────────────────────────
    h1(doc, '1. Contexto y Objetivo')

    para(doc,
         'Necesito que desarrolles una aplicacion web standalone (fichero HTML '
         'unico, sin servidor, sin dependencias externas) para sustituir una '
         'hoja de calculo Excel de planificacion diaria y seguimiento de '
         'proyectos de consultoria.',
         size=10)

    h2(doc, '1.1 Sobre la empresa')

    bullet_bold_value(doc, 'Empresa', 'CODANOR (marca comercial de JAFA, S.L.)')
    bullet_bold_value(doc, 'Sede', 'Barcelona')
    bullet_bold_value(doc, 'Actividad',
                      'Consultoria organizativa y legal especializada en la '
                      'implantacion, mantenimiento y auditoria de sistemas de '
                      'gestion basados en normativas voluntarias (ISO) y '
                      'normativas legales')
    bullet_bold_value(doc, 'Web', 'https://www.codanor.com')
    bullet_bold_value(doc, 'Canales de captacion',
                      'Directo (CODANOR) y a traves de GOVERTIS (partner)')

    h2(doc, '1.2 Problema a resolver')

    para(doc,
         'Actualmente se utiliza un Excel de ~367 columnas con calendario anual '
         'dia a dia, gestion de clientes por normativas, fases de proyecto y '
         'control economico. Es inmanejable, propenso a errores y no permite '
         'vistas dinamicas ni alertas automaticas. Se necesita una herramienta '
         'web que ofrezca vistas de calendario (Gantt + diaria + semanal), '
         'gestion de clientes y sesiones, control economico con margenes, '
         'alertas de solapamiento, y exportaciones a Excel y Word.')

    h2(doc, '1.3 Normativas gestionadas')

    styled_table(doc,
                 ['Codigo', 'Normativa', 'Ambito', 'Color asignado'],
                 [
                     ['RGPD / LOPD-GDD',
                      'Reglamento General de Proteccion de Datos',
                      'Privacidad', '#e74c3c (rojo)'],
                     ['ISO 9001', 'Sistemas de Gestion de Calidad',
                      'Calidad', '#2ecc71 (verde)'],
                     ['ISO 14001', 'Sistemas de Gestion Ambiental',
                      'Medioambiente', '#27ae60 (verde oscuro)'],
                     ['ISO 27001', 'Seguridad de la Informacion',
                      'Ciberseguridad', '#3498db (azul)'],
                     ['ISO 27701', 'Gestion de Privacidad',
                      'Privacidad', '#9b59b6 (purpura)'],
                     ['ENS', 'Esquema Nacional de Seguridad (RD 311/2022)',
                      'Seguridad Publica', '#f39c12 (naranja)'],
                     ['TISAX',
                      'Trusted Information Security Assessment Exchange',
                      'Automocion', '#e67e22 (naranja oscuro)'],
                 ],
                 col_widths=[3.5, 5.5, 3, 4])

    h2(doc, '1.4 Tipos de servicio y ciclo de vida')

    styled_table(doc,
                 ['Codigo', 'Servicio', 'Duracion tipica', 'Frecuencia'],
                 [
                     ['07', 'Adecuacion / Consultoria', '7-8 meses',
                      'Quincenal (2h/sesion)'],
                     ['11', 'Mantenimiento', 'Anual (renovable)',
                      'Segun necesidad'],
                     ['09', 'Formacion', '1 sesion', 'Puntual (1h)'],
                     ['08', 'Auditoria Interna', '3 jornadas',
                      '1 vez por ciclo'],
                     ['08', 'Auditoria Certificacion', '3 jornadas',
                      '1 vez por ciclo'],
                 ],
                 col_widths=[2, 4.5, 3.5, 4])

    doc.add_paragraph()
    para(doc, 'Ciclo de vida tipico:', bold=True, size=10)
    add_code_block(doc,
                   'INICIO → Adecuacion (07) → Formacion (09) → '
                   'Audit. Interna (08) → Audit. Certif. (08) → FIN\n'
                   '                                                  '
                   '                                     ↓\n'
                   '                                                  '
                   '                          Mantenimiento (11) [anual]')

    # ── SECCION 2: REQUISITOS TECNICOS ────────────────────────────────
    h1(doc, '2. Requisitos Tecnicos')

    h2(doc, '2.1 Stack tecnologico')

    bullet_bold_value(doc, 'Formato', 'Fichero HTML unico (~3000 lineas). '
                      'Todo el CSS y JS inline, sin ficheros externos')
    bullet_bold_value(doc, 'Dependencias', 'CERO. No se permite ningun '
                      'framework, libreria o CDN. Todo vanilla HTML/CSS/JS')
    bullet_bold_value(doc, 'Servidor', 'NO requerido. La app se abre '
                      'directamente con file:// en el navegador')
    bullet_bold_value(doc, 'Navegadores objetivo', 'Chrome, Edge, Safari '
                      '(versiones actuales). Se usa :has() CSS y otras '
                      'funcionalidades modernas')

    h2(doc, '2.2 Persistencia de datos')

    bullet_bold_value(doc, 'Almacenamiento primario',
                      'localStorage bajo la clave "codanor_project_tracker"')
    bullet_bold_value(doc, 'Formato', 'JSON.stringify del objeto appData')
    bullet_bold_value(doc, 'Primera carga',
                      'Si no hay datos en localStorage, cargar datos de '
                      'ejemplo (~29 clientes, ~163 sesiones) via '
                      'loadSampleData()')
    bullet_bold_value(doc, 'Export/Import',
                      'JSON descargable e importable como backup. '
                      'exportData() actualiza KEY_LAST_EXPORT y limpia '
                      'flag fatal')
    bullet_bold_value(doc, 'Validacion',
                      'loadData() debe validar estructura tras JSON.parse. '
                      'saveData() debe capturar QuotaExceededError y abrir '
                      'modal bloqueante (showStorageFatalModal)')
    bullet_bold_value(doc, 'Claves auxiliares (NO exportadas en JSON)',
                      'codanor_last_export_at (ISO timestamp), '
                      'codanor_warning_snooze_until (ISO timestamp), '
                      'codanor_save_fatal_pending ("1" si save anterior fallo)')
    bullet_bold_value(doc, 'Monitor de uso (S22)',
                      'getStorageStats() estima bytes = raw.length * 2 '
                      '(UTF-16). Umbrales: STORAGE_WARN_BYTES=3MB, '
                      'STORAGE_CRITICAL_BYTES=4MB, STORAGE_LIMIT_BYTES=5MB. '
                      'updateStorageIndicator() se llama tras cada saveData '
                      'exitoso y desde DOMContentLoaded')

    h2(doc, '2.3 Imagen corporativa CODANOR')

    styled_table(doc,
                 ['Variable CSS', 'Valor', 'Uso'],
                 [
                     ['--primary', '#1a3a5c', 'Azul oscuro corporativo (header, titulos, fondos)'],
                     ['--primary-light', '#2a5a8c', 'Variante clara del primary'],
                     ['--primary-dark', '#0d1f33', 'Variante oscura (header gradient)'],
                     ['--accent', '#00b4d8', 'Cyan (botones, badges, resaltados)'],
                     ['--accent-light', '#48cae4', 'Cyan claro'],
                     ['--accent-dark', '#0096b7', 'Cyan oscuro'],
                     ['--success', '#2ecc71', 'Verde (positivo, Mantenimiento)'],
                     ['--warning', '#f39c12', 'Naranja (alertas, ENS, Audit. Interna)'],
                     ['--danger', '#e74c3c', 'Rojo (errores, RGPD, Audit. Certif.)'],
                     ['--info', '#3498db', 'Azul info'],
                     ['--bg', '#f4f6f9', 'Fondo de pagina'],
                     ['--bg-card', '#ffffff', 'Fondo de tarjetas/paneles'],
                     ['--text', '#2c3e50', 'Texto principal'],
                     ['--text-light', '#7f8c8d', 'Texto secundario'],
                     ['--border', '#dce1e8', 'Bordes'],
                     ['--radius', '8px', 'Border-radius estandar'],
                     ['--radius-lg', '12px', 'Border-radius grande'],
                 ],
                 col_widths=[3.5, 2.5, 8])

    doc.add_paragraph()
    para(doc, 'Colores por normativa (para badges):', bold=True, size=10)

    styled_table(doc,
                 ['Variable CSS', 'Valor', 'Normativa'],
                 [
                     ['--color-rgpd', '#e74c3c', 'RGPD-LOPD'],
                     ['--color-iso9001', '#2ecc71', 'ISO 9001'],
                     ['--color-iso14001', '#27ae60', 'ISO 14001'],
                     ['--color-iso27001', '#3498db', 'ISO 27001'],
                     ['--color-iso27701', '#9b59b6', 'ISO 27701'],
                     ['--color-ens', '#f39c12', 'ENS'],
                     ['--color-tisax', '#e67e22', 'TISAX'],
                 ],
                 col_widths=[4, 2.5, 5])

    doc.add_paragraph()
    para(doc, 'Colores por tipo de servicio:', bold=True, size=10)

    styled_table(doc,
                 ['Variable CSS', 'Valor', 'Servicio'],
                 [
                     ['--color-adecuacion', '#3498db', 'Consultoria/Adecuacion'],
                     ['--color-mantenimiento', '#2ecc71', 'Mantenimiento'],
                     ['--color-formacion', '#9b59b6', 'Formacion'],
                     ['--color-audit-int', '#f39c12', 'Auditoria Interna'],
                     ['--color-audit-cert', '#e74c3c', 'Auditoria Certificacion'],
                 ],
                 col_widths=[4, 2.5, 5])

    doc.add_paragraph()
    para(doc, 'Elementos visuales:', bold=True, size=10)
    bullet_bold_value(doc, 'Logo',
                      'Cuadrado cyan (40x40px, radius 8px) con letra "C" '
                      'en blanco + texto "CODANOR" en blanco + subtitulo '
                      '"Project Tracker" en gris claro')
    bullet_bold_value(doc, 'Tipografia',
                      '"Segoe UI", -apple-system, BlinkMacSystemFont, '
                      'sans-serif. Base 14px, line-height 1.5')
    bullet_bold_value(doc, 'Sombras',
                      'var(--shadow): 0 2px 8px rgba(26,58,92,0.08). '
                      'var(--shadow-lg): 0 4px 20px rgba(26,58,92,0.12)')

    # ── SECCION 3: MODELO DE DATOS ────────────────────────────────────
    h1(doc, '3. Modelo de Datos')

    h2(doc, '3.1 Estructura principal (appData)')

    add_code_block(doc, '''{
  year: 2025,                  // Ano fiscal del tracker
  nextClientId: 1000,          // Auto-incremento para IDs de cliente
  clients: [ ... ],            // Array de objetos cliente
  sessions: [ ... ]            // Array de objetos sesion
}''')

    h2(doc, '3.2 Objeto Cliente')

    styled_table(doc,
                 ['Campo', 'Tipo', 'Descripcion', 'Valores / Restricciones'],
                 [
                     ['id', 'number', 'ID unico auto-asignado', 'nextClientId++'],
                     ['num', 'string', 'Numero de cliente (referencia externa)', 'Ej: "871"'],
                     ['name', 'string', 'Nombre del cliente (OBLIGATORIO)', 'Texto libre, max ~500 chars'],
                     ['origin', 'string', 'Canal de captacion', '"codanor" | "govertis"'],
                     ['status', 'string', 'Estado del proyecto', '"active" | "pending" | "closed"'],
                     ['contact', 'string', 'Persona de contacto', 'Texto libre'],
                     ['norms', 'string[]', 'Normativas aplicables', 'Subconjunto de NORMS'],
                     ['meetingDay', 'number', 'Dia reunion semanal', '0=sin asignar, 1=Lun...5=Vie'],
                     ['meetingStart', 'string', 'Hora inicio reunion', 'Formato "HH:MM"'],
                     ['meetingEnd', 'string', 'Hora fin reunion', 'Formato "HH:MM"'],
                     ['phases', 'string[]', 'Fases activas del proyecto', 'Subconjunto de PHASES'],
                     ['startDate', 'string', 'Fecha inicio proyecto', 'Formato "YYYY-MM-DD"'],
                     ['endDate', 'string', 'Fecha fin prevista', 'Formato "YYYY-MM-DD"'],
                     ['jornadas', 'number', 'Jornadas previstas', 'Puede ser decimal (step 0.5)'],
                     ['costJornada', 'number', 'Coste por jornada (EUR)', 'Default 400'],
                     ['vendido', 'number', 'Precio vendido al cliente (EUR)', 'Default 0'],
                     ['notes', 'string', 'Notas/observaciones', 'Texto libre'],
                 ],
                 col_widths=[2.5, 2, 4, 5])

    h2(doc, '3.3 Objeto Sesion')

    styled_table(doc,
                 ['Campo', 'Tipo', 'Descripcion', 'Valores / Restricciones'],
                 [
                     ['id', 'number', 'ID unico (max existente + 1)', 'Auto-generado'],
                     ['clientId', 'number', 'FK al cliente', 'Referencia a client.id'],
                     ['type', 'string', 'Tipo de sesion', 'Uno de PHASES'],
                     ['date', 'string', 'Fecha de la sesion', 'Formato "YYYY-MM-DD"'],
                     ['startTime', 'string', 'Hora inicio', 'Formato "HH:MM"'],
                     ['endTime', 'string', 'Hora fin', 'Formato "HH:MM"'],
                     ['notes', 'string', 'Notas de la sesion', 'Texto libre'],
                     ['completed', 'boolean', 'Sesion completada',
                      'Se calcula solo al guardar: date < hoy'],
                 ],
                 col_widths=[2.5, 2, 4, 5])

    h2(doc, '3.4 Constantes globales')

    add_code_block(doc, '''const NORMS = ['rgpd','iso9001','iso14001','iso27001','iso27701','ens','tisax'];
const PHASES = ['consultoria','mantenimiento','formacion','audit_int','audit_cert'];
const NORM_LABELS = {
  rgpd:'RGPD-LOPD', iso9001:'ISO 9001', iso14001:'ISO 14001',
  iso27001:'ISO 27001', iso27701:'ISO 27701', ens:'ENS', tisax:'TISAX'
};
const PHASE_LABELS = {
  consultoria:'Consultoria', mantenimiento:'Mantenimiento',
  formacion:'Formacion', audit_int:'Audit. Interna', audit_cert:'Audit. Certif.'
};
const PHASE_COLORS = {
  consultoria:'var(--accent)', mantenimiento:'var(--color-mantenimiento)',
  formacion:'var(--color-formacion)', audit_int:'var(--color-audit-int)',
  audit_cert:'var(--color-audit-cert)'
};
const DAY_NAMES = ['Domingo','Lunes','Martes','Miercoles','Jueves','Viernes','Sabado'];
const DAY_NAMES_SHORT = ['Dom','Lun','Mar','Mie','Jue','Vie','Sab'];
const MONTH_NAMES = ['Enero','Febrero',...'Diciembre'];''')

    # ── SECCION 4: VISTAS ─────────────────────────────────────────────
    h1(doc, '4. Vistas de la Aplicacion')

    para(doc,
         'La aplicacion tiene 6 vistas conmutables desde la barra de '
         'navegacion del header. Cada vista se renderiza bajo demanda '
         '(lazy rendering) al activarla. El Dashboard es la vista por defecto.',
         size=10)

    # 4.1 Dashboard
    h2(doc, '4.1 Dashboard')

    h3(doc, '4.1.1 KPI Cards')
    para(doc,
         'Grid responsivo (auto-fit, minmax 240px). 4 tarjetas con borde '
         'superior coloreado:')
    bullet_bold_value(doc, 'Clientes Activos',
                      'Cuenta de clientes con status="active". '
                      'Subtexto: N pendientes. Color: primary')
    bullet_bold_value(doc, 'Sesiones este mes',
                      'Sesiones cuya fecha empieza por YYYY-MM actual. '
                      'Subtexto: N completadas. Color: accent')
    bullet_bold_value(doc, 'Total Vendido',
                      'Suma de vendido de clientes activos, '
                      'formato moneda es-ES EUR. Color: success')
    bullet_bold_value(doc, 'Jornadas Totales',
                      'Suma de jornadas de clientes activos. '
                      'Subtexto: N ajustadas (x0.5). Color: warning')

    h3(doc, '4.1.2 Panel de Alertas')
    para(doc, 'Alertas generadas dinamicamente:')
    bullet_bold_value(doc, 'info',
                      'Sesiones programadas hoy (cuenta)')
    bullet_bold_value(doc, 'danger',
                      'SOLAPAMIENTO: detecta pares de sesiones en la misma '
                      'fecha donde startTime1 < endTime2 AND startTime2 < '
                      'endTime1. Solo para fechas >= hoy. Muestra nombres '
                      'de ambos clientes y horarios')
    bullet_bold_value(doc, 'warning',
                      'Clientes pendientes sin fecha de inicio asignada')
    bullet_bold_value(doc, 'warning',
                      'Clientes activos cuya endDate esta a < 14 dias')
    bullet_bold_value(doc, 'danger',
                      'Clientes activos cuya endDate ya ha pasado')
    bullet_bold_value(doc, 'success',
                      '"Sin alertas pendientes" si la lista esta vacia')

    h3(doc, '4.1.3 Proximas Actividades')
    para(doc,
         'Tabla con sesiones de los proximos 7 dias, ordenadas por fecha y '
         'hora. Columnas: Fecha (DD/MM + dia abreviado), Hora (inicio-fin), '
         'Cliente (nombre), Tipo (badge de fase), Notas.')

    h3(doc, '4.1.4 Resumen por Normativa')
    para(doc,
         'Fila horizontal de tarjetas, una por normativa. Cada una muestra '
         'el badge de la norma + numero grande de clientes activos con esa '
         'norma + texto "clientes".')

    # 4.2 Gantt
    h2(doc, '4.2 Vista Gantt Anual')

    bullet_bold_value(doc, 'Toolbar',
                      'Botones zoom -/+ (rango 60%-200%, paso 20%, '
                      'modifica font-size de la tabla). Filtro por mes '
                      '(select: "Todo el ano" o meses individuales)')
    bullet_bold_value(doc, 'Leyenda',
                      'Colores estaticos: Consultoria (cyan), '
                      'Mantenimiento (verde), Formacion (purpura), '
                      'Audit. Interna (naranja), Audit. Certificacion '
                      '(rojo), FIN (primary-dark)')
    bullet_bold_value(doc, 'Tabla',
                      'Columna sticky con nombre de cliente (num + '
                      'nombre truncado a 25 chars + norm-badges). '
                      'Cabecera fila 1: nombres de meses con colspan. '
                      'Cabecera fila 2: numeros de dia. Excluye '
                      'fines de semana. Dia actual en rojo')
    bullet_bold_value(doc, 'Celdas',
                      '22x22px. Coloreadas por tipo de sesion. '
                      'Contenido: numero de sesiones ("1" o mas). '
                      'Click: abre sesion existente o crea nueva')
    bullet_bold_value(doc, 'Deteccion FIN',
                      'Si session.notes contiene "fin" (case-insensitive), '
                      'la celda usa clase CSS dark (primary-dark)')
    bullet_bold_value(doc, 'Filtrado',
                      'Excluye clientes con status="pending". '
                      'Respeta filtros del sidebar')

    # 4.3 Diaria
    h2(doc, '4.3 Vista Diaria')

    bullet_bold_value(doc, 'Navegacion',
                      'Botones dia anterior/siguiente (saltan fines de '
                      'semana). Titulo con fecha completa es-ES. '
                      'Boton "Hoy"')
    bullet_bold_value(doc, 'Grid',
                      'Columna de tiempos (7:00-19:00, 60px/slot, '
                      'fondo primary) + columna de schedule')
    bullet_bold_value(doc, 'Eventos',
                      'Posicionados absolutamente. top = (horaInicio - 7) '
                      '* 60px. height = (horaFin - horaInicio) * 60px '
                      '(min 30px). Color de fondo segun PHASE_COLORS. '
                      'Contenido: nombre cliente (bold), tipo + horario, '
                      'notas (si existen). Click abre modal sesion')

    # 4.4 Semanal
    h2(doc, '4.4 Vista Semanal')

    bullet_bold_value(doc, 'Navegacion',
                      'Semana anterior/siguiente (+/- 7 dias). '
                      'Titulo: "Semana N | DD/MM - DD/MM/YYYY". '
                      'Boton "Esta semana"')
    bullet_bold_value(doc, 'Grid',
                      '5 columnas (Lunes a Viernes). Cabecera con '
                      'nombre dia + fecha, resaltado si es hoy')
    bullet_bold_value(doc, 'Eventos',
                      'Lista vertical por dia. Cada evento: borde '
                      'izquierdo coloreado por fase, horario (bold), '
                      'nombre cliente (bold), tipo, norm-badges, notas. '
                      'Boton "+ Sesion" al final de cada dia')
    bullet_bold_value(doc, 'Vacio',
                      'Texto "Sin actividad" centrado cuando no hay '
                      'sesiones en un dia')

    # 4.5 Clientes
    h2(doc, '4.5 Gestion de Clientes')

    bullet_bold_value(doc, 'Cabecera',
                      'Titulo + boton "+ Nuevo Cliente" (btn-primary)')
    bullet_bold_value(doc, 'Tabla',
                      '12 columnas: Estado (dot + texto), Origen (badge C/G), '
                      'Num., Cliente (bold), Normativas (badges), Dia/Hora, '
                      'Fases (badges truncados 6 chars), Jornadas (raw + '
                      'ajustado), Coste, Vendido, Margen %, Acciones '
                      '(Editar + Sesion)')
    bullet_bold_value(doc, 'Calculos',
                      'Coste = jornadas * 0.5 * costJornada. '
                      'Margen = (vendido - coste) / vendido * 100')

    # 4.6 Economico
    h2(doc, '4.6 Vista Economica')

    bullet_bold_value(doc, 'Summary Cards',
                      '4 tarjetas en grid: Jornadas Totales (primary), '
                      'Coste Total (danger), Total Vendido (success), '
                      'Margen Global (condicional verde/rojo)')
    bullet_bold_value(doc, 'Tabla detalle',
                      'Columnas: Cliente, Jornadas Glob., Jornadas Ajust. '
                      '(x0.5), Coste, Vendido, Diferencia (coloreada), '
                      'Margen % (coloreado), Progreso (barra + fraccion)')
    bullet_bold_value(doc, 'Fila TOTAL',
                      'Fondo gris, bold, suma de todas las columnas numericas')
    bullet_bold_value(doc, 'Filtrado',
                      'Excluye clientes pending')

    # ── SECCION 5: MODALES ────────────────────────────────────────────
    h1(doc, '5. Modales')

    h2(doc, '5.1 Modal de Cliente')

    para(doc,
         'Modal de 700px max-width, max-height 90vh con scroll. '
         'Cabecera con degradado corporativo (primary → primary-light), '
         'titulo blanco, boton cerrar. Pie con fondo gris claro.',
         size=10)

    para(doc, 'Secciones del formulario (separadas por divisor con '
         'linea horizontal):', bold=True, size=10)

    h3(doc, 'Datos basicos')
    bullet(doc, 'Numero de Cliente (text, placeholder "Ej: 871")')
    bullet(doc, 'Origen (select: CODANOR / GOVERTIS)')
    bullet(doc, 'Nombre del Cliente (text, OBLIGATORIO, validado al guardar)')
    bullet(doc, 'Estado (select: Activo / Pendiente / Cerrado)')
    bullet(doc, 'Persona de contacto (text)')

    h3(doc, 'Normativas aplicables')
    para(doc,
         'Grid de checkboxes (auto-fill, minmax 130px). Cada uno es una '
         'tarjeta con borde, padding 8px 12px, radius 8px. Al marcar: '
         'borde accent, fondo azul claro, box-shadow. Indicador de color '
         'por normativa (barra vertical 4px x 20px a la izquierda del '
         'texto). Las 7 normativas: RGPD-LOPD, ISO 9001, ISO 14001, '
         'ISO 27001, ISO 27701, ENS, TISAX.',
         size=10)

    h3(doc, 'Reunion Habitual')
    bullet(doc, 'Dia (select: Sin asignar / Lunes-Viernes, value 1-5)')
    bullet(doc, 'Hora inicio (time, default 09:00)')
    bullet(doc, 'Hora fin (time, default 10:00)')
    para(doc,
         'IMPORTANTE: meetingDay usa convencion 0=sin asignar, '
         '1=Lunes...5=Viernes. NO es Date.getDay() donde 0=Domingo.',
         bold=True, size=9.5, color=RGBColor(0xe7, 0x4c, 0x3c))

    h3(doc, 'Fases del Proyecto')
    para(doc,
         'Mismo estilo de checkbox-tarjeta que normativas, con indicador '
         'de color por fase. Fases: Adecuacion (checked por defecto en '
         'nuevo), Mantenimiento, Formacion, Audit. Interna, Audit. '
         'Certificacion.',
         size=10)

    h3(doc, 'Fechas y Planificacion')
    bullet(doc, 'Fecha inicio proyecto (date)')
    bullet(doc, 'Fecha fin prevista (date)')

    h3(doc, 'Datos Economicos')
    para(doc,
         'Grid de 3 columnas (1fr 1fr 1fr):',
         size=10)
    bullet(doc, 'Jornadas previstas (number, step 0.5, default 0)')
    bullet(doc, 'Precio vendido EUR (number, step 100, default 0)')
    bullet(doc, 'Coste por jornada EUR (number, step 10, default 400)')

    h3(doc, 'Notas')
    bullet(doc, 'Textarea, 3 filas, placeholder "Observaciones..."')

    h3(doc, 'Botones')
    bullet(doc, 'Cancelar (btn neutro)')
    bullet(doc, 'Eliminar (btn-danger, oculto para nuevos, confirm() dialog, '
           'elimina cliente + TODAS sus sesiones asociadas)')
    bullet(doc, 'Guardar (btn-primary): merge con spread operator si edita, '
           'push + nextClientId++ si nuevo')

    h2(doc, '5.2 Modal de Sesion')

    para(doc,
         'Modal de 500px max-width. Campos:',
         size=10)
    bullet(doc, 'Cliente (select, solo status != "closed")')
    bullet(doc, 'Tipo de sesion (select: 5 tipos de PHASES)')
    bullet(doc, 'Fecha (date, requerido)')
    bullet(doc, 'Hora inicio / fin (time, defaults 09:00-11:00)')
    bullet(doc, 'Notas (text)')

    para(doc, 'Comportamientos especiales:', bold=True, size=10)
    bullet(doc, 'Pre-rellena meetingStart/End del cliente si existe')
    bullet(doc, 'Deteccion de solapamiento al guardar: compara con todas '
           'las sesiones de la misma fecha. Si hay conflicto, muestra '
           'confirm() pero permite forzar')
    bullet(doc, 'Flag completed = (date < hoy) al momento de guardar. '
           'NO se recalcula posteriormente')

    # ── SECCION 6: SIDEBAR ────────────────────────────────────────────
    h1(doc, '6. Sidebar y Filtros')

    para(doc,
         'Panel lateral fijo de 280px. Fondo blanco con borde derecho. '
         'Contiene secciones de filtrado, lista de clientes e indicador '
         'de almacenamiento al pie.',
         size=10)

    h2(doc, '6.1 Filtros')

    bullet_bold_value(doc, 'Por Normativa',
                      '8 checkboxes en #normFilters (todos checked por '
                      'defecto), cada uno con su norm-badge coloreado: '
                      'rgpd, iso9001, iso14001, iso27001, iso27701, ens, '
                      'tisax, nis2')
    bullet_bold_value(doc, 'Por Origen',
                      '2 checkboxes en #originFilters: codanor, govertis '
                      '(ambos checked)')
    bullet_bold_value(doc, 'Por Estado',
                      '3 checkboxes en #statusFilters con status-dot '
                      'coloreado: active (checked), pending (checked), '
                      'closed (NO checked por defecto)')
    bullet_bold_value(doc, 'Logica getFilteredClients()',
                      'Lee #normFilters, #originFilters, #statusFilters '
                      'usando IDs (no selectores por value). El cliente '
                      'pasa si: (1) su origin esta en activeOrigins, '
                      '(2) su status esta en activeStatuses, (3) si tiene '
                      'norms, al menos una coincide con activeNorms. '
                      'Clientes sin normativas siempre pasan el filtro '
                      'de normativa')
    bullet_bold_value(doc, 'Constante FILTER_GROUPS (S21)',
                      'Centraliza selectores: {norms: "#normFilters input'
                      '[type=checkbox]", origin: "#originFilters input...", '
                      'status: "#statusFilters input..."}. Reutilizada por '
                      'setFilterGroup() y updateFilterBadges()')

    h2(doc, '6.2 Vistas afectadas por los filtros (S21)')

    para(doc,
         'TODAS las vistas que listan clientes/proyectos/sesiones DEBEN '
         'cruzar con getFilteredClients() para respetar los filtros del '
         'sidebar:',
         size=10)

    add_code_block(doc, '''const allowedClientIds = new Set(
  getFilteredClients().map(cv => cv.id)
);
// Para proyectos/clientes
items.filter(x => allowedClientIds.has(x.clientId));
// Para sesiones
sessions.filter(s => {
  const c = getClientForSession(s);
  return c && allowedClientIds.has(c.id);
});''')

    styled_table(doc,
                 ['Vista', 'Cruza con getFilteredClients()', 'Nota'],
                 [
                     ['Sidebar lista', 'Si', 'renderClientList()'],
                     ['Dashboard', 'Si', 'KPIs + sesiones del mes'],
                     ['Gantt', 'Si', 'Excluye status=pending'],
                     ['Vista Diaria', 'Si (S21)', 'Aplicado por sesion'],
                     ['Vista Semanal', 'Si (S21)', 'Aplicado por sesion'],
                     ['Tabla Clientes', 'Si', 'directamente'],
                     ['Economico', 'Si', 'Excluye status=pending'],
                     ['Vista Normas', 'Si (S21)', 'Ademas oculta tarjetas '
                      'de normas desmarcadas (cruza con activeNormsSet)'],
                     ['Vista Historial', 'Si (S21)', 'Cruza ANTES de '
                      'aplicar filtros internos year/status'],
                 ],
                 col_widths=[3, 4, 7])

    h2(doc, '6.3 UX de filtros (S21)')

    bullet_bold_value(doc, 'Botones Todos / Ninguno',
                      'Bajo el titulo de cada grupo. Llaman a '
                      'setFilterGroup(group, value) que marca/desmarca '
                      'todas las casillas y dispara applyFilters()')
    bullet_bold_value(doc, 'Badges contador',
                      'Spans con id "badgeNorms", "badgeOrigin", '
                      '"badgeStatus" junto al h3. Muestran "n/total" '
                      'cuando hay alguno desmarcado, se ocultan si '
                      'todos marcados. CSS class .filter-badge')
    bullet_bold_value(doc, 'Boton Resetear filtros',
                      'En #filterResetBar arriba del sidebar. Visible '
                      'solo cuando algun grupo difiere del default. '
                      'resetAllFilters() restaura: norms all on, origin '
                      'all on, status = active+pending (closed off)')
    bullet_bold_value(doc, 'updateFilterBadges()',
                      'Calcula badges y visibilidad del boton Resetear. '
                      'Se llama al final de applyFilters() y desde '
                      'DOMContentLoaded')

    h2(doc, '6.4 Lista de Clientes')

    bullet(doc, 'Contador de clientes filtrados')
    bullet(doc, 'Lista scrollable <ul>. Cada item muestra: status-dot '
           '(verde/amarillo/gris), "num - nombre" (con ellipsis), '
           'badge de origen (C o G)')
    bullet(doc, 'Click en item abre modal de cliente')
    bullet(doc, 'Boton "+ Nuevo Cliente" al final (borde punteado)')

    h2(doc, '6.5 Indicador de almacenamiento (S22)')

    para(doc,
         'Al pie del sidebar, debajo de la lista de clientes:',
         size=10)
    bullet(doc, 'Div #storageIndicator clickeable que abre '
           'openStorageDetail()')
    bullet(doc, 'Barra horizontal .storage-bar con .storage-bar-fill '
           'cuya width refleja el porcentaje')
    bullet(doc, 'Texto con tamano en MB y porcentaje exacto')
    bullet(doc, 'Clases CSS .level-normal/warning/critical cambian '
           'color de fondo, borde y barra (gris/naranja/rojo)')
    bullet(doc, 'Se actualiza desde updateStorageIndicator() llamada '
           'tras cada saveData() exitoso y desde DOMContentLoaded')

    # ── SECCION 7: HEADER ─────────────────────────────────────────────
    h1(doc, '7. Header')

    para(doc,
         'Barra sticky (top:0, z-index:1000), 64px. Fondo degradado '
         '(primary-dark → primary). Contiene:',
         size=10)

    bullet(doc, 'Logo: cuadrado cyan con "C" + "CODANOR" + "Project Tracker"')
    bullet(doc, 'Navegacion: 6 botones (Dashboard, Gantt Semanal, Vista '
           'Diaria, Vista Semanal, Clientes, Economico). Boton activo '
           'con fondo accent')
    bullet(doc, 'Seccion derecha: badge del ano (pill cyan), menu desplegable '
           '"Exportar" (JSON/Excel/Word), boton "Importar"')

    # ── SECCION 8: EXPORTACIONES ──────────────────────────────────────
    h1(doc, '8. Exportaciones')

    h2(doc, '8.1 Export JSON')
    bullet(doc, 'Blob download de JSON.stringify(appData, null, 2)')
    bullet(doc, 'Nombre: codanor_tracker_{year}_{fecha}.json')

    h2(doc, '8.2 Export Excel (.xlsx)')

    para(doc,
         'Generador OpenXML SpreadsheetML puro en JS (sin librerias). '
         'ZIP builder custom con CRC32. 4 hojas:',
         size=10)

    h3(doc, 'Hoja 1: Clientes')
    para(doc,
         'Fila titulo (fondo cyan, bold 14pt, texto blanco): '
         '"CODANOR - PLANIFICACION Y SEGUIMIENTO DE PROYECTOS {year}". '
         'Cabecera (fondo primary, bold 11pt, blanco): 19 columnas '
         '(Origen, Num., Cliente, Estado, Normativas, Dia Reunion, '
         'Hora Inicio/Fin, Fases, Fecha Inicio/Fin, Jornadas Glob., '
         'Jornadas Ajust., Coste/Jornada, Coste Total, Vendido, '
         'Diferencia, Margen %, Notas). Fila TOTALES al final.',
         size=9.5)

    h3(doc, 'Hoja 2: Sesiones')
    para(doc,
         'Cronologico. 9 columnas: Fecha, Dia, Cliente, Num., Tipo, '
         'Hora Inicio/Fin, Completada (SI/NO), Notas. Ordenado por '
         'fecha + startTime.',
         size=9.5)

    h3(doc, 'Hoja 3: Resumen Mensual')
    para(doc,
         '8 columnas: Mes, Total Sesiones, Consultoria, Mantenimiento, '
         'Formacion, Audit. Interna, Audit. Certif., Clientes Distintos. '
         '12 filas (Enero-Diciembre).',
         size=9.5)

    h3(doc, 'Hoja 4: Planificacion Semanal')
    para(doc,
         '7 columnas: Semana, Fecha Lunes, Lunes-Viernes. Cada celda '
         'contiene texto tipo "09:00 ClientName (Cons.)" separado por '
         'pipes. Semanas S1-S52.',
         size=9.5)

    h2(doc, '8.3 Export Word (.docx)')

    para(doc,
         'Generador OpenXML WordprocessingML puro en JS (sin librerias). '
         'A4, margenes 1440 twips. 7 secciones:',
         size=10)

    styled_table(doc,
                 ['Seccion', 'Contenido'],
                 [
                     ['Titulo', '"CODANOR" (cyan, 40hp) + subtitulo (primary, 28hp) + fecha'],
                     ['1. Resumen Ejecutivo', 'Conteo clientes activos/pendientes/cerrados, jornadas, vendido, coste, margen, total sesiones'],
                     ['2. Distribucion por Normativa', 'Tabla: Normativa | Clientes Activos'],
                     ['3. Clientes Activos', 'Tabla: Num, Cliente, Origen, Normativas, Dia/Hora, Jornadas, Vendido'],
                     ['4. Clientes Pendientes', 'Condicional. Tabla: Num, Cliente, Origen, Contacto, Notas'],
                     ['5. Clientes Cerrados', 'Condicional. Titulo incluye "(Proponer Renovacion {year+1})". Tabla con datos'],
                     ['6. Detalle Economico', 'Tabla completa + fila TOTAL'],
                     ['7. Resumen Mensual', 'Tabla 12 meses: Mes, Total, Cons., Mant., Form., A.Int., A.Cert.'],
                     ['Footer', 'Separador + nota "generado automaticamente" (gris) + URL codanor.com (cyan)'],
                 ],
                 col_widths=[4, 10])

    # ── SECCION 9: LOGICA DE NEGOCIO ──────────────────────────────────
    h1(doc, '9. Logica de Negocio')

    h2(doc, '9.1 Calculo de jornadas y economia')

    add_code_block(doc, '''Jornada completa = 8 horas
Factor de ajuste = 0.5 (una sesion de consultoria de ~4h = 0.5 jornadas)

coste = jornadas * 0.5 * costJornada
margen = (vendido - coste) / vendido * 100  (si vendido > 0, sino "-")
diferencia = vendido - coste''')

    h2(doc, '9.2 Deteccion de solapamientos')

    para(doc,
         'Dos puntos de deteccion:',
         size=10)
    bullet_bold_value(doc, 'Dashboard',
                      'Itera todas las sesiones agrupadas por fecha. '
                      'Compara pares: overlap si startTime1 < endTime2 '
                      'AND startTime2 < endTime1. Solo alertas para '
                      'fechas >= hoy')
    bullet_bold_value(doc, 'Al guardar sesion',
                      'Misma logica pero contra sesiones de la misma '
                      'fecha (excluyendo la sesion editada). Muestra '
                      'confirm() pero permite override')

    h2(doc, '9.3 Convencion meetingDay')

    add_code_block(doc, '''meetingDay: 0 = sin asignar / no fijo
             1 = Lunes
             2 = Martes
             3 = Miercoles
             4 = Jueves
             5 = Viernes

ATENCION: NO es Date.getDay() donde 0=Domingo, 1=Lunes...6=Sabado.
El array DAY_NAMES esta indexado 0=Domingo...6=Sabado,
asi que DAY_NAMES[meetingDay] funciona para 1-5.''')

    h2(doc, '9.4 Flag completed')

    para(doc,
         'Se establece SOLO al momento de crear/guardar una sesion: '
         'completed = (new Date(date) < new Date()). '
         'NO se recalcula al cargar la app ni al pasar de dia. '
         'Es una limitacion conocida.',
         size=10)

    h2(doc, '9.5 Filtrado de clientes')

    bullet_bold_value(doc, 'getFilteredClients()',
                      'Lee los checkboxes del sidebar via IDs '
                      '(#normFilters, #originFilters, #statusFilters). '
                      'Cliente pasa si: (1) su origin esta en origenes '
                      'checked, (2) su status esta en estados checked, '
                      '(3) si tiene norms, al menos una coincide con '
                      'normas checked. Clientes sin normativas siempre '
                      'pasan el filtro de norma. Logica OR (incluyente)')
    bullet_bold_value(doc, 'Gantt',
                      'Ademas excluye status="pending"')
    bullet_bold_value(doc, 'Economico',
                      'Ademas excluye status="pending"')
    bullet_bold_value(doc, 'Todas las vistas (S21)',
                      'Vista Diaria, Vista Semanal, Vista Normas y Vista '
                      'Historial cruzan con getFilteredClients(). Vista '
                      'Normas ademas oculta tarjetas de normas desmarcadas')

    h2(doc, '9.6 Sincronizacion Sesion -> customDates (S20)')

    para(doc,
         'Para proyectos en modo "Sin periodificar" '
         '(periodificacion === "none"), la app mantiene '
         'project.customDates[] sincronizado con las sesiones manuales '
         'reales del proyecto.',
         size=10)

    add_code_block(doc, '''function syncCustomDatesFromSessions(projectId) {
  const p = getProject(projectId);
  if (!p || p.periodificacion !== 'none') return;
  // Filtro: solo sesiones manuales validas
  const manualSessions = appData.sessions
    .filter(s => s.projectId === projectId && !s.autoGenerated
               && s.date && s.startTime && s.endTime)
    .sort((a,b) => a.date.localeCompare(b.date)
                || a.startTime.localeCompare(b.startTime));
  // Dedup por (date, startTime, endTime)
  const seen = new Set();
  const newCustomDates = [];
  for (const s of manualSessions) {
    const key = `${s.date}|${s.startTime}|${s.endTime}`;
    if (seen.has(key)) continue;
    seen.add(key);
    newCustomDates.push({
      date: s.date, startTime: s.startTime, endTime: s.endTime
    });
  }
  p.customDates = newCustomDates;  // reemplazo total
}''')

    para(doc, 'Llamadas obligatorias:', bold=True)
    bullet(doc, 'saveSession(): tras crear/editar sesion. Si projectId '
           'cambia, sincronizar ambos (origen y destino)')
    bullet(doc, 'deleteSession(): tras filtrar, con projectId capturado '
           'ANTES del filtro')
    bullet(doc, 'openProjectModal(): para sanear datos legacy al cargar '
           'el modal')

    h2(doc, '9.7 Navegacion cross-modal Sesion <-> Proyecto (S19)')

    para(doc,
         'Boton "+ Anyadir reunion extra" en cabecera del Historial del '
         'modal Editar Proyecto y "editar sesion desde historial" usan '
         'el mismo flag de retorno.',
         size=10)

    bullet_bold_value(doc, 'window._returnToProjectModalId',
                      'Memoriza projectId al que volver tras cerrar '
                      'sessionModal')
    bullet_bold_value(doc, 'openSessionFromProjectModal(sessionId)',
                      'Editar sesion existente desde el historial. Setea '
                      'el flag antes de cerrar projectModal y abrir '
                      'sessionModal')
    bullet_bold_value(doc, 'addExtraSessionFromProjectModal()',
                      'Crear nueva sesion. Setea flag, cierra projectModal, '
                      'llama openSessionModal(null, projId)')
    bullet_bold_value(doc, '_returnToProjectModalIfNeeded()',
                      'Lee el flag, lo limpia y reabre openProjectModal con '
                      'setTimeout 150ms. Invocada desde closeSessionModal '
                      '(unico punto de salida del modal sesion)')

    h2(doc, '9.8 Monitor de almacenamiento (S22)')

    para(doc, 'Componentes principales:', bold=True)
    bullet_bold_value(doc, 'getStorageStats()',
                      'Devuelve {bytes, limit, percent, level, '
                      'attachBytes, attachCount, byCategory, counts}. '
                      'Estima bytes = (raw.length * 2) por UTF-16. '
                      'level = "critical"/"warning"/"normal" segun '
                      'umbrales')
    bullet_bold_value(doc, 'updateStorageIndicator()',
                      'Refresca el div #storageIndicator (sidebar) y el '
                      '#storageBanner (debajo del header). Aplica clases '
                      '.level-normal/warning/critical/fatal. Si '
                      'KEY_FATAL_PENDING="1" muestra banner fatal '
                      'persistente')
    bullet_bold_value(doc, 'openStorageDetail()',
                      'Modal con desglose por categoria, ultima '
                      'exportacion, top-20 adjuntos pesados '
                      '(renderLargeAttachmentsTable) y botones de '
                      'accion')
    bullet_bold_value(doc, 'goToSessionFromAttachment(sessionId)',
                      'Cierra modal y abre openSessionModal(sessionId) '
                      'con setTimeout para revisar/borrar adjunto')
    bullet_bold_value(doc, 'snoozeStorageWarning()',
                      'Guarda KEY_SNOOZE_UNTIL = now + 24h para ocultar '
                      'el banner durante 24 horas')
    bullet_bold_value(doc, 'showStorageFatalModal(error)',
                      'Modal bloqueante #storageFatalModal cuando '
                      'localStorage.setItem lanza QuotaExceededError. '
                      'Setea KEY_FATAL_PENDING="1"')
    bullet_bold_value(doc, 'clearFatalFlag()',
                      'Borra KEY_FATAL_PENDING y oculta modal. Llamado '
                      'desde exportData() tras descarga exitosa')
    bullet_bold_value(doc, 'maybeOfferAutoSnapshot()',
                      'Al cargar app (DOMContentLoaded): si level=='
                      '"critical" Y last_export > 7 dias, confirm() '
                      'ofreciendo descarga automatica de JSON')

    h2(doc, '9.6 Salto de fines de semana')

    bullet(doc, 'Gantt: filtra dias con getDay() == 0 o 6')
    bullet(doc, 'Vista Diaria: changeDay() salta Sab/Dom en ambas '
           'direcciones')
    bullet(doc, 'Vista Semanal: solo muestra 5 columnas Lun-Vie')
    bullet(doc, 'NO se saltan festivos (limitacion conocida)')

    # ── SECCION 10: SEGURIDAD ─────────────────────────────────────────
    h1(doc, '10. Seguridad')

    h2(doc, '10.1 Prevencion XSS')

    para(doc,
         'Funcion global escHtml(s) que escapa &, <, >, ", \' a entidades '
         'HTML. Se aplica a TODO dato de usuario antes de interpolarlo '
         'en innerHTML: client.name, client.num, client.status, '
         'client.origin, session.notes.',
         size=10)

    add_code_block(doc, '''function escHtml(s) {
  return String(s == null ? '' : s)
    .replace(/&/g, '&amp;').replace(/</g, '&lt;')
    .replace(/>/g, '&gt;').replace(/"/g, '&quot;')
    .replace(/'/g, '&#39;');
}''')

    para(doc,
         'Para las exportaciones XML (XLSX/DOCX), funciones separadas '
         'escXml() y esc() dentro de cada builder.',
         size=10)

    h2(doc, '10.2 Validacion de importacion JSON')

    bullet(doc, 'Limite de tamano: 10 MB max')
    bullet(doc, 'Extension: debe terminar en .json')
    bullet(doc, 'Esquema: clients y sessions deben ser Arrays, '
           'year debe ser number')
    bullet(doc, 'Sanitizacion campo a campo: cada cliente y sesion se '
           'reconstruye con whitelist de campos, tipos forzados, '
           'strings truncados (max 500/2000), enums validados contra '
           'NORMS y PHASES')

    h2(doc, '10.3 Validacion de localStorage')

    bullet(doc, 'loadData(): JSON.parse en try/catch, validacion '
           'estructural (Array.isArray + typeof year). Fallback '
           'a loadSampleData() si falla')
    bullet(doc, 'saveData(): try/catch para QuotaExceededError. '
           'En caso de fallo llama showStorageFatalModal(e) que abre '
           'modal bloqueante (NO se cierra hasta exportar JSON) y setea '
           'KEY_FATAL_PENDING="1"')
    bullet(doc, 'Claves auxiliares: codanor_last_export_at, '
           'codanor_warning_snooze_until, codanor_save_fatal_pending. '
           'NO se incluyen en el JSON exportado (metadata local pura). '
           'handleImport no debe pisar estas claves')
    bullet(doc, 'updateStorageIndicator() se llama tras CADA saveData '
           'exitoso. Si anyades flujos que mutan appData masivamente '
           'fuera de saveData, llama updateStorageIndicator() al final')

    # ── SECCION 11: TECNICAS CSS ──────────────────────────────────────
    h1(doc, '11. Tecnicas CSS y Layout')

    bullet_bold_value(doc, 'Reset',
                      '*, *::before, *::after { box-sizing: border-box; '
                      'margin: 0; padding: 0 }')
    bullet_bold_value(doc, 'Layout general',
                      'Sidebar fija 280px + main con overflow-y auto')
    bullet_bold_value(doc, 'Header sticky',
                      'position:sticky, top:0, z-index:1000, 64px alto, '
                      'linear-gradient(135deg, primary-dark, primary)')
    bullet_bold_value(doc, 'CSS Grid',
                      'Dashboard KPIs (auto-fit minmax 240px), weekly '
                      '(repeat(5,1fr)), daily (80px 1fr), eco-summary '
                      '(repeat(4,1fr)), form-row (1fr 1fr), checkboxes '
                      '(auto-fill minmax 130px), datos economicos '
                      '(1fr 1fr 1fr)')
    bullet_bold_value(doc, 'Gantt sticky',
                      'Columna cliente: position:sticky left:0 z-index:5. '
                      'Headers: position:sticky top:0 z-index:10/20')
    bullet_bold_value(doc, ':has() selector',
                      'form-checkboxes label:has(input:checked) para '
                      'resaltar tarjetas de checkbox activas')
    bullet_bold_value(doc, 'Badges',
                      '.norm-badge con colores de fondo semitransparentes. '
                      '.phase-badge igual. Generados con CSS class '
                      'matching el nombre de la norma/fase')
    bullet_bold_value(doc, 'Modal',
                      'Overlay fixed z-index:2000, fondo negro 50%. '
                      'Display toggle via .show class (display:none → flex)')
    bullet_bold_value(doc, 'Responsive',
                      '@media (max-width:768px): sidebar oculta, '
                      'grids de 1 columna')
    bullet_bold_value(doc, 'Print',
                      '@media print: oculta header/sidebar, '
                      'quita sombras, anade bordes')
    bullet_bold_value(doc, 'Scrollbar custom',
                      '::-webkit-scrollbar 8px, gray track/thumb')

    # ── SECCION 12: DATOS DE EJEMPLO ──────────────────────────────────
    h1(doc, '12. Datos de Ejemplo (loadSampleData)')

    para(doc,
         'Al primer uso (sin datos en localStorage), la app carga '
         'automaticamente datos de muestra para que el usuario vea '
         'la plataforma en funcionamiento. Estructura:',
         size=10)

    bullet_bold_value(doc, 'Ano', '2025')
    bullet_bold_value(doc, 'Clientes',
                      '~29 en total: 19 activos + 3 cerrados + 7 pendientes')
    bullet_bold_value(doc, 'Sesiones',
                      '~163 sesiones generadas a partir de templates con '
                      'fechas explicitas para cada cliente activo')

    h2(doc, '12.1 Clientes activos de ejemplo')

    styled_table(doc,
                 ['ID', 'Nombre', 'Origen', 'Normativas', 'Dia/Hora'],
                 [
                     ['871', 'V2V Factory', 'CODANOR', 'ISO 27001', 'Mie 09-10'],
                     ['703', 'IBO Engineering', 'CODANOR', 'ISO 9001/14001/27001', '-'],
                     ['779', 'INCOFISA DETECTIVES', 'GOVERTIS', 'ISO 9001/14001/27001', '-'],
                     ['78', 'ADQA Ingenieria', 'CODANOR', 'ISO 9001/ENS', '-'],
                     ['948', 'Ajunt. Caldes Montbui', 'CODANOR', 'RGPD/ENS', '-'],
                     ['769', 'BSM', 'GOVERTIS', 'ENS', '-'],
                     ['598', 'SWHOSTING', 'CODANOR', 'ISO 27001', '-'],
                     ['963', 'DIAVO INVESTMENTS', 'CODANOR', 'RGPD', '-'],
                     ['11', 'CNV', 'CODANOR', 'ISO 9001/14001', '-'],
                     ['845', 'ESADE', 'GOVERTIS', 'ISO 27001/27701', 'Jue 14:30-15:30'],
                     ['875', 'XARXA', 'GOVERTIS', 'ENS', 'Mie 15-16'],
                     ['869', 'AIA', 'CODANOR', 'RGPD/ISO 27001', 'Vie 12-13:30'],
                     ['940', 'SBP', 'CODANOR', 'ENS', 'Mie 15-16'],
                     ['969', 'ARCANGEL MAGGIO', 'CODANOR', 'ISO 9001/14001', '-'],
                     ['953', 'FUND. PUNTU EUS', 'CODANOR', 'ENS', 'Jue 11-12'],
                     ['931', 'FUNDACIO PUNT CAT', 'CODANOR', 'ENS', 'Mar 09:30-11'],
                     ['855', 'ACENS', 'GOVERTIS', 'ISO 9001/14001/27001/TISAX', 'Mar 08:30-09:30'],
                     ['921', 'COGAC', 'CODANOR', 'ENS', 'Mie 16-17'],
                     ['803', 'WKI Automotive', 'CODANOR', 'TISAX', '-'],
                 ],
                 col_widths=[1.2, 4, 2.5, 4.5, 3])

    h2(doc, '12.2 Clientes cerrados (proponer renovacion)')

    styled_table(doc,
                 ['ID', 'Nombre', 'Normativas'],
                 [
                     ['896', 'APDCAT', 'ISO 27001/ENS'],
                     ['746', 'PORT AVENTURA', 'ISO 27001'],
                     ['831', 'TELEFONICA TdE/TECH', 'ENS'],
                 ],
                 col_widths=[2, 5, 5])

    h2(doc, '12.3 Clientes pendientes')

    styled_table(doc,
                 ['ID', 'Nombre', 'Origen', 'Normativas'],
                 [
                     ['923', 'ANTARA ZENITH', 'CODANOR', 'TISAX'],
                     ['967', 'Apen (Genis Margarit)', 'CODANOR', '-'],
                     ['960', 'GEPROM TISAX', 'GOVERTIS', 'TISAX'],
                     ['944', 'NubemSystems / Moeenia', 'CODANOR', '-'],
                     ['966', 'Col.legi Infermeres BCN', 'CODANOR', '-'],
                     ['971', 'DAHER (fuente DNV)', 'CODANOR', '-'],
                     ['972', 'APFUTURA TELECOM', 'CODANOR', 'ISO 27001/ENS'],
                 ],
                 col_widths=[1.5, 5, 2.5, 4])

    # ── SECCION 13: NOTAS FINALES ─────────────────────────────────────
    h1(doc, '13. Notas de Implementacion')

    h2(doc, '13.1 Gotchas que hay que respetar')

    bullet(doc, 'Las funciones crc32/crc32zip del ZIP builder estan '
           'duplicadas (una en buildXLSX, otra en buildDOCX). Si se '
           'refactoriza, extraer a utilidad compartida manteniendo '
           'ambos callers')
    bullet(doc, 'meetingDay usa 1=Lunes...5=Viernes, NO el getDay() '
           'de JavaScript donde 0=Domingo')
    bullet(doc, 'Session.completed se establece solo al guardar, '
           'no se recalcula')
    bullet(doc, 'PHASE_LABELS y NORM_LABELS son la unica fuente de '
           'verdad para nombres de display. Mantener sincronizados '
           'con las clases CSS (.norm-badge.rgpd, .phase-badge.audit-int)')
    bullet(doc, 'El Gantt no salta festivos (solo fines de semana)')
    bullet(doc, 'getElementById("clientCount", clients.length) en '
           'renderClientList tiene un argumento extra que es no-op. '
           'El conteo real se hace en la linea siguiente con textContent')
    bullet(doc, 'S17 - isSessionPreserved(s): manual (!autoGenerated) '
           'OR otra fase (type!=consultoria) OR isSessionProtected '
           '(completed/acta/adjunto/notes/fecha pasada). Solo '
           'auto-generadas de consultoria SIN historico se borran al '
           'regenerar. Dedup universal por (date,startTime,endTime)')
    bullet(doc, 'S19 - window._returnToProjectModalId: flag de '
           'navegacion cross-modal. Setear antes de abrir sessionModal '
           'desde projectModal. closeSessionModal() es el unico punto '
           'de salida del modal sesion (saveSession/deleteSession lo '
           'llaman internamente)')
    bullet(doc, 'S20 - syncCustomDatesFromSessions(projectId): llamar '
           'tras CUALQUIER mutacion de appData.sessions que afecte '
           'projectId/date/startTime/endTime de sesion manual. Solo '
           'aplica si periodificacion==="none". Reemplazo total (limpia '
           'huerfanos). Llamadas obligatorias en saveSession (origen+'
           'destino si projectId cambia), deleteSession (capturar '
           'projectId ANTES del filter), openProjectModal (sanear '
           'legacy)')
    bullet(doc, 'S21 - Filtros sidebar globales: TODA vista que liste '
           'clientes/proyectos/sesiones DEBE cruzar con '
           'getFilteredClients(). Patron: new Set(getFilteredClients()'
           '.map(cv=>cv.id)) y filtrar por allowedClientIds.has(...). '
           'Constante FILTER_GROUPS centraliza los 3 selectores. '
           'applyFilters() llama updateFilterBadges() al final')
    bullet(doc, 'S22 - Storage monitor: 3 claves auxiliares en '
           'localStorage que NO se exportan en JSON (codanor_'
           'last_export_at, codanor_warning_snooze_until, '
           'codanor_save_fatal_pending). handleImport NO debe pisarlas. '
           'updateStorageIndicator() debe llamarse tras CADA mutacion '
           'masiva fuera de saveData. getStorageStats() estima '
           'length*2 (UTF-16 conservador)')

    h2(doc, '13.2 Funciones auxiliares necesarias')

    add_code_block(doc, '''getClient(id)               → busca cliente por id
getProject(id)              → busca proyecto por id
getActiveProject(clientId)  → proyecto activo del cliente (prioridades S2)
getClientForSession(s)      → cliente cuyo proyecto contiene la sesion
formatCurrency(n)           → Intl.NumberFormat es-ES EUR
formatDate(d)               → toLocaleDateString es-ES (completo)
formatDateShort(d)          → DD/MM
formatBytes(b)              → "X B" / "X KB" / "X.XX MB" (S22)
isWeekend(d)                → getDay() == 0 || 6
isSameDay(d1, d2)           → toDateString comparison
getWeekNumber(d)            → ISO 8601 week number
getMondayOfWeek(d)          → Date del lunes de la semana
getSessionsForDate(str)     → filtra y ordena sesiones por fecha
getFilteredClients()        → aplica filtros del sidebar (S21)
refreshAll()                → actualiza ano, sidebar, vista activa
showView(name)              → cambia vista activa
applyFilters()              → re-renderiza + updateFilterBadges (S21)
setFilterGroup(group,bool)  → marca/desmarca grupo (S21)
resetAllFilters()           → restaura defaults (S21)
updateFilterBadges()        → badges n/total + reset button (S21)
isSessionPreserved(s)       → manual OR otra fase OR protegida (S17)
syncCustomDatesFromSessions(projId) → sync customDates (S20)
getStorageStats()           → bytes/percent/level/byCategory (S22)
updateStorageIndicator()    → refresca barra + banner (S22)
openStorageDetail()         → modal de uso detallado (S22)
showStorageFatalModal(err)  → modal bloqueante (S22)
maybeOfferAutoSnapshot()    → confirm() autobackup en DOMContentLoaded
downloadBlob(blob,name)     → crea <a> temporal, click, revoke''')

    h2(doc, '13.3 Estructura del fichero')

    para(doc,
         'Todo en un unico fichero HTML. Organizado con banners de '
         'comentario // ==== por secciones:',
         size=10)

    add_code_block(doc, '''<style>
  VARIABLES CORPORATIVAS → RESET & BASE → HEADER → SIDEBAR →
  FILTER BADGES & QUICK TOGGLE (S21) →
  STORAGE BANNER + INDICATOR (S22) →
  DASHBOARD → KPI CARDS → GANTT → DAILY → WEEKLY → CLIENTS TABLE →
  ECONOMIC → MODAL → FORM → ALERTS → VIEWS → LEGEND →
  PROGRESS BAR → BADGES → TOOLTIPS → RESPONSIVE → PRINT
</style>

<body>
  HEADER (nav + logo + export) →
  STORAGE BANNER (S22, debajo del header) →
  SIDEBAR (filter reset bar + filtros + Todos/Ninguno + badges +
           lista clientes + storage indicator) →
  MAIN (8 vistas) →
  CLIENT MODAL → PROJECT MODAL (con historial + boton "+ Reunion
  extra" S19) → SESSION MODAL →
  STORAGE DETAIL MODAL (S22) → STORAGE FATAL MODAL (S22)
</body>

<script>
  DATA MODEL → PERSISTENCE (saveData/loadData/STORAGE MONITOR S22) →
  EXPORT EXCEL → EXPORT WORD → EXPORT MANUAL → SAMPLE DATA →
  HELPERS (isSessionPreserved S17, syncCustomDates S20,
           getStorageStats S22) →
  VIEWS → SIDEBAR (getFilteredClients S21, setFilterGroup,
                   resetAllFilters, updateFilterBadges) →
  DASHBOARD → GANTT → DAILY → WEEKLY → CLIENTS TABLE →
  ECONOMIC → NORMS VIEW → HISTORY VIEW →
  CLIENT MODAL → PROJECT MODAL (con historial + reunion extra S19) →
  SESSION MODAL → STORAGE MONITOR (updateStorageIndicator,
  openStorageDetail, showStorageFatalModal, maybeOfferAutoSnapshot) →
  ALERT BADGE → REFRESH → INIT
</script>''')

    # ── PIE FINAL ─────────────────────────────────────────────────────
    doc.add_paragraph()
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = p.add_run('━' * 40)
    run.font.color.rgb = ACCENT
    run.font.size = Pt(12)

    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = p.add_run(f'Documento generado el {date.today().strftime("%d/%m/%Y")} '
                    f'por CODANOR Project Tracker')
    run.font.size = Pt(9)
    run.font.color.rgb = GRAY
    run.italic = True

    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = p.add_run('www.codanor.com')
    run.font.size = Pt(9)
    run.font.color.rgb = ACCENT

    # ── Guardar ───────────────────────────────────────────────────────
    doc.save(OUTPUT)
    print(f'Documento generado: {OUTPUT}')


if __name__ == '__main__':
    build()
