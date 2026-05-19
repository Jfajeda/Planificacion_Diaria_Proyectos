# Memory.md - CODANOR Project Tracker

> Ultima actualizacion: 2026-05-14
> Sesion: Sesion 11 - Mejoras masivas: Gantt sort/scroll, selector ano, ficha cliente ampliada, sesion con acta/progreso/adjuntos, economico pendientes, mails multilingues, manual de usuario

---

## 1. Resumen del Proyecto

**Objetivo**: Sustituir el Excel de planificacion diaria y seguimiento de proyectos de CODANOR por una herramienta web automatizada que permita gestionar clientes, sesiones, calendario y control economico de forma mas eficiente.

**Origen**: El usuario (Jaime Fajeda, JAFA S.L. / CODANOR) utilizaba un Excel de ~367 columnas (`Planificacion_Diaria_Seguimiento de _Proyectos.xlsx`) con calendario anual dia a dia, gestion de clientes por normativas, fases de proyecto y control economico.

---

## 2. Decisiones de Diseno

### 2.1 Tecnologia
| Decision | Opcion elegida | Alternativas descartadas | Motivo |
|----------|---------------|-------------------------|--------|
| Stack tecnologico | HTML/JS standalone (fichero unico) | Python+SQLite, SPA con framework | Portabilidad, sin dependencias, apertura inmediata en navegador |
| Persistencia | localStorage + export/import JSON | Base de datos, ficheros CSV | Simplicidad, sin servidor necesario |
| Vistas de calendario | Ambas conmutables (Gantt + Diaria) | Solo semanal, solo diaria | El usuario necesita ambas perspectivas |

### 2.2 Imagen Corporativa
- **Fuente**: https://www.codanor.com
- **Color primario**: `#1a3a5c` (azul oscuro)
- **Color acento**: `#00b4d8` (cyan)
- **Logo**: Icono "C" sobre fondo cyan + texto "CODANOR"
- **Tipografia**: Segoe UI / system fonts (sin dependencias externas)

### 2.3 Modelo de Datos
- Ver estructura completa en `AGENTS.md`, seccion 6
- Clientes con normativas multiples, fases multiples, horario fijo de reunion
- Sesiones individuales con fecha, hora, tipo y estado de completado
- Factor de ajuste 0.5 para calculo de jornadas reales

---

## 3. Estado Actual del Desarrollo

### 3.1 Ficheros del Proyecto
| Fichero | Proposito | Estado |
|---------|-----------|--------|
| `codanor-project-tracker.html` | Aplicacion web principal (standalone) | v2.1 - ~5467 lineas |
| `AGENTS.md` | Contexto de negocio + instrucciones para agentes AI | Actualizado v2.1 |
| `Memory.md` | Memoria persistente del proyecto (este fichero) | Actualizado |
| `CODANOR_Prompt_Especificacion.docx` | Documento Word con prompt completo | Generado (desactualizado respecto a v2) |
| `CODANOR_Manual_Plataforma.docx` | Manual de usuario generado con Python | Generado (tambien exportable desde la app) |
| `generate_prompt_docx.py` | Script Python para regenerar el documento Word | Funcional |
| `generate_manual_docx.py` | Script Python para regenerar el manual de usuario | Funcional |
| `Planificacion_Diaria_Seguimiento de _Proyectos.*` | Excel/CSV/PDF original | Referencia (no modificar) |

### 3.2 Funcionalidades Implementadas (v2.0)

**Modelo de datos v2 - Cliente + Proyectos (1:N):**
- [x] Cliente como entidad permanente (id, num, name, origin, nif, razonSocial, contact, contactName, web, notes)
- [x] Proyecto como ciclo temporal (normativas, fases, reunion, fechas, economico, cierre)
- [x] Sesiones vinculadas al proyecto (projectId, no clientId)
- [x] Migracion automatica v1 → v2 al cargar datos antiguos

**8 Vistas:**
- [x] **Dashboard**: KPIs (clientes activos, sesiones mes, vendido, jornadas previstas/realizadas), alertas solapamiento, proximas actividades, resumen normativas (excluye cerrados)
- [x] **Gantt Anual**: Calendario con mini barra progreso, filtro por mes, zoom, celdas clicables, **selector de ordenacion** (Num/A-Z), **auto-scroll al dia actual**
- [x] **Vista Diaria**: Franjas 7h-19h, eventos posicionados, navegacion con salto de fines de semana
- [x] **Vista Semanal**: 5 columnas L-V, norm-badges, boton "+ Sesion" por dia
- [x] **Clientes**: Tabla con 12 columnas, **headers clicables Num./Cliente para ordenar asc/desc**, acciones (Editar/+Sesion)
- [x] **Economico**: 6 KPIs en 2 filas (Jorn. Previstas/Realizadas/Pendientes + Coste Real/Total Vendido/Pendiente Facturar), coste pendiente como subtexto, excluye cerrados de totales
- [x] **Normas**: Cards por normativa (excluye cerrados) + tabla desplegable por norma (excluye cerrados)
- [x] **Historico**: Tabla de todos los proyectos filtrable por ano y estado, con jornadas realizadas y cierre

**Modales:**
- [x] **Modal Cliente**: Datos permanentes ampliados:
  - Fila 1: Num, Origen, Fecha de Alta
  - Fila 2: Nombre Preceptor, Email Preceptor (con Copiar)
  - Fila 3: Nombre del Cliente + Logo (.png con preview, adjuntar/descargar/copiar/eliminar)
  - Fila 4: NIF, Razon Social
  - Fila 5: Direccion, Codigo Postal, Poblacion, Provincia
  - Fila 6: Email (con Copiar), Nombre y apellido contacto
  - Bloque dinamico: Otras Personas de Interes (nombre+email+puesto, + Anadir / × Eliminar)
  - Fila 7: Web, Notas generales
  - Seccion "Datos de Administracion y Facturacion": Idioma (ES/CA/EN/FR), Nombre Admin, Email Admin (con Copiar)
  - Colapsable "Comunicacion con el Cliente": Mail Comunicacion, Mail Propuesta, Mail Facturas, Mail Conciliacion (todos con Copiar). Plantillas multilingues (4 idiomas) vinculadas al campo Idioma via `MAIL_TEMPLATES` + `onIdiomaChange()`
  - Timeline de proyectos con texto guia + apertura automatica del proyecto al crear cliente nuevo
- [x] **Modal Proyecto**: Normativas, reunion habitual, periodificacion, fechas arbitrarias, fases, fechas, datos economicos con resumen calculado en tiempo real (coste proyecto ×0.5, jornadas realizadas, margen), cierre con motivo, auto-renovacion
- [x] **Modal Sesion**: Cliente/Proyecto, tipo, fecha, horario, jornada realizada (step 0.25), notas, **linea de progreso** ("Progreso: X/Y jornadas (Z%) — Pendientes: W"), colapsable **"Acta de la Reunion"** (textarea + Descargar .txt / Cargar .txt + **Fichero adjunto** .docx/.pdf/.txt con adjuntar/descargar/eliminar en base64)

**Generacion de sesiones:**
- [x] **Periodificacion**: Semanal / Cada 2 semanas / Cada 3 semanas / Mensual. Boton "Generar sesiones periodicas" con confirm y preview
- [x] **Fechas arbitrarias**: Lista de fechas con horario individual. Boton "Generar sesiones para N fechas"
- [x] **autoGenerated flag**: Distingue sesiones generadas de manuales. Solo las auto-generadas de consultoria se eliminan al regenerar

**Ciclo de vida del proyecto:**
- [x] **Cierre**: closeDate + closeReason (completado/cancelado/renovado)
- [x] **Renovacion**: Hereda norms, meetingDay/Start/End, costJornada, periodificacion. Crea proyecto year+1
- [x] **Auto-renovar**: Checkbox al cerrar como "renovado" crea proyecto nuevo automaticamente

**Normativas (8):** RGPD-LOPD, ISO 9001, ISO 14001, ISO 27001, ISO 27701, ENS, TISAX, NIS2

**Exportaciones:**
- [x] JSON (datos completos)
- [x] Excel (.xlsx, 4 hojas con jornadas previstas/realizadas y coste real, totales excluyen cerrados)
- [x] Word (.docx, 7 secciones con colores corporativos)
- [x] Manual de Usuario (.docx, 11 capitulos, generado desde la app via `buildManualDOCX()` o desde Python via `generate_manual_docx.py`)

**Selector de ano:**
- [x] Header: selector interactivo que muestra los anos de todos los proyectos existentes
- [x] `changeYear()` actualiza `appData.year`, guarda y refresca todo
- [x] `getActiveProject()` prioriza proyecto del ano seleccionado

**Seguridad:**
- [x] `escHtml()` en todas las interpolaciones innerHTML
- [x] Import JSON con validacion de esquema, sanitizacion campo a campo, limite tamano 10MB
- [x] `loadData()` con validacion estructural + migracion automatica
- [x] `saveData()` con try/catch para QuotaExceeded

---

## 4. Problemas Conocidos y Limitaciones

1. ~~**Generacion automatica de recurrencias**~~: RESUELTO (periodificacion + fechas arbitrarias)
2. **Festivos**: No hay calendario de festivos integrado (nacionales ni Catalunya). Solo se saltan fines de semana.
3. **Vista Gantt en dispositivos moviles**: La tabla horizontal es dificil de navegar en pantallas pequenas.
4. ~~**Calculo de jornadas automatico**~~: PARCIALMENTE RESUELTO (jornadaRealizada por sesion + getJornadasRealizadas). Las jornadas previstas siguen siendo manuales.
5. **Sin historial de cambios**: No hay log de auditorias ni registro de modificaciones.
6. **Exportacion Word desactualizada**: El export Word no refleja el modelo v2 (sigue leyendo del flat view, no muestra datos de proyecto separados).
7. **Prompt DOCX desactualizado**: El fichero `CODANOR_Prompt_Especificacion.docx` refleja la v1 y necesita regenerarse.

---

## 5. Backlog / Proximos Pasos

### Completado
- [x] ~~Generador de sesiones recurrentes~~ (periodificacion semanal/quincenal/triweekly/mensual + fechas arbitrarias)
- [x] ~~Control de jornadas realizadas~~ (jornadaRealizada por sesion, avance en Gantt/Economic/Timeline)
- [x] ~~Exportacion a Excel~~ (4 hojas con estilos corporativos)
- [x] ~~Exportacion a Word~~ (7 secciones con colores CODANOR)
- [x] ~~Modelo Cliente + Proyectos (1:N)~~ (cierre, renovacion, historico)
- [x] ~~Vista Normas~~ (cards + tabla desplegable por normativa)
- [x] ~~Vista Historico~~ (todos los proyectos filtrable por ano/estado)
- [x] ~~Auditoria de seguridad~~ (XSS, import, localStorage)

### Prioridad Alta
- [ ] Calendario de festivos de Catalunya/Espana
- [ ] Regenerar `CODANOR_Prompt_Especificacion.docx` con modelo v2
- [ ] Mejorar responsive para tablet

### Prioridad Media
- [ ] Exportacion a PDF (resumen mensual/trimestral)
- [ ] Vista de carga de trabajo (heatmap semanal: cuantas horas por dia)
- [ ] Drag & drop para mover sesiones en el calendario diario
- [ ] Campo "entrega" en sesiones (primera entrega, segunda entrega, etc.)
- [ ] Filtro por fase activa en el Gantt
- [ ] Actualizar export Word para reflejar modelo v2 (proyectos separados)

### Prioridad Baja
- [ ] Sincronizacion con Google Calendar (requiere servidor)
- [ ] Multi-usuario con roles (requiere backend)
- [ ] Modo oscuro
- [ ] Notificaciones por email (requiere servidor)
- [ ] Integracion con plataforma Sandas GRC (Telefonica)

---

## 6. Historial de Sesiones de Trabajo

### 2026-04-28 - Sesion 1: Creacion Inicial
- **Contexto**: El usuario proporciona el Excel de planificacion y solicita una herramienta automatizada
- **Acciones realizadas**:
  1. Analisis del CSV/PDF de planificacion (estructura, clientes, normativas, economia)
  2. Consulta de la web codanor.com para imagen corporativa
  3. Elaboracion de propuesta con opciones tecnologicas
  4. Desarrollo del prototipo `codanor-project-tracker.html` con:
     - 6 vistas: Dashboard, Gantt, Diaria, Semanal, Clientes, Economico
     - Datos de ejemplo precargados (~28 clientes, ~150 sesiones)
     - Imagen corporativa CODANOR aplicada
  5. Creacion de `AGENTS.md` (contexto de negocio + instrucciones AI)
  6. Creacion de `Memory.md` (este fichero)
- **Decisiones clave**:
  - App HTML standalone (sin servidor, portable)
  - Ambas vistas conmutables (Gantt + diaria)
  - localStorage como persistencia principal + JSON export/import

### 2026-04-28 - Sesion 2: Exportacion Excel y Word
- **Contexto**: El usuario solicita funcionalidad de exportacion a Excel y Word
- **Acciones realizadas**:
  1. Implementacion de exportacion Excel (.xlsx) con generador OpenXML puro en JS (sin librerias externas):
     - Hoja 1: Clientes (datos completos, normativas, economico, totales)
     - Hoja 2: Sesiones (detalle cronologico de todas las sesiones)
     - Hoja 3: Resumen Mensual (desglose por tipo de sesion por mes)
     - Hoja 4: Planificacion Semanal (mini-Gantt textual S1-S52)
     - Estilos: cabeceras con fondo azul oscuro CODANOR, titulo con fondo cyan
  2. Implementacion de exportacion Word (.docx) con generador OpenXML puro en JS:
     - Seccion 1: Resumen Ejecutivo (KPIs globales)
     - Seccion 2: Distribucion por Normativa (tabla)
     - Seccion 3: Clientes Activos (tabla completa)
     - Seccion 4: Clientes Pendientes de Asignar (tabla)
     - Seccion 5: Clientes Cerrados (tabla)
     - Seccion 6: Detalle Economico (tabla con totales)
     - Seccion 7: Resumen Mensual de Sesiones (tabla 12 meses)
     - Colores corporativos CODANOR en cabeceras y titulo
  3. Menu dropdown de exportacion (JSON / Excel / Word)
  4. Actualizacion de Memory.md
- **Notas tecnicas**:
  - Ambos formatos (.xlsx y .docx) se generan 100% en el navegador sin librerias externas
  - Se usa un generador ZIP minimo en JavaScript para crear los paquetes OpenXML
  - Los ficheros se descargan directamente desde el navegador

### 2026-04-28 - Sesion 3: Mejora estetica del modal de cliente
- **Contexto**: El usuario reporta que los checkboxes de normativas y fases estan mal alineados, con texto superpuesto, y la seccion economica tiene un layout inconsistente
- **Acciones realizadas**:
  1. Checkboxes de normativas: de flex-wrap basico a grid con tarjetas estilizadas (borde, padding, hover, estado checked resaltado con accent), con indicador de color por normativa (barra lateral coloreada)
  2. Checkboxes de fases: mismo tratamiento card-style con indicador de color por tipo de servicio
  3. Separadores de seccion: sustituido HR+H3 inline por componente `.form-section-divider` con linea decorativa (Reunion Habitual, Fases del Proyecto, Fechas y Planificacion, Datos Economicos)
  4. Datos economicos: de 2 campos en fila + 1 suelto a grid de 3 columnas (Jornadas, Vendido, Coste/jornada alineados)
  5. Modal header: fondo degradado con colores corporativos (primary -> primary-light), titulo en blanco, boton cerrar con hover
  6. Modal footer: fondo sutil var(--bg), border-radius en esquinas inferiores
  7. Checkboxes nativos: tamano uniforme 16px, accent-color cyan, flex-shrink:0 para alineacion consistente
- **CSS nuevo anadido**: `.form-section-divider`, `.norm-indicator`, `.phase-indicator`, `:has(input:checked)` para checkboxes activos
- **Actualizacion de Memory.md**

### 2026-04-28 - Sesion 4: Auditoria de seguridad y correcciones
- **Contexto**: El usuario solicita una revision de seguridad de la aplicacion
- **Auditoria realizada**:
  - XSS / inyeccion DOM: 8 vulnerabilidades HIGH, 1 MEDIUM, 3 LOW
  - eval / Function constructor: Limpio (0 hallazgos)
  - JSON Import: Sin validacion de esquema (HIGH)
  - localStorage: Sin validacion estructural post-parse (MEDIUM), sin manejo de QuotaExceeded (LOW)
  - File handling: Sin limite de tamano ni validacion MIME (LOW)
  - URL handling: Limpio (solo Blob URLs)
  - Prototype pollution: Bajo riesgo (JSON.parse es seguro)
- **Correcciones aplicadas**:
  1. **`escHtml()`**: Nueva funcion global para escapar HTML. Aplicada a todos los puntos de interpolacion de datos de usuario en innerHTML (~15 ubicaciones): `c.name`, `c.num`, `c.origin`, `c.status`, `s.notes` en renderClientList, renderDashboard (alertas, actividades), renderGantt, renderDaily, renderWeekly, renderClientsTable, renderEconomic, openSessionModal (dropdown)
  2. **`handleImport()` reforzada**:
     - Limite de tamano de archivo: 10 MB
     - Validacion de extension .json
     - Validacion de esquema: `Array.isArray(clients)`, `Array.isArray(sessions)`, `typeof year === 'number'`
     - Sanitizacion campo por campo: tipos validados, strings truncados (maxStr=500/2000), enums validados contra NORMS/PHASES, numericos validados
     - Solo se admiten propiedades conocidas (whitelist implícita via reconstruccion de objetos)
  3. **`loadData()` reforzada**: Validacion estructural post-parse (`Array.isArray` + `typeof year`)
  4. **`saveData()` reforzada**: try/catch para QuotaExceededError con alerta al usuario
  5. **`const PHASES`**: Nueva constante global para validar fases en imports
- **Hallazgos positivos (sin problemas)**:
  - Zero uso de eval/Function/setTimeout(string)
  - JSON.parse en loadData envuelto en try/catch con fallback
  - accept=".json" en el input file
  - URLs solo via Blob, revocadas tras uso
  - Exportaciones XLSX/DOCX ya usaban escXml()/esc() para XML
- **Nota**: La app se sirve como fichero local (file://), por lo que CSP headers no aplican. El riesgo principal era XSS via datos de usuario persistidos en localStorage o importados via JSON, que ahora esta mitigado.

### 2026-04-29 - Sesion 5: Documento Word con Prompt de Especificacion
- **Contexto**: El usuario solicita un documento Word con imagen corporativa CODANOR que contenga el prompt completo y detallado que un agente AI necesitaria para reproducir la plataforma desde cero
- **Acciones realizadas**:
  1. Catalogo exhaustivo de todas las funcionalidades de la app (~3080 lineas de codigo auditadas)
  2. Script Python `generate_prompt_docx.py` con python-docx que genera el documento
  3. Documento `CODANOR_Prompt_Especificacion.docx` (53 KB) con:
     - **Portada**: Logo textual CODANOR (cyan), titulo, subtitulo, fecha, URL
     - **Indice**: Campo TOC automatico (actualizable en Word/LibreOffice)
     - **Cabecera**: "CODANOR · Prompt de Especificacion · Project Tracker" con linea cyan
     - **Pie de pagina**: "CODANOR / JAFA, S.L. · Barcelona · www.codanor.com · Pagina N"
     - **13 secciones**: Contexto y Objetivo, Requisitos Tecnicos, Modelo de Datos, Vistas (6 sub-secciones), Modales, Sidebar y Filtros, Header, Exportaciones, Logica de Negocio, Seguridad, Tecnicas CSS, Datos de Ejemplo, Notas de Implementacion
     - Tablas corporativas (cabecera primary #1a3a5c, texto blanco, filas alternas)
     - Bloques de codigo con fondo gris
     - Bullets con label:valor (label en negrita)
  4. Actualizacion de Memory.md
- **Ficheros nuevos**:
  - `CODANOR_Prompt_Especificacion.docx` - Documento final
  - `generate_prompt_docx.py` - Script generador (reutilizable)

### 2026-04-29 - Sesion 6: Refactor modelo Cliente + Proyectos (1:N) con historico
- **Contexto**: El usuario necesita seguimiento repetitivo de clientes que renuevan proyectos cada ano. El modelo monolitico (1 cliente = 1 proyecto) no permite historico ni trazabilidad
- **Decisiones tomadas** (confirmadas por el usuario):
  - Refactor completo: separar Cliente (entidad permanente) de Proyecto (ciclo temporal)
  - Herencia en renovacion: norms + meetingDay/Start/End + costJornada
  - Visualizacion: timeline en modal de cliente + vista global Historico
- **Cambios estructurales**:
  1. **Nuevo modelo de datos v2**: `appData = {version, year, clients[], projects[], sessions[], nextClientId, nextProjectId}`
  2. **Cliente simplificado**: solo {id, num, name, origin, contact, notes}
  3. **Proyecto (nuevo)**: {id, clientId, year, status, norms, phases, meetingDay/Start/End, startDate, endDate, **closeDate**, **closeReason**, jornadas, costJornada, vendido, notes}
  4. **Sesion**: `clientId` → `projectId`
  5. **Migracion automatica v1→v2**: `migrateV1toV2()` detecta datos antiguos y crea un proyecto por cada cliente, remapeando sesiones
- **Nuevas funciones**:
  - `getProject()`, `getProjectsForClient()`, `getActiveProject()`, `getClientForProject()`, `getClientForSession()`
  - `getClientProjectViews()` - fusiona cliente + proyecto activo para compatibilidad con vistas existentes
  - `closeProject()` - establece status=closed + closeDate + closeReason
  - `renewProject()` - cierra proyecto actual como "renovado" y crea uno nuevo para year+1 heredando norms, meetingDay, costJornada
  - `getSessionsForProject()` - filtra sesiones por projectId
- **Modal de Cliente refactorizado**: Solo datos permanentes (num, nombre, origen, contacto, notas). Timeline de proyectos con cards clicables (ano, status, normativas, vendido, sesiones)
- **Modal de Proyecto (nuevo)**: Formulario completo con todas las secciones (normativas, reunion, fases, fechas, economico). Seccion de cierre condicional (closeDate + closeReason + checkbox auto-renovar). Botones: Cancelar, Eliminar, Renovar, Guardar
- **Modal de Sesion actualizado**: Dropdown ahora muestra "ClientName (year)" con projectId como value
- **Vista Historico (nueva)**: 7a vista con tabla de todos los proyectos. Filtros por ano y estado. Columnas: Ano, Cliente, Estado, Normativas, Jornadas, Vendido, Margen, Cierre, Motivo, Sesiones. Fila TOTAL
- **Todas las vistas adaptadas**: Dashboard, Gantt, Daily, Weekly, Clients, Economic ahora usan `getClientProjectViews()` y `getClientForSession()` en vez de leer campos de proyecto directamente del cliente
- **Exportaciones adaptadas**: Excel y Word usan `getClientProjectViews()` y `getClientForSession()`
- **Import JSON**: Acepta tanto formato v1 (migra automaticamente) como formato v2 (sanitiza)
- **Sample data reescrito**: Usa `addCP()` helper para crear cliente + proyecto + retornar projectId para sesiones
- **Estadisticas del refactor**: De ~3080 a ~3626 lineas (+546). 79 funciones (antes ~55). Estructura HTML/JS balanceada (divs, llaves, parentesis)
- **Constantes nuevas**: `CLOSE_REASONS`, `DATA_VERSION`, `PHASES` (ya existia de sesion anterior)

### 2026-04-29 - Sesion 7: Campo jornadaRealizada para control de avance de jornadas
- **Contexto**: El usuario necesita registrar las jornadas efectivamente realizadas en cada sesion para llevar control del avance real del proyecto vs jornadas previstas
- **Campo nuevo**: `session.jornadaRealizada` (number, default 0.5, step 0.25, max 8)
- **Helper nuevo**: `getJornadasRealizadas(projectId)` - suma jornadaRealizada de sesiones completadas
- **Cambios en vistas**:
  1. **Modal Sesion**: Nuevo input "Jornada realizada" (number, step 0.25, default 0.5)
  2. **Gantt Anual**: Mini barra de progreso bajo el nombre del cliente en la columna sticky (realizadas/previstas con %). Colores: >75% verde, >40% naranja, resto cyan
  3. **Dashboard KPI**: Card "Jornadas Previstas" ahora muestra subtexto "X.X realizadas (N%)"
  4. **Clients table**: Nueva columna "Realizadas" entre Jornadas y Coste
  5. **Economic view**: Refactorizado completo:
     - Nuevas columnas: Jorn. Previstas, Jorn. Realizadas, Coste Previsto, Coste Real
     - Barra de progreso ahora basada en jornadas realizadas vs previstas (no en sesiones completadas)
     - Summary cards: Jornadas Previstas, Jornadas Realizadas, Coste Real, Total Vendido
  6. **Project timeline (modal cliente)**: Barra de progreso de jornadas + texto "X.X/N jorn. (N%)"
  7. **Vista Historico**: Nueva columna "Jorn. Real." con totales
  8. **Export Excel**:
     - Sheet 1 (Clientes): Columnas renombradas a "Jornadas Prev." / "Jornadas Real." + nueva columna "Coste Real"
     - Sheet 2 (Sesiones): Nueva columna "Jornada Real." (valor por sesion)
- **Migracion**: Sesiones existentes sin jornadaRealizada reciben 0.5 por defecto (v1→v2 y datos antiguos)
- **Import validation**: jornadaRealizada sanitizado (number, clamped 0-8, default 0.5)
- **Sample data**: Sesiones generadas con jornadaRealizada: 0.5
- **Bug corregido**: `clientSessions.length` en economic view → `projSessions.length` (variable renombrada en sesion anterior no actualizada)
- **Estadisticas**: ~3670 lineas (antes 3626, +44)

### 2026-04-29 - Sesion 8: Periodificacion automatica de reuniones + Resumen economico en proyecto
- **Contexto**: El usuario necesita generar sesiones periodicas de consultoria automaticamente segun la frecuencia de reunion del proyecto, y ver un resumen economico calculado en tiempo real en el modal de proyecto
- **Campos nuevos**:
  - `project.periodificacion`: 'none' | 'weekly' | 'biweekly' | 'triweekly' | 'monthly'
  - `session.autoGenerated`: boolean (distingue sesiones auto-generadas de manuales)
- **Constantes nuevas**: `PERIOD_OPTIONS`, `PERIOD_LABELS`, `PERIOD_WEEKS`
- **Modal Proyecto - Periodificacion**:
  - Select "Periodificacion de reuniones" (5 opciones: Sin periodificar, Semanal, Cada 2 semanas, Cada 3 semanas, Mensual)
  - Boton "Generar sesiones periodicas" (visible solo si: periodificacion != none AND meetingDay > 0 AND startDate AND endDate AND modo edicion)
  - Visibilidad del boton se actualiza dinamicamente con onchange en los 4 campos
  - Al pulsar: confirm() con preview (N sesiones, frecuencia, dia, horario, rango de fechas)
  - Logica: elimina sesiones existentes con autoGenerated=true y type=consultoria, luego genera nuevas
- **Modal Proyecto - Resumen Economico calculado**:
  - Panel con 3 indicadores bajo los campos editables: Total Proyecto (jornadas × coste), Jornadas Realizadas (X.X / N + % avance), Margen (% verde/rojo + diferencia EUR)
  - Se actualiza en tiempo real con oninput en jornadas, vendido y coste/jornada
  - Funcion `updateProjEcoSummary()` llamada al abrir modal y en cada cambio
- **Funciones nuevas**:
  - `generatePeriodicSessionsFromModal()` - lee el formulario, valida, confirm, elimina auto-generadas, genera nuevas
  - `calcPeriodicDates(meetingDay, weekInterval, startDate, endDate)` - calcula array de fechas
  - `updateProjEcoSummary()` - actualiza panel resumen economico en tiempo real
- **Session modal**: Titulo cambia a "Editar Sesion (auto-generada)" si session.autoGenerated=true
- **renewProject**: Hereda periodificacion del proyecto anterior
- **Import/Migration**: Nuevos campos sanitizados (periodificacion validada contra PERIOD_OPTIONS, autoGenerated como boolean)
- **Sample data**: addCP acepta periodificacion, sesiones con autoGenerated:false
- **Estadisticas**: ~3852 lineas (antes 3670, +182)

### 2026-04-29 - Sesion 9: Fechas arbitrarias de sesion con horario individual
- **Contexto**: Para clientes sin patron regular de reuniones (minoria), permitir anadir fechas concretas con horario individual y generar sesiones a partir de ellas
- **Campo nuevo**: `project.customDates` - array de `{date:'YYYY-MM-DD', startTime:'HH:MM', endTime:'HH:MM'}`
- **UI en Modal Proyecto**:
  - Bloque visible solo cuando `periodificacion = 'none'` (alternativo al generador periodico)
  - Input date + 2 inputs time (pre-rellenados con meetingStart/End del proyecto) + boton "+ Anadir"
  - Lista visual de fechas anadidas (ordenada cronologicamente) con dia de la semana, horario, boton eliminar [×]
  - Boton "Generar sesiones para N fechas" (mismo flujo que periodico: confirm → elimina auto-generadas → crea nuevas)
  - Max-height 150px con scroll para listas largas
- **Funciones nuevas**:
  - `addCustomDate()` - valida duplicados, anade a array temporal, re-renderiza lista
  - `removeCustomDate(idx)` - elimina del array temporal, re-renderiza
  - `renderCustomDatesList()` - renderiza la lista visual + controla visibilidad del boton generar
  - `generateCustomDateSessions()` - confirm, saveProject, elimina auto-generadas, genera sesiones con horario individual
- **Persistencia**: customDates se guarda en el proyecto al pulsar "Guardar" (via `saveProject`)
- **Logica**:
  - Las sesiones generadas tienen `autoGenerated:true`, `type:'consultoria'`, `jornadaRealizada:0.5`
  - Al regenerar, solo se eliminan las de `autoGenerated && consultoria` (las manuales o de otro tipo no se tocan)
  - `renewProject` NO hereda customDates (las fechas son especificas del ciclo)
- **Import validation**: customDates sanitizado (array de objetos con date/startTime/endTime, max 100 entradas)
- **Migration v1→v2**: Default `customDates: []`
- **Estadisticas**: ~3978 lineas (antes 3852, +126)

### 2026-04-29 - Sesion 10: Vista Normas + Campos optativos cliente + NIS2 + Fix margen + Docs
- **Contexto**: El usuario solicita: (1) nueva vista "Normas" para ver distribucion de proyectos por normativa, (2) campos optativos en ficha cliente, (3) normativa NIS2, (4) correccion del calculo de margen, (5) actualizacion de AGENTS.md y Memory.md
- **Vista Normas (nueva - 8a vista)**:
  - Boton "Normas" en la barra de navegacion entre Economico e Historico
  - Cards en grid responsivo (auto-fill minmax 200px) por normativa, ordenadas por numero de proyectos desc
  - Cada card muestra: badge normativa con color, numero de proyectos (activos), jornadas totales, vendido total, margen medio
  - Al hacer clic en una card: se despliega tabla detalle debajo con todos los proyectos de esa normativa (Ano, Cliente, Estado, Jorn. Prev., Jorn. Real., Vendido, Margen + fila TOTAL)
  - Toggle: clic de nuevo colapsa la tabla. Boton × para cerrar
  - Incluye todos los proyectos de todos los anos (vision historica completa)
  - CSS nuevo: `.norm-card`, `.norm-detail`, `.norm-detail-header`
  - Funciones: `renderNormsView()`, `toggleNormDetail(norm)`
- **Normativa NIS2 anadida**:
  - Color: `#1abc9c` (turquesa)
  - CSS: `--color-nis2`, `.norm-badge.nis2`, `.norm-indicator[data-norm="nis2"]`
  - JS: `NORMS` array + `NORM_LABELS` + checkbox en sidebar + modal proyecto + openProjectModal/saveProject
- **Campos optativos en ficha cliente**:
  - Nuevos campos (todos opcionales): `nif`, `razonSocial`, `contactName`, `web`
  - "Persona de contacto" renombrado a "Email"
  - Layout: 3 filas de 2 columnas (NIF+Razon Social / Email+Nombre contacto / Web+Notas)
  - Model, migration, import validation actualizados
- **Fix calculo margen en Modal Proyecto**:
  - Error: `totalProyecto = jornadas * costJornada` (sin factor 0.5)
  - Correccion: `costeProyecto = jornadas * 0.5 * costJornada`
  - Etiqueta cambiada a "Coste Proyecto" con subtexto "Jornadas × 0.5 × Coste"
- **AGENTS.md actualizado**:
  - Seccion 6: Modelo de datos v2 completo (clients simplificados, projects con periodificacion/customDates/closeDate, sessions con projectId/jornadaRealizada/autoGenerated)
  - Seccion 7: Ficheros actualizados (~4200 lineas), code sections, gotchas nuevos (getClientProjectViews, periodificacion vs customDates, updateProjEcoSummary factor 0.5, _customDatesTemp, autoGenerated)
- **Memory.md actualizado**:
  - Seccion 3: Estado actual reescrito con todas las funcionalidades v2
  - Seccion 4: Problemas conocidos actualizados (resueltos marcados, nuevos anadidos)
  - Seccion 5: Backlog reescrito (completados vs pendientes)
- **Estadisticas**: ~4184 lineas (antes 3985, +199)

### 2026-05-14 - Sesion 11: Mejoras masivas de funcionalidad y usabilidad
- **Contexto**: Sesion extensa con multiples mejoras en todas las areas de la plataforma
- **Cambios realizados**:

  **Limpieza:**
  1. Eliminado `codanor-project-tracker.v1.html` (backup obsoleto v1). Referencias eliminadas de AGENTS.md y Memory.md.

  **Gantt Anual:**
  2. Selector de ordenacion (Num. / A-Z) en la toolbar del Gantt
  3. Auto-scroll al dia actual al abrir el Gantt (solo en vista "Todo el ano")

  **Selector de ano (header):**
  4. Badge estatico "2025" convertido en `<select>` interactivo con todos los anos de los proyectos
  5. `changeYear()` + `updateYearSelector()` — cambia `appData.year`, guarda y refresca todo
  6. `getActiveProject()` mejorada: prioriza proyecto activo del ano seleccionado

  **Vista Economica:**
  7. Totales (KPIs + fila TOTAL) excluyen proyectos cerrados
  8. Excel export: fila TOTALES excluye cerrados
  9. Tres nuevos KPIs: Jornadas Pendientes (con subtexto "Coste pdte"), Pendiente Facturar. Grid cambiado de 4 a 3 columnas (6 tarjetas en 2 filas)

  **Vista Normas:**
  10. Excluye proyectos cerrados tanto en tarjetas como en panel de detalle

  **Tabla de Clientes:**
  11. Headers "Num." y "Cliente" clicables para ordenar asc/desc con flecha indicadora

  **Modal Cliente — Nuevos campos:**
  12. Preceptor (nombre + email con Copiar)
  13. Fecha de Alta (campo date)
  14. Logo del cliente (.png, base64, max 200KB, preview 120x60, adjuntar/descargar/copiar imagen/eliminar)
  15. Domicilio Social (Direccion + Codigo Postal + Poblacion + Provincia en 1 fila)
  16. Otras Personas de Interes (bloque dinamico con nombre+email+puesto, + Anadir / × Eliminar, patron identico a customDates)
  17. Seccion "Datos de Administracion y Facturacion": Idioma ampliado a 4 opciones (ESPANOL/CATALA/ENGLISH/FRANCAIS)
  18. Nuevo campo "Mail Envio Propuesta" en colapsable "Comunicacion con el Cliente"
  19. `MAIL_TEMPLATES` — Objeto con 4 idiomas × 3 textos plantilla (propuesta/facturas/conciliacion)
  20. `onIdiomaChange()` — Al cambiar idioma, recarga plantillas si no fueron editadas manualmente (deteccion por primera linea)
  21. Colapsable "Comunicacion con el Cliente" con `<details>` para reducir scroll
  22. `copyToClipboard()` con feedback visual "Copiado!" en verde durante 2s
  23. Apertura automatica del Modal Proyecto tras crear un nuevo cliente
  24. Texto guia en Timeline de Proyectos

  **Modal Cliente — Mensaje duplicado mejorado:**
  25. Alerta de numero duplicado ahora muestra estado del cliente conflictivo y sugiere activar filtro "Cerrados"

  **Modal Sesion — Mejoras:**
  26. Linea informativa de progreso del proyecto: "Progreso: X/Y jornadas (Z%) — Pendientes: W". Se recalcula al cambiar proyecto
  27. Colapsable "Acta de la Reunion": textarea (texto plano) + Descargar .txt / Cargar .txt
  28. Fichero adjunto en la sesion (.docx/.pdf/.txt/.xlsx/.odt/.doc, max 500KB, base64): adjuntar/descargar/eliminar. Un fichero por sesion

  **Sidebar:**
  29. Selector de ordenacion de clientes (Num / A-Z)

  **Manual de Usuario:**
  30. `generate_manual_docx.py` — Script Python que genera `CODANOR_Manual_Plataforma.docx` (11 capitulos, formato corporativo, portada, cabecera/pie, indice TOC, cajas de consejo/aviso)
  31. Boton "Manual de Usuario (.docx)" en menu Exportar — genera el mismo manual directamente desde el navegador via `buildManualDOCX()` (~590 lineas de OpenXML puro)

- **Campos nuevos en el modelo del cliente**:
  `preceptorName`, `preceptorEmail`, `fechaAlta`, `direccion`, `codigoPostal`, `poblacion`, `provincia`, `otrasPersonas` (array de {nombre,email,puesto}), `logoFileName`, `logoData`, `logoSize`, `mailPropuesta`

- **Campos nuevos en el modelo de sesion**:
  `acta` (texto plano), `actaFileName`, `actaFileData`, `actaFileSize` (fichero adjunto base64)

- **Constantes nuevas**: `MAIL_TEMPLATES` (4 idiomas × 3 textos), `MAIL_FACTURAS_DEFAULT` y `MAIL_CONCILIACION_DEFAULT` (aliases backward-compatible)

- **Funciones nuevas**:
  `changeYear()`, `updateYearSelector()`, `onIdiomaChange()`, `copyToClipboard()`, `addOtraPersona()`, `removeOtraPersona()`, `renderOtrasPersonasList()`, `attachLogo()`, `downloadLogo()`, `copyLogo()`, `removeLogo()`, `renderLogoInfo()`, `updateSessionProgressInfo()`, `downloadActa()`, `loadActaFile()`, `attachActaFile()`, `downloadActaFile()`, `removeActaFile()`, `renderActaFileInfo()`, `sortClientsTable()`, `exportManual()`, `buildManualDOCX()`

- **Variables temporales nuevas**: `window._otrasPersonasTemp`, `_logoFileName/_logoData/_logoSize`, `_actaFileName/_actaFileData/_actaFileSize`, `clientsTableSortField/clientsTableSortDir`

- **Estadisticas**: ~5467 lineas (antes 4184, +1283)
