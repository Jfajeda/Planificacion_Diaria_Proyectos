# AGENTS.md - CODANOR Project Tracker

## 1. Contexto del Negocio

**CODANOR** (marca comercial de JAFA, S.L.) es una consultoria organizativa y legal con sede en Barcelona, especializada en la implantacion, mantenimiento y auditoria de sistemas de gestion basados en normativas voluntarias (ISO) y normativas legales.

- **Web**: https://www.codanor.com
- **Entidad legal**: JAFA, S.L.
- **Canales de captacion**: Directo (CODANOR) y a traves de GOVERTIS (partner)

---

## 2. Normativas y Cuerpos Normativos

### Normas Voluntarias (ISO)
| Codigo | Normativa | Ambito |
|--------|-----------|--------|
| ISO 9001 | Sistemas de Gestion de Calidad | Calidad |
| ISO 14001 | Sistemas de Gestion Ambiental | Medioambiente |
| ISO 27001 | Seguridad de la Informacion | Ciberseguridad |
| ISO 27701 | Gestion de Privacidad | Privacidad |

### Normativas Legales y Sectoriales
| Codigo | Normativa | Ambito |
|--------|-----------|--------|
| RGPD / LOPD-GDD | Reglamento General de Proteccion de Datos / Ley Organica de Proteccion de Datos | Privacidad |
| ENS | Esquema Nacional de Seguridad (RD 311/2022) | Seguridad - Sector Publico |
| NIS2 | Directiva de Seguridad de Redes y Sistemas de Informacion | Ciberseguridad - UE |
| TISAX | Trusted Information Security Assessment Exchange | Automocion |
| LSSI-CE | Ley de Servicios de la Sociedad de la Informacion | Comercio electronico |

---

## 3. Roles Humanos del Proyecto

### 3.1 Consultor Senior
- **Funcion**: Presta servicio de consultoria a clientes para la implantacion y adecuacion a normativas
- **Dedicacion tipica**: Proyecto de 7-8 meses con reuniones quincenales
- **Sesion tipo**: 2 horas de promedio (incluye preparacion, reunion y cierre)
- **Calculo de jornada**: Factor 0.5 (4h reales = 2h preparacion + 1h reunion + 1h cierre = 0.5 jornadas)

### 3.2 Auditor Interno
- **Funcion**: Realiza auditorias internas previas a la certificacion
- **Dedicacion tipica**: 3 jornadas completas por auditoria
- **Planificacion**: Se programa una vez completada la fase de consultoria/adecuacion

### 3.3 Acompanante en Auditoria de Certificacion
- **Funcion**: Asiste al cliente durante la auditoria externa de certificacion
- **Dedicacion tipica**: 3 jornadas completas
- **Planificacion**: Se programa tras la auditoria interna y correccion de no conformidades

### 3.4 Formador
- **Funcion**: Imparte sesiones de formacion sobre normativas a los equipos del cliente
- **Dedicacion tipica**: Sesiones de 1 hora
- **Planificacion**: Puede programarse en cualquier momento del ciclo del proyecto

---

## 4. Tipos de Servicio (Codigos Internos)

| Codigo | Servicio | Duracion Tipica | Frecuencia |
|--------|----------|-----------------|------------|
| 07 | Adecuacion / Consultoria | 7-8 meses | Quincenal (2h/sesion) |
| 11 | Mantenimiento | Anual (renovable) | Segun necesidad |
| 09 | Formacion | 1 sesion | Puntual (1h) |
| 08 | Auditoria Interna | 3 jornadas | 1 vez por ciclo |
| 08 | Auditoria de Certificacion | 3 jornadas | 1 vez por ciclo |

### Ciclo de vida tipico de un proyecto:
```
INICIO -> Adecuacion (07) -> Formacion (09) -> Audit. Interna (08) -> Audit. Certif. (08) -> FIN
                                                                                              |
                                                                                    Mantenimiento (11) [anual]
```

---

## 5. Reglas de Negocio para Agentes AI

### 5.1 Calculo de Jornadas
- **Jornada completa** = 8 horas
- **Factor de ajuste** = 0.5 (una sesion de consultoria de ~4h cuenta como 0.5 jornadas)
- **Coste por jornada** = variable por cliente (por defecto 400 EUR)
- **Formula coste**: `coste = jornadas_globales * factor_ajuste * coste_jornada`
- **Formula margen**: `margen = (vendido - coste) / vendido * 100`

### 5.2 Planificacion
- Las sesiones de consultoria se programan en dia y hora fijos por cliente (ej: "Miercoles 09h-10h")
- Las auditorias internas y de certificacion son bloques de 3 jornadas consecutivas
- No deben existir solapamientos horarios en un mismo dia
- Los fines de semana y festivos no son laborables
- Agosto tiene actividad reducida (vacaciones)

### 5.3 Categorias de Clientes
- **Activos**: Proyecto en curso con sesiones planificadas
- **Pendientes**: Oferta presentada, esperando aceptacion o asignacion de fechas
- **Cerrados**: Proyecto finalizado, candidatos a renovacion para el ejercicio siguiente

### 5.4 Origen del Cliente
- **CODANOR**: Captacion directa
- **GOVERTIS**: Captacion a traves del partner GOVERTIS

---

## 6. Instrucciones para Agentes AI

### Al trabajar sobre este proyecto, un agente AI debe:

1. **Respetar la terminologia**: Usar los nombres de normativas, fases y codigos tal como se definen arriba
2. **Respetar las reglas de negocio**: Especialmente el factor 0.5 para jornadas y la deteccion de solapamientos
3. **Mantener la imagen corporativa CODANOR**:
   - Color primario: `#1a3a5c` (azul oscuro)
   - Color acento: `#00b4d8` (cyan)
   - Logo: Texto "CODANOR" con icono "C" en fondo cyan
   - Web de referencia: https://www.codanor.com
4. **Consultar Memory.md** para decisiones previas y estado del proyecto
5. **Actualizar Memory.md** al finalizar cambios significativos
6. **No exponer datos reales de clientes** fuera del contexto del proyecto (nombres de contacto, emails, etc.)

### Estructura de datos del tracker v2 (JSON):

El modelo separa **Cliente** (entidad permanente) de **Proyecto** (ciclo temporal). Un cliente puede tener multiples proyectos (renovaciones anuales). Las sesiones se vinculan al proyecto, no al cliente.

```json
{
  "version": 2,
  "year": 2025,
  "nextClientId": 1000,
  "nextProjectId": 5000,
  "clients": [
    {
      "id": 871,
      "num": "871",
      "name": "V2V Factory",
      "origin": "codanor|govertis",
      "nif": "",
      "razonSocial": "",
      "contact": "",
      "contactName": "",
      "web": "",
      "notes": ""
    }
  ],
  "projects": [
    {
      "id": 5001,
      "clientId": 871,
      "year": 2025,
      "status": "active|pending|closed",
      "norms": ["rgpd","iso9001","iso14001","iso27001","iso27701","ens","tisax","nis2"],
      "phases": ["consultoria","mantenimiento","formacion","audit_int","audit_cert"],
      "meetingDay": 3,
      "meetingStart": "09:00",
      "meetingEnd": "10:00",
      "periodificacion": "none|weekly|biweekly|triweekly|monthly",
      "customDates": [{"date":"2025-01-15","startTime":"09:00","endTime":"10:00"}],
      "startDate": "2025-01-08",
      "endDate": "2025-10-08",
      "closeDate": "",
      "closeReason": "completado|cancelado|renovado",
      "jornadas": 26,
      "costJornada": 400,
      "vendido": 5200,
      "notes": ""
    }
  ],
  "sessions": [
    {
      "id": 1,
      "projectId": 5001,
      "type": "consultoria|mantenimiento|formacion|audit_int|audit_cert",
      "date": "2025-01-08",
      "startTime": "09:00",
      "endTime": "10:00",
      "jornadaRealizada": 0.5,
      "autoGenerated": false,
      "notes": "",
      "completed": false
    }
  ]
}
```

### Relaciones entre entidades:
```
Cliente (permanente) ──1:N──▶ Proyecto (ciclo anual) ──1:N──▶ Sesion
```

### Campos clave del Proyecto:
- `periodificacion`: define la frecuencia de reuniones (weekly/biweekly/triweekly/monthly/none)
- `customDates`: fechas arbitrarias con horario individual (alternativa a periodificacion regular)
- `closeDate` + `closeReason`: cierre formal del proyecto con motivo
- Al renovar un proyecto: se heredan norms, meetingDay/Start/End, costJornada, periodificacion

### Campos clave de la Sesion:
- `projectId`: vincula la sesion al proyecto (NO al cliente directamente)
- `jornadaRealizada`: jornadas efectivamente consumidas (default 0.5, step 0.25)
- `autoGenerated`: distingue sesiones creadas por el generador periodico de las manuales
- `completed`: se establece al guardar si date < hoy. NO se recalcula

### Colores por normativa:
| Normativa | Color |
|-----------|-------|
| RGPD-LOPD | `#e74c3c` (rojo) |
| ISO 9001 | `#2ecc71` (verde) |
| ISO 14001 | `#27ae60` (verde oscuro) |
| ISO 27001 | `#3498db` (azul) |
| ISO 27701 | `#9b59b6` (purpura) |
| ENS | `#f39c12` (naranja) |
| TISAX | `#e67e22` (naranja oscuro) |
| NIS2 | `#1abc9c` (turquesa) |

### Colores por tipo de servicio:
| Servicio | Color |
|----------|-------|
| Consultoria/Adecuacion | `#00b4d8` (cyan) |
| Mantenimiento | `#2ecc71` (verde) |
| Formacion | `#9b59b6` (purpura) |
| Auditoria Interna | `#f39c12` (naranja) |
| Auditoria Certificacion | `#e74c3c` (rojo) |

---

## 7. Architecture and Development

### Project structure
- **`codanor-project-tracker.html`** -- Single-file standalone web app (~5467 lines). Contains all CSS, HTML, and JS inline. No build step, no dependencies, no server required. Open directly in a browser.
- **`Memory.md`** -- Running log of design decisions, current state, backlog, and session history. **Read before making changes; update after.**
- **`CODANOR_Prompt_Especificacion.docx`** -- Word document with the full prompt specification to reproduce the platform from scratch.
- **`CODANOR_Manual_Plataforma.docx`** -- User manual (11 chapters). Also exportable from within the app via "Exportar > Manual de Usuario (.docx)".
- **`generate_prompt_docx.py`** -- Python script (python-docx) that generates the prompt specification document.
- **`generate_manual_docx.py`** -- Python script (python-docx) that generates the user manual.
- **`Planificacion_Diaria_Seguimiento de _Proyectos.*`** (xlsx/csv/pdf) -- Original Excel planning sheet. Reference only, do not modify.

### Key technical facts
- **Zero external dependencies**: All exports (JSON, XLSX, DOCX) are generated with pure JS OpenXML + a minimal ZIP builder. Do not introduce libraries without explicit user approval.
- **Data persistence**: `localStorage` under key `codanor_project_tracker`. First load seeds ~29 sample clients with projects and ~163 sessions from `loadSampleData()`.
- **Data version**: `DATA_VERSION = 2`. Model separates Client (permanent) from Project (cycle). Automatic migration from v1 via `migrateV1toV2()`.
- **CSS variables**: All colors are defined in `:root` at the top of the file. Always use the CSS custom properties, never hardcode hex values in new code.
- **Code sections**: The JS is organized with `// ====` comment banners: DATA MODEL, PERSISTENCE, EXPORT EXCEL, EXPORT WORD, SAMPLE DATA, HELPERS, VIEWS, SIDEBAR CLIENT LIST, DASHBOARD, GANTT, DAILY, WEEKLY, CLIENTS TABLE, ECONOMIC, NORMS VIEW, HISTORY VIEW, CLIENT MODAL, PROJECT MODAL, SESSION MODAL, REFRESH, INIT.

### Gotchas an agent would miss
- The `crc32` / `crc32zip` functions are duplicated (one inside `buildXLSX`, one inside `buildDOCX`). If refactoring, extract to a shared utility but keep both callers working.
- `meetingDay` uses JS convention: 0=none/unassigned, 1=Monday ... 5=Friday (not `Date.getDay()` where 0=Sunday).
- Session `completed` is a boolean set automatically based on `date < today` at creation time; it is not recalculated later.
- The Gantt view skips weekends but does **not** skip Spanish/Catalan holidays. This is a known limitation.
- `PHASE_LABELS` and `NORM_LABELS` are the single source of truth for display names. Keep them in sync with CSS class names (`norm-badge.rgpd`, `phase-badge.audit-int`, etc.).
- `getClientProjectViews()` is the compatibility layer that merges Client + active Project into a flat object used by most render functions. Always use it for filtered/displayed data.
- `getActiveProject()` prioritizes: active project for `appData.year` > any active > pending for year > any pending > most recent.
- `periodificacion` and `customDates` are mutually exclusive in the UI: periodic generation shows when periodificacion != 'none', custom dates show when periodificacion == 'none'.
- `updateProjEcoSummary()` applies the factor 0.5: `costeProyecto = jornadas * 0.5 * costJornada`. The 0.5 factor is the core business rule.
- `window._customDatesTemp` is a temporary array used by the Project Modal for custom dates before saving.
- `window._otrasPersonasTemp` is a temporary array used by the Client Modal for "Otras personas de interes" before saving.
- `_logoFileName/_logoData/_logoSize` are temporary variables for the client logo (base64 PNG, max 200KB).
- `_actaFileName/_actaFileData/_actaFileSize` are temporary variables for the session file attachment (base64, max 500KB).
- `autoGenerated` flag on sessions distinguishes periodic/custom-generated sessions from manually created ones. Only `autoGenerated && type==='consultoria'` sessions are deleted on regeneration.
- `MAIL_TEMPLATES` is an object with 4 languages (ESPAÑOL/CATALÁ/ENGLISH/FRANÇAIS) × 3 mail templates (propuesta/facturas/conciliacion). `onIdiomaChange()` detects templates by first line and replaces them when switching language.
- The Gantt auto-scrolls to today's column on render (only when monthFilter === 'all').
- Economic view and Norms view exclude `status === 'closed'` projects from totals/cards.
- The year selector in the header controls `appData.year` which affects Gantt calendar and `getActiveProject()` priority.
- `clientsTableSortField` / `clientsTableSortDir` control the Clients table column sort (click headers "Num." or "Cliente").

### When modifying the app
1. All edits go into the single HTML file. Keep it self-contained.
2. Test by opening the file in a browser and verifying localStorage round-trips and export downloads.
3. Preserve the corporate color scheme (`--primary: #1a3a5c`, `--accent: #00b4d8`).
4. After significant changes, update `Memory.md` with a new session entry.

### Key constants and patterns (Session 11+)
- `MAIL_TEMPLATES`: Object `{ ESPAÑOL: {propuesta, facturas, conciliacion}, CATALÁ: {...}, ENGLISH: {...}, FRANÇAIS: {...} }`
- `MAIL_FACTURAS_DEFAULT` / `MAIL_CONCILIACION_DEFAULT`: backward-compatible aliases pointing to `MAIL_TEMPLATES['ESPAÑOL']`
- Client model new fields (Session 11): `preceptorName`, `preceptorEmail`, `fechaAlta`, `direccion`, `codigoPostal`, `poblacion`, `provincia`, `otrasPersonas[]`, `logoFileName`, `logoData`, `logoSize`, `mailPropuesta`, `idioma` (ESPAÑOL/CATALÁ/ENGLISH/FRANÇAIS)
- Session model new fields (Session 11): `acta` (text), `actaFileName`, `actaFileData`, `actaFileSize` (file attachment in base64)
