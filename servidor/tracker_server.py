#!/usr/bin/env python3
# =============================================================================
# CODANOR — Planificación Diaria de Proyectos
# tracker_server.py  ·  Flask v2.x  ·  Puerto 5002  ·  SQLite WAL
# =============================================================================
# Arquitectura:
#   HTML/JS (codanor-project-tracker.html)
#     → fetch() Store Layer
#       → Flask :5002  (este fichero)
#         → tracker.db  (SQLite WAL)
#         → uploads/tracker/sessions/   (actas adjuntas)
#         → uploads/tracker/logos/      (logos cliente PNG)
#         → backups/                    (backups .db)
# =============================================================================

import os
import sys
import json
import sqlite3
import uuid
import base64
import hashlib
import shutil
import threading
import time
from datetime import datetime, timezone
from pathlib import Path
from flask import Flask, request, jsonify, send_file, abort
from flask_cors import CORS

# ---------------------------------------------------------------------------
# CONFIGURACIÓN
# ---------------------------------------------------------------------------
BASE_DIR      = Path(__file__).parent.resolve()
DB_PATH       = BASE_DIR / "tracker.db"
UPLOADS_DIR   = BASE_DIR / "uploads" / "tracker"
SESSIONS_DIR  = UPLOADS_DIR / "sessions"
LOGOS_DIR     = UPLOADS_DIR / "logos"
BACKUPS_DIR   = BASE_DIR / "backups"

# Retención de backups escalonada (grandfather-father-son)
BACKUP_KEEP_DAILY   = 7    # últimos 7 backups diarios
BACKUP_KEEP_WEEKLY  = 4    # últimas 4 semanas
BACKUP_KEEP_MONTHLY = 3    # últimos 3 meses
BACKUP_INTERVAL_H   = 24   # timer automático cada 24 horas

PORT          = 5002
HOST          = "0.0.0.0"

ALLOWED_ATTACH_EXTS  = {".docx", ".pdf", ".txt", ".xlsx", ".odt", ".doc"}
ALLOWED_LOGO_EXTS    = {".png"}
MAX_ATTACH_BYTES     = 10 * 1024 * 1024   # 10 MB (más generoso que el límite base64)
MAX_LOGO_BYTES       = 1  * 1024 * 1024   # 1 MB

# ---------------------------------------------------------------------------
# APP FLASK
# ---------------------------------------------------------------------------
app = Flask(__name__)
CORS(app, resources={r"/api/*": {"origins": "*"}})

# ---------------------------------------------------------------------------
# HELPERS
# ---------------------------------------------------------------------------

def ok(data=None, **kwargs):
    payload = {"ok": True}
    if data is not None:
        payload["data"] = data
    payload.update(kwargs)
    return jsonify(payload), 200

def err(msg, status=400):
    return jsonify({"ok": False, "error": msg}), status

def now_iso():
    return datetime.now(timezone.utc).isoformat()

def get_db():
    conn = sqlite3.connect(str(DB_PATH))
    conn.row_factory = sqlite3.Row
    conn.execute("PRAGMA journal_mode=WAL")
    conn.execute("PRAGMA foreign_keys=ON")
    return conn

def gen_id(prefix=""):
    ts  = int(datetime.now().timestamp() * 1000)
    rnd = uuid.uuid4().hex[:8]
    return f"{prefix}{ts}_{rnd}" if prefix else f"{ts}_{rnd}"

# ---------------------------------------------------------------------------
# RUTA PRINCIPAL — Sirve la app HTML
# ---------------------------------------------------------------------------
APP_HTML = BASE_DIR.parent / "codanor-project-tracker.html"

@app.route("/")
def index():
    if APP_HTML.exists():
        return send_file(str(APP_HTML))
    return "<h2>Error: no se encontró codanor-project-tracker.html en la carpeta del proyecto.</h2>", 404
    return f"{prefix}{ts}_{rnd}" if prefix else f"{ts}_{rnd}"

def safe_filename(name):
    """Limpia un nombre de fichero para guardar en disco."""
    keep = set("abcdefghijklmnopqrstuvwxyzABCDEFGHIJKLMNOPQRSTUVWXYZ0123456789._- ")
    cleaned = "".join(c if c in keep else "_" for c in name)
    return cleaned[:200] or "fichero"

# ---------------------------------------------------------------------------
# INIT DB
# ---------------------------------------------------------------------------

def init_db():
    """Crea las tablas e índices si no existen. Idempotente."""
    conn = get_db()
    c = conn.cursor()

    # --- Clientes ---
    c.execute("""
        CREATE TABLE IF NOT EXISTS clients (
            id          TEXT NOT NULL PRIMARY KEY,
            data_json   TEXT NOT NULL,
            updated_at  TEXT NOT NULL
        )
    """)
    c.execute("CREATE INDEX IF NOT EXISTS idx_clients_updated ON clients(updated_at DESC)")

    # --- Proyectos ---
    c.execute("""
        CREATE TABLE IF NOT EXISTS projects (
            id          TEXT NOT NULL PRIMARY KEY,
            client_id   TEXT NOT NULL,
            year        INTEGER NOT NULL,
            status      TEXT NOT NULL DEFAULT 'active',
            data_json   TEXT NOT NULL,
            updated_at  TEXT NOT NULL
        )
    """)
    c.execute("CREATE INDEX IF NOT EXISTS idx_projects_client ON projects(client_id)")
    c.execute("CREATE INDEX IF NOT EXISTS idx_projects_year   ON projects(year, status)")

    # --- Sesiones ---
    c.execute("""
        CREATE TABLE IF NOT EXISTS sessions (
            id          TEXT NOT NULL PRIMARY KEY,
            project_id  TEXT NOT NULL,
            client_id   TEXT NOT NULL,
            date        TEXT NOT NULL,
            completed   INTEGER NOT NULL DEFAULT 0,
            data_json   TEXT NOT NULL,
            updated_at  TEXT NOT NULL
        )
    """)
    c.execute("CREATE INDEX IF NOT EXISTS idx_sessions_project ON sessions(project_id)")
    c.execute("CREATE INDEX IF NOT EXISTS idx_sessions_date    ON sessions(date)")
    c.execute("CREATE INDEX IF NOT EXISTS idx_sessions_client  ON sessions(client_id, date)")

    # --- Adjuntos (metadatos; binarios en uploads/) ---
    c.execute("""
        CREATE TABLE IF NOT EXISTS attachments (
            id          TEXT NOT NULL PRIMARY KEY,
            entity      TEXT NOT NULL,
            entity_id   TEXT NOT NULL,
            filename    TEXT NOT NULL,
            filepath    TEXT NOT NULL,
            mimetype    TEXT,
            size_bytes  INTEGER,
            created_at  TEXT NOT NULL
        )
    """)
    c.execute("CREATE INDEX IF NOT EXISTS idx_attach_entity ON attachments(entity, entity_id)")

    # --- Settings (año activo, configuración global) ---
    c.execute("""
        CREATE TABLE IF NOT EXISTS settings (
            key     TEXT NOT NULL PRIMARY KEY,
            value   TEXT NOT NULL
        )
    """)

    conn.commit()
    conn.close()

    # Asegurar directorios de uploads
    SESSIONS_DIR.mkdir(parents=True, exist_ok=True)
    LOGOS_DIR.mkdir(parents=True, exist_ok=True)
    BACKUPS_DIR.mkdir(parents=True, exist_ok=True)

    print(f"[DB] Base de datos lista: {DB_PATH}")

# ---------------------------------------------------------------------------
# BACKUP — funciones internas
# ---------------------------------------------------------------------------

def _rotate_backups():
    """Elimina los backups más antiguos que superen el límite de cada tipo."""
    limits = {
        "daily":   BACKUP_KEEP_DAILY,
        "weekly":  BACKUP_KEEP_WEEKLY,
        "monthly": BACKUP_KEEP_MONTHLY,
    }
    for btype, keep in limits.items():
        files = sorted(
            BACKUPS_DIR.glob(f"tracker_*_{btype}.db"),
            key=lambda f: f.name
        )
        to_delete = files[:-keep] if len(files) > keep else []
        for f in to_delete:
            try:
                f.unlink()
                print(f"[BACKUP] Eliminado {f.name} (rotación {btype})")
            except Exception as e:
                print(f"[BACKUP] Error al eliminar {f.name}: {e}")


def run_backup(label="auto"):
    """
    Crea un backup seguro de tracker.db usando la sqlite3 online backup API.
    Determina el tipo (daily/weekly/monthly) según la fecha actual.
    Siempre crea al menos un 'daily'. Si es lunes → también 'weekly'.
    Si es día 1 del mes → también 'monthly'.
    Acepta también label='pre-restore' para backups de seguridad sin rotación.
    """
    if not DB_PATH.exists():
        print("[BACKUP] tracker.db no existe todavía, omitiendo backup.")
        return None

    now     = datetime.now()
    ts      = now.strftime("%Y-%m-%d_%H%M%S")
    created = []

    if label == "pre-restore":
        types = ["pre-restore"]
    else:
        types = ["daily"]
        if now.weekday() == 0:       # lunes
            types.append("weekly")
        if now.day == 1:             # primer día del mes
            types.append("monthly")

    for btype in types:
        dest = BACKUPS_DIR / f"tracker_{ts}_{btype}.db"
        try:
            src_conn  = sqlite3.connect(str(DB_PATH))
            dest_conn = sqlite3.connect(str(dest))
            src_conn.backup(dest_conn)
            dest_conn.close()
            src_conn.close()
            size_kb = round(dest.stat().st_size / 1024, 1)
            print(f"[BACKUP] {dest.name} ({size_kb} KB) [{label}]")
            created.append({"filename": dest.name, "size_kb": size_kb, "type": btype})
        except Exception as e:
            print(f"[BACKUP] Error creando {dest.name}: {e}")

    if label != "pre-restore":
        _rotate_backups()

    return created


def _backup_timer_loop():
    """Thread daemon: ejecuta run_backup cada BACKUP_INTERVAL_H horas."""
    while True:
        time.sleep(BACKUP_INTERVAL_H * 3600)
        print(f"[BACKUP] Timer de {BACKUP_INTERVAL_H}h — iniciando backup automático")
        run_backup("timer")


# ---------------------------------------------------------------------------
# ENDPOINT: HEALTH
# ---------------------------------------------------------------------------

@app.route("/api/health", methods=["GET"])
def health():
    conn = get_db()
    counts = {}
    for tbl in ("clients", "projects", "sessions", "attachments"):
        row = conn.execute(f"SELECT COUNT(*) AS n FROM {tbl}").fetchone()
        counts[tbl] = row["n"]
    conn.close()
    return ok({
        "status":   "ok",
        "db":       str(DB_PATH),
        "counts":   counts,
        "port":     PORT,
        "timestamp": now_iso()
    })

# ---------------------------------------------------------------------------
# ENDPOINTS: CLIENTES
# ---------------------------------------------------------------------------

@app.route("/api/clients", methods=["GET"])
def list_clients():
    conn = get_db()
    rows = conn.execute("SELECT id, data_json, updated_at FROM clients ORDER BY updated_at DESC").fetchall()
    conn.close()
    result = []
    for r in rows:
        d = json.loads(r["data_json"])
        d["_db_id"]         = r["id"]
        d["_db_updated_at"] = r["updated_at"]
        result.append(d)
    return ok(result)

@app.route("/api/clients", methods=["POST"])
def upsert_client():
    body = request.get_json(force=True, silent=True)
    if not body or "id" not in body:
        return err("Se requiere campo 'id'")
    cid = str(body["id"])
    # El binario del logo NO se guarda en data_json (va a uploads/)
    body.pop("logoData", None)
    now = now_iso()
    conn = get_db()
    conn.execute("""
        INSERT INTO clients (id, data_json, updated_at)
        VALUES (?, ?, ?)
        ON CONFLICT(id) DO UPDATE SET
            data_json  = excluded.data_json,
            updated_at = excluded.updated_at
    """, (cid, json.dumps(body, ensure_ascii=False), now))
    conn.commit()
    conn.close()
    return ok({"id": cid, "updated_at": now})

@app.route("/api/clients/<cid>", methods=["DELETE"])
def delete_client(cid):
    conn = get_db()
    conn.execute("DELETE FROM clients WHERE id=?", (cid,))
    conn.commit()
    conn.close()
    return ok({"deleted": cid})

# ---------------------------------------------------------------------------
# ENDPOINTS: PROYECTOS
# ---------------------------------------------------------------------------

@app.route("/api/projects", methods=["GET"])
def list_projects():
    client_id = request.args.get("client_id")
    year      = request.args.get("year")
    status    = request.args.get("status")
    sql  = "SELECT id, client_id, year, status, data_json, updated_at FROM projects WHERE 1=1"
    args = []
    if client_id:
        sql += " AND client_id=?"; args.append(str(client_id))
    if year:
        sql += " AND year=?"; args.append(int(year))
    if status:
        sql += " AND status=?"; args.append(status)
    sql += " ORDER BY year DESC, updated_at DESC"
    conn = get_db()
    rows = conn.execute(sql, args).fetchall()
    conn.close()
    result = []
    for r in rows:
        d = json.loads(r["data_json"])
        d["_db_id"]         = r["id"]
        d["_db_updated_at"] = r["updated_at"]
        result.append(d)
    return ok(result)

@app.route("/api/projects", methods=["POST"])
def upsert_project():
    body = request.get_json(force=True, silent=True)
    if not body or "id" not in body:
        return err("Se requiere campo 'id'")
    pid       = str(body["id"])
    client_id = str(body.get("clientId", body.get("client_id", "")))
    year      = int(body.get("year", datetime.now().year))
    status    = body.get("status", "active")
    now = now_iso()
    conn = get_db()
    conn.execute("""
        INSERT INTO projects (id, client_id, year, status, data_json, updated_at)
        VALUES (?, ?, ?, ?, ?, ?)
        ON CONFLICT(id) DO UPDATE SET
            client_id  = excluded.client_id,
            year       = excluded.year,
            status     = excluded.status,
            data_json  = excluded.data_json,
            updated_at = excluded.updated_at
    """, (pid, client_id, year, status, json.dumps(body, ensure_ascii=False), now))
    conn.commit()
    conn.close()
    return ok({"id": pid, "updated_at": now})

@app.route("/api/projects/<pid>", methods=["DELETE"])
def delete_project(pid):
    conn = get_db()
    conn.execute("DELETE FROM projects WHERE id=?", (pid,))
    conn.commit()
    conn.close()
    return ok({"deleted": pid})

# ---------------------------------------------------------------------------
# ENDPOINTS: SESIONES
# ---------------------------------------------------------------------------

@app.route("/api/sessions", methods=["GET"])
def list_sessions():
    project_id = request.args.get("project_id")
    client_id  = request.args.get("client_id")
    date_from  = request.args.get("date_from")
    date_to    = request.args.get("date_to")
    sql  = "SELECT id, project_id, client_id, date, completed, data_json, updated_at FROM sessions WHERE 1=1"
    args = []
    if project_id:
        sql += " AND project_id=?"; args.append(str(project_id))
    if client_id:
        sql += " AND client_id=?"; args.append(str(client_id))
    if date_from:
        sql += " AND date>=?"; args.append(date_from)
    if date_to:
        sql += " AND date<=?"; args.append(date_to)
    sql += " ORDER BY date ASC, updated_at ASC"
    conn = get_db()
    rows = conn.execute(sql, args).fetchall()
    conn.close()
    result = []
    for r in rows:
        d = json.loads(r["data_json"])
        d["_db_id"]         = r["id"]
        d["_db_updated_at"] = r["updated_at"]
        result.append(d)
    return ok(result)

@app.route("/api/sessions", methods=["POST"])
def upsert_session():
    body = request.get_json(force=True, silent=True)
    if not body or "id" not in body:
        return err("Se requiere campo 'id'")
    sid        = str(body["id"])
    project_id = str(body.get("projectId", body.get("project_id", "")))
    # Recuperar client_id desde el proyecto si no viene en el body
    client_id  = str(body.get("clientId", body.get("client_id", "")))
    if not client_id:
        conn2 = get_db()
        row2 = conn2.execute("SELECT client_id FROM projects WHERE id=?", (project_id,)).fetchone()
        conn2.close()
        client_id = row2["client_id"] if row2 else ""
    date       = body.get("date", "")
    completed  = 1 if body.get("completed") else 0
    # El binario del adjunto NO se guarda en data_json
    body.pop("actaFileData", None)
    now = now_iso()
    conn = get_db()
    conn.execute("""
        INSERT INTO sessions (id, project_id, client_id, date, completed, data_json, updated_at)
        VALUES (?, ?, ?, ?, ?, ?, ?)
        ON CONFLICT(id) DO UPDATE SET
            project_id = excluded.project_id,
            client_id  = excluded.client_id,
            date       = excluded.date,
            completed  = excluded.completed,
            data_json  = excluded.data_json,
            updated_at = excluded.updated_at
    """, (sid, project_id, client_id, date, completed,
          json.dumps(body, ensure_ascii=False), now))
    conn.commit()
    conn.close()
    return ok({"id": sid, "updated_at": now})

@app.route("/api/sessions/<sid>", methods=["DELETE"])
def delete_session(sid):
    conn = get_db()
    # Eliminar adjunto físico si existe
    row = conn.execute("SELECT filepath FROM attachments WHERE entity='session' AND entity_id=?", (sid,)).fetchone()
    if row:
        fpath = BASE_DIR / row["filepath"]
        if fpath.exists():
            fpath.unlink()
        conn.execute("DELETE FROM attachments WHERE entity='session' AND entity_id=?", (sid,))
    conn.execute("DELETE FROM sessions WHERE id=?", (sid,))
    conn.commit()
    conn.close()
    return ok({"deleted": sid})

@app.route("/api/sessions/bulk", methods=["POST"])
def bulk_upsert_sessions():
    """Upsert masivo para regeneración periódica."""
    body = request.get_json(force=True, silent=True)
    if not body or "sessions" not in body:
        return err("Se requiere array 'sessions'")
    sessions = body["sessions"]
    now = now_iso()
    conn = get_db()
    saved = 0
    for s in sessions:
        if "id" not in s:
            continue
        sid        = str(s["id"])
        project_id = str(s.get("projectId", s.get("project_id", "")))
        client_id  = str(s.get("clientId", s.get("client_id", "")))
        if not client_id:
            row2 = conn.execute("SELECT client_id FROM projects WHERE id=?", (project_id,)).fetchone()
            client_id = row2["client_id"] if row2 else ""
        date      = s.get("date", "")
        completed = 1 if s.get("completed") else 0
        s.pop("actaFileData", None)
        conn.execute("""
            INSERT INTO sessions (id, project_id, client_id, date, completed, data_json, updated_at)
            VALUES (?, ?, ?, ?, ?, ?, ?)
            ON CONFLICT(id) DO UPDATE SET
                project_id = excluded.project_id,
                client_id  = excluded.client_id,
                date       = excluded.date,
                completed  = excluded.completed,
                data_json  = excluded.data_json,
                updated_at = excluded.updated_at
        """, (sid, project_id, client_id, date, completed,
              json.dumps(s, ensure_ascii=False), now))
        saved += 1
    conn.commit()
    conn.close()
    return ok({"saved": saved})

@app.route("/api/sessions/bulk-delete", methods=["POST"])
def bulk_delete_sessions():
    """Eliminar múltiples sesiones por IDs (para regeneración)."""
    body = request.get_json(force=True, silent=True)
    if not body or "ids" not in body:
        return err("Se requiere array 'ids'")
    ids  = [str(i) for i in body["ids"]]
    conn = get_db()
    deleted = 0
    for sid in ids:
        row = conn.execute("SELECT filepath FROM attachments WHERE entity='session' AND entity_id=?", (sid,)).fetchone()
        if row:
            fpath = BASE_DIR / row["filepath"]
            if fpath.exists():
                fpath.unlink()
            conn.execute("DELETE FROM attachments WHERE entity='session' AND entity_id=?", (sid,))
        conn.execute("DELETE FROM sessions WHERE id=?", (sid,))
        deleted += 1
    conn.commit()
    conn.close()
    return ok({"deleted": deleted})

# ---------------------------------------------------------------------------
# ENDPOINTS: ADJUNTOS (sesiones y logos de cliente)
# ---------------------------------------------------------------------------

@app.route("/api/attachments/<entity>/<entity_id>", methods=["GET"])
def get_attachment_meta(entity, entity_id):
    conn = get_db()
    row = conn.execute(
        "SELECT * FROM attachments WHERE entity=? AND entity_id=?",
        (entity, str(entity_id))
    ).fetchone()
    conn.close()
    if not row:
        return ok(None)
    return ok(dict(row))

@app.route("/api/attachments/<entity>/<entity_id>", methods=["POST"])
def upload_attachment(entity, entity_id):
    """
    Acepta multipart/form-data con campo 'file',
    O JSON con campo 'base64' + 'filename' (para migración desde IDB).
    """
    entity_id = str(entity_id)
    if entity not in ("session", "client"):
        return err("entity debe ser 'session' o 'client'")

    # --- Determinar directorio destino ---
    if entity == "session":
        dest_dir = SESSIONS_DIR
        allowed  = ALLOWED_ATTACH_EXTS
        max_size = MAX_ATTACH_BYTES
    else:
        dest_dir = LOGOS_DIR
        allowed  = ALLOWED_LOGO_EXTS
        max_size = MAX_LOGO_BYTES

    filename_orig = None
    file_bytes    = None

    # Opción A: multipart/form-data
    if "file" in request.files:
        f = request.files["file"]
        filename_orig = f.filename
        file_bytes    = f.read()

    # Opción B: JSON con base64 (usado por migrate y Store Layer)
    elif request.is_json:
        body = request.get_json(force=True, silent=True) or {}
        b64  = body.get("base64", "")
        filename_orig = body.get("filename", "fichero")
        if not b64:
            return err("Se requiere campo 'base64' o fichero multipart")
        # Eliminar prefijo data:...;base64,
        if "," in b64:
            b64 = b64.split(",", 1)[1]
        try:
            file_bytes = base64.b64decode(b64)
        except Exception:
            return err("base64 inválido")
    else:
        return err("Se requiere fichero multipart o JSON con base64")

    if not filename_orig:
        return err("Nombre de fichero vacío")

    ext = Path(filename_orig).suffix.lower()
    if allowed and ext not in allowed:
        return err(f"Extensión no permitida: {ext}")
    if len(file_bytes) > max_size:
        return err(f"Fichero demasiado grande: {len(file_bytes)} bytes (máx {max_size})")

    # Nombre único en disco: entityId_timestamp_nombre_original
    ts        = int(datetime.now().timestamp() * 1000)
    safe_name = safe_filename(Path(filename_orig).stem) + ext
    disk_name = f"{entity_id}_{ts}_{safe_name}"
    dest_path = dest_dir / disk_name
    rel_path  = f"uploads/tracker/{'sessions' if entity == 'session' else 'logos'}/{disk_name}"

    dest_path.write_bytes(file_bytes)

    mime_map = {
        ".pdf": "application/pdf",
        ".docx": "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
        ".xlsx": "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        ".txt": "text/plain",
        ".doc": "application/msword",
        ".odt": "application/vnd.oasis.opendocument.text",
        ".png": "image/png",
    }
    mimetype = mime_map.get(ext, "application/octet-stream")
    now = now_iso()

    conn = get_db()
    # Eliminar adjunto anterior si existe
    old = conn.execute(
        "SELECT filepath FROM attachments WHERE entity=? AND entity_id=?",
        (entity, entity_id)
    ).fetchone()
    if old:
        old_path = BASE_DIR / old["filepath"]
        if old_path.exists():
            old_path.unlink()
        conn.execute("DELETE FROM attachments WHERE entity=? AND entity_id=?",
                     (entity, entity_id))

    aid = gen_id("att_")
    conn.execute("""
        INSERT INTO attachments (id, entity, entity_id, filename, filepath, mimetype, size_bytes, created_at)
        VALUES (?, ?, ?, ?, ?, ?, ?, ?)
    """, (aid, entity, entity_id, filename_orig, rel_path, mimetype, len(file_bytes), now))
    conn.commit()
    conn.close()

    return ok({
        "id":         aid,
        "entity":     entity,
        "entity_id":  entity_id,
        "filename":   filename_orig,
        "filepath":   rel_path,
        "size_bytes": len(file_bytes),
        "created_at": now
    })

@app.route("/api/attachments/<entity>/<entity_id>", methods=["DELETE"])
def delete_attachment(entity, entity_id):
    entity_id = str(entity_id)
    conn = get_db()
    row = conn.execute(
        "SELECT filepath FROM attachments WHERE entity=? AND entity_id=?",
        (entity, entity_id)
    ).fetchone()
    if row:
        fpath = BASE_DIR / row["filepath"]
        if fpath.exists():
            fpath.unlink()
        conn.execute("DELETE FROM attachments WHERE entity=? AND entity_id=?",
                     (entity, entity_id))
        conn.commit()
    conn.close()
    return ok({"deleted": True})

@app.route("/api/uploads/<path:filepath>", methods=["GET"])
def serve_upload(filepath):
    """Sirve un fichero de uploads/."""
    full_path = BASE_DIR / "uploads" / filepath
    if not full_path.exists():
        abort(404)
    # Seguridad: asegurar que la ruta no sale de uploads/
    try:
        full_path.resolve().relative_to((BASE_DIR / "uploads").resolve())
    except ValueError:
        abort(403)
    return send_file(str(full_path))

# ---------------------------------------------------------------------------
# ENDPOINT: SETTINGS
# ---------------------------------------------------------------------------

@app.route("/api/settings/<key>", methods=["GET"])
def get_setting(key):
    conn = get_db()
    row = conn.execute("SELECT value FROM settings WHERE key=?", (key,)).fetchone()
    conn.close()
    return ok({"value": row["value"] if row else None})

@app.route("/api/settings/<key>", methods=["POST"])
def set_setting(key):
    body = request.get_json(force=True, silent=True) or {}
    val  = str(body.get("value", ""))
    conn = get_db()
    conn.execute("""
        INSERT INTO settings (key, value) VALUES (?, ?)
        ON CONFLICT(key) DO UPDATE SET value=excluded.value
    """, (key, val))
    conn.commit()
    conn.close()
    return ok({"key": key, "value": val})

# ---------------------------------------------------------------------------
# ENDPOINT: STORAGE STATS
# ---------------------------------------------------------------------------

@app.route("/api/storage", methods=["GET"])
def storage_stats():
    db_size = DB_PATH.stat().st_size if DB_PATH.exists() else 0
    uploads_size = sum(f.stat().st_size for f in UPLOADS_DIR.rglob("*") if f.is_file())
    conn = get_db()
    counts = {}
    for tbl in ("clients", "projects", "sessions", "attachments"):
        row = conn.execute(f"SELECT COUNT(*) AS n FROM {tbl}").fetchone()
        counts[tbl] = row["n"]
    conn.close()
    return ok({
        "db_bytes":       db_size,
        "uploads_bytes":  uploads_size,
        "total_bytes":    db_size + uploads_size,
        "counts":         counts
    })

# ---------------------------------------------------------------------------
# ENDPOINT: BACKUP (GET lista / POST crear) y RESTORE
# ---------------------------------------------------------------------------

@app.route("/api/backup", methods=["GET"])
def list_backups():
    """Devuelve la lista de backups existentes ordenada de más reciente a más antiguo."""
    backups = []
    for f in sorted(BACKUPS_DIR.glob("tracker_*.db"), key=lambda x: x.name, reverse=True):
        # Extraer tipo del nombre: tracker_YYYY-MM-DD_HHMMSS_TYPE.db
        parts = f.stem.split("_")   # ['tracker', 'YYYY-MM-DD', 'HHMMSS', 'TYPE']
        btype = parts[-1] if len(parts) >= 4 else "unknown"
        try:
            created_str = f"{parts[1]}T{parts[2][:2]}:{parts[2][2:4]}:{parts[2][4:6]}"
        except Exception:
            created_str = ""
        backups.append({
            "filename":  f.name,
            "size_kb":   round(f.stat().st_size / 1024, 1),
            "type":      btype,
            "created":   created_str,
        })
    # Totales por tipo
    totals = {"daily": 0, "weekly": 0, "monthly": 0, "pre-restore": 0}
    for b in backups:
        t = b["type"]
        if t in totals:
            totals[t] += 1
    total_kb = round(sum(f.stat().st_size for f in BACKUPS_DIR.glob("tracker_*.db")) / 1024, 1)
    return ok({"backups": backups, "totals": totals, "total_kb": total_kb})


@app.route("/api/backup", methods=["POST"])
def create_backup():
    """Dispara un backup manual (tipo daily + weekly/monthly si toca)."""
    created = run_backup("manual")
    if not created:
        return err("No se pudo crear el backup", 500)
    return ok({"created": created})


@app.route("/api/restore/<path:filename>", methods=["POST"])
def restore_backup(filename):
    """
    Restaura tracker.db desde un backup existente en BACKUPS_DIR.
    Antes de restaurar hace un backup automático del estado actual (pre-restore).
    """
    # Validación path traversal
    target = (BACKUPS_DIR / filename).resolve()
    try:
        target.relative_to(BACKUPS_DIR.resolve())
    except ValueError:
        return err("Nombre de fichero no válido", 400)

    if not target.exists():
        return err(f"Backup no encontrado: {filename}", 404)

    if not target.suffix == ".db":
        return err("Solo se pueden restaurar ficheros .db", 400)

    # Backup de seguridad del estado actual antes de restaurar
    pre = run_backup("pre-restore")
    pre_name = pre[0]["filename"] if pre else None

    # Restaurar: copiar backup → tracker.db usando sqlite3 online backup API
    try:
        src_conn  = sqlite3.connect(str(target))
        dest_conn = sqlite3.connect(str(DB_PATH))
        src_conn.backup(dest_conn)
        dest_conn.close()
        src_conn.close()
        print(f"[RESTORE] Restaurado desde {filename} (pre-restore: {pre_name})")
        return ok({"restored": filename, "pre_restore_saved": pre_name})
    except Exception as e:
        return err(f"Error al restaurar: {e}", 500)


# ---------------------------------------------------------------------------
# ENDPOINT: EXPORT (backup JSON autocontenido)
# ---------------------------------------------------------------------------

@app.route("/api/export", methods=["GET"])
def export_data():
    """
    Genera un JSON autocontenido compatible con handleImport() del frontend.
    Rehidrata los binarios (adjuntos + logos) como base64 en los objetos.
    """
    conn = get_db()

    clients_rows  = conn.execute("SELECT data_json FROM clients ORDER BY updated_at DESC").fetchall()
    projects_rows = conn.execute("SELECT data_json FROM projects ORDER BY year DESC, updated_at DESC").fetchall()
    sessions_rows = conn.execute("SELECT data_json FROM sessions ORDER BY date ASC").fetchall()
    attach_rows   = conn.execute("SELECT * FROM attachments").fetchall()
    year_row      = conn.execute("SELECT value FROM settings WHERE key='active_year'").fetchone()
    conn.close()

    # Mapa entity_id → base64
    attach_map = {}
    for a in attach_rows:
        fpath = BASE_DIR / a["filepath"]
        if fpath.exists():
            data_b64 = base64.b64encode(fpath.read_bytes()).decode("ascii")
            attach_map[(a["entity"], a["entity_id"])] = {
                "base64":   data_b64,
                "filename": a["filename"],
                "size":     a["size_bytes"]
            }

    clients = []
    for r in clients_rows:
        d = json.loads(r["data_json"])
        att = attach_map.get(("client", str(d.get("id", ""))))
        if att:
            d["logoData"]     = att["base64"]
            d["logoFileName"] = att["filename"]
            d["logoSize"]     = att["size"]
        else:
            d["logoData"] = ""
        clients.append(d)

    sessions = []
    for r in sessions_rows:
        d = json.loads(r["data_json"])
        att = attach_map.get(("session", str(d.get("id", ""))))
        if att:
            d["actaFileData"] = att["base64"]
        else:
            d["actaFileData"] = ""
        sessions.append(d)

    projects = [json.loads(r["data_json"]) for r in projects_rows]

    payload = {
        "version":       2,
        "year":          int(year_row["value"]) if year_row else datetime.now().year,
        "nextClientId":  max((c.get("id", 0) for c in clients), default=1000) + 1,
        "nextProjectId": max((p.get("id", 0) for p in projects), default=5000) + 1,
        "clients":       clients,
        "projects":      projects,
        "sessions":      sessions,
        "_exported_at":  now_iso(),
        "_source":       "tracker_server"
    }
    resp = app.response_class(
        response=json.dumps(payload, ensure_ascii=False, indent=2),
        status=200,
        mimetype="application/json"
    )
    date_str = datetime.now().strftime("%Y-%m-%d")
    resp.headers["Content-Disposition"] = f'attachment; filename="codanor_tracker_backup_{date_str}.json"'
    return resp

# ---------------------------------------------------------------------------
# ENDPOINT: IMPORT (restaurar desde backup JSON)
# ---------------------------------------------------------------------------

@app.route("/api/import", methods=["POST"])
def import_data():
    """
    Fusión: inserta clientes/proyectos/sesiones que no existan.
    No borra ni sobreescribe datos existentes.
    """
    body = request.get_json(force=True, silent=True)
    if not body:
        return err("JSON inválido o vacío")
    if body.get("version") not in (1, 2):
        return err("Versión de backup no soportada (se requiere v1 o v2)")

    conn     = get_db()
    now      = now_iso()
    added    = {"clients": 0, "projects": 0, "sessions": 0, "attachments": 0}
    skipped  = {"clients": 0, "projects": 0, "sessions": 0}

    # Clientes
    for c in body.get("clients", []):
        cid = str(c.get("id", ""))
        if not cid:
            continue
        existing = conn.execute("SELECT id FROM clients WHERE id=?", (cid,)).fetchone()
        if existing:
            skipped["clients"] += 1
            continue
        logo_b64  = c.pop("logoData", "")
        logo_name = c.get("logoFileName", "")
        conn.execute("INSERT INTO clients (id, data_json, updated_at) VALUES (?, ?, ?)",
                     (cid, json.dumps(c, ensure_ascii=False), now))
        if logo_b64 and logo_name:
            _save_attachment_from_b64("client", cid, logo_b64, logo_name, conn, now)
            added["attachments"] += 1
        added["clients"] += 1

    # Proyectos
    for p in body.get("projects", []):
        pid       = str(p.get("id", ""))
        client_id = str(p.get("clientId", p.get("client_id", "")))
        year      = int(p.get("year", datetime.now().year))
        status    = p.get("status", "active")
        if not pid:
            continue
        existing = conn.execute("SELECT id FROM projects WHERE id=?", (pid,)).fetchone()
        if existing:
            skipped["projects"] += 1
            continue
        conn.execute("""
            INSERT INTO projects (id, client_id, year, status, data_json, updated_at)
            VALUES (?, ?, ?, ?, ?, ?)
        """, (pid, client_id, year, status, json.dumps(p, ensure_ascii=False), now))
        added["projects"] += 1

    # Sesiones
    for s in body.get("sessions", []):
        sid        = str(s.get("id", ""))
        project_id = str(s.get("projectId", s.get("project_id", "")))
        client_id  = str(s.get("clientId", s.get("client_id", "")))
        if not client_id:
            row2 = conn.execute("SELECT client_id FROM projects WHERE id=?", (project_id,)).fetchone()
            client_id = row2["client_id"] if row2 else ""
        date      = s.get("date", "")
        completed = 1 if s.get("completed") else 0
        if not sid:
            continue
        existing = conn.execute("SELECT id FROM sessions WHERE id=?", (sid,)).fetchone()
        if existing:
            skipped["sessions"] += 1
            continue
        acta_b64  = s.pop("actaFileData", "")
        acta_name = s.get("actaFileName", "")
        conn.execute("""
            INSERT INTO sessions (id, project_id, client_id, date, completed, data_json, updated_at)
            VALUES (?, ?, ?, ?, ?, ?, ?)
        """, (sid, project_id, client_id, date, completed,
              json.dumps(s, ensure_ascii=False), now))
        if acta_b64 and acta_name:
            _save_attachment_from_b64("session", sid, acta_b64, acta_name, conn, now)
            added["attachments"] += 1
        added["sessions"] += 1

    conn.commit()
    conn.close()
    return ok({"added": added, "skipped": skipped})

# ---------------------------------------------------------------------------
# ENDPOINT: MIGRATE (one-shot desde localStorage JSON)
# ---------------------------------------------------------------------------

@app.route("/api/migrate", methods=["POST"])
def migrate_from_localstorage():
    """
    Acepta el JSON exportado por la app (codanor_tracker_YYYY_MM-DD.json).
    Upsert completo: actualiza si existe, inserta si no existe.
    Idempotente: seguro de ejecutar más de una vez.
    """
    body = request.get_json(force=True, silent=True)
    if not body:
        return err("JSON inválido o vacío")

    conn  = get_db()
    now   = now_iso()
    stats = {"clients": 0, "projects": 0, "sessions": 0, "attachments": 0}

    # Guardar año activo
    year = body.get("year", datetime.now().year)
    conn.execute("""
        INSERT INTO settings (key, value) VALUES ('active_year', ?)
        ON CONFLICT(key) DO UPDATE SET value=excluded.value
    """, (str(year),))

    # --- CLIENTES ---
    for c in body.get("clients", []):
        cid = str(c.get("id", ""))
        if not cid:
            continue
        logo_b64  = c.pop("logoData", "")
        logo_name = c.get("logoFileName", "")
        conn.execute("""
            INSERT INTO clients (id, data_json, updated_at) VALUES (?, ?, ?)
            ON CONFLICT(id) DO UPDATE SET
                data_json=excluded.data_json, updated_at=excluded.updated_at
        """, (cid, json.dumps(c, ensure_ascii=False), now))
        if logo_b64 and logo_name:
            # Eliminar logo anterior si hay
            old = conn.execute("SELECT filepath FROM attachments WHERE entity='client' AND entity_id=?", (cid,)).fetchone()
            if old:
                old_p = BASE_DIR / old["filepath"]
                if old_p.exists(): old_p.unlink()
                conn.execute("DELETE FROM attachments WHERE entity='client' AND entity_id=?", (cid,))
            _save_attachment_from_b64("client", cid, logo_b64, logo_name, conn, now)
            stats["attachments"] += 1
        stats["clients"] += 1

    # --- PROYECTOS ---
    for p in body.get("projects", []):
        pid       = str(p.get("id", ""))
        client_id = str(p.get("clientId", p.get("client_id", "")))
        year_p    = int(p.get("year", year))
        status    = p.get("status", "active")
        if not pid:
            continue
        conn.execute("""
            INSERT INTO projects (id, client_id, year, status, data_json, updated_at)
            VALUES (?, ?, ?, ?, ?, ?)
            ON CONFLICT(id) DO UPDATE SET
                client_id=excluded.client_id, year=excluded.year,
                status=excluded.status, data_json=excluded.data_json,
                updated_at=excluded.updated_at
        """, (pid, client_id, year_p, status, json.dumps(p, ensure_ascii=False), now))
        stats["projects"] += 1

    # --- SESIONES ---
    for s in body.get("sessions", []):
        sid        = str(s.get("id", ""))
        project_id = str(s.get("projectId", s.get("project_id", "")))
        client_id  = str(s.get("clientId", s.get("client_id", "")))
        if not client_id:
            row2 = conn.execute("SELECT client_id FROM projects WHERE id=?", (project_id,)).fetchone()
            client_id = row2["client_id"] if row2 else ""
        date      = s.get("date", "")
        completed = 1 if s.get("completed") else 0
        if not sid:
            continue
        acta_b64  = s.pop("actaFileData", "")
        acta_name = s.get("actaFileName", "")
        conn.execute("""
            INSERT INTO sessions (id, project_id, client_id, date, completed, data_json, updated_at)
            VALUES (?, ?, ?, ?, ?, ?, ?)
            ON CONFLICT(id) DO UPDATE SET
                project_id=excluded.project_id, client_id=excluded.client_id,
                date=excluded.date, completed=excluded.completed,
                data_json=excluded.data_json, updated_at=excluded.updated_at
        """, (sid, project_id, client_id, date, completed,
              json.dumps(s, ensure_ascii=False), now))
        if acta_b64 and acta_name:
            old = conn.execute("SELECT filepath FROM attachments WHERE entity='session' AND entity_id=?", (sid,)).fetchone()
            if old:
                old_p = BASE_DIR / old["filepath"]
                if old_p.exists(): old_p.unlink()
                conn.execute("DELETE FROM attachments WHERE entity='session' AND entity_id=?", (sid,))
            _save_attachment_from_b64("session", sid, acta_b64, acta_name, conn, now)
            stats["attachments"] += 1
        stats["sessions"] += 1

    conn.commit()
    conn.close()
    print(f"[MIGRATE] Clientes: {stats['clients']} | Proyectos: {stats['projects']} | "
          f"Sesiones: {stats['sessions']} | Adjuntos: {stats['attachments']}")
    return ok(stats)

# ---------------------------------------------------------------------------
# HELPER INTERNO: guardar adjunto desde base64
# ---------------------------------------------------------------------------

def _save_attachment_from_b64(entity, entity_id, b64, filename, conn, now):
    """Guarda un binario base64 en disco e inserta en tabla attachments."""
    if "," in b64:
        b64 = b64.split(",", 1)[1]
    try:
        file_bytes = base64.b64decode(b64)
    except Exception:
        return

    ext      = Path(filename).suffix.lower()
    dest_dir = LOGOS_DIR if entity == "client" else SESSIONS_DIR
    ts       = int(datetime.now().timestamp() * 1000)
    safe_n   = safe_filename(Path(filename).stem) + ext
    disk_n   = f"{entity_id}_{ts}_{safe_n}"
    rel_path = f"uploads/tracker/{'logos' if entity == 'client' else 'sessions'}/{disk_n}"
    dest     = dest_dir / disk_n
    dest.write_bytes(file_bytes)

    mime_map = {
        ".pdf": "application/pdf",
        ".docx": "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
        ".xlsx": "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        ".txt": "text/plain",
        ".doc": "application/msword",
        ".odt": "application/vnd.oasis.opendocument.text",
        ".png": "image/png",
    }
    mimetype = mime_map.get(ext, "application/octet-stream")
    aid = gen_id("att_")
    conn.execute("""
        INSERT INTO attachments (id, entity, entity_id, filename, filepath, mimetype, size_bytes, created_at)
        VALUES (?, ?, ?, ?, ?, ?, ?, ?)
    """, (aid, entity, entity_id, filename, rel_path, mimetype, len(file_bytes), now))

# ---------------------------------------------------------------------------
# ARRANQUE
# ---------------------------------------------------------------------------

if __name__ == "__main__":
    init_db()

    # Backup automático al arrancar
    run_backup("startup")

    # Timer de backup cada 24h (thread daemon, muere con el proceso principal)
    _timer = threading.Thread(target=_backup_timer_loop, daemon=True, name="backup-timer")
    _timer.start()
    print(f"[BACKUP] Timer activo — backup automático cada {BACKUP_INTERVAL_H}h")

    # Mostrar banner en terminal (mismo estilo que server.py de PSP)
    print()
    print("╔══════════════════════════════════════════════════════╗")
    print("║   CODANOR — Planificación Diaria de Proyectos v1.0  ║")
    print("╠══════════════════════════════════════════════════════╣")
    print(f"║   http://localhost:{PORT}/                           ║")
    print(f"║   Base de datos: tracker.db                         ║")
    print(f"║   Backups: backups/ (7d/4w/3m)                      ║")
    print("╚══════════════════════════════════════════════════════╝")
    print()
    print(f"  http://localhost:{PORT}/")
    print()
    print(f"  API: http://localhost:{PORT}/api/...")
    print(f"  Ctrl+C para detener")
    print()

    app.run(host=HOST, port=PORT, debug=False)
