"""
AGENTE DE CORREOS IA - Version Web
====================================
Flask app que corre en Railway.
Lee Outlook via Microsoft Graph, analiza con Claude, muestra dashboard.
"""

import os
import json
import sqlite3
import threading
import time
from datetime import datetime, timedelta
from pathlib import Path
import requests
from flask import Flask, render_template, jsonify, redirect, url_for, session, request

app = Flask(__name__)
app.secret_key = os.environ.get("SECRET_KEY", "cambia-esto-por-algo-aleatorio-123")

# ── Credenciales desde variables de entorno (se configuran en Railway) ──
CLIENT_ID     = os.environ.get("CLIENT_ID", "")
CLIENT_SECRET = os.environ.get("CLIENT_SECRET", "")
TENANT_ID     = os.environ.get("TENANT_ID", "")
CLAUDE_KEY    = os.environ.get("CLAUDE_API_KEY", "")
MAX_CORREOS   = int(os.environ.get("MAX_CORREOS", "30"))
DIAS_ATRAS    = int(os.environ.get("DIAS_ATRAS", "3"))
# URL publica de tu app en Railway (ej: https://mi-agente.up.railway.app)
APP_URL       = os.environ.get("APP_URL", "http://localhost:5000")

DB_PATH = Path("/tmp/correos.db")   # Railway usa /tmp para storage temporal


# ═══════════════════════════════════════════
#  BASE DE DATOS
# ═══════════════════════════════════════════

def iniciar_db():
    con = sqlite3.connect(DB_PATH)
    cur = con.cursor()
    cur.execute("""
        CREATE TABLE IF NOT EXISTS correos (
            id TEXT PRIMARY KEY,
            de TEXT, asunto TEXT, fecha TEXT,
            resumen TEXT, prioridad TEXT, tipo TEXT,
            accion INTEGER DEFAULT 0, accion_texto TEXT,
            es_prospecto INTEGER DEFAULT 0,
            empresa TEXT, monto_estimado TEXT,
            procesado_en TEXT
        )
    """)
    cur.execute("""
        CREATE TABLE IF NOT EXISTS prospectos (
            email TEXT PRIMARY KEY,
            nombre TEXT, empresa TEXT, monto_estimado TEXT,
            estado TEXT, ultimo_contacto TEXT,
            dias_sin_respuesta INTEGER DEFAULT 0, notas TEXT
        )
    """)
    cur.execute("""
        CREATE TABLE IF NOT EXISTS tokens (
            id INTEGER PRIMARY KEY,
            access_token TEXT, refresh_token TEXT,
            expires_at TEXT, user_email TEXT
        )
    """)
    con.commit()
    con.close()


def guardar_token(access_token, refresh_token, expires_in, user_email):
    expira = (datetime.utcnow() + timedelta(seconds=expires_in)).isoformat()
    con = sqlite3.connect(DB_PATH)
    cur = con.cursor()
    cur.execute("DELETE FROM tokens")
    cur.execute(
        "INSERT INTO tokens (access_token, refresh_token, expires_at, user_email) VALUES (?,?,?,?)",
        (access_token, refresh_token, expira, user_email)
    )
    con.commit()
    con.close()


def obtener_token_guardado():
    con = sqlite3.connect(DB_PATH)
    con.row_factory = sqlite3.Row
    cur = con.cursor()
    cur.execute("SELECT * FROM tokens LIMIT 1")
    row = cur.fetchone()
    con.close()
    return dict(row) if row else None


def refrescar_token_si_necesario():
    datos = obtener_token_guardado()
    if not datos:
        return None
    expira = datetime.fromisoformat(datos["expires_at"])
    if datetime.utcnow() >= expira - timedelta(minutes=5):
        # Refrescar
        resp = requests.post(
            f"https://login.microsoftonline.com/{TENANT_ID}/oauth2/v2.0/token",
            data={
                "client_id": CLIENT_ID,
                "client_secret": CLIENT_SECRET,
                "grant_type": "refresh_token",
                "refresh_token": datos["refresh_token"],
                "scope": "offline_access Mail.Read User.Read",
            }, timeout=30
        )
        if resp.ok:
            j = resp.json()
            guardar_token(
                j["access_token"],
                j.get("refresh_token", datos["refresh_token"]),
                j.get("expires_in", 3600),
                datos["user_email"]
            )
            return j["access_token"]
        return None
    return datos["access_token"]


def correo_ya_procesado(cid):
    con = sqlite3.connect(DB_PATH)
    cur = con.cursor()
    cur.execute("SELECT id FROM correos WHERE id=?", (cid,))
    existe = cur.fetchone() is not None
    con.close()
    return existe


def guardar_correo(datos):
    con = sqlite3.connect(DB_PATH)
    cur = con.cursor()
    cur.execute("""
        INSERT OR REPLACE INTO correos VALUES
        (:id,:de,:asunto,:fecha,:resumen,:prioridad,:tipo,
         :accion,:accion_texto,:es_prospecto,:empresa,:monto_estimado,:procesado_en)
    """, datos)
    if datos["es_prospecto"] and datos.get("prospecto_datos"):
        p = datos["prospecto_datos"]
        cur.execute("""
            INSERT INTO prospectos
            (email,nombre,empresa,monto_estimado,estado,ultimo_contacto,dias_sin_respuesta,notas)
            VALUES (:email,:nombre,:empresa,:monto_estimado,'Activo',:ultimo_contacto,0,:notas)
            ON CONFLICT(email) DO UPDATE SET
                ultimo_contacto=excluded.ultimo_contacto,
                dias_sin_respuesta=CAST(
                    (julianday('now')-julianday(excluded.ultimo_contacto)) AS INTEGER),
                notas=excluded.notas
        """, p)
    con.commit()
    con.close()


def obtener_correos_db(filtro="todos"):
    con = sqlite3.connect(DB_PATH)
    con.row_factory = sqlite3.Row
    cur = con.cursor()
    where = ""
    if filtro == "urgentes":
        where = "WHERE prioridad='alta'"
    elif filtro == "prospectos":
        where = "WHERE es_prospecto=1"
    elif filtro == "accion":
        where = "WHERE accion=1"
    cur.execute(f"""
        SELECT * FROM correos {where}
        ORDER BY
            CASE prioridad WHEN 'alta' THEN 1 WHEN 'media' THEN 2 ELSE 3 END,
            fecha DESC
        LIMIT 60
    """)
    rows = [dict(r) for r in cur.fetchall()]
    con.close()
    return rows


def obtener_prospectos_db():
    con = sqlite3.connect(DB_PATH)
    con.row_factory = sqlite3.Row
    cur = con.cursor()
    cur.execute("SELECT * FROM prospectos ORDER BY dias_sin_respuesta DESC LIMIT 20")
    rows = [dict(r) for r in cur.fetchall()]
    con.close()
    return rows


def obtener_stats():
    con = sqlite3.connect(DB_PATH)
    cur = con.cursor()
    cur.execute("SELECT COUNT(*) FROM correos")
    total = cur.fetchone()[0]
    cur.execute("SELECT COUNT(*) FROM correos WHERE prioridad='alta'")
    urgentes = cur.fetchone()[0]
    cur.execute("SELECT COUNT(*) FROM correos WHERE accion=1")
    con_accion = cur.fetchone()[0]
    cur.execute("SELECT COUNT(*) FROM prospectos")
    prospectos = cur.fetchone()[0]
    con.close()
    return {"total": total, "urgentes": urgentes,
            "con_accion": con_accion, "prospectos": prospectos}


# ═══════════════════════════════════════════
#  MICROSOFT GRAPH (OAUTH + CORREOS)
# ═══════════════════════════════════════════

def auth_url():
    scopes = "offline_access Mail.Read User.Read"
    redirect = f"{APP_URL}/callback"
    return (
        f"https://login.microsoftonline.com/{TENANT_ID}/oauth2/v2.0/authorize"
        f"?client_id={CLIENT_ID}"
        f"&response_type=code"
        f"&redirect_uri={requests.utils.quote(redirect, safe='')}"
        f"&scope={requests.utils.quote(scopes, safe='')}"
        f"&response_mode=query"
    )


def obtener_correos_outlook(token):
    desde = (datetime.utcnow() - timedelta(days=DIAS_ATRAS)).strftime("%Y-%m-%dT00:00:00Z")
    url = (
        f"https://graph.microsoft.com/v1.0/me/messages"
        f"?$filter=receivedDateTime ge {desde}"
        f"&$orderby=receivedDateTime desc"
        f"&$top={MAX_CORREOS}"
        f"&$select=id,subject,from,receivedDateTime,bodyPreview,isRead"
    )
    resp = requests.get(url, headers={"Authorization": f"Bearer {token}"}, timeout=30)
    resp.raise_for_status()
    return resp.json().get("value", [])


# ═══════════════════════════════════════════
#  CLAUDE AI
# ═══════════════════════════════════════════

def analizar_con_claude(asunto, remitente, preview):
    prompt = f"""Analiza este correo de trabajo. Responde SOLO con JSON valido, sin texto adicional ni backticks.

Correo:
- De: {remitente}
- Asunto: {asunto}
- Contenido: {preview[:800]}

JSON requerido:
{{
  "prioridad": "alta|media|baja",
  "tipo": "prospecto|cliente|interno|proveedor|spam|info|otro",
  "resumen": "maximo 2 oraciones claras",
  "accion_requerida": true|false,
  "accion_texto": "que hacer (vacio si no aplica)",
  "es_prospecto": true|false,
  "empresa": "nombre empresa o vacio",
  "monto_estimado": "monto si se menciona o vacio",
  "notas_prospecto": "contexto clave si es prospecto o vacio"
}}

Prioridad alta = respuesta urgente hoy, decision de negocio, prospecto caliente.
Prioridad media = requiere atencion esta semana.
Prioridad baja = informativo, sin accion."""

    resp = requests.post(
        "https://api.anthropic.com/v1/messages",
        headers={
            "x-api-key": CLAUDE_KEY,
            "anthropic-version": "2023-06-01",
            "content-type": "application/json",
        },
        json={
            "model": "claude-sonnet-4-20250514",
            "max_tokens": 500,
            "messages": [{"role": "user", "content": prompt}],
        },
        timeout=30,
    )
    resp.raise_for_status()
    texto = resp.json()["content"][0]["text"].strip()
    texto = texto.replace("```json", "").replace("```", "").strip()
    return json.loads(texto)


# ═══════════════════════════════════════════
#  SINCRONIZACION (corre en hilo separado)
# ═══════════════════════════════════════════

sync_status = {"corriendo": False, "ultimo": None, "mensaje": "Sin sincronizar", "nuevos": 0}


def sincronizar():
    global sync_status
    if sync_status["corriendo"]:
        return
    sync_status["corriendo"] = True
    sync_status["mensaje"] = "Sincronizando..."
    nuevos = 0
    try:
        token = refrescar_token_si_necesario()
        if not token:
            sync_status["mensaje"] = "Error: no hay sesion activa. Vuelve a conectar Outlook."
            return
        correos = obtener_correos_outlook(token)
        for correo in correos:
            cid = correo.get("id", "")
            if correo_ya_procesado(cid):
                continue
            rem = correo.get("from", {}).get("emailAddress", {})
            nombre = rem.get("name", "") or rem.get("address", "Desconocido")
            email  = rem.get("address", "")
            asunto  = correo.get("subject", "(sin asunto)")
            preview = correo.get("bodyPreview", "")
            fecha   = correo.get("receivedDateTime", "")
            try:
                analisis = analizar_con_claude(asunto, f"{nombre} <{email}>", preview)
            except Exception:
                continue
            datos = {
                "id": cid,
                "de": f"{nombre} <{email}>",
                "asunto": asunto,
                "fecha": fecha,
                "resumen": analisis.get("resumen", ""),
                "prioridad": analisis.get("prioridad", "baja"),
                "tipo": analisis.get("tipo", "otro"),
                "accion": 1 if analisis.get("accion_requerida") else 0,
                "accion_texto": analisis.get("accion_texto", ""),
                "es_prospecto": 1 if analisis.get("es_prospecto") else 0,
                "empresa": analisis.get("empresa", ""),
                "monto_estimado": analisis.get("monto_estimado", ""),
                "procesado_en": datetime.now().isoformat(),
            }
            if datos["es_prospecto"]:
                datos["prospecto_datos"] = {
                    "email": email,
                    "nombre": nombre,
                    "empresa": analisis.get("empresa", ""),
                    "monto_estimado": analisis.get("monto_estimado", ""),
                    "ultimo_contacto": fecha[:10] if fecha else datetime.now().strftime("%Y-%m-%d"),
                    "notas": analisis.get("notas_prospecto", ""),
                }
            guardar_correo(datos)
            nuevos += 1
        sync_status["ultimo"] = datetime.now().strftime("%d/%m/%Y %H:%M")
        sync_status["nuevos"] = nuevos
        sync_status["mensaje"] = f"OK · {nuevos} correos nuevos procesados"
    except Exception as e:
        sync_status["mensaje"] = f"Error: {str(e)[:100]}"
    finally:
        sync_status["corriendo"] = False


def auto_sync():
    """Sincroniza automaticamente cada 60 minutos."""
    while True:
        time.sleep(3600)
        token = refrescar_token_si_necesario()
        if token:
            sincronizar()


# ═══════════════════════════════════════════
#  RUTAS FLASK
# ═══════════════════════════════════════════

@app.route("/")
def index():
    token = refrescar_token_si_necesario()
    if not token:
        return render_template("login.html")
    return render_template("dashboard.html")


@app.route("/login")
def login():
    return redirect(auth_url())


@app.route("/callback")
def callback():
    code = request.args.get("code")
    if not code:
        return "Error: no se recibio codigo de autorizacion.", 400
    redirect_uri = f"{APP_URL}/callback"
    resp = requests.post(
        f"https://login.microsoftonline.com/{TENANT_ID}/oauth2/v2.0/token",
        data={
            "client_id": CLIENT_ID,
            "client_secret": CLIENT_SECRET,
            "code": code,
            "grant_type": "authorization_code",
            "redirect_uri": redirect_uri,
            "scope": "offline_access Mail.Read User.Read",
        }, timeout=30
    )
    if not resp.ok:
        return f"Error al obtener token: {resp.text}", 400
    j = resp.json()
    # Obtener email del usuario
    me = requests.get(
        "https://graph.microsoft.com/v1.0/me",
        headers={"Authorization": f"Bearer {j['access_token']}"},
        timeout=15
    ).json()
    user_email = me.get("mail") or me.get("userPrincipalName", "usuario")
    guardar_token(
        j["access_token"],
        j.get("refresh_token", ""),
        j.get("expires_in", 3600),
        user_email
    )
    # Sincronizar en segundo plano
    threading.Thread(target=sincronizar, daemon=True).start()
    return redirect("/")


@app.route("/api/stats")
def api_stats():
    return jsonify(obtener_stats())


@app.route("/api/correos")
def api_correos():
    filtro = request.args.get("filtro", "todos")
    return jsonify(obtener_correos_db(filtro))


@app.route("/api/prospectos")
def api_prospectos():
    return jsonify(obtener_prospectos_db())


@app.route("/api/sync", methods=["POST"])
def api_sync():
    threading.Thread(target=sincronizar, daemon=True).start()
    return jsonify({"ok": True, "mensaje": "Sincronizacion iniciada"})


@app.route("/api/sync/status")
def api_sync_status():
    return jsonify(sync_status)


@app.route("/logout")
def logout():
    con = sqlite3.connect(DB_PATH)
    con.execute("DELETE FROM tokens")
    con.commit()
    con.close()
    return redirect("/")


# ═══════════════════════════════════════════
#  INICIO
# ═══════════════════════════════════════════

iniciar_db()
threading.Thread(target=auto_sync, daemon=True).start()

if __name__ == "__main__":
    port = int(os.environ.get("PORT", 5000))
    app.run(host="0.0.0.0", port=port, debug=False)
