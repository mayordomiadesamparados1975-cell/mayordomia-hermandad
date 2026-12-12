import streamlit as st
import requests
import pandas as pd
import io
import os
from PIL import Image
import zipfile
import base64
import json
from datetime import datetime
from operator import itemgetter

@st.cache_resource
def obtener_sesion_http():
    s = requests.Session()
    s.headers.update({
        "Authorization": f"Bearer {st.secrets['TURSO_AUTH_TOKEN']}",
        "Content-Type": "application/json"
    })
    return s

def ejecutar_turso_http(sql, params=()):
    url = st.secrets["TURSO_DATABASE_URL"].replace("libsql://", "https://").rstrip("/") + "/v2/pipeline"
    args = list()
    for p in params:
        if p is None:
            args.append({"type": "null"})
        elif isinstance(p, int):
            args.append({"type": "integer", "value": str(p)})
        elif isinstance(p, float):
            args.append({"type": "float", "value": p})
        else:
            args.append({"type": "text", "value": str(p)})
    payload = {"requests": [{"type": "execute", "stmt": {"sql": sql, "args": args}}, {"type": "close"}]}
    try:
        r = obtener_sesion_http().post(url, json=payload, timeout=15)
    except requests.exceptions.RequestException:
        obtener_sesion_http.clear()
        r = obtener_sesion_http().post(url, json=payload, timeout=15)
    r.raise_for_status()
    res = itemgetter(0)(r.json()["results"])["response"]["result"]
    cols = [c["name"] for c in res.get("cols", list())]
    rows = list()
    for row in res.get("rows", list()):
        fila = list()
        for cell in row:
            t = cell.get("type")
            if t == "null":
                fila.append(None)
            elif t == "integer":
                fila.append(int(cell.get("value")))
            elif t == "float":
                fila.append(float(cell.get("value")))
            else:
                fila.append(cell.get("value"))
        rows.append(tuple(fila))
    return cols, rows

class TursoCursor:
    def __init__(self):
        self.rows = list()
    def execute(self, sql, params=()):
        _, self.rows = ejecutar_turso_http(sql, params)
        return self
    def fetchall(self):
        return self.rows
    def fetchone(self):
        return itemgetter(0)(self.rows) if self.rows else None

class TursoConn:
    def cursor(self):
        return TursoCursor()
    def commit(self):
        pass
    def sync(self):
        pass

def leer_tabla_turso(sql):
    cols, rows = ejecutar_turso_http(sql)
    return pd.DataFrame(rows, columns=cols)

def registrar_presencia_usuario(nombre_usuario, accion="registrar"):
    ahora_str = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    ejecutar_turso_http("INSERT OR REPLACE INTO config_sistema (clave, valor) VALUES ('ultimo_usuario', ?)", (f"{nombre_usuario} ({ahora_str})",))
    ejecutar_turso_http("INSERT OR REPLACE INTO config_sistema (clave, valor) VALUES ('ultima_accion', ?)", (accion,))

def comprobar_bloqueo_concurrencia(nombre_actual):
    try:
        _, res_u = ejecutar_turso_http("SELECT valor FROM config_sistema WHERE clave = 'ultimo_usuario'")
        _, res_a = ejecutar_turso_http("SELECT valor FROM config_sistema WHERE clave = 'ultima_accion'")
        if res_u and res_a:
            user_info = itemgetter(0)(res_u)[0]
            accion_info = itemgetter(0)(res_a)[0]
            if nombre_actual not in user_info:
                fecha_partes = user_info.split("(")[1].replace(")", "").strip()
                fecha_dt = datetime.strptime(fecha_partes, "%Y-%m-%d %H:%M:%S")
                if (datetime.now() - fecha_dt).total_seconds() < 300:
                    return f"⚠️ {user_info} está usando el módulo de {accion_info} ahora mismo. Espera a que termine para evitar duplicados."
    except:
        pass
    return None

def conectar_bd():
    conn = TursoConn()
    if "bd_inicializada" not in st.session_state:
        cursor = conn.cursor()
        cursor.execute("CREATE TABLE IF NOT EXISTS contabilidad (id INTEGER PRIMARY KEY AUTOINCREMENT, fecha TEXT NOT NULL, tipo TEXT NOT NULL, origen_destino TEXT NOT NULL, partida TEXT NOT NULL, proveedor TEXT DEFAULT '', num_factura TEXT DEFAULT '', concepto TEXT NOT NULL, forma_pago TEXT NOT NULL, importe REAL NOT NULL, comprobante TEXT, eliminado INTEGER DEFAULT 0, pendiente INTEGER DEFAULT 0)")
        try: cursor.execute("ALTER TABLE contabilidad ADD COLUMN eliminado INTEGER DEFAULT 0")
        except: pass
        try: cursor.execute("ALTER TABLE contabilidad ADD COLUMN pendiente INTEGER DEFAULT 0")
        except: pass
        try: cursor.execute("ALTER TABLE contabilidad ADD COLUMN proveedor TEXT DEFAULT ''")
        except: pass
        try: cursor.execute("ALTER TABLE contabilidad ADD COLUMN num_factura TEXT DEFAULT ''")
        except: pass
        cursor.execute("CREATE TABLE IF NOT EXISTS traspasos_internos (id INTEGER PRIMARY KEY AUTOINCREMENT, fecha TEXT NOT NULL, origen TEXT NOT NULL, destino TEXT NOT NULL, importe REAL NOT NULL, concepto TEXT NOT NULL)")
        cursor.execute("CREATE TABLE IF NOT EXISTS partidas_personalizadas (id INTEGER PRIMARY KEY AUTOINCREMENT, tipo TEXT NOT NULL, nombre TEXT NOT NULL UNIQUE)")
        cursor.execute("CREATE TABLE IF NOT EXISTS saldos_iniciales (id INTEGER PRIMARY KEY, caja_inicio REAL DEFAULT 0.0, banco_inicio REAL DEFAULT 0.0)")
        cursor.execute("INSERT OR IGNORE INTO saldos_iniciales (id, caja_inicio, banco_inicio) VALUES (1, 0.0, 0.0)")
        cursor.execute("CREATE TABLE IF NOT EXISTS presupuestos (partida TEXT PRIMARY KEY, tipo TEXT NOT NULL, importe_presupuestado REAL DEFAULT 0.0)")
        cursor.execute("CREATE TABLE IF NOT EXISTS archivos_nube (nombre TEXT PRIMARY KEY, datos_b64 TEXT NOT NULL)")
        cursor.execute("CREATE TABLE IF NOT EXISTS config_sistema (clave TEXT PRIMARY KEY, valor TEXT NOT NULL)")
        cursor.execute("CREATE TABLE IF NOT EXISTS auditoria (id INTEGER PRIMARY KEY AUTOINCREMENT, fecha_hora TEXT NOT NULL, usuario TEXT NOT NULL, accion TEXT NOT NULL, detalle TEXT)")
        st.session_state.bd_inicializada = True
    return conn

def guardar_archivo_nube(nombre, datos_bytes):
    if nombre.lower().endswith((".png", ".jpg", ".jpeg")):
        try:
            img = Image.open(io.BytesIO(datos_bytes))
            if img.mode in ("RGBA", "P"):
                img = img.convert("RGB")
            img.thumbnail((1100, 1100))
            buf_comp = io.BytesIO()
            img.save(buf_comp, format="JPEG", quality=75, optimize=True)
            datos_bytes = buf_comp.getvalue()
        except Exception:
            pass
    b64_str = base64.b64encode(datos_bytes).decode("utf-8")
    ejecutar_turso_http("INSERT OR REPLACE INTO archivos_nube (nombre, datos_b64) VALUES (?, ?)", (nombre, b64_str))

def registrar_auditoria(usuario, accion, detalle):
    ahora_str = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    ejecutar_turso_http("INSERT INTO auditoria (fecha_hora, usuario, accion, detalle) VALUES (?, ?, ?, ?)", (ahora_str, usuario, accion, detalle))


def leer_archivo_nube(nombre):
    _, rows = ejecutar_turso_http("SELECT datos_b64 FROM archivos_nube WHERE nombre = ?", (nombre,))
    if rows and rows[0][0]:
        return base64.b64decode(rows[0][0])
    return None

def borrar_registro(id_reg):
    ejecutar_turso_http("UPDATE contabilidad SET eliminado = 1 WHERE id = ?", (id_reg,))

def generar_backup_zip():
    buf = io.BytesIO()
    excel_buf = io.BytesIO()
    tablas = ["contabilidad", "partidas_personalizadas", "saldos_iniciales", "presupuestos", "config_sistema", "traspasos_internos"]
    respaldo = {}
    with pd.ExcelWriter(excel_buf, engine="openpyxl") as writer:
        for t in tablas:
            try:
                cols, rows = ejecutar_turso_http(f"SELECT * FROM {t}")
                respaldo[t] = {"cols": cols, "rows": rows}
                pd.DataFrame(rows, columns=cols).to_excel(writer, sheet_name=t[:31], index=False)
            except Exception as e:
                respaldo[t] = {"cols": [], "rows": [], "error": str(e)}
    _, archivos = ejecutar_turso_http("SELECT nombre, datos_b64 FROM archivos_nube")
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("datos_hermandad.json", json.dumps(respaldo, ensure_ascii=False, indent=2))
        zf.writestr("Contabilidad_Completa_Desamparados.xlsx", excel_buf.getvalue())
        for nom, b64 in archivos:
            if nom and b64:
                zf.writestr(f"tickets/{nom}", base64.b64decode(b64))
    buf.seek(0)
    return buf

def restaurar_backup_zip(archivo_zip):
    with zipfile.ZipFile(archivo_zip, "r") as zf:
        respaldo = json.loads(zf.read("datos_hermandad.json").decode("utf-8"))
        for t in ["contabilidad", "partidas_personalizadas", "saldos_iniciales", "presupuestos", "config_sistema", "traspasos_internos", "archivos_nube"]:
            ejecutar_turso_http(f"DELETE FROM {t}")
        for t, contenido in respaldo.items():
            if not contenido.get("rows"):
                continue
            cols = contenido["cols"]
            placeholders = ", ".join(["?"] * len(cols))
            col_names = ", ".join(cols)
            for fila in contenido["rows"]:
                ejecutar_turso_http(f"INSERT INTO {t} ({col_names}) VALUES ({placeholders})", tuple(fila))
        for item in zf.namelist():
            if item.startswith("tickets/") and not item.endswith("/"):
                nom_real = item.replace("tickets/", "", 1)
                b64_str = base64.b64encode(zf.read(item)).decode("utf-8")
                ejecutar_turso_http("INSERT OR REPLACE INTO archivos_nube (nombre, datos_b64) VALUES (?, ?)", (nom_real, b64_str))
@st.cache_data
def obtener_escudo_b64():
    if os.path.exists("escudo.png"):
        with open("escudo.png", "rb") as f:
            return base64.b64encode(f.read()).decode()
    return ""
def obtener_partidas(tipo):
    df_p = leer_tabla_turso(f"SELECT nombre FROM partidas_personalizadas WHERE tipo = '{tipo}' ORDER BY nombre ASC")
    if not df_p.empty:
        return df_p['nombre'].tolist()
    if tipo == "Ingreso":
        return ["DH1 - Cuota de Hermanos", "EH1 - Donativos y Limosnas", "IH2 - Ambigú / Convivencias"]
    return ["AH1 - Cultos y Función Principal", "BH1 - Caridad y Obra Social", "LH1 - Mantenimiento y Suministros"]
def generar_excel(df, agrupar=False):
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as writer:
        if agrupar and "Partida" in df.columns:
            df.sort_values(by=["Partida", "Fecha"] if "Fecha" in df.columns else ["Partida"]).to_excel(writer, index=False, sheet_name="Contabilidad")
        else:
            df.to_excel(writer, index=False, sheet_name="Contabilidad")
    buf.seek(0)
    return buf.getvalue()
