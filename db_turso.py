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
from zoneinfo import ZoneInfo
import re

ZONA_MADRID = ZoneInfo("Europe/Madrid")

def ahora_madrid():
    return datetime.now(ZONA_MADRID).replace(tzinfo=None)

from zoneinfo import ZoneInfo
import re

ZONA_MADRID = ZoneInfo("Europe/Madrid")

def ahora_madrid():
    return datetime.now(ZONA_MADRID).replace(tzinfo=None)

from operator import itemgetter

def _fecha_hora_es(valor):
    """Fecha guardada como DD/MM/AAAA [HH:MM] para mostrarla; no toca lo guardado."""
    txt = str(valor or "").strip()
    for fmt in ("%Y-%m-%d %H:%M:%S", "%Y-%m-%d %H:%M", "%Y-%m-%d"):
        try:
            dt = datetime.strptime(txt, fmt)
            return dt.strftime("%d/%m/%Y %H:%M" if "%H" in fmt else "%d/%m/%Y")
        except Exception:
            pass
    return txt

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
        # Solo se reintentan lecturas. Reintentar una escritura podría duplicarla
        # si Turso la ejecutó pero se perdió la respuesta.
        if not sql.lstrip().upper().startswith(("SELECT", "PRAGMA")):
            raise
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
    ahora_str = ahora_madrid().strftime("%Y-%m-%d %H:%M:%S")
    ejecutar_turso_http("INSERT OR REPLACE INTO config_sistema (clave, valor) VALUES ('ultimo_usuario', ?)", (f"{nombre_usuario} ({ahora_str})",))
    ejecutar_turso_http("INSERT OR REPLACE INTO config_sistema (clave, valor) VALUES ('ultima_accion', ?)", (accion,))

def comprobar_bloqueo_concurrencia(nombre_actual):
    try:
        _, res_cfg = ejecutar_turso_http("SELECT clave, valor FROM config_sistema WHERE clave IN ('ultimo_usuario', 'ultima_accion')")
        _cfg = {fila[0]: fila[1] for fila in res_cfg}
        if _cfg.get("ultimo_usuario") and _cfg.get("ultima_accion"):
            user_info = _cfg["ultimo_usuario"]
            accion_info = _cfg["ultima_accion"]
            if nombre_actual not in user_info:
                fecha_partes = user_info.split("(")[1].replace(")", "").strip()
                fecha_dt = datetime.strptime(fecha_partes, "%Y-%m-%d %H:%M:%S")
                if (ahora_madrid() - fecha_dt).total_seconds() < 300:
                    _nombre_otro = user_info.split("(")[0].strip()
                    return f"⚠️ {_nombre_otro} ({_fecha_hora_es(fecha_partes)}) está usando el módulo de {accion_info} ahora mismo. Espera a que termine para evitar duplicados."
    except:
        pass
    return None

def conectar_bd():
    conn = TursoConn()
    if "bd_inicializada" not in st.session_state:
        cursor = conn.cursor()
        cursor.execute("CREATE TABLE IF NOT EXISTS contabilidad (id INTEGER PRIMARY KEY AUTOINCREMENT, fecha TEXT NOT NULL, tipo TEXT NOT NULL, origen_destino TEXT NOT NULL, partida TEXT NOT NULL, proveedor TEXT DEFAULT '', num_factura TEXT DEFAULT '', concepto TEXT NOT NULL, forma_pago TEXT NOT NULL, importe REAL NOT NULL CHECK (importe > 0), comprobante TEXT, eliminado INTEGER DEFAULT 0, pendiente INTEGER DEFAULT 0, observaciones TEXT DEFAULT '', importe_liquidado REAL, fecha_primer_pago TEXT DEFAULT '', fecha_segundo_pago TEXT DEFAULT '', pagos_fraccionados TEXT DEFAULT '')")
        try: cursor.execute("ALTER TABLE contabilidad ADD COLUMN eliminado INTEGER DEFAULT 0")
        except: pass
        try: cursor.execute("ALTER TABLE contabilidad ADD COLUMN pendiente INTEGER DEFAULT 0")
        except: pass
        try: cursor.execute("ALTER TABLE contabilidad ADD COLUMN proveedor TEXT DEFAULT ''")
        except: pass
        try: cursor.execute("ALTER TABLE contabilidad ADD COLUMN num_factura TEXT DEFAULT ''")
        except: pass
        try: cursor.execute("ALTER TABLE contabilidad ADD COLUMN observaciones TEXT DEFAULT ''")
        except: pass
        try: cursor.execute("ALTER TABLE contabilidad ADD COLUMN importe_liquidado REAL")
        except: pass
        try: cursor.execute("ALTER TABLE contabilidad ADD COLUMN fecha_primer_pago TEXT DEFAULT ''")
        except: pass
        try: cursor.execute("ALTER TABLE contabilidad ADD COLUMN fecha_segundo_pago TEXT DEFAULT ''")
        except: pass
        try: cursor.execute("ALTER TABLE contabilidad ADD COLUMN pagos_fraccionados TEXT DEFAULT ''")
        except: pass
        cursor.execute("CREATE TABLE IF NOT EXISTS traspasos_internos (id INTEGER PRIMARY KEY AUTOINCREMENT, fecha TEXT NOT NULL, origen TEXT NOT NULL, destino TEXT NOT NULL, importe REAL NOT NULL CHECK (importe > 0), concepto TEXT NOT NULL)")
        cursor.execute("CREATE TABLE IF NOT EXISTS partidas_personalizadas (id INTEGER PRIMARY KEY AUTOINCREMENT, tipo TEXT NOT NULL, nombre TEXT NOT NULL UNIQUE)")
        cursor.execute("CREATE TABLE IF NOT EXISTS saldos_iniciales (id INTEGER PRIMARY KEY, caja_inicio REAL DEFAULT 0.0, banco_inicio REAL DEFAULT 0.0)")
        cursor.execute("INSERT OR IGNORE INTO saldos_iniciales (id, caja_inicio, banco_inicio) VALUES (1, 0.0, 0.0)")
        cursor.execute("CREATE TABLE IF NOT EXISTS presupuestos (partida TEXT PRIMARY KEY, tipo TEXT NOT NULL, importe_presupuestado REAL DEFAULT 0.0)")
        cursor.execute("CREATE TABLE IF NOT EXISTS archivos_nube (nombre TEXT PRIMARY KEY, datos_b64 TEXT NOT NULL)")
        cursor.execute("CREATE TABLE IF NOT EXISTS config_sistema (clave TEXT PRIMARY KEY, valor TEXT NOT NULL)")
        cursor.execute("CREATE TABLE IF NOT EXISTS auditoria (id INTEGER PRIMARY KEY AUTOINCREMENT, fecha_hora TEXT NOT NULL, usuario TEXT NOT NULL, accion TEXT NOT NULL, detalle TEXT)")
        for _sql_idx in (
            "CREATE INDEX IF NOT EXISTS idx_contabilidad_fecha ON contabilidad(fecha)",
            "CREATE INDEX IF NOT EXISTS idx_contabilidad_partida ON contabilidad(tipo, partida)",
            "CREATE INDEX IF NOT EXISTS idx_auditoria_fecha ON auditoria(fecha_hora)",
        ):
            try: cursor.execute(_sql_idx)
            except Exception: pass
        st.session_state.bd_inicializada = True
    return conn

def guardar_archivo_nube(nombre, datos_bytes):
    if nombre.lower().endswith((".png", ".jpg", ".jpeg")):
        try:
            img = Image.open(io.BytesIO(datos_bytes))
            if img.mode in ("RGBA", "P"):
                img = img.convert("RGB")
            img.thumbnail((1600, 1600))
            buf_comp = io.BytesIO()
            img.save(buf_comp, format="JPEG", quality=90, optimize=True)
            datos_bytes = buf_comp.getvalue()
        except Exception:
            pass
    b64_str = base64.b64encode(datos_bytes).decode("utf-8")
    ejecutar_turso_http("INSERT OR REPLACE INTO archivos_nube (nombre, datos_b64) VALUES (?, ?)", (nombre, b64_str))

def registrar_auditoria(usuario, accion, detalle):
    ahora_str = ahora_madrid().strftime("%Y-%m-%d %H:%M:%S")
    ejecutar_turso_http("INSERT INTO auditoria (fecha_hora, usuario, accion, detalle) VALUES (?, ?, ?, ?)", (ahora_str, usuario, accion, detalle))


def leer_archivo_nube(nombre):
    _, rows = ejecutar_turso_http("SELECT datos_b64 FROM archivos_nube WHERE nombre = ?", (nombre,))
    if rows and rows[0][0]:
        return base64.b64decode(rows[0][0])
    return None

def borrar_registro(id_reg):
    ejecutar_turso_http("UPDATE contabilidad SET eliminado = 1 WHERE id = ?", (id_reg,))

def restaurar_registro(id_reg):
    ejecutar_turso_http("UPDATE contabilidad SET eliminado = 0 WHERE id = ?", (int(id_reg),))

def borrar_definitivo(id_reg):
    _, rows = ejecutar_turso_http("SELECT comprobante FROM contabilidad WHERE id = ?", (int(id_reg),))
    ejecutar_turso_http("DELETE FROM contabilidad WHERE id = ?", (int(id_reg),))
    if rows and rows[0][0]:
        _, refs = ejecutar_turso_http("SELECT COUNT(*) FROM contabilidad WHERE comprobante = ?", (rows[0][0],))
        if not refs or int(refs[0][0]) == 0:
            ejecutar_turso_http("DELETE FROM archivos_nube WHERE nombre = ?", (rows[0][0],))

def generar_backup_zip():
    buf = io.BytesIO()
    excel_buf = io.BytesIO()
    tablas = ["contabilidad", "partidas_personalizadas", "saldos_iniciales", "presupuestos", "config_sistema", "traspasos_internos", "auditoria"]
    respaldo = {}
    with pd.ExcelWriter(excel_buf, engine="openpyxl") as writer:
        for t in tablas:
            try:
                cols, rows = ejecutar_turso_http(f"SELECT * FROM {t}")
                respaldo[t] = {"cols": cols, "rows": rows}
                _df_xl = pd.DataFrame(rows, columns=cols)
                for _col_f in _df_xl.columns:
                    if "fecha" in str(_col_f).lower():
                        _df_xl[_col_f] = _df_xl[_col_f].apply(_fecha_hora_es)
                _df_xl.to_excel(writer, sheet_name=t[:31], index=False)
                # Acabado profesional sin mover ni una celda de datos:
                # la cabecera sigue en la fila 1 (la copia se restaura
                # desde el JSON, pero el Excel también debe leerse bien).
                try:
                    from openpyxl.styles import Font as _F, PatternFill as _PF, Alignment as _Al
                    _ws = writer.sheets[t[:31]]
                    _ws.sheet_properties.tabColor = "800020"
                    _ws.sheet_view.showGridLines = False
                    for _ci, _col in enumerate(_df_xl.columns, 1):
                        _c = _ws.cell(row=1, column=_ci)
                        _c.font = _F(name="Calibri", size=10, bold=True, color="FFFFFF")
                        _c.fill = _PF("solid", fgColor="800020")
                        _c.alignment = _Al(horizontal="center", vertical="center", wrap_text=True)
                        _ws.column_dimensions[_c.column_letter].width = min(34, max(13, len(str(_col)) + 4))
                    for _f in range(2, len(_df_xl) + 2):
                        _fondo = _PF("solid", fgColor="FFFFFF" if _f % 2 == 0 else "F7F0F2")
                        for _ci in range(1, len(_df_xl.columns) + 1):
                            _ws.cell(row=_f, column=_ci).fill = _fondo
                    _ws.freeze_panes = "A2"
                    _ws.print_title_rows = "1:1"
                    _ws.page_setup.paperSize = _ws.PAPERSIZE_A4
                    _ws.page_setup.orientation = "landscape" if len(_df_xl.columns) > 6 else "portrait"
                    _ws.page_setup.fitToWidth = 1
                    _ws.page_setup.fitToHeight = 0
                    _ws.sheet_properties.pageSetUpPr.fitToPage = True
                    _ws.oddFooter.center.text = ("Hermandad de Nuestra Señora de los Desamparados"
                                                " · Área de Mayordomía  —  Página &P de &N")
                    _ws.protection.sheet = False
                except Exception:
                    pass
            except Exception as e:
                raise RuntimeError(f"No se pudo leer la tabla {t}; copia cancelada para no generar un respaldo incompleto") from e
    _, archivos = ejecutar_turso_http("SELECT nombre, datos_b64 FROM archivos_nube")
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as zf:
        manifiesto = {"version": 2, "generado_en": ahora_madrid().isoformat(timespec="seconds"), "zona_horaria": "Europe/Madrid", "tablas": {t: len(respaldo[t]["rows"]) for t in tablas}, "archivos": len(archivos)}
        zf.writestr("manifiesto.json", json.dumps(manifiesto, ensure_ascii=False, indent=2))
        zf.writestr("datos_hermandad.json", json.dumps(respaldo, ensure_ascii=False, indent=2))
        zf.writestr("Contabilidad_Completa_Desamparados.xlsx", excel_buf.getvalue())
        usados = set()
        for i, (nom, b64) in enumerate(archivos, 1):
            if nom and b64:
                seguro = re.sub(r"[^A-Za-z0-9._-]+", "_", str(nom).replace("\\", "/").split("/")[-1]) or f"archivo_{i}"
                if seguro in usados:
                    seguro = f"{i}_{seguro}"
                usados.add(seguro)
                zf.writestr(f"tickets/{seguro}", base64.b64decode(b64))
    buf.seek(0)
    return buf

def restaurar_backup_zip(archivo_zip):
    tablas_permitidas = {
        "contabilidad": {"id","fecha","tipo","origen_destino","partida","proveedor","num_factura","concepto","forma_pago","importe","comprobante","eliminado","pendiente","observaciones","importe_liquidado","fecha_primer_pago","fecha_segundo_pago","pagos_fraccionados"},
        "partidas_personalizadas": {"id","tipo","nombre"},
        "saldos_iniciales": {"id","caja_inicio","banco_inicio"},
        "presupuestos": {"partida","tipo","importe_presupuestado"},
        "config_sistema": {"clave","valor"},
        "traspasos_internos": {"id","fecha","origen","destino","importe","concepto"},
        "auditoria": {"id","fecha_hora","usuario","accion","detalle"},
    }
    with zipfile.ZipFile(archivo_zip, "r") as zf:
        respaldo = json.loads(zf.read("datos_hermandad.json").decode("utf-8"))
        if not isinstance(respaldo, dict):
            raise ValueError("El archivo de copia no tiene el formato esperado")
        # Validación completa ANTES de borrar ningún dato.
        for t, contenido in respaldo.items():
            if t not in tablas_permitidas:
                raise ValueError(f"Tabla no permitida en la copia: {t}")
            if not isinstance(contenido, dict) or contenido.get("error"):
                raise ValueError(f"La copia contiene un error en la tabla {t}")
            cols = contenido.get("cols", [])
            rows = contenido.get("rows", [])
            if not cols or not set(cols).issubset(tablas_permitidas[t]):
                raise ValueError(f"Columnas no permitidas en la tabla {t}")
            if any(not isinstance(fila, (list, tuple)) or len(fila) != len(cols) for fila in rows):
                raise ValueError(f"Filas incompletas en la tabla {t}")
        tickets = []
        for item in zf.namelist():
            if item.startswith("tickets/") and not item.endswith("/"):
                nom_real = re.sub(r"[^A-Za-z0-9._-]+", "_", item.replace("tickets/", "", 1).replace("\\", "/").split("/")[-1])
                tickets.append((nom_real, base64.b64encode(zf.read(item)).decode("utf-8")))
        for t in list(tablas_permitidas) + ["archivos_nube"]:
            ejecutar_turso_http(f"DELETE FROM {t}")
        for t, contenido in respaldo.items():
            cols = contenido["cols"]
            placeholders = ", ".join(["?"] * len(cols))
            col_names = ", ".join(cols)
            for fila in contenido.get("rows", []):
                ejecutar_turso_http(f"INSERT INTO {t} ({col_names}) VALUES ({placeholders})", tuple(fila))
        for nom_real, b64_str in tickets:
            ejecutar_turso_http("INSERT OR REPLACE INTO archivos_nube (nombre, datos_b64) VALUES (?, ?)", (nom_real, b64_str))
@st.cache_data
def obtener_escudo_b64():
    if os.path.exists("escudo.png"):
        with open("escudo.png", "rb") as f:
            return base64.b64encode(f.read()).decode()
    return ""
GRUPOS_PALACIO = {
    "Ingreso": {"AH", "BH", "CH", "DH", "EH", "FH", "GH", "HH", "IH"},
    "Gasto": {"LH", "MH", "NH", "OH", "PH", "QH", "RH", "SH", "TH", "UH", "VH"},
}

def partida_vinculada_palacio(tipo, nombre):
    texto = str(nombre or "").strip()
    coincidencia = re.match(r"^([A-Z]{2})([0-9]*)\s*-\s*(.+)$", texto)
    return bool(coincidencia and coincidencia.group(1) in GRUPOS_PALACIO.get(tipo, set()) and coincidencia.group(3).strip())

def obtener_partidas(tipo):
    cols_p, rows_p = ejecutar_turso_http("SELECT nombre FROM partidas_personalizadas WHERE tipo = ? ORDER BY nombre ASC", (tipo,))
    df_p = pd.DataFrame(rows_p, columns=cols_p)
    if not df_p.empty:
        return [nombre for nombre in df_p['nombre'].tolist() if partida_vinculada_palacio(tipo, nombre)]
    if tipo == "Ingreso":
        return ["DH1 - Cuota de Hermanos", "EH2 - Otros donativos sin finalidad específica", "IH2 - Otros ingresos de actividades económicas"]
    return ["TH2 - Actividades de evangelización: catequesis y cultos", "TH3 - Actividades asistenciales sociales (Bolsa de Caridad)", "QH9 - Otros suministros y conservación"]
def generar_excel(df, agrupar=False):
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as writer:
        if agrupar and "Partida" in df.columns:
            df.sort_values(by=["Partida", "Fecha"] if "Fecha" in df.columns else ["Partida"]).to_excel(writer, index=False, sheet_name="Contabilidad")
        else:
            df.to_excel(writer, index=False, sheet_name="Contabilidad")
    buf.seek(0)
    return buf.getvalue()
