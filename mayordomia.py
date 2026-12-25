import streamlit as st, requests, pandas as pd, io, os, zipfile, base64, json
from datetime import datetime, date
from zoneinfo import ZoneInfo
import html, hmac, uuid
from operator import itemgetter
from reportlab.lib.pagesizes import letter, landscape
from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Table as RLTable, TableStyle, Image as RLImage, PageBreak
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib import colors
from db_turso import *
from generadores_pdf import *
# Streamlit Cloud puede quedarse con una version anterior en cache de
# generadores_pdf aunque mayordomia.py ya sea el nuevo: paso el 23/12/2026
# con importe_en_letras (NameError en el Libro Diario) y el 25/12/2026 con
# el parametro solo_tablas de generar_informe_arzobispado (TypeError al
# entrar en Presupuestos). Si el modulo cargado no trae lo que este
# archivo espera, se recarga desde disco antes de seguir.
import importlib as _importlib
import inspect as _inspect
import generadores_pdf as _generadores_pdf

def _funcion_al_dia(_modulo, _nombre, _parametro=None):
    _f = getattr(_modulo, _nombre, None)
    if _f is None:
        return False
    return _parametro is None or _parametro in _inspect.signature(_f).parameters

if not (_funcion_al_dia(_generadores_pdf, "importe_en_letras")
        and _funcion_al_dia(_generadores_pdf, "generar_informe_arzobispado", "solo_tablas")):
    _importlib.reload(_generadores_pdf)
    globals().update({k: v for k, v in vars(_generadores_pdf).items()
                      if not k.startswith("__")})
from generadores_pdf import importe_en_letras

_generar_informe_arzobispado_modulo = _generadores_pdf.generar_informe_arzobispado

def generar_informe_arzobispado(df_global, dict_pres, solo_tablas=False):
    """Impreso de Palacio, robusto frente a un generadores_pdf en cache.

    Si el modulo cargado es anterior al parametro solo_tablas, se recarga
    y se reintenta; si aun asi no lo trae, se llama como antes y se
    devuelven solo las tablas cuando eso es lo que se pide en pantalla.
    """
    _f = _generar_informe_arzobispado_modulo
    if "solo_tablas" not in _inspect.signature(_f).parameters:
        _importlib.reload(_generadores_pdf)
        _f = _generadores_pdf.generar_informe_arzobispado
        globals().update({k: v for k, v in vars(_generadores_pdf).items()
                          if not k.startswith("__")
                          and k != "generar_informe_arzobispado"})
    if "solo_tablas" in _inspect.signature(_f).parameters:
        return _f(df_global, dict_pres, solo_tablas=solo_tablas)
    _resultado = _f(df_global, dict_pres)
    return _resultado[:2] if solo_tablas else _resultado
import re as _re_palacio
GRUPOS_PALACIO = {
    "Ingreso": {"AH", "BH", "CH", "DH", "EH", "FH", "GH", "HH", "IH"},
    "Gasto": {"LH", "MH", "NH", "OH", "PH", "QH", "RH", "SH", "TH", "UH", "VH"},
}
def fmt_eur(valor):
    try:
        v = float(valor)
    except Exception:
        v = 0.0
    return f"{v:,.2f} €".replace(",", "X").replace(".", ",").replace("X", ".")

def fmt_tabla_eur(df):
    """Copia para pantalla con importes 1.234,56 € (separador de miles)."""
    if df is None or getattr(df, "empty", True):
        return df
    out = df.copy()
    for col in out.columns:
        if "€" in str(col) or str(col).lower() in ("importe", "presupuestado", "ejecutado", "diferencia"):
            out[col] = out[col].apply(fmt_eur)
        elif "fecha" in str(col).lower() or "vencimiento" in str(col).lower():
            # En pantalla siempre día/mes/año (con hora si la trae).
            out[col] = out[col].apply(_fecha_hora_es)
    return out

def generar_excel(df, agrupar=False):
    """Excel con Gasto € e Ingreso € separados, autosumas y formato 1.234,56 €."""
    datos = df.copy() if df is not None else pd.DataFrame()
    if not datos.empty and ("_pagos_guardados" in datos.columns or "Observaciones" in datos.columns):
        # Lista legible de pagos de cada fraccionado (1er, 2º, 3º... con fecha).
        datos["Pagos fraccionados"] = [
            texto_pagos(str(f.get("Tipo", "") or ""), pagos_de_fila(f, *liquidado_y_falta_fila(f)))
            for _, f in datos.iterrows()
        ]
    datos = datos.drop(columns=[c for c in datos.columns if str(c).startswith("_")], errors="ignore")
    if agrupar and "Partida" in datos.columns:
        datos = datos.sort_values(by=["Partida", "Fecha"] if "Fecha" in datos.columns else ["Partida"])
    # En el Excel todas las fechas en formato español día/mes/año.
    for _col_f in datos.columns:
        if "fecha" in str(_col_f).lower() or "vencimiento" in str(_col_f).lower():
            datos[_col_f] = datos[_col_f].apply(_fecha_hora_es)
    if {"Tipo", "Importe (€)"}.issubset(datos.columns):
        # Gasto/Ingreso del Excel = lo liquidado (lo que mueve saldos y cuadra
        # con los totales de la app). El total y lo que falta quedan en las
        # columnas Importe/Liquidado/Falta de cada asiento parcial.
        columna_liq = "Liquidado (€)" if "Liquidado (€)" in datos.columns else "Importe (€)"
        importes = pd.to_numeric(datos[columna_liq], errors="coerce").fillna(0)
        datos["Gasto €"] = [float(v) if t == "Gasto" else None for t, v in zip(datos["Tipo"], importes)]
        datos["Ingreso €"] = [float(v) if t == "Ingreso" else None for t, v in zip(datos["Tipo"], importes)]
        if columna_liq != "Importe (€)":
            datos = datos.rename(columns={"Importe (€)": "Importe total (€)"})
        else:
            datos = datos.drop(columns=["Importe (€)"])
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as writer:
        datos.to_excel(writer, index=False, sheet_name="Contabilidad")
        ws = writer.sheets["Contabilidad"]
        # Formato español forzado: miles con punto y céntimos con coma (1.234,56 €),
        # independientemente del idioma configurado en Excel/LibreOffice.
        fmt = '[$-C0A]#,##0.00 "€"'
        for col_idx, col in enumerate(datos.columns, 1):
            if "€" in str(col) or str(col).lower() in ("importe", "presupuestado", "ejecutado", "diferencia"):
                for row in range(2, len(datos) + 2):
                    ws.cell(row=row, column=col_idx).number_format = fmt
        if {"Gasto €", "Ingreso €"}.issubset(datos.columns) and len(datos):
            from openpyxl.utils import get_column_letter
            fila_total = len(datos) + 2
            ws.cell(row=fila_total, column=1, value="TOTAL").font = __import__("openpyxl.styles", fromlist=["Font"]).Font(bold=True)
            for nombre in ("Gasto €", "Ingreso €"):
                letra = get_column_letter(list(datos.columns).index(nombre) + 1)
                celda = ws.cell(row=fila_total, column=list(datos.columns).index(nombre) + 1)
                celda.value = f"=SUM({letra}2:{letra}{len(datos) + 1})"
                celda.number_format = fmt
                celda.font = __import__("openpyxl.styles", fromlist=["Font"]).Font(bold=True)
    buf.seek(0)
    return buf.getvalue()

def aviso_ok(mensaje):
    st.session_state["mensaje_ok"] = mensaje

def invalidar_archivos_preparados():
    """Descarta archivos ya preparados para descargar (PDF/Excel/ZIP,
    recibos y fotos): si los datos cambian, hay que prepararlos de nuevo
    y nunca se descarga una versión vieja sin darse cuenta."""
    for _k in list(st.session_state.keys()):
        if str(_k).startswith(("archivo_preparado_", "pdf_recibo_", "pdf_listo_", "img_lista_")):
            st.session_state.pop(_k, None)

def datos_actualizados():
    """Tras guardar un cambio: vacía la caché y descarta lo preparado."""
    st.cache_data.clear()
    invalidar_archivos_preparados()

def boton_archivo_preparado(clave, etiqueta_preparar, etiqueta_descargar,
                            generar, nombre_base, mime, contenedor=None,
                            al_descargar=None):
    """Patrón «Preparar» -> «Descargar», como el recibo: el archivo solo
    se fabrica cuando se pide, no en cada recarga de la pantalla.
    El nombre descargado lleva fecha y hora para no abrir uno viejo."""
    cont = contenedor if contenedor is not None else st
    clave_sesion = f"archivo_preparado_{clave}"
    if cont.button(etiqueta_preparar, key=f"prep_{clave}", use_container_width=True):
        datos = generar()
        if hasattr(datos, "getvalue"):
            datos = datos.getvalue()
        _raiz, _ext = os.path.splitext(nombre_base)
        st.session_state[clave_sesion] = {
            "datos": datos,
            "nombre": f"{_raiz}_{ahora_madrid().strftime('%d-%m-%Y_%H%M%S')}{_ext}",
        }
    _prep = st.session_state.get(clave_sesion)
    if isinstance(_prep, dict) and _prep.get("datos"):
        cont.download_button(label=etiqueta_descargar, data=_prep["datos"],
                             file_name=_prep["nombre"], mime=mime,
                             key=f"dl_{clave}", on_click=al_descargar,
                             use_container_width=True)
        cont.caption("✅ Archivo preparado con los datos de ahora. Si cambias algo, vuelve a prepararlo.")

def partida_vinculada_palacio(tipo, nombre):
    coincidencia = _re_palacio.match(r"^([A-Z]{2})([0-9]*)\s*-\s*(.+)$", str(nombre or "").strip())
    return bool(coincidencia and coincidencia.group(1) in GRUPOS_PALACIO.get(tipo, set()) and coincidencia.group(3).strip())

ZONA_MADRID = ZoneInfo("Europe/Madrid")

def ahora_madrid():
    return datetime.now(ZONA_MADRID).replace(tzinfo=None)

def importe_valido(valor):
    try:
        return float(valor) > 0
    except Exception:
        return False

def desglose_parcial(importe_total, importe_liquidado):
    """Devuelve (total, liquidado, pendiente) redondeados a céntimos, o None si no cuadra."""
    try:
        total = round(float(importe_total), 2)
        liquidado = round(float(importe_liquidado), 2)
    except Exception:
        return None
    if total <= 0 or liquidado < 0 or liquidado > total:
        return None
    return total, liquidado, round(total - liquidado, 2)

def fmt_cantidad(valor):
    try:
        v = float(valor)
    except Exception:
        v = 0.0
    txt = f"{v:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")
    return txt.rstrip("0").rstrip(",") if "," in txt else txt

def total_cantidad(cantidad, precio_unidad):
    try:
        c, pr = float(cantidad), float(precio_unidad)
    except Exception:
        return 0.0
    return round(c * pr, 2) if c > 0 and pr > 0 else 0.0

def nota_cantidad(cantidad, precio_unidad):
    return f"Más detalle: {fmt_cantidad(cantidad)} × {fmt_eur(precio_unidad)} = {fmt_eur(total_cantidad(cantidad, precio_unidad))}."

def _fecha_es(fecha):
    """Fecha guardada (AAAA-MM-DD[ HH:MM]) como DD/MM/AAAA para leerla."""
    txt = str(fecha or "").strip()[:10]
    try:
        return datetime.strptime(txt, "%Y-%m-%d").strftime("%d/%m/%Y")
    except Exception:
        return txt

def _fecha_hora_es(fecha):
    """Fecha guardada como DD/MM/AAAA, conservando la hora si la trae."""
    txt = str(fecha or "").strip()
    if not txt or txt.lower() in ("nan", "none", "nat"):
        return "" if txt.lower() in ("nan", "none", "nat") else txt
    for fmt in ("%Y-%m-%d %H:%M:%S", "%Y-%m-%d %H:%M", "%Y-%m-%d",
                "%d/%m/%Y %H:%M:%S", "%d/%m/%Y %H:%M", "%d/%m/%Y"):
        try:
            dt = datetime.strptime(txt, fmt)
            return dt.strftime("%d/%m/%Y %H:%M" if "%H" in fmt else "%d/%m/%Y")
        except Exception:
            pass
    # Fecha de Excel/pandas tipo 2026-12-21 00:00:00 ya cubierta; si no, tal cual.
    return txt

def _fecha_obj(fecha):
    """date desde la fecha guardada (para los desplegables); hoy si no vale."""
    iso = _fecha_iso(fecha)
    try:
        return datetime.strptime(iso, "%Y-%m-%d").date()
    except Exception:
        return ahora_madrid().date()

def _hora_guardada(fecha, defecto="12:00"):
    """Hora HH:MM que traía la fecha guardada, para no perderla al editar."""
    txt = str(fecha or "").strip()
    m_h = _re_palacio.search(r"(\d{2}:\d{2})", txt)
    return m_h.group(1) if m_h else defecto

def _fecha_iso(fecha):
    """Fecha en AAAA-MM-DD desde AAAA-MM-DD o DD/MM/AAAA; '' si no vale."""
    txt = str(fecha or "").strip()[:10]
    for fmt in ("%Y-%m-%d", "%d/%m/%Y"):
        try:
            return datetime.strptime(txt, fmt).strftime("%Y-%m-%d")
        except Exception:
            pass
    return ""

def _eur_desde_texto(txt):
    try:
        return round(float(str(txt).replace(".", "").replace(",", ".")), 2)
    except Exception:
        return 0.0

def _ordinal_pago(n):
    return "1er" if int(n) == 1 else f"{int(n)}º"

def normalizar_pagos(pagos):
    """Lista limpia [{'importe': float, 'fecha': 'AAAA-MM-DD'}], solo importes > 0."""
    salida = []
    for pago in pagos or []:
        try:
            if isinstance(pago, dict):
                importe_p = round(float(pago.get("importe", 0) or 0), 2)
                fecha_p = _fecha_iso(pago.get("fecha", ""))
            else:
                importe_p = round(float(pago[0]), 2)
                fecha_p = _fecha_iso(pago[1] if len(pago) > 1 else "")
        except Exception:
            continue
        if importe_p > 0:
            salida.append({"importe": importe_p, "fecha": fecha_p})
    return salida

def suma_pagos(pagos):
    return round(sum(p["importe"] for p in normalizar_pagos(pagos)), 2)

def texto_pagos(tipo, pagos):
    """«1er pago 400,00 € el 16/12/2026, 2º pago 300,00 € el 20/12/2026»."""
    sust = "cobro" if tipo == "Ingreso" else "pago"
    partes = []
    for i, pago in enumerate(normalizar_pagos(pagos), 1):
        parte = f"{_ordinal_pago(i)} {sust} {fmt_eur(pago['importe'])}"
        if pago["fecha"]:
            parte += f" el {_fecha_es(pago['fecha'])}"
        partes.append(parte)
    return ", ".join(partes)

def serializar_pagos(pagos):
    return json.dumps(normalizar_pagos(pagos), ensure_ascii=False)

def pagos_desde_json(texto):
    try:
        datos = json.loads(str(texto or ""))
    except Exception:
        return []
    return normalizar_pagos(datos) if isinstance(datos, list) else []

def ajustar_pagos(pagos, liquidado_objetivo, fecha_ajuste="", fecha_primera=""):
    """Deja la lista sumando lo liquidado, tocando solo el último pago.

    Sirve al corregir un asiento en el panel de edición: si se cambia lo
    pagado/cobrado, la diferencia se suma o resta del último pago en vez de
    perder el historial. Si lo liquidado pasa a 0, la lista queda vacía.
    """
    pagos = normalizar_pagos(pagos)
    objetivo = round(float(liquidado_objetivo or 0), 2)
    if objetivo <= 0:
        return []
    if not pagos:
        return [{"importe": objetivo, "fecha": _fecha_iso(fecha_primera) or _fecha_iso(fecha_ajuste)}]
    diferencia = round(objetivo - suma_pagos(pagos), 2)
    if abs(diferencia) <= 0.01:
        return pagos
    if diferencia > 0:
        # Lo que falta hasta lo liquidado es un pago más, con su fecha.
        pagos.append({"importe": diferencia, "fecha": _fecha_iso(fecha_ajuste) or ahora_madrid().strftime("%Y-%m-%d")})
        return pagos
    # Sobra: se recorta desde el último pago hacia atrás.
    sobra = -diferencia
    while pagos and sobra > 0.01:
        ultimo = pagos[-1]
        if ultimo["importe"] > sobra + 0.01:
            ultimo["importe"] = round(ultimo["importe"] - sobra, 2)
            sobra = 0.0
        else:
            sobra = round(sobra - ultimo["importe"], 2)
            pagos.pop()
    return pagos

def nota_parcial(tipo, total, liquidado, pendiente, fecha_primer="", pagos=None):
    # Un solo asiento fraccionado con su lista de pagos (1, 2, 3 o más) y lo
    # que falta. Cada pago nuevo se añade a este mismo asiento; al completar
    # el total queda liquidado con toda la lista (ver nota_parcial_liquidado).
    if tipo == "Ingreso":
        sust, verbo, falta = "cobro", "cobrado", "cobrar"
    else:
        sust, verbo, falta = "pago", "pagado", "pagar"
    pagos = normalizar_pagos(pagos)
    if pagos:
        return f"Pago/cobro fraccionado: total {fmt_eur(total)}; pagos: {texto_pagos(tipo, pagos)}; pendiente de {falta} {fmt_eur(pendiente)}. Estado: pendiente."
    if float(liquidado or 0) > 0:
        primero = f"primer {sust} {fmt_eur(liquidado)}" + (f" el {_fecha_es(fecha_primer)}" if _fecha_iso(fecha_primer) else "")
    else:
        primero = f"sin primer {sust} todavía ({verbo} {fmt_eur(0)})"
    return f"Pago/cobro fraccionado: total {fmt_eur(total)}; {primero}; pendiente de {falta} {fmt_eur(pendiente)}. Estado: pendiente."

# Formato nuevo con lista de pagos, el de dos pagos con fechas y el antiguo.
_PATRON_NOTA_FRACCIONADO = _re_palacio.compile(
    r"Pago/cobro fraccionado: total ([0-9.]+,[0-9]{2}) €; pagos: (.+?); "
    r"pendiente de (?:pagar|cobrar) ([0-9.]+,[0-9]{2}) €\. Estado: pendiente\."
)
_PATRON_NOTA_FRACCIONADO_LIQ = _re_palacio.compile(
    r"Pago/cobro fraccionado liquidado: total ([0-9.]+,[0-9]{2}) €; pagos: (.+?)\. Estado: liquidado\."
)
_PATRON_UN_PAGO = _re_palacio.compile(
    r"\d+(?:er|º) (?:pago|cobro) ([0-9.]+,[0-9]{2}) €(?: el ([0-9]{2}/[0-9]{2}/[0-9]{4}))?"
)
_PATRON_NOTA_PARCIAL = _re_palacio.compile(
    r"Pago/cobro (?:parcial|fraccionado): total ([0-9.]+,[0-9]{2}) €; "
    r"(?:primer (?:pago|cobro) ([0-9.]+,[0-9]{2}) €(?: el ([0-9]{2}/[0-9]{2}/[0-9]{4}))?|sin primer (?:pago|cobro) todavía \((?:pagado|cobrado) ([0-9.]+,[0-9]{2}) €\)|(?:pagado|cobrado) ([0-9.]+,[0-9]{2}) €); "
    r"pendiente de (?:pagar|cobrar) ([0-9.]+,[0-9]{2}) €\.(?: Estado: pendiente\.)?"
)
_PATRON_NOTA_PARCIAL_LIQ = _re_palacio.compile(
    r"Pago/cobro (?:parcial liquidado|fraccionado liquidado): total ([0-9.]+,[0-9]{2}) €; "
    r"(?:primer (?:pago|cobro) ([0-9.]+,[0-9]{2}) €(?: el ([0-9]{2}/[0-9]{2}/[0-9]{4}))?; segundo (?:pago|cobro) ([0-9.]+,[0-9]{2}) €(?: el ([0-9]{2}/[0-9]{2}/[0-9]{4}))?|(?:pagado|cobrado) ([0-9.]+,[0-9]{2}) €; pendiente de (?:pagar|cobrar) ([0-9.]+,[0-9]{2}) €(?: \(antes (?:pagado|cobrado) [0-9.]+,[0-9]{2} €; pendiente [0-9.]+,[0-9]{2} €\))?|pago/cobro único ([0-9.]+,[0-9]{2}) €(?: el ([0-9]{2}/[0-9]{2}/[0-9]{4}))?)"
    r"\.(?: Estado: liquidado\.)?"
)

def _pagos_desde_texto(segmento):
    return normalizar_pagos([
        {"importe": _eur_desde_texto(m.group(1)), "fecha": _fecha_iso(m.group(2) or "")}
        for m in _PATRON_UN_PAGO.finditer(str(segmento or ""))
    ])

def _resumen_pagos(pagos):
    pagos = normalizar_pagos(pagos)
    return {
        "pagos": pagos,
        "primer_importe": pagos[0]["importe"] if pagos else 0.0,
        "segundo_importe": pagos[1]["importe"] if len(pagos) > 1 else 0.0,
        "fecha_primer": pagos[0]["fecha"] if pagos else "",
        "fecha_segundo": pagos[1]["fecha"] if len(pagos) > 1 else "",
        "fecha_ultimo": pagos[-1]["fecha"] if pagos else "",
    }

def parse_nota_parcial(observaciones):
    """Desglose de un fraccionado guardado en observaciones, o None.

    Lee la lista de pagos (2, 3 o más), el formato de dos pagos con fechas y
    el antiguo sin fechas. Siempre devuelve también la lista «pagos».
    """
    obs = str(observaciones or "")
    m = _PATRON_NOTA_FRACCIONADO.search(obs)
    if m:
        pagos = _pagos_desde_texto(m.group(2))
        return {"total": _eur_desde_texto(m.group(1)), "liquidado": suma_pagos(pagos),
                "pendiente": _eur_desde_texto(m.group(3)), "estado": "pendiente", **_resumen_pagos(pagos)}
    m = _PATRON_NOTA_FRACCIONADO_LIQ.search(obs)
    if m:
        total = _eur_desde_texto(m.group(1))
        pagos = _pagos_desde_texto(m.group(2))
        return {"total": total, "liquidado": total, "pendiente": 0.0,
                "estado": "liquidado", **_resumen_pagos(pagos)}
    m = _PATRON_NOTA_PARCIAL.search(obs)
    if m:
        liquidado_txt = m.group(2) or m.group(4) or m.group(5)
        liquidado = _eur_desde_texto(liquidado_txt)
        pagos = [{"importe": liquidado, "fecha": _fecha_iso(m.group(3) or "")}] if liquidado > 0 else []
        return {"total": _eur_desde_texto(m.group(1)), "liquidado": liquidado,
                "pendiente": _eur_desde_texto(m.group(6)), "estado": "pendiente", **_resumen_pagos(pagos)}
    m = _PATRON_NOTA_PARCIAL_LIQ.search(obs)
    if m:
        total = _eur_desde_texto(m.group(1))
        if m.group(2):
            pagos = [{"importe": _eur_desde_texto(m.group(2)), "fecha": _fecha_iso(m.group(3) or "")},
                     {"importe": _eur_desde_texto(m.group(4)), "fecha": _fecha_iso(m.group(5) or "")}]
        elif m.group(8):
            pagos = [{"importe": total, "fecha": _fecha_iso(m.group(9) or "")}]
        else:
            primero = _eur_desde_texto(m.group(6))
            pagos = [{"importe": primero, "fecha": ""},
                     {"importe": _eur_desde_texto(m.group(7)), "fecha": ""}]
        pagos = normalizar_pagos(pagos)
        return {"total": total, "liquidado": total, "pendiente": 0.0,
                "estado": "liquidado", **_resumen_pagos(pagos)}
    return None

def nota_parcial_liquidado(tipo, total, antes_liquidado=None, antes_pendiente=None, fecha_primer="", fecha_segundo="", pagos=None):
    # El mismo asiento, ya liquidado, con la lista completa de pagos y fechas.
    pagos = normalizar_pagos(pagos)
    if pagos:
        return f"Pago/cobro fraccionado liquidado: total {fmt_eur(total)}; pagos: {texto_pagos(tipo, pagos)}. Estado: liquidado."
    sust = "cobro" if tipo == "Ingreso" else "pago"
    primero = float(antes_liquidado or 0)
    segundo = float(antes_pendiente) if antes_pendiente is not None else round(float(total) - primero, 2)
    if primero > 0 and segundo > 0:
        detalle = f"primer {sust} {fmt_eur(primero)}" + (f" el {_fecha_es(fecha_primer)}" if _fecha_iso(fecha_primer) else "")
        detalle += f"; segundo {sust} {fmt_eur(segundo)}" + (f" el {_fecha_es(fecha_segundo)}" if _fecha_iso(fecha_segundo) else "")
    else:
        fecha_unica = fecha_segundo or fecha_primer
        detalle = f"pago/cobro único {fmt_eur(total)}" + (f" el {_fecha_es(fecha_unica)}" if _fecha_iso(fecha_unica) else "")
    return f"Pago/cobro fraccionado liquidado: total {fmt_eur(total)}; {detalle}. Estado: liquidado."

def reemplazar_nota_parcial(observaciones, nota_nueva):
    obs = str(observaciones or "").strip()
    for patron in (_PATRON_NOTA_FRACCIONADO, _PATRON_NOTA_FRACCIONADO_LIQ, _PATRON_NOTA_PARCIAL, _PATRON_NOTA_PARCIAL_LIQ):
        if patron.search(obs):
            return patron.sub(lambda _m: nota_nueva, obs, count=1).strip()
    return (obs + " " + nota_nueva).strip() if obs else nota_nueva

def pagos_de_fila(row, liquidado=None, falta=None):
    """Lista de pagos de un asiento, de la columna guardada o de la nota.

    Los fraccionados de dos pagos ya existentes no tienen columna: su lista
    se reconstruye de las observaciones y de las fechas guardadas.
    """
    if liquidado is None or falta is None:
        liquidado, falta = liquidado_y_falta_fila(row)
    liquidado = round(float(liquidado or 0), 2)
    if liquidado <= 0:
        return []
    pagos = pagos_desde_json(row.get("_pagos_guardados", "")) if hasattr(row, "get") else []
    if pagos and abs(suma_pagos(pagos) - liquidado) <= 0.01:
        return pagos
    nota = parse_nota_parcial(row.get("Observaciones", "")) if hasattr(row, "get") else None
    if nota and nota.get("pagos") and abs(suma_pagos(nota["pagos"]) - liquidado) <= 0.01:
        return nota["pagos"]
    fecha_unica = _fecha_iso(row.get("Fecha 1er pago", "")) or ((nota or {}).get("fecha_primer", "") if nota else "") or _fecha_iso(row.get("Fecha", ""))
    return [{"importe": liquidado, "fecha": fecha_unica}]

def liquidado_y_falta_fila(row):
    """(liquidado, falta) de un asiento.

    Un parcial nuevo es UN solo asiento: importe = total, importe_liquidado =
    lo pagado/cobrado y falta = total - liquidado. Los asientos antiguos sin
    importe_liquidado se interpretan como hasta ahora: pendiente = falta todo,
    liquidado = cuenta todo (así los pares antiguos siguen cuadrando).
    """
    try:
        total = round(float(row.get("Importe (€)", 0) or 0), 2)
    except Exception:
        total = 0.0
    if "Liquidado (€)" in row and "Falta (€)" in row:
        try:
            _liq_c = float(row.get("Liquidado (€)"))
            _falta_c = float(row.get("Falta (€)"))
            if _liq_c == _liq_c and _falta_c == _falta_c:  # no NaN
                return round(_liq_c, 2), round(_falta_c, 2)
        except Exception:
            pass
    guardado = row.get("_liquidado_guardado", None)
    try:
        guardado = float(guardado) if guardado is not None else None
    except Exception:
        guardado = None
    if guardado is not None and guardado >= 0:
        liq = min(max(round(guardado, 2), 0.0), total)
        return liq, round(total - liq, 2)
    try:
        es_pend = int(float(row.get("Pendiente", 0) or 0)) == 1
    except Exception:
        es_pend = False
    return (0.0, total) if es_pend else (total, 0.0)

def es_fraccionado_sin_liquidar(row):
    """True si es un pago/cobro fraccionado al que aún le falta una parte.

    Esos asientos ya salen en el desplegable «Pendientes de pago/cobro»,
    donde se les añaden los pagos, así que el listado de movimientos del
    Libro Diario no los repite: aparecen allí cuando quedan liquidados.
    Un pendiente ordinario entero (sin fraccionar) no entra aquí y sigue
    saliendo en el listado como hasta ahora. Solo decide qué se dibuja en
    el listado; saldos, totales, filtros y Excel/PDF no se tocan.
    """
    liquidado, falta = liquidado_y_falta_fila(row)
    if falta <= 0.005:
        return False
    if liquidado > 0.005:
        return True
    # Fraccionado creado sin primer pago todavía, o resto antiguo pendiente:
    # falta todo, pero consta como fraccionado en observaciones/concepto.
    nota = parse_nota_parcial(row.get("Observaciones", "")) if hasattr(row, "get") else None
    if nota and nota.get("estado") == "pendiente" and float(nota.get("pendiente") or 0) > 0.005:
        return True
    return str(row.get("Concepto", "") or "").strip().endswith("(resto pendiente)") if hasattr(row, "get") else False

def buscar_asiento_original_parcial(df, fila_resto):
    """Asiento original de un resto antiguo «(resto pendiente)», si es único."""
    concepto = str(fila_resto.get("Concepto", "") or "").strip()
    if not concepto.endswith("(resto pendiente)") or df is None or getattr(df, "empty", True):
        return None
    nota = parse_nota_parcial(fila_resto.get("Observaciones", ""))
    if not nota:
        return None
    base = concepto[: -len(" (resto pendiente)")].strip()
    candidatos = []
    for _, r in df.iterrows():
        if int(r.get("id")) == int(fila_resto.get("id")):
            continue
        if str(r.get("Concepto", "") or "").strip() != base:
            continue
        if str(r.get("Tipo", "") or "").strip() != str(fila_resto.get("Tipo", "") or "").strip():
            continue
        if str(r.get("Partida", "") or "").strip() != str(fila_resto.get("Partida", "") or "").strip():
            continue
        if str(r.get("Fecha", "") or "").strip() != str(fila_resto.get("Fecha", "") or "").strip():
            continue
        if str(r.get("Proveedor", "") or "").strip() != str(fila_resto.get("Proveedor", "") or "").strip():
            continue
        if str(r.get("Nº Factura", "") or "").strip() != str(fila_resto.get("Nº Factura", "") or "").strip():
            continue
        try:
            imp_r = round(float(r.get("Importe (€)", 0) or 0), 2)
        except Exception:
            continue
        if abs(imp_r - nota["liquidado"]) > 0.01:
            continue
        nota_r = parse_nota_parcial(r.get("Observaciones", ""))
        if not nota_r or abs(nota_r["total"] - nota["total"]) > 0.01 or abs(nota_r["pendiente"] - nota["pendiente"]) > 0.01:
            continue
        candidatos.append(r)
    return candidatos[0] if len(candidatos) == 1 else None

def unir_resto_con_original(fila_resto, df):
    """Deja un parcial antiguo en un solo asiento. Devuelve True si lo unió.

    El asiento original pasa a importe total liquidado y el apunte-resto va a
    la papelera (recuperable). El saldo no cambia: antes contaban lo liquidado
    del original más el resto ya pagado, y ahora cuenta el total una vez.
    Solo se llama al pulsar el botón o al marcar pagado el resto.
    """
    original = buscar_asiento_original_parcial(df, fila_resto)
    if original is None:
        return False
    nota = parse_nota_parcial(fila_resto.get("Observaciones", ""))
    try:
        imp_resto = round(float(fila_resto.get("Importe (€)", 0) or 0), 2)
    except Exception:
        return False
    if not nota or abs(imp_resto - nota["pendiente"]) > 0.01:
        return False
    tipo = str(fila_resto.get("Tipo", "") or "").strip()
    _liq_resto, _falta_resto = liquidado_y_falta_fila(fila_resto)
    _f_primer = _fecha_iso(original.get("Fecha 1er pago", "")) or nota.get("fecha_primer", "") or _fecha_iso(original.get("Fecha", ""))
    # Si el resto ya estaba pagado, su fecha es la del segundo pago; si se
    # está pagando ahora al marcarlo, el segundo pago es hoy.
    _f_segundo = ahora_madrid().strftime("%Y-%m-%d") if _falta_resto > 0 else (_fecha_iso(fila_resto.get("Fecha", "")) or ahora_madrid().strftime("%Y-%m-%d"))
    _pagos_unidos = normalizar_pagos([{"importe": nota["liquidado"], "fecha": _f_primer}, {"importe": nota["pendiente"], "fecha": _f_segundo}])
    obs_nueva = reemplazar_nota_parcial(original.get("Observaciones", ""), nota_parcial_liquidado(tipo, nota["total"], nota["liquidado"], nota["pendiente"], _f_primer, _f_segundo, pagos=_pagos_unidos))
    ejecutar_turso_http("UPDATE contabilidad SET importe = ?, importe_liquidado = ?, pendiente = 0, observaciones = ?, fecha_primer_pago = ?, fecha_segundo_pago = ?, pagos_fraccionados = ? WHERE id = ?", (nota["total"], nota["total"], obs_nueva, _f_primer, _f_segundo, serializar_pagos(_pagos_unidos), int(original.get("id"))))
    ejecutar_turso_http("UPDATE contabilidad SET eliminado = 1 WHERE id = ?", (int(fila_resto.get("id")),))
    registrar_auditoria(quien_opera, "PARCIAL A UN SOLO ASIENTO", f"Asiento #{int(original.get('id'))} queda único por {nota['total']:.2f} € liquidado; resto #{int(fila_resto.get('id'))} a la papelera")
    return True

def anadir_pago_fraccionado(row, df, importe_pago, fecha_pago=""):
    """Añade un pago/cobro más al mismo asiento fraccionado.

    Solo ese importe mueve el saldo (sube lo liquidado) y lo que falta baja
    en la cabecera. Si con este pago se completa el total, el asiento queda
    liquidado con la lista completa. Devuelve (liquidado, falta) nuevos.
    Lanza ValueError si el importe no vale; no se toca ningún dato.
    """
    concepto = str(row.get("Concepto", "") or "").strip()
    if concepto.endswith("(resto pendiente)"):
        raise ValueError("Este es el resto de un parcial antiguo: usa «Pagar/cobrar todo lo que falta» para unirlo en un solo asiento.")
    liq, falta = liquidado_y_falta_fila(row)
    try:
        total = round(float(row.get("Importe (€)", 0) or 0), 2)
        pago = round(float(importe_pago), 2)
    except Exception:
        raise ValueError("Escribe un importe válido para este pago/cobro. No se ha guardado nada.")
    if falta <= 0:
        raise ValueError("Este asiento ya está liquidado; no falta nada por pagar/cobrar.")
    if pago <= 0:
        raise ValueError("El importe de este pago/cobro debe ser mayor que cero. No se ha guardado nada.")
    if pago > falta + 0.01:
        raise ValueError(f"Ese importe supera lo que falta ({fmt_eur(falta)}). No se ha guardado nada.")
    pago = min(pago, falta)
    fecha_pago = _fecha_iso(fecha_pago) or ahora_madrid().strftime("%Y-%m-%d")
    tipo = str(row.get("Tipo", "") or "").strip()
    obs = str(row.get("Observaciones", "") or "")
    nota = parse_nota_parcial(obs)
    pagos = pagos_de_fila(row, liq, falta)
    pagos.append({"importe": pago, "fecha": fecha_pago})
    nuevo_liq = round(liq + pago, 2)
    nueva_falta = round(total - nuevo_liq, 2)
    _f_primer = pagos[0]["fecha"] if pagos else ""
    _f_segundo = pagos[1]["fecha"] if len(pagos) > 1 else ""
    if nueva_falta > 0:
        obs_nueva = reemplazar_nota_parcial(obs, nota_parcial(tipo, total, nuevo_liq, nueva_falta, _f_primer, pagos=pagos))
    elif nota or liq > 0 or len(pagos) > 1:
        obs_nueva = reemplazar_nota_parcial(obs, nota_parcial_liquidado(tipo, total, liq, pago, _f_primer, fecha_pago, pagos=pagos))
    else:
        # Operación pendiente entera, sin fraccionar: se liquida sin nota.
        obs_nueva = obs.strip()
        pagos = []
        _f_primer, _f_segundo = "", fecha_pago
    ejecutar_turso_http("UPDATE contabilidad SET pendiente = ?, importe_liquidado = ?, observaciones = ?, fecha_primer_pago = ?, fecha_segundo_pago = ?, pagos_fraccionados = ? WHERE id = ?", (1 if nueva_falta > 0 else 0, nuevo_liq, obs_nueva.strip(), _f_primer, _f_segundo, serializar_pagos(pagos), int(row.get("id"))))
    sust = "cobro" if tipo == "Ingreso" else "pago"
    registrar_auditoria(quien_opera, "PAGO FRACCIONADO", f"Asiento #{int(row.get('id'))}: {_ordinal_pago(len(pagos)) if pagos else ''} {sust} de {pago:.2f} € el {_fecha_es(fecha_pago)}; liquidado {nuevo_liq:.2f} € de {total:.2f} €, falta {nueva_falta:.2f} €, en el mismo asiento")
    return nuevo_liq, nueva_falta

def liquidar_asiento_pendiente(row, df, importe_pago=None, fecha_pago=""):
    """Paga/cobra todo lo que falta (o un importe dado), sin crear otro asiento."""
    concepto = str(row.get("Concepto", "") or "").strip()
    liq, falta = liquidado_y_falta_fila(row)
    # Resto antiguo con su original: se unen en un solo asiento liquidado.
    if concepto.endswith("(resto pendiente)") and unir_resto_con_original(row, df):
        return liq, 0.0
    return anadir_pago_fraccionado(row, df, falta if importe_pago is None else importe_pago, fecha_pago)

def restos_parciales_sin_apunte(df):
    """Restos de un parcial que constan en observaciones pero sin su apunte pendiente.

    Ahora un parcial es un solo asiento (importe total y lo liquidado aparte).
    Los asientos antiguos guardaban solo lo liquidado y el resto en otro apunte
    «(resto pendiente)»; si ese resto no existe, el asiento sigue diciendo en
    observaciones cuánto falta y aquí se recupera para que salga en la cabecera
    y en pendientes, y poder dejarlo en un solo asiento. No toca ningún dato.
    """
    restos = []
    if df is None or getattr(df, "empty", True) or "Observaciones" not in df.columns:
        return restos
    # Apuntes-resto ya existentes (pendientes o ya pagados): se consumen de uno en uno.
    disponibles = []
    for _, r in df.iterrows():
        if str(r.get("Concepto", "")).strip().endswith("(resto pendiente)"):
            disponibles.append(r)
    for _, r in df.iterrows():
        concepto = str(r.get("Concepto", "")).strip()
        if concepto.endswith("(resto pendiente)"):
            continue
        try:
            if int(float(r.get("Pendiente", 0) or 0)) == 1:
                continue
        except Exception:
            pass
        nota_resto = parse_nota_parcial(r.get("Observaciones", ""))
        if not nota_resto or nota_resto.get("estado") != "pendiente":
            continue
        total = nota_resto["total"]
        liquidado = nota_resto["liquidado"]
        falta = nota_resto["pendiente"]
        if falta <= 0:
            continue
        # Solo es el apunte liquidado si su importe es lo pagado/cobrado (o 0 si no se pagó nada y no se creó).
        try:
            importe_r = round(float(r.get("Importe (€)", 0) or 0), 2)
        except Exception:
            importe_r = 0.0
        if abs(importe_r - liquidado) > 0.01:
            continue
        # ¿Ya existe su resto? Mismo concepto con sufijo, tipo, partida e importe = falta.
        encontrado = None
        for i, cand in enumerate(disponibles):
            try:
                imp_c = round(float(cand.get("Importe (€)", 0) or 0), 2)
            except Exception:
                imp_c = 0.0
            if (
                str(cand.get("Concepto", "")).strip() == concepto + " (resto pendiente)"
                and str(cand.get("Tipo", "")).strip() == str(r.get("Tipo", "")).strip()
                and str(cand.get("Partida", "")).strip() == str(r.get("Partida", "")).strip()
                and abs(imp_c - falta) <= 0.01
            ):
                encontrado = i
                break
        if encontrado is not None:
            disponibles.pop(encontrado)
            continue
        restos.append({
            "id_origen": int(r.get("id")),
            "fecha": str(r.get("Fecha", "")),
            "tipo": str(r.get("Tipo", "")).strip(),
            "cuenta": str(r.get("Cuenta", "")).strip(),
            "partida": str(r.get("Partida", "")).strip(),
            "proveedor": str(r.get("Proveedor", "") or "").strip(),
            "factura": str(r.get("Nº Factura", "") or "").strip(),
            "concepto": concepto,
            "observaciones": str(r.get("Observaciones", "") or "").strip(),
            "forma_pago": str(r.get("Forma Pago", "")).strip(),
            "comprobante": str(r.get("Comprobante", "") or ""),
            "total": total,
            "liquidado": liquidado,
            "falta": falta,
            "fecha_primer": nota_resto.get("fecha_primer", "") or _fecha_iso(r.get("Fecha", "")),
            "pagos": nota_resto.get("pagos", []),
        })
    return restos

def dibujar_restos_sin_apunte(restos, prefijo):
    """Restos antiguos sin apunte: ofrece dejarlos en su mismo asiento."""
    for resto in restos:
        with st.container(border=True):
            st.markdown(
                f"**Asiento #{resto['id_origen']}** — {html.escape(resto['partida'])} · {html.escape(resto['concepto'])}"
                f"<br/>⏳ Falta por {'cobrar' if resto['tipo'] == 'Ingreso' else 'pagar'}: **{fmt_eur(resto['falta'])}**"
                f" (total {fmt_eur(resto['total'])}, ya {'cobrado' if resto['tipo'] == 'Ingreso' else 'pagado'} {fmt_eur(resto['liquidado'])})"
                f"<br/><small style='color:gray;'>Este asiento antiguo guardó solo lo ya {'cobrado' if resto['tipo'] == 'Ingreso' else 'pagado'}. "
                f"Pulsa el botón y quedará en este mismo asiento, con el importe total y lo que falta; no se crea otro asiento y no se mueve ningún saldo ahora.</small>",
                unsafe_allow_html=True,
            )
            if st.button(f"💶 Dejar el asiento #{resto['id_origen']} en uno solo (total {fmt_eur(resto['total'])}, falta {fmt_eur(resto['falta'])})", key=f"{prefijo}_crear_resto_{resto['id_origen']}", use_container_width=True, disabled=es_solo_lectura):
                # Mismo asiento: importe pasa a total y lo liquidado queda aparte.
                # El saldo no cambia, porque solo cuenta lo liquidado.
                _pagos_resto = resto.get("pagos") or ([{"importe": resto["liquidado"], "fecha": resto.get("fecha_primer", "")}] if resto["liquidado"] > 0 else [])
                _obs_resto = reemplazar_nota_parcial(resto.get("observaciones", ""), nota_parcial(resto["tipo"], resto["total"], resto["liquidado"], resto["falta"], resto.get("fecha_primer", ""), pagos=_pagos_resto))
                ejecutar_turso_http("UPDATE contabilidad SET importe = ?, importe_liquidado = ?, pendiente = 1, observaciones = ?, fecha_primer_pago = ?, pagos_fraccionados = ? WHERE id = ?", (resto["total"], resto["liquidado"], _obs_resto, resto.get("fecha_primer", ""), serializar_pagos(_pagos_resto), int(resto["id_origen"])))
                registrar_auditoria(quien_opera, "PARCIAL A UN SOLO ASIENTO", f"Asiento #{resto['id_origen']}: total {resto['total']:.2f} €, liquidado {resto['liquidado']:.2f} €, pendiente {resto['falta']:.2f} € ({resto['partida']} - {resto['concepto'][:40]})")
                datos_actualizados()
                aviso_ok(f"✅ Asiento #{resto['id_origen']} dejado en uno solo: total {fmt_eur(resto['total'])}, falta {fmt_eur(resto['falta'])}.")
                st.rerun()

def nombre_archivo_seguro(nombre_original):
    limpio = "".join(c if c.isalnum() or c in "._-" else "_" for c in str(nombre_original).replace("\\", "/").split("/")[-1])
    return f"{ahora_madrid().strftime('%d-%m-%Y_%H%M%S')}_{uuid.uuid4().hex[:8]}_{limpio}"

st.set_page_config(page_title="Hermandad de Ntra. Sra. de los Desamparados", page_icon="escudo.png", layout="wide")
ESCUDO_COLOR_B64 = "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"
ESCUDO_COLOR_BYTES = base64.b64decode(ESCUDO_COLOR_B64)
# Escudo en blanco con fondo transparente (WebP, alto 320 px, unos
# 30 KB), derivado del monocolor burdeos de Pablo. Va directamente
# sobre la cabecera burdeos oscuro, sin medallón, como pidió Pablo
# el 25/12/2026, y un poco más grande que antes.
ESCUDO_BLANCO_B64 = (
    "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"
)
if os.path.exists("escudo.png"):
    with open("escudo.png", "rb") as _f:
        _ico_b64 = base64.b64encode(_f.read()).decode()
    st.markdown(f'<link rel="apple-touch-icon" href="data:image/png;base64,{_ico_b64}"><link rel="icon" sizes="192x192" href="data:image/png;base64,{_ico_b64}">', unsafe_allow_html=True)
st.markdown("""
<style>
/* Aspecto profesional aprobado por Pablo el 25/12/2026 (maqueta):
   fondo crema, cabecera burdeos oscuro con línea dorada, escudo
   escudo en blanco sin medallón, tarjetas blancas y bordes suaves.
   Solo aspecto: no cambia datos, apartados ni velocidad. */
.stApp, [data-testid="stAppViewContainer"] { background-color: #FAF5EF; }
header[data-testid="stHeader"] { background: transparent; }
.block-container { padding-top: 1.2rem; padding-bottom: 3rem; max-width: 1400px; }
body, .stApp, p, label, input, select, textarea, button {
    font-family: "Segoe UI", "Helvetica Neue", Arial, sans-serif; }
h1, h2, h3, h4 { color: #4A0013 !important; font-family: Georgia, "Times New Roman", serif; }
.stButton > button, .stDownloadButton > button {
    background: linear-gradient(180deg, #8A0023, #800020);
    color: #FFFFFF; border: 1px solid #800020; border-radius: 12px;
    min-height: 46px; font-weight: 700; font-size: 15px;
    box-shadow: 0 2px 6px rgba(74, 0, 19, 0.18); white-space: normal; }
.stButton > button:hover, .stDownloadButton > button:hover {
    background: linear-gradient(180deg, #6E001B, #5C0017);
    color: #FFFFFF; border-color: #5C0017; }
.stButton > button:disabled { background: #D8CFC8; border-color: #D8CFC8; color: #6B7280; box-shadow: none; }
.stDownloadButton > button { background: #F7E8EC; color: #800020; border: 1px solid #E3C4CC; box-shadow: none; }
.stDownloadButton > button:hover { background: #F1D6DD; color: #5C0017; border-color: #D9A7B4; }
/* Botones de apartado: grandes, activo en burdeos */
div[class*="st-key-apartado_btn_"] button {
    background: #FFFFFF !important; color: #2B2B2B !important;
    border: 1px solid #E3D5CC !important; border-radius: 14px;
    min-height: 62px; font-size: 16px; font-weight: 700;
    box-shadow: 0 3px 8px rgba(74, 0, 19, 0.10); }
div[class*="st-key-apartado_btn_"] button:hover { background: #F7E8EC !important; color: #800020 !important; }
div[class*="st-key-apartado_btn_"][class*="_activo"] button {
    background: linear-gradient(180deg, #8A0023, #6E001B) !important;
    color: #FFFFFF !important; border-color: #6E001B !important; }
div[class*="st-key-apartado_btn_"][class*="_activo"] button:hover {
    background: linear-gradient(180deg, #6E001B, #5C0017) !important; color: #FFFFFF !important; }
/* Cabecera burdeos oscuro con línea dorada */
div[class*="st-key-cabecera_hermandad"] {
    background: linear-gradient(135deg, #5C0017, #4A0013);
    border-bottom: 4px solid #C9A227; border-radius: 18px;
    padding: 20px 24px 16px 24px; margin-bottom: 18px;
    box-shadow: 0 6px 18px rgba(74, 0, 19, 0.28); }
/* Escudo en blanco sin medallón, directo sobre el burdeos (Pablo 25/12/2026) */
.escudo-cabecera {
    height: 150px; display: flex; align-items: center; justify-content: center; }
.escudo-cabecera img { height: 100%; width: auto; max-width: 100%; object-fit: contain; }
.panel-acceso {
    background: linear-gradient(135deg, #5C0017, #4A0013);
    border-bottom: 4px solid #C9A227; border-radius: 18px;
    padding: 26px 20px 22px 20px; margin-bottom: 18px; text-align: center;
    box-shadow: 0 6px 18px rgba(74, 0, 19, 0.28); }
.titulo-hermandad {
    font-family: Georgia, "Times New Roman", serif; font-size: 34px;
    font-weight: 700; color: #FFFFFF; line-height: 1.18; padding-top: 8px; }
.subtitulo-hermandad { font-size: 16px; color: #EAD3D9; margin-top: 8px; letter-spacing: 0.4px; }
div[class*="st-key-btn_refrescar_datos"] button {
    background: #FFFFFF !important; color: #800020 !important;
    border: 1px solid #FFFFFF !important; border-radius: 999px; box-shadow: none; }
div[class*="st-key-btn_refrescar_datos"] button:hover { background: #F7E8EC !important; color: #5C0017 !important; }
div[class*="st-key-btn_cerrar_sesion"] button {
    background: transparent !important; color: #FFFFFF !important;
    border: 1px solid #EAD3D9 !important; border-radius: 999px; box-shadow: none; }
div[class*="st-key-btn_cerrar_sesion"] button:hover { background: rgba(255,255,255,0.14) !important; color: #FFFFFF !important; }
div[class*="st-key-cabecera_hermandad"] [data-testid="stCaptionContainer"] p { color: #EAD3D9; text-align: center; }
/* Tarjetas de saldos */
.tarjetas-saldos { display: grid; grid-template-columns: 1fr 1fr 1fr; gap: 16px; margin: 6px 0 8px 0; }
.tarjeta-saldo {
    background: #FFFFFF; border: 1px solid #E7DDD8; border-left: 6px solid #800020;
    border-radius: 16px; padding: 16px 20px; box-shadow: 0 3px 10px rgba(74, 0, 19, 0.08); }
.tarjeta-saldo .etiqueta { font-size: 13px; font-weight: 700; letter-spacing: 1.2px; color: #6B7280; text-transform: uppercase; }
.tarjeta-saldo .cantidad { font-size: 32px; font-weight: 800; color: #4A0013; margin-top: 4px; }
.tarjeta-total { border-left-color: #C9A227; }
.pendientes-saldos { font-size: 15px; color: #4B5563; margin: 2px 0 14px 0; }
@media (max-width: 700px) {
    .tarjetas-saldos { grid-template-columns: 1fr 1fr; gap: 12px; }
    .tarjeta-total { grid-column: span 2; background: linear-gradient(135deg, #5C0017, #4A0013); border-color: #4A0013; }
    .tarjeta-total .etiqueta { color: #EAD3D9; }
    .tarjeta-total .cantidad { color: #FFFFFF; }
    .tarjeta-saldo .cantidad { font-size: 26px; }
    .titulo-hermandad { font-size: 25px; text-align: center; }
    .subtitulo-hermandad { text-align: center; font-size: 14px; }
    .escudo-cabecera { height: 112px; }
}
/* Tarjetas de asiento y desplegables limpios */
div[data-testid="stVerticalBlockBorderWrapper"] {
    background: #FFFFFF; border: 1px solid #E7DDD8 !important;
    border-radius: 16px; box-shadow: 0 3px 10px rgba(74, 0, 19, 0.07);
    padding: 6px 10px; margin-bottom: 12px; }
div[data-testid="stExpander"] {
    background: #FFFFFF; border: 1px solid #E7DDD8; border-radius: 14px;
    box-shadow: 0 2px 8px rgba(74, 0, 19, 0.06); }
div[data-testid="stExpander"] summary { font-weight: 700; color: #4A0013; }
/* Campos de formulario */
div[data-baseweb="input"], div[data-baseweb="select"] > div, div[data-baseweb="textarea"] {
    background: #FFFFFF; border-radius: 12px; border-color: #E3D5CC; }
div[data-testid="stMetric"] {
    background: #FFFFFF; border: 1px solid #E7DDD8; border-left: 6px solid #800020;
    border-radius: 16px; padding: 14px 18px; box-shadow: 0 3px 10px rgba(74, 0, 19, 0.08); }
div[data-testid="stMetricValue"] { font-size: 28px; font-weight: 800; color: #4A0013; }
div[data-testid="stMetricLabel"] { font-size: 13px; font-weight: 700; letter-spacing: 1px; color: #6B7280; text-transform: uppercase; }
.stRadio > label, .stCheckbox > label, .stToggle > label { font-weight: 700; color: #4A0013; }
div[data-testid="stAlert"] { border-radius: 14px; }
hr { border-color: #E3D5CC; }
</style>
""", unsafe_allow_html=True)

def _tarjetas_saldos_html(s_caja, s_banco, pend_cobro, pend_pago, mostrar=True):
    """Tarjetas de saldos de la maqueta profesional: caja y banco en
    blanco con franja burdeos, total destacado (dorado en ordenador,
    burdeos a todo el ancho en móvil) y pendientes en una línea.
    Con mostrar=False las cantidades salen con asteriscos, como antes."""
    _oculto = "**** €"
    _caja = fmt_eur(s_caja) if mostrar else _oculto
    _banco = fmt_eur(s_banco) if mostrar else _oculto
    _total = fmt_eur(s_caja + s_banco) if mostrar else _oculto
    _pc = fmt_eur(pend_cobro) if mostrar else _oculto
    _pp = fmt_eur(pend_pago) if mostrar else _oculto
    return (
        "<div class='tarjetas-saldos'>"
        f"<div class='tarjeta-saldo'><div class='etiqueta'>Caja</div><div class='cantidad'>{_caja}</div></div>"
        f"<div class='tarjeta-saldo'><div class='etiqueta'>Banco</div><div class='cantidad'>{_banco}</div></div>"
        f"<div class='tarjeta-saldo tarjeta-total'><div class='etiqueta'>Total</div><div class='cantidad'>{_total}</div></div>"
        "</div>"
        f"<div class='pendientes-saldos'>Pendiente de cobro {_pc} · Pendiente de pago {_pp}</div>"
    )


if "autenticado" not in st.session_state:
    st.session_state.autenticado = False
if "rol_usuario" not in st.session_state:
    st.session_state.rol_usuario = ""
if "solo_lectura" not in st.session_state:
    st.session_state.solo_lectura = True

if not st.session_state.autenticado:
    col1, col2, col3 = st.columns([1, 2, 1])
    with col2:
        st.markdown(
            "<div class='panel-acceso'>"
            "<div class='escudo-cabecera'>"
            f"<img src='data:image/webp;base64,{ESCUDO_BLANCO_B64}' alt='Escudo de la hermandad'></div>"
            "<div style='margin-top:14px'>"
            "<div style='font-family:Georgia,serif;font-size:32px;font-weight:700;color:#FFFFFF;line-height:1.2'>"
            "Hermandad de Nuestra Señora<br>de los Desamparados</div>"
            "<div style='font-size:16px;color:#EAD3D9;margin-top:8px'>Acceso Junta de Gobierno — Área de Mayordomía</div></div></div>",
            unsafe_allow_html=True,
        )
        cargos_mayordomia = ["Mayordomo 1º", "Mayordomo 2º"]
        cargos_consulta = ["Hermano Mayor", "Teniente Hermano Mayor", "Fiscal", "Secretaría"]
        cargo_sel = st.selectbox("Seleccione su Cargo en Junta:", cargos_mayordomia + cargos_consulta)
        clave = st.text_input("Contraseña de acceso:", type="password")
        st.caption("¿Olvidaste la contraseña? Contacta con Mayordomía para recuperarla.")
        if st.button("Entrar", use_container_width=True):
            pass_may = st.secrets.get("password_hermandad", "")
            pass_con = st.secrets.get("password_consulta", "")
            if cargo_sel in cargos_mayordomia and bool(pass_may) and hmac.compare_digest(clave, pass_may):
                st.session_state.autenticado = True
                st.session_state.rol_usuario = cargo_sel
                st.session_state.solo_lectura = False
                st.rerun()
            elif cargo_sel in cargos_consulta and bool(pass_con) and hmac.compare_digest(clave, pass_con):
                st.session_state.autenticado = True
                st.session_state.rol_usuario = cargo_sel
                st.session_state.solo_lectura = True
                st.rerun()
            else:
                st.error("Contraseña incorrecta para el cargo seleccionado.")
    st.stop()

es_solo_lectura = st.session_state.get("solo_lectura", True)
quien_opera = st.session_state.get("rol_usuario", "Junta")

if es_solo_lectura:
    st.info(f"👁️ **MODO SOLO LECTURA ({quien_opera})**: Puede consultar saldos, filtrar el Libro Diario y descargar informes oficiales en PDF o Excel. Las funciones de grabación y edición están deshabilitadas.")

# Partidas y configuración se leen UNA vez por recarga y se reutilizan en
# todas las pestañas (antes las partidas se pedían 6-7 veces por recarga).
# No es caché entre recargas: al guardar algo o pulsar Refrescar, la
# siguiente recarga las vuelve a leer de la base de datos.
try:
    _df_partidas_todas = leer_tabla_turso("SELECT id, tipo, nombre FROM partidas_personalizadas ORDER BY tipo, nombre")
except Exception:
    _df_partidas_todas = pd.DataFrame(columns=["id", "tipo", "nombre"])
_PARTIDAS_POR_TIPO = {}
for _tipo_p in ("Ingreso", "Gasto"):
    _nombres_p = [str(n) for t, n in zip(_df_partidas_todas.get("tipo", []), _df_partidas_todas.get("nombre", [])) if t == _tipo_p] if not _df_partidas_todas.empty else []
    if _nombres_p:
        _PARTIDAS_POR_TIPO[_tipo_p] = [n for n in _nombres_p if partida_vinculada_palacio(_tipo_p, n)]
    elif _tipo_p == "Ingreso":
        _PARTIDAS_POR_TIPO[_tipo_p] = ["DH1 - Cuota de Hermanos", "EH2 - Otros donativos sin finalidad específica", "IH2 - Otros ingresos de actividades económicas"]
    else:
        _PARTIDAS_POR_TIPO[_tipo_p] = ["TH2 - Actividades de evangelización: catequesis y cultos", "TH3 - Actividades asistenciales sociales (Bolsa de Caridad)", "QH9 - Otros suministros y conservación"]

def obtener_partidas_una_vez(tipo):
    return list(_PARTIDAS_POR_TIPO.get(tipo, []))

try:
    _df_config_toda = leer_tabla_turso("SELECT clave, valor FROM config_sistema")
except Exception:
    _df_config_toda = pd.DataFrame(columns=["clave", "valor"])
_CONFIG_SISTEMA = dict(zip(_df_config_toda.get("clave", []), _df_config_toda.get("valor", []))) if not _df_config_toda.empty else {}

# El aviso de concurrencia se comprueba una vez por recarga y se reutiliza
# en todos los formularios (antes eran 2 consultas por formulario).
_BLOQUEO_EN_ESTA_RECARGA = {}

def comprobar_bloqueo_una_vez(nombre_actual):
    if nombre_actual not in _BLOQUEO_EN_ESTA_RECARGA:
        _BLOQUEO_EN_ESTA_RECARGA[nombre_actual] = comprobar_bloqueo_concurrencia(nombre_actual)
    return _BLOQUEO_EN_ESTA_RECARGA[nombre_actual]


def mostrar_panel_respaldos(df_global):
    st.markdown("---")
    st.markdown("**🛡️ Copias de Seguridad y Restauración**")
    if es_solo_lectura:
        st.caption("La copia integral y la restauración solo están disponibles para Mayordomía.")
    else:
        boton_archivo_preparado(
            "backup_integral", "📦 Preparar BACKUP INTEGRAL (.ZIP CON TICKETS)",
            "⬇️ DESCARGAR BACKUP INTEGRAL (.ZIP CON TICKETS)",
            generar_backup_zip, "Backup_Integral_Desamparados.zip",
            "application/zip",
            al_descargar=lambda: ejecutar_turso_http("INSERT OR REPLACE INTO config_sistema (clave, valor) VALUES ('ultima_copia_integral', ?)", (ahora_madrid().strftime("%Y-%m-%d"),)))
    boton_archivo_preparado(
        "movimientos_xlsx", "📊 Preparar Solo Movimientos (.XLSX)",
        "⬇️ Exportar Solo Movimientos (.XLSX)",
        lambda: generar_excel(df_global), "Movimientos_Mayordomia.xlsx",
        "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
    with st.expander("⏪ Restaurar Base de Datos desde Backup (.ZIP)", expanded=False):
        st.warning("⚠️ Atención: Al restaurar un archivo .ZIP se reemplazarán todos los datos actuales por los de la copia.")
        zip_subido = st.file_uploader("Selecciona el archivo Backup_Integral (.zip):", type=["zip"], key="up_zip_restore", disabled=es_solo_lectura)
        if zip_subido is not None:
            confirma_restore = st.text_input("Escribe RESTAURAR para confirmar que se reemplazarán los datos actuales:", key="confirma_restore")
            if st.button("🔄 CONFIRMAR Y RESTAURAR AHORA", use_container_width=True, disabled=es_solo_lectura or confirma_restore.strip().upper() != "RESTAURAR"):
                try:
                    restaurar_backup_zip(zip_subido)
                    registrar_auditoria(quien_opera, "RESTAURACIÓN COPIA", "Base de datos restaurada desde copia ZIP")
                    aviso_ok("✅ Copia restaurada correctamente."); st.rerun()
                except Exception as e:
                    st.error(f"Error al restaurar el backup: {e}")
    st.markdown("---")
    with st.expander("🗑️ Papelera de Reciclaje", expanded=False):
        # La papelera solo se consulta cuando se pide verla, no en cada recarga.
        _ver_papelera = st.checkbox("Ver apuntes borrados", key="ver_papelera")
        df_pap = leer_tabla_turso("SELECT id, fecha, tipo, origen_destino, partida, concepto, importe FROM contabilidad WHERE eliminado = 1 ORDER BY id DESC") if _ver_papelera else pd.DataFrame()
        if not _ver_papelera:
            st.caption("Marca «Ver apuntes borrados» para consultar la papelera.")
        elif df_pap.empty:
            st.caption("La papelera está vacía.")
        else:
            for _, rp in df_pap.iterrows():
                pid_b = rp.get("id")
                with st.container(border=True):
                    st.markdown(f"**#{pid_b}** | {html.escape(str(rp.get('partida')))} — {html.escape(str(rp.get('concepto')))} (**{fmt_eur(float(rp.get('importe')))}**)<br/><small style='color:gray;'>{html.escape(_fecha_hora_es(rp.get('fecha')))} | {html.escape(str(rp.get('origen_destino')))}</small>", unsafe_allow_html=True)
                    b_res, b_del = st.columns(2)
                    if b_res.button("♻️ Restaurar", key=f"rest_{pid_b}", use_container_width=True, disabled=es_solo_lectura):
                        restaurar_registro(pid_b); registrar_auditoria(quien_opera, "RESTAURAR ASIENTO", f"Restaurado asiento #{pid_b} desde papelera"); st.rerun()
                    if b_del.button("🔥 Borrar Definitivo", key=f"pdel_{pid_b}", use_container_width=True, disabled=es_solo_lectura):
                        st.session_state["confirmar_borrado_definitivo"] = pid_b
                    if st.session_state.get("confirmar_borrado_definitivo") == pid_b and not es_solo_lectura:
                        st.warning(f"¿Seguro que quieres borrar definitivamente el asiento #{pid_b}? No se podrá recuperar.")
                        bc1, bc2 = st.columns(2)
                        if bc1.button("Sí, borrar definitivamente", key=f"pdel_ok_{pid_b}", use_container_width=True):
                            borrar_definitivo(pid_b); registrar_auditoria(quien_opera, "BORRADO DEFINITIVO", f"Borrado definitivo asiento #{pid_b}"); st.session_state.pop("confirmar_borrado_definitivo", None); st.rerun()
                        if bc2.button("Cancelar", key=f"pdel_no_{pid_b}", use_container_width=True):
                            st.session_state.pop("confirmar_borrado_definitivo", None); st.rerun()

def _texto_campo(valor):
    texto = str(valor or "").strip()
    return "" if texto.lower() == "nan" else texto

def dibujar_formulario_edicion_asiento(row, prefijo="diario"):
    """Edición de un asiento en su propia tarjeta (sustituye al antiguo
    panel central). Solo se dibuja para el asiento que se está editando,
    así el listado no se ralentiza."""
    r_edit = row
    id_a_editar = int(r_edit.get('id'))
    _k = f"{prefijo}_ed"
    st.markdown(f"---\n#### ✏️ Editando el asiento #{id_a_editar}")
    c_ed1, c_ed2 = st.columns(2)
    ed_fec_d = c_ed1.date_input("Fecha:", value=_fecha_obj(r_edit.get('Fecha')), key=f"{_k}_fec_{id_a_editar}", format="DD/MM/YYYY")
    ed_fec = f"{ed_fec_d.isoformat()} {_hora_guardada(r_edit.get('Fecha'))}"
    ed_cue = c_ed1.selectbox("Cuenta:", ["Caja", "Banco"], index=0 if r_edit.get('Cuenta') == "Caja" else 1, key=f"{_k}_cue_{id_a_editar}")
    p_t_op = obtener_partidas_una_vez("Ingreso") if r_edit.get('Tipo') == "Ingreso" else obtener_partidas_una_vez("Gasto")
    idx_p_op = p_t_op.index(r_edit.get('Partida')) if r_edit.get('Partida') in p_t_op else 0
    ed_par = c_ed1.selectbox("Partida:", p_t_op, index=idx_p_op, key=f"{_k}_par_{id_a_editar}")
    ed_prov = c_ed1.text_input("Proveedor / Hermano:", value=_texto_campo(r_edit.get('Proveedor', '')), key=f"{_k}_prov_{id_a_editar}")

    opciones_pago = ["Efectivo", "Tarjeta / TPV Físico", "Domiciliación Bancaria", "Transferencia Bancaria", "Cargo / Comisión Bancaria"]
    idx_pago = opciones_pago.index(r_edit.get('Forma Pago')) if r_edit.get('Forma Pago') in opciones_pago else 0
    ed_pag = c_ed2.selectbox("Forma de Pago:", opciones_pago, index=idx_pago, key=f"{_k}_pag_{id_a_editar}")
    ed_fac = c_ed2.text_input("Nº Ticket / Factura:", value=_texto_campo(r_edit.get('Nº Factura', '')), key=f"{_k}_fac_{id_a_editar}")
    ed_con = c_ed2.text_input("Concepto:", value=_texto_campo(r_edit.get('Concepto')), key=f"{_k}_con_{id_a_editar}")
    ed_obs = c_ed2.text_area("Observaciones:", value=_texto_campo(r_edit.get('Observaciones', '')), key=f"{_k}_obs_{id_a_editar}")
    _ed_liq0, _ed_falta0 = liquidado_y_falta_fila(r_edit)
    _ed_nota = parse_nota_parcial(r_edit.get('Observaciones', ''))
    _ed_es_resto_antiguo = str(r_edit.get('Concepto', '') or '').strip().endswith("(resto pendiente)")
    # Asiento antiguo que guardó solo lo liquidado: al editarlo se
    # presenta ya como un solo asiento (total + liquidado).
    _ed_es_original_antiguo = bool(_ed_nota and not _ed_es_resto_antiguo and _ed_nota["pendiente"] > 0 and abs(float(r_edit.get('Importe (€)')) - _ed_nota["liquidado"]) <= 0.01)
    _ed_total0 = _ed_nota["total"] if _ed_es_original_antiguo else float(r_edit.get('Importe (€)'))
    _ed_liquidado0 = _ed_nota["liquidado"] if _ed_es_original_antiguo else _ed_liq0
    if _ed_es_resto_antiguo:
        c_ed2.caption("Este es el apunte-resto de un parcial antiguo. Para dejarlo en un solo asiento usa el botón «Unir con el asiento original» en su tarjeta; aquí solo se corrigen sus datos sin cambiar su estado.")
        ed_imp = c_ed2.number_input("Importe (€):", value=_ed_total0, step=1.0, key=f"{_k}_imp_{id_a_editar}")
        ed_liq = _ed_liquidado0
    else:
        ed_imp = c_ed2.number_input("Importe TOTAL (€):", value=_ed_total0, step=1.0, key=f"{_k}_imp_{id_a_editar}")
        ed_liq = c_ed2.number_input("Pagado/cobrado de este asiento (€):", value=_ed_liquidado0, step=1.0, key=f"{_k}_liq_{id_a_editar}")
        _ed_desglose = desglose_parcial(ed_imp, ed_liq)
        c_ed2.caption(f"⏳ Falta por pagar/cobrar: **{fmt_eur(_ed_desglose[2])}** (en este mismo asiento)" if _ed_desglose else "⚠️ Lo pagado/cobrado debe estar entre 0 y el importe total.")
    _ed_f1_0 = _fecha_iso(r_edit.get('Fecha 1er pago', '')) or ((_ed_nota or {}).get('fecha_primer', '') if _ed_nota else '') or (_fecha_iso(r_edit.get('Fecha', '')) if _ed_liquidado0 > 0 and (_ed_nota or _ed_falta0 > 0) else '')
    _ed_pagos0 = pagos_de_fila(r_edit, _ed_liquidado0, _ed_falta0) if (_ed_nota or _ed_falta0 > 0) else []
    _ed_f2_0 = (_ed_pagos0[-1]["fecha"] if _ed_pagos0 else "") or _fecha_iso(r_edit.get('Fecha 2º pago', '')) or ((_ed_nota or {}).get('fecha_ultimo', '') if _ed_nota else '')
    ed_f1 = ed_f2 = ""
    if not _ed_es_resto_antiguo and (_ed_nota or _ed_falta0 > 0 or _ed_f1_0 or _ed_f2_0):
        _cf1, _cf2 = c_ed2.columns(2)
        ed_f1 = _cf1.date_input("Fecha 1er pago/cobro:", value=_fecha_obj(_ed_f1_0) if _ed_f1_0 else ahora_madrid().date(), key=f"{_k}_f1_{id_a_editar}", format="DD/MM/YYYY").isoformat() if _ed_f1_0 else ""
        ed_f2 = _cf2.date_input("Fecha último pago/cobro:", value=_fecha_obj(_ed_f2_0) if _ed_f2_0 else ahora_madrid().date(), key=f"{_k}_f2_{id_a_editar}", format="DD/MM/YYYY").isoformat() if _ed_f2_0 else ""
        if _ed_pagos0:
            c_ed2.caption("Pagos de este asiento: " + texto_pagos(str(r_edit.get('Tipo', '') or ''), _ed_pagos0) + ". Si cambias lo pagado/cobrado, la diferencia se ajusta en el último pago sin perder los anteriores.")
        else:
            c_ed2.caption("En un fraccionado constan todos los pagos con su fecha en el mismo asiento.")
    _comprobante_actual = _texto_campo(r_edit.get('Comprobante'))
    if _comprobante_actual:
        st.caption(f"📷 Este asiento ya tiene foto del ticket/recibo guardada ({_comprobante_actual}). Solo elige otra si quieres cambiarla; si no eliges ninguna, se queda la que tiene.")
    else:
        st.caption("📷 Este asiento aún no tiene foto del ticket/recibo guardada. Elígela aquí y pulsa «💾 GUARDAR CAMBIOS EN EL ASIENTO» para que quede guardada.")
    ed_file = st.file_uploader("📷 Añadir o Cambiar Foto del Ticket/Recibo:", type=["png", "jpg", "jpeg", "pdf"], key=f"{_k}_file_{id_a_editar}", disabled=es_solo_lectura)

    _c_guardar, _c_cancelar = st.columns(2)
    if _c_cancelar.button("✖️ Cerrar sin guardar", use_container_width=True, key=f"{_k}_cancel_{id_a_editar}"):
        st.session_state.pop("asiento_en_edicion", None)
        st.rerun()
    if _c_guardar.button("💾 GUARDAR CAMBIOS EN EL ASIENTO", use_container_width=True, disabled=es_solo_lectura, key=f"{_k}_btn_save_{id_a_editar}"):
        _ed_desglose = desglose_parcial(ed_imp, ed_liq) if not _ed_es_resto_antiguo else (round(float(ed_imp), 2), _ed_liquidado0, _ed_falta0)
        if not importe_valido(ed_imp) or not ed_con.strip():
            st.error("El importe debe ser mayor que cero y el concepto no puede estar vacío. No se ha guardado nada.")
        elif not _ed_desglose:
            st.error("Revisa el parcial: lo pagado/cobrado debe estar entre 0 y el importe total. No se ha guardado nada.")
        else:
            _ed_total, _ed_liquidado, _ed_falta = _ed_desglose
            _ed_obs_final = ed_obs.strip()
            _ed_f1 = _fecha_iso(ed_f1) if ed_f1 else ""
            _ed_f2 = _fecha_iso(ed_f2) if ed_f2 else ""
            _ed_pagos_final = _ed_pagos0
            if not _ed_es_resto_antiguo:
                _ed_tipo = str(r_edit.get('Tipo', '') or '').strip()
                if _ed_nota or _ed_falta > 0 or _ed_pagos0:
                    if _ed_liquidado > 0 and not _ed_f1:
                        _ed_f1 = _fecha_iso(ed_fec) or ahora_madrid().strftime("%Y-%m-%d")
                    _ed_pagos_final = ajustar_pagos(_ed_pagos0, _ed_liquidado, fecha_ajuste=_ed_f2 or ahora_madrid().strftime("%Y-%m-%d"), fecha_primera=_ed_f1)
                    if _ed_pagos_final and _ed_f1:
                        _ed_pagos_final[0]["fecha"] = _ed_f1
                    if len(_ed_pagos_final) > 1 and _ed_f2:
                        _ed_pagos_final[-1]["fecha"] = _ed_f2
                    _ed_f1 = _ed_pagos_final[0]["fecha"] if _ed_pagos_final else ""
                    _ed_f2 = _ed_pagos_final[1]["fecha"] if len(_ed_pagos_final) > 1 else ""
                    if _ed_falta > 0:
                        _ed_obs_final = reemplazar_nota_parcial(_ed_obs_final, nota_parcial(_ed_tipo, _ed_total, _ed_liquidado, _ed_falta, _ed_f1, pagos=_ed_pagos_final))
                    elif _ed_nota or _ed_pagos_final:
                        _ed_obs_final = reemplazar_nota_parcial(_ed_obs_final, nota_parcial_liquidado(_ed_tipo, _ed_total, pagos=_ed_pagos_final))
            n_arc = _comprobante_actual
            if ed_file is not None:
                n_arc = nombre_archivo_seguro(ed_file.name)
                guardar_archivo_nube(n_arc, ed_file.getbuffer())
            conn = conectar_bd(); cur = conn.cursor()
            if _ed_es_resto_antiguo:
                cur.execute("UPDATE contabilidad SET fecha=?, origen_destino=?, partida=?, proveedor=?, forma_pago=?, num_factura=?, concepto=?, observaciones=?, importe=?, comprobante=? WHERE id=?", (ed_fec, ed_cue, ed_par, ed_prov.strip(), ed_pag, ed_fac.strip(), ed_con.strip(), _ed_obs_final, _ed_total, n_arc, id_a_editar))
            else:
                cur.execute("UPDATE contabilidad SET fecha=?, origen_destino=?, partida=?, proveedor=?, forma_pago=?, num_factura=?, concepto=?, observaciones=?, importe=?, comprobante=?, pendiente=?, importe_liquidado=?, fecha_primer_pago=?, fecha_segundo_pago=?, pagos_fraccionados=? WHERE id=?", (ed_fec, ed_cue, ed_par, ed_prov.strip(), ed_pag, ed_fac.strip(), ed_con.strip(), _ed_obs_final, _ed_total, n_arc, 1 if _ed_falta > 0 else 0, _ed_liquidado, _ed_f1, _ed_f2, serializar_pagos(_ed_pagos_final), id_a_editar))
            conn.commit(); conn.sync()
            registrar_auditoria(quien_opera, "EDITAR ASIENTO", f"Asiento #{id_a_editar}: total {float(r_edit.get('Importe (€)')):.2f} € → {_ed_total:.2f} €, liquidado {_ed_liquidado:.2f} €, pendiente {_ed_falta:.2f} €; concepto «{str(r_edit.get('Concepto'))[:40]}» → «{ed_con.strip()[:40]}»")
            datos_actualizados()
            for _k_pdf in list(st.session_state.keys()):
                if str(_k_pdf).startswith(("pdf_recibo_", "pdf_listo_")) and str(_k_pdf).endswith(f"_{id_a_editar}"):
                    st.session_state.pop(_k_pdf, None)
            st.session_state.pop(f"img_lista_{id_a_editar}", None)
            st.session_state.pop("asiento_en_edicion", None)
            aviso_ok(f"✅ Asiento #{id_a_editar} actualizado correctamente.")
            st.rerun()

def dibujar_tabla_movimientos(df_f, prefijo="diario"):
    total_regs = len(df_f)
    por_pagina = 10
    total_paginas = max(1, (total_regs + por_pagina - 1) // por_pagina)
    
    if total_paginas > 1:
        col_pag1, col_pag2 = st.columns((1.5, 3))
        pagina_actual = col_pag1.number_input(f"Página (1 a {total_paginas}):", min_value=1, max_value=total_paginas, value=1, step=1, key=f"pag_{prefijo}")
        col_pag2.caption(f"Mostrando bloques de {por_pagina} apuntes para máxima fluidez (Total filtrados: {total_regs}).")
    else:
        pagina_actual = 1
        
    inicio = (pagina_actual - 1) * por_pagina
    fin = inicio + por_pagina
    df_pagina = df_f.iloc[inicio:fin]

    for idx, row in df_pagina.iterrows():
        r_id = row.get('id'); r_tipo = row.get('Tipo'); r_cue = row.get('Cuenta'); r_par = row.get('Partida'); r_prov = str(row.get('Proveedor', '') or '').strip(); r_fac = str(row.get('Nº Factura', '') or '').strip(); r_con = row.get('Concepto'); r_obs = str(row.get('Observaciones', '') or '').strip(); r_fec = row.get('Fecha'); r_pag = row.get('Forma Pago'); r_imp = float(row.get('Importe (€)')); r_com = _texto_campo(row.get('Comprobante'))
        es_pend = 1 if str(row.get('Pendiente', 0)).strip() in ('1', '1.0', 'True', 'true') else 0
        r_liq, r_falta = liquidado_y_falta_fila(row)

        with st.container(border=True):
            ca, cb, cc, cd = st.columns((0.6, 4.4, 1.5, 2.5))
            ca.markdown(f"**#{r_id}**")
            _nota_fila = parse_nota_parcial(r_obs)
            _f1 = _fecha_iso(row.get('Fecha 1er pago', '')) or ((_nota_fila or {}).get('fecha_primer', '') if _nota_fila else '') or (_fecha_iso(r_fec) if _nota_fila and r_liq > 0 else '')
            _f2 = _fecha_iso(row.get('Fecha 2º pago', '')) or ((_nota_fila or {}).get('fecha_segundo', '') if _nota_fila else '')
            if r_falta > 0 and r_liq > 0:
                txt_p = f" <span style='color:#d97706; font-weight:bold; font-size:11px; background:#fef3c7; padding:2px 6px; border-radius:3px;'>⏳ FRACCIONADO · falta {fmt_eur(r_falta)}</span>"
            elif r_falta > 0:
                txt_p = " <span style='color:#d97706; font-weight:bold; font-size:11px; background:#fef3c7; padding:2px 6px; border-radius:3px;'>⏳ PENDIENTE</span>"
            elif _nota_fila and _nota_fila.get('estado') == 'liquidado':
                txt_p = " <span style='color:#166534; font-weight:bold; font-size:11px; background:#dcfce7; padding:2px 6px; border-radius:3px;'>✅ FRACCIONADO LIQUIDADO</span>"
            else:
                txt_p = ""
            _sust_fila = 'cobro' if r_tipo == 'Ingreso' else 'pago'
            _pagos_fila = pagos_de_fila(row, r_liq, r_falta) if (_nota_fila or r_falta > 0) else []
            _partes_fechas = []
            if _pagos_fila:
                _partes_fechas.append(texto_pagos(r_tipo, _pagos_fila))
                if r_falta > 0:
                    _partes_fechas.append(f"falta {fmt_eur(r_falta)}")
                elif _nota_fila:
                    _partes_fechas.append("✅ Liquidado")
            elif _nota_fila or _f1 or _f2:
                if _f1:
                    _partes_fechas.append(f"1er {_sust_fila}: {_fecha_es(_f1)}")
                if r_falta > 0:
                    _partes_fechas.append(f"siguiente {_sust_fila}: pendiente")
                elif _f2:
                    _partes_fechas.append(f"2º {_sust_fila}: {_fecha_es(_f2)}")
                if _nota_fila and r_falta <= 0:
                    _partes_fechas.append("✅ Liquidado")
            txt_fechas = f"<br/><small style='color:#800020; font-weight:bold;'>💶 {' · '.join(_partes_fechas)}</small>" if _partes_fechas else ""
            txt_prov = f" <span style='color:#800020; font-weight:bold;'>[{html.escape(r_prov)}]</span>" if r_prov else ""
            txt_fac = f" <span style='color:#4b5563; font-size:11.5px; background:#f3f4f6; padding:1px 5px; border-radius:3px;'>Doc: {html.escape(r_fac)}</span>" if r_fac else ""
            txt_obs = f"<br/><small style='color:#4b5563;'>Observaciones: {html.escape(r_obs)}</small>" if r_obs else ""
            cb.markdown(f"**{html.escape(str(r_par))}**{txt_prov}{txt_fac} - {html.escape(str(r_con))}{txt_p}{txt_obs}{txt_fechas}<br/><small style='color:gray;'>{html.escape(_fecha_hora_es(r_fec))} | {html.escape(str(r_pag))} ({html.escape(str(r_cue))})</small>", unsafe_allow_html=True)
            c_val = "green" if r_tipo == 'Ingreso' else "red"
            _desglose_txt = f"<br/><small style='color:#4b5563;'>{'cobrado' if r_tipo == 'Ingreso' else 'pagado'} {fmt_eur(r_liq)} · falta {fmt_eur(r_falta)}</small>" if r_falta > 0 else ""
            cc.markdown(f"<h4 style='color:{c_val}; margin:0;'>{fmt_eur(r_imp)}</h4>{_desglose_txt}", unsafe_allow_html=True)
            
            _clave_edicion = f"{prefijo}:{r_id}"
            _editando_este = st.session_state.get("asiento_en_edicion") == _clave_edicion
            if cd.button("✖️ Cerrar edición" if _editando_este else "✏️ Editar", key=f"{prefijo}_editar_{r_id}", disabled=es_solo_lectura, use_container_width=True):
                if _editando_este:
                    st.session_state.pop("asiento_en_edicion", None)
                else:
                    st.session_state["asiento_en_edicion"] = _clave_edicion
                st.rerun()
            txt_b = "📥 Preparar Justificante" if r_tipo == 'Ingreso' else "📄 Preparar Recibí"
            # Clave versionada (v3 = recibo con cantidad en letras y nombre
            # de descarga con fecha y hora): un PDF preparado en sesion con
            # una version anterior de la app no se ofrece para descargar;
            # hay que volver a prepararlo. El nombre con fecha y hora evita
            # abrir por error una descarga vieja con el mismo nombre.
            _clave_pdf = f"pdf_recibo_v3_{r_id}"
            st.session_state.pop(f"pdf_listo_{r_id}", None)
            st.session_state.pop(f"pdf_recibo_v2_{r_id}", None)
            if cd.button(txt_b, key=f"{prefijo}_prep_pdf_{r_id}", use_container_width=True):
                st.session_state[_clave_pdf] = {
                    "datos": generar_pdf_recibo(row).getvalue(),
                    "nombre": f"Justificante_{r_id}_{ahora_madrid().strftime('%d-%m-%Y_%H%M%S')}.pdf",
                    "letras": importe_en_letras(abs(float(r_imp))).capitalize(),
                }
            _pdf_preparado = st.session_state.get(_clave_pdf)
            if isinstance(_pdf_preparado, dict) and _pdf_preparado.get("datos"):
                cd.download_button(label="⬇️ Descargar PDF Listo", data=_pdf_preparado["datos"], file_name=_pdf_preparado["nombre"], mime="application/pdf", key=f"{prefijo}_dl_pdf_{r_id}", use_container_width=True)
                cd.caption(f"✅ PDF preparado con cantidad en letras: {_pdf_preparado['letras']}.")
            
            if r_falta > 0:
                _es_resto_antiguo = str(r_con or "").strip().endswith("(resto pendiente)")
                if not _es_resto_antiguo:
                    _sust_btn = 'cobro' if r_tipo == 'Ingreso' else 'pago'
                    _n_siguiente = len(_pagos_fila) + 1
                    _imp_siguiente = cd.number_input(f"Importe del {_ordinal_pago(_n_siguiente)} {_sust_btn} (€):", value=float(r_falta), step=1.0, format="%.2f", key=f"{prefijo}_pago_imp_{r_id}")
                    _fec_siguiente = cd.date_input(f"Fecha del {_ordinal_pago(_n_siguiente)} {_sust_btn}:", value=ahora_madrid().date(), key=f"{prefijo}_pago_fec_{r_id}", format="DD/MM/YYYY")
                    if cd.button(f"➕ Añadir {_sust_btn} a este asiento", key=f"{prefijo}_anadir_pago_{r_id}", use_container_width=True, disabled=es_solo_lectura):
                        try:
                            _liq_nuevo, _falta_nueva = anadir_pago_fraccionado(row, globals().get("df_global"), _imp_siguiente, _fec_siguiente.isoformat())
                        except ValueError as _e_pago:
                            st.error(str(_e_pago))
                        else:
                            datos_actualizados()
                            aviso_ok(f"✅ {_ordinal_pago(_n_siguiente)} {_sust_btn} añadido al asiento #{r_id}: liquidado {fmt_eur(_liq_nuevo)}" + (f", falta {fmt_eur(_falta_nueva)}." if _falta_nueva > 0 else ", ya está liquidado del todo, sin crear otro asiento."))
                            st.rerun()
                if cd.button("🟢 Pagar/cobrar todo lo que falta", key=f"{prefijo}_liq_{r_id}", use_container_width=True, disabled=es_solo_lectura):
                    try:
                        liquidar_asiento_pendiente(row, globals().get("df_global"))
                    except ValueError as _e_liq:
                        st.error(str(_e_liq))
                    else:
                        datos_actualizados()
                        aviso_ok(f"✅ Asiento #{r_id} liquidado del todo, sin crear otro asiento.")
                        st.rerun()
            elif str(r_con or "").strip().endswith("(resto pendiente)") and buscar_asiento_original_parcial(globals().get("df_global"), row) is not None:
                # Parcial antiguo ya pagado en dos asientos (ej. el #39): unirlos.
                if cd.button("🧩 Unir con el asiento original en uno solo", key=f"{prefijo}_unir_{r_id}", use_container_width=True, disabled=es_solo_lectura):
                    if unir_resto_con_original(row, globals().get("df_global")):
                        datos_actualizados()
                        aviso_ok("✅ Dejado en un solo asiento. El apunte-resto ha ido a la papelera, por si hubiera que recuperarlo.")
                        st.rerun()
                    else:
                        st.error("No se ha podido unir automáticamente; no se ha tocado nada.")
            
            if r_com:
                if cd.button("📷 Cargar Ticket", key=f"{prefijo}_prep_img_{r_id}", use_container_width=True):
                    st.session_state[f"img_lista_{r_id}"] = leer_archivo_nube(r_com)
                if st.session_state.get(f"img_lista_{r_id}"):
                    cd.download_button(label="⬇️ Descargar Ticket", data=st.session_state[f"img_lista_{r_id}"], file_name=r_com, key=f"{prefijo}_dl_img_{r_id}", use_container_width=True)
            if cd.button("❌ Eliminar Asiento", key=f"{prefijo}_del_{r_id}", disabled=es_solo_lectura, use_container_width=True):
                st.session_state["confirmar_eliminar_asiento"] = r_id
            if st.session_state.get("confirmar_eliminar_asiento") == r_id and not es_solo_lectura:
                cd.warning(f"¿Enviar el asiento #{r_id} a la papelera?")
                ce1, ce2 = cd.columns(2)
                if ce1.button("Sí, a la papelera", key=f"{prefijo}_del_ok_{r_id}", use_container_width=True):
                    borrar_registro(r_id)
                    registrar_auditoria(quien_opera, "BORRADO ASIENTO", f"Eliminado asiento #{r_id} ({r_par}: {r_imp:.2f}€)")
                    st.session_state.pop("confirmar_eliminar_asiento", None)
                    datos_actualizados(); st.rerun()
                if ce2.button("Cancelar", key=f"{prefijo}_del_no_{r_id}", use_container_width=True):
                    st.session_state.pop("confirmar_eliminar_asiento", None); st.rerun()
            if _editando_este and not es_solo_lectura:
                dibujar_formulario_edicion_asiento(row, prefijo=prefijo)

def dibujar_formulario_edicion_traspaso(row):
    """Edición de un traspaso interno en su propia tarjeta (sustituye al
    antiguo desplegable de editar por número). Solo se dibuja para el
    traspaso que se está editando, así el listado no se ralentiza."""
    rt = row
    id_t_ed = int(rt.get('id'))
    st.markdown(f"---\n#### ✏️ Editando el traspaso #{id_t_ed}")
    ct1, ct2 = st.columns(2)
    ed_t_fec_d = ct1.date_input("Fecha:", value=_fecha_obj(rt.get('fecha')), key=f"et_fec_{id_t_ed}", format="DD/MM/YYYY")
    ed_t_fec = f"{ed_t_fec_d.isoformat()} {_hora_guardada(rt.get('fecha'))}"
    ed_t_ori = ct1.selectbox("Origen (Sale de):", ["Caja", "Banco"], index=0 if rt.get('origen') == "Caja" else 1, key=f"et_ori_{id_t_ed}")
    ed_t_des = "Banco" if ed_t_ori == "Caja" else "Caja"
    ct1.markdown(f"➡️ **Destino (Entra en):** `{ed_t_des}`")
    ed_t_imp = ct2.number_input("Importe (€):", value=float(rt.get('importe')), step=10.0, format="%.2f", key=f"et_imp_{id_t_ed}")
    ed_t_con = ct2.text_input("Motivo / Concepto:", value=str(rt.get('concepto') or ''), key=f"et_con_{id_t_ed}")

    _c_guardar_t, _c_cancelar_t = st.columns(2)
    if _c_cancelar_t.button("✖️ Cerrar sin guardar", use_container_width=True, key=f"et_cancel_{id_t_ed}"):
        st.session_state.pop("traspaso_en_edicion", None)
        st.rerun()
    if _c_guardar_t.button("💾 GUARDAR CAMBIOS DEL TRASPASO", use_container_width=True, disabled=es_solo_lectura, key=f"btn_sv_trasp_{id_t_ed}"):
        if not importe_valido(ed_t_imp) or not ed_t_con.strip():
            st.error("El importe debe ser mayor que cero y el concepto no puede estar vacío. No se ha guardado nada.")
        else:
            ejecutar_turso_http("UPDATE traspasos_internos SET fecha=?, origen=?, destino=?, importe=?, concepto=? WHERE id=?", (ed_t_fec, ed_t_ori, ed_t_des, float(ed_t_imp), ed_t_con.strip(), id_t_ed))
            registrar_auditoria(quien_opera, "EDITAR TRASPASO", f"Traspaso #{id_t_ed}: {float(rt.get('importe')):.2f} € → {float(ed_t_imp):.2f} €")
            st.session_state.pop("traspaso_en_edicion", None)
            datos_actualizados()
            aviso_ok(f"✅ Traspaso #{id_t_ed} actualizado.")
            st.rerun()

def dibujar_tabla_traspasos(df_t):
    if df_t.empty:
        st.caption("No se han registrado traspasos internos de fondos en este ejercicio.")
        return
    df_t = df_t.sort_values(by="id", ascending=False)
    for idx, row in df_t.iterrows():
        t_id = int(row.get('id'))
        t_fec = row.get('fecha')
        t_ori = row.get('origen')
        t_des = row.get('destino')
        t_imp = float(row.get('importe'))
        t_con = row.get('concepto')
        with st.container(border=True):
            cx, cy, cz, cw = st.columns((1.2, 5.0, 1.8, 2.0))
            cx.markdown(f"**🔄 #{t_id}**")
            cy.markdown(f"**Traspaso de Fondos:** {html.escape(str(t_con))}<br/><small style='color:gray;'>{html.escape(_fecha_hora_es(t_fec))} | Origen: <b>{html.escape(str(t_ori))}</b> &rarr; Destino: <b>{html.escape(str(t_des))}</b></small>", unsafe_allow_html=True)
            cz.markdown(f"<h4 style='color:#b45309; margin:0; text-align:right;'>{fmt_eur(t_imp)}</h4>", unsafe_allow_html=True)
            _editando_este_t = st.session_state.get("traspaso_en_edicion") == t_id
            if cw.button("✖️ Cerrar edición" if _editando_este_t else "✏️ Editar", key=f"trasp_editar_{t_id}", disabled=es_solo_lectura, use_container_width=True):
                if _editando_este_t:
                    st.session_state.pop("traspaso_en_edicion", None)
                else:
                    st.session_state["traspaso_en_edicion"] = t_id
                st.rerun()
            if cw.button("❌ Eliminar Traspaso", key=f"trasp_del_{t_id}", disabled=es_solo_lectura, use_container_width=True):
                st.session_state["confirmar_eliminar_traspaso"] = t_id
            if st.session_state.get("confirmar_eliminar_traspaso") == t_id and not es_solo_lectura:
                cw.warning(f"¿Seguro que quieres eliminar el traspaso #{t_id}?")
                ctb1, ctb2 = cw.columns(2)
                if ctb1.button("Sí, eliminar", key=f"btn_dl_trasp_ok_{t_id}", use_container_width=True):
                    ejecutar_turso_http("DELETE FROM traspasos_internos WHERE id=?", (t_id,))
                    registrar_auditoria(quien_opera, "ELIMINAR TRASPASO", f"Eliminado traspaso #{t_id} ({t_imp:.2f} €)")
                    st.session_state.pop("confirmar_eliminar_traspaso", None)
                    if st.session_state.get("traspaso_en_edicion") == t_id:
                        st.session_state.pop("traspaso_en_edicion", None)
                    datos_actualizados()
                    aviso_ok(f"✅ Traspaso #{t_id} eliminado.")
                    st.rerun()
                if ctb2.button("Cancelar", key=f"btn_dl_trasp_no_{t_id}", use_container_width=True):
                    st.session_state.pop("confirmar_eliminar_traspaso", None); st.rerun()
            if _editando_este_t and not es_solo_lectura:
                dibujar_formulario_edicion_traspaso(row)

conn = conectar_bd()
# Las columnas nuevas solo se comprueban la primera vez de la sesión,
# no en cada recarga (eran 5 consultas por toque).
if "columnas_comprobadas" not in st.session_state:
    for _col_nueva in ("observaciones TEXT DEFAULT ''", "importe_liquidado REAL", "fecha_primer_pago TEXT DEFAULT ''", "fecha_segundo_pago TEXT DEFAULT ''", "pagos_fraccionados TEXT DEFAULT ''"):
        try:
            ejecutar_turso_http(f"ALTER TABLE contabilidad ADD COLUMN {_col_nueva}")
        except Exception:
            pass  # Ya existe: no se toca ningún dato.
    st.session_state["columnas_comprobadas"] = True
df_global = leer_tabla_turso("SELECT id, fecha as 'Fecha', tipo as 'Tipo', origen_destino as 'Cuenta', partida as 'Partida', COALESCE(proveedor, '') as 'Proveedor', COALESCE(num_factura, '') as 'Nº Factura', concepto as 'Concepto', COALESCE(observaciones, '') as 'Observaciones', forma_pago as 'Forma Pago', importe as 'Importe (€)', comprobante as 'Comprobante', CAST(COALESCE(pendiente, 0) AS INTEGER) as 'Pendiente', COALESCE(importe_liquidado, -1) as '_liquidado_guardado', COALESCE(fecha_primer_pago, '') as 'Fecha 1er pago', COALESCE(fecha_segundo_pago, '') as 'Fecha 2º pago', COALESCE(pagos_fraccionados, '') as '_pagos_guardados' FROM contabilidad WHERE CAST(COALESCE(eliminado, 0) AS INTEGER) = 0 ORDER BY id DESC")
ALIAS_PARTIDAS_ANTIGUAS = {
    "LH1 - Mantenimiento y Suministros": "QH9 - Otros suministros y conservación",
    "AH1 - Cultos y Función Principal": "TH2 - Actividades de evangelización: catequesis y cultos",
    "BH1 - Caridad y Obra Social": "TH3 - Actividades asistenciales sociales (Bolsa de Caridad)",
    "EH1 - Donativos y Limosnas": "EH2 - Otros donativos sin finalidad específica",
    "IH2 - Ambigú / Convivencias": "IH2 - Otros ingresos de actividades económicas",
}
if not df_global.empty:
    df_global['Partida'] = df_global['Partida'].replace(ALIAS_PARTIDAS_ANTIGUAS)
    for _col_num in ('id', 'Importe (€)', 'Pendiente'):
        if _col_num in df_global.columns:
            df_global[_col_num] = pd.to_numeric(df_global[_col_num], errors='coerce').fillna(0)
    if 'Pendiente' in df_global.columns:
        df_global['Pendiente'] = df_global['Pendiente'].astype(int)
    if 'id' in df_global.columns:
        df_global['id'] = df_global['id'].astype(int)
# Un solo asiento por parcial: Importe = total, Liquidado = pagado/cobrado
# (lo único que mueve saldos) y Falta = lo pendiente. Los asientos antiguos
# sin importe_liquidado se interpretan como antes, sin tocar sus datos.
if 'Liquidado (€)' not in df_global.columns:
    _liq_falta = [liquidado_y_falta_fila(r) for _, r in df_global.iterrows()] if not df_global.empty else []
    df_global['Liquidado (€)'] = [x[0] for x in _liq_falta]
    df_global['Falta (€)'] = [x[1] for x in _liq_falta]
if '_liquidado_guardado' in df_global.columns:
    df_global = df_global.drop(columns=['_liquidado_guardado'])
cursor = conn.cursor(); cursor.execute("SELECT caja_inicio, banco_inicio FROM saldos_iniciales WHERE id = 1"); s_ini = cursor.fetchone()
if s_ini:
    caja_ini, banco_ini = s_ini
else:
    caja_ini, banco_ini = 0.0, 0.0

# --- REGENERACIÓN COMPLETA Y REPARADA DE SALDOS REALES ---
if "usr_activo" not in st.session_state: 
    st.session_state.usr_activo = quien_opera

# Leemos los traspasos de fondos directamente desde la nube
df_traspasos_todos = leer_tabla_turso("SELECT id, fecha, origen, destino, importe, concepto FROM traspasos_internos")
df_traspasos_calc = df_traspasos_todos
if df_traspasos_calc.empty:
    df_traspasos_calc = pd.DataFrame(columns=['origen', 'destino', 'importe'])

# Saldos: solo cuenta lo liquidado de cada asiento. En un parcial de un solo
# asiento eso es lo pagado/cobrado; lo que falta no mueve caja ni banco.
if df_global.empty:
    ing_caja, gas_caja = 0.0, 0.0
    ing_banco, gas_banco = 0.0, 0.0
else:
    ing_caja = df_global.loc[(df_global['Cuenta'] == 'Caja') & (df_global['Tipo'] == 'Ingreso'), 'Liquidado (€)'].sum()
    gas_caja = df_global.loc[(df_global['Cuenta'] == 'Caja') & (df_global['Tipo'] == 'Gasto'), 'Liquidado (€)'].sum()
    ing_banco = df_global.loc[(df_global['Cuenta'] == 'Banco') & (df_global['Tipo'] == 'Ingreso'), 'Liquidado (€)'].sum()
    gas_banco = df_global.loc[(df_global['Cuenta'] == 'Banco') & (df_global['Tipo'] == 'Gasto'), 'Liquidado (€)'].sum()

# Calculamos los traspasos internos realizados entre bolsillos
tr_in_c = df_traspasos_calc.loc[df_traspasos_calc['destino'] == 'Caja', 'importe'].sum()
tr_out_c = df_traspasos_calc.loc[df_traspasos_calc['origen'] == 'Caja', 'importe'].sum()

tr_in_b = df_traspasos_calc.loc[df_traspasos_calc['destino'] == 'Banco', 'importe'].sum()
tr_out_b = df_traspasos_calc.loc[df_traspasos_calc['origen'] == 'Banco', 'importe'].sum()

# Consolidación final de los tres marcadores de la cabecera
s_caja = caja_ini + ing_caja - gas_caja + tr_in_c - tr_out_c
s_banco = banco_ini + ing_banco - gas_banco + tr_in_b - tr_out_b
# Totales pendientes: lo que falta de cada asiento (parcial de un solo asiento,
# operación pendiente entera o resto antiguo), para la cabecera.
_pend_cobro = float(df_global.loc[df_global["Tipo"] == "Ingreso", "Falta (€)"].sum()) if not df_global.empty else 0.0
_pend_pago = float(df_global.loc[df_global["Tipo"] == "Gasto", "Falta (€)"].sum()) if not df_global.empty else 0.0
# Restos antiguos sin su apunte: cuentan en cabecera igual, para que un
# asiento como el #36 no deje el pendiente a 0,00 € hasta dejarlo en uno solo.
_restos_sin_apunte = restos_parciales_sin_apunte(df_global)
for _resto_sa in _restos_sin_apunte:
    if _resto_sa["tipo"] == "Ingreso":
        _pend_cobro = round(_pend_cobro + _resto_sa["falta"], 2)
    elif _resto_sa["tipo"] == "Gasto":
        _pend_pago = round(_pend_pago + _resto_sa["falta"], 2)
# --- FIN DEL REEMPLAZO DE LA CABECERA ---
# --- REPARACIÓN DE CABECERA, MODO MÓVIL AUTOMÁTICO Y SALDOS ---
if "usr_activo" not in st.session_state: 
    st.session_state.usr_activo = "Mayordomo"

# 1. Dibujamos el Escudo y el Título de la Hermandad
with st.container(key="cabecera_hermandad"):
    _hc1, _hc2, _hc3 = st.columns([1.25, 4.05, 1.3])
    with _hc1:
        st.markdown(
            "<div class='escudo-cabecera'>"
            f"<img src='data:image/webp;base64,{ESCUDO_BLANCO_B64}' alt='Escudo de la hermandad'></div>",
            unsafe_allow_html=True,
        )
    with _hc2:
        st.markdown(
            "<div class='titulo-hermandad'>Hermandad de Nuestra Señora<br>de los Desamparados</div>"
            "<div class='subtitulo-hermandad'>Parque Alcosa · Sevilla — Área de Mayordomía</div>",
            unsafe_allow_html=True,
        )
    with _hc3:
        if st.button("🔄 Refrescar", use_container_width=True, key="btn_refrescar_datos", help="Actualiza los datos de la pantalla sin salir ni volver a meter la contraseña."):
            # Refresco dentro de la misma sesión: se vacía la caché de datos
            # (y los PDF/fotos ya preparados, para regenerarlos con lo último)
            # y se recarga la pantalla. La sesión iniciada no se toca, así que
            # no hay que volver a meter la contraseña. Lo escrito en un
            # formulario sin guardar se mantiene en la sesión salvo la foto
            # elegida en un selector de archivo, que Streamlit no conserva.
            datos_actualizados()
            aviso_ok("🔄 Datos actualizados. Sigues dentro, sin volver a meter la contraseña.")
            st.rerun()
        st.caption("Actualiza los datos sin salir.")
        if st.button("Cerrar sesión", use_container_width=True, key="btn_cerrar_sesion"):
            st.session_state.autenticado = False
            st.session_state.rol_usuario = ""
            st.session_state.solo_lectura = True
            st.rerun()
        st.caption(quien_opera)

if st.session_state.get("mensaje_ok"):
    st.success(st.session_state.pop("mensaje_ok"))

# 2. DETECTOR DE MÓVIL (Fuerza la vista simplificada de forma automática)
_ua = st.context.headers.get("User-Agent", "").lower() if hasattr(st, "context") else ""
_es_movil = any(k in _ua for k in ("android", "iphone", "ipad", "mobile"))
modo_movil = st.toggle("📱 Activar Vista Móvil Simplificada (Registro Rápido)", value=_es_movil)

# 3. Si es móvil, se muestra la vista móvil simplificada y se detiene aquí la carga
if modo_movil:
    st.markdown(_tarjetas_saldos_html(s_caja, s_banco, _pend_cobro, _pend_pago, mostrar=True), unsafe_allow_html=True)
    _df_pend_movil = df_global[df_global["Falta (€)"] > 0] if not df_global.empty else df_global.iloc[0:0]
    if not _df_pend_movil.empty or _restos_sin_apunte:
        with st.expander(f"⏳ Pendientes de pago/cobro ({len(_df_pend_movil) + len(_restos_sin_apunte)}): pulsa aquí para añadir pagos", expanded=bool(_restos_sin_apunte)):
            st.caption("Cada fraccionado es un solo asiento con su lista de pagos y lo que falta: no lo metas de nuevo. Cada vez que pagues o cobres una parte, escribe el importe y la fecha y pulsa «➕ Añadir pago/cobro a este asiento» (vale para el 2º, el 3º y los que hagan falta); solo ese importe mueve el saldo. Cuando completes el total quedará liquidado con todos los pagos y sus fechas, sin crear otro asiento.")
            if not _df_pend_movil.empty:
                dibujar_tabla_movimientos(_df_pend_movil, prefijo="movil_pend")
            dibujar_restos_sin_apunte(_restos_sin_apunte, prefijo="movil")
    st.markdown("---")
    st.markdown("#### ⚡ Apunte Rápido desde Móvil")
    m_tipo = st.radio("Operación:", ["Gasto", "Ingreso"], horizontal=True, key="m_tipo")
    m_cuenta = st.radio("Cuenta:", ["Caja", "Banco"], horizontal=True, key="m_cuenta")
    m_partida = st.selectbox("Concepto / Partida:", obtener_partidas_una_vez(m_tipo), key="m_part")
    m_pago = st.selectbox("Forma de Pago:", ["Efectivo", "Tarjeta / TPV Físico"] if m_cuenta == "Caja" else ["Transferencia Bancaria", "Domiciliación Bancaria", "Cargo / Comisión Bancaria"], key="m_pago")
    m_proveedor = st.text_input("Proveedor / Hermano (Opcional):", placeholder="Ej: Cerería Bellido / Manuel García", key="m_prov")
    m_factura = st.text_input("Nº Ticket / Factura (Opcional):", placeholder="Ej: F-2026/104", key="m_fac")
    m_concepto = st.text_input("Detalle (¿Qué o quién?):", placeholder="Ej: Compra de cera / Limosna", key="m_con")
    m_observaciones = st.text_area("Observaciones (opcional):", placeholder="Algo más que dejar claro...", key="m_obs")
    m_es_detalle = st.checkbox("🧮 Más detalle: cantidad × precio por unidad", value=False, key="m_detalle")
    m_cantidad = m_precio = 0.0
    if m_es_detalle:
        m_cantidad = st.number_input("Cantidad:", value=0.0, step=1.0, format="%.2f", key="m_cantidad")
        m_precio = st.number_input("Precio por unidad (€):", value=0.0, step=0.5, format="%.2f", key="m_precio")
        st.caption(f"Total calculado: **{fmt_eur(total_cantidad(m_cantidad, m_precio))}**")
    m_es_parcial = st.checkbox("💶 Pago/cobro parcial (queda un resto pendiente)", value=False, key="m_parcial")
    if m_es_parcial:
        m_importe = total_cantidad(m_cantidad, m_precio) if m_es_detalle else st.number_input("Importe TOTAL (€):", value=0.0, step=1.0, format="%.2f", key="m_imp")
        m_liquidado = st.number_input("Pagado/cobrado ahora (€):", value=0.0, step=1.0, format="%.2f", key="m_liquidado")
        _m_desglose = desglose_parcial(m_importe, m_liquidado)
        if _m_desglose:
            st.caption(f"⏳ Quedará pendiente: **{fmt_eur(_m_desglose[2])}**, en este mismo asiento (solo lo pagado/cobrado mueve el saldo).")
        else:
            st.caption("⚠️ Lo pagado/cobrado no puede superar el total.")
    else:
        m_importe = total_cantidad(m_cantidad, m_precio) if m_es_detalle else st.number_input("Importe (€):", value=0.0, step=1.0, format="%.2f", key="m_imp")
        m_liquidado = m_importe
    m_foto = st.file_uploader("📸 Hacer Foto al Ticket / Recibo:", type=["png", "jpg", "jpeg", "pdf"], key="m_foto", disabled=es_solo_lectura)

    bloqueo_movil = comprobar_bloqueo_una_vez(st.session_state.get("usr_activo", "Usuario"))
    if bloqueo_movil:
        st.warning(bloqueo_movil)
        st.button("🔒 GUARDADO DESACTIVADO POR CONCURRENCIA", disabled=True, use_container_width=True)
    else:
        if st.button("✅ GUARDAR APUNTE AHORA", use_container_width=True, disabled=es_solo_lectura, key="m_btn_save"):
            _m_desglose = desglose_parcial(m_importe, m_liquidado) if m_es_parcial else None
            if m_es_detalle and not total_cantidad(m_cantidad, m_precio):
                st.error("Revisa la cantidad y el precio por unidad: deben ser mayores que cero. No se ha guardado nada.")
            elif not importe_valido(m_importe):
                st.error("El importe debe ser mayor que cero. No se ha guardado nada.")
            elif m_es_parcial and not _m_desglose:
                st.error("Revisa el parcial: lo pagado/cobrado debe estar entre 0 y el importe total. No se ha guardado nada.")
            elif not m_concepto.strip():
                st.error("Escribe un detalle antes de guardar.")
            else:
                registrar_presencia_usuario(st.session_state.get("usr_activo", "Usuario"), "Vista Móvil")
                n_arc = ""
                if m_foto is not None:
                    n_arc = nombre_archivo_seguro(m_foto.name)
                    guardar_archivo_nube(n_arc, m_foto.getbuffer())
                conn = conectar_bd(); cur = conn.cursor()
                _fecha_m = ahora_madrid().strftime("%Y-%m-%d %H:%M")
                _obs_base_m = (m_observaciones.strip() + " " if m_observaciones.strip() else "") + (nota_cantidad(m_cantidad, m_precio) + " " if m_es_detalle else "")
                if m_es_parcial:
                    _total_m, _liq_m, _pen_m = _m_desglose
                    _f1_m = _fecha_m[:10] if _liq_m > 0 else ""
                    _pagos_m = [{"importe": _liq_m, "fecha": _f1_m}] if _liq_m > 0 else []
                    _obs_m = _obs_base_m + (nota_parcial(m_tipo, _total_m, _liq_m, _pen_m, _f1_m, pagos=_pagos_m) if _pen_m > 0 else nota_parcial_liquidado(m_tipo, _total_m, _liq_m, _pen_m, _f1_m, "", pagos=_pagos_m))
                    # UN solo asiento: importe total, lo liquidado aparte y
                    # pendiente solo si falta algo. No se crea asiento-resto.
                    cur.execute("INSERT INTO contabilidad (fecha, tipo, origen_destino, partida, proveedor, num_factura, concepto, observaciones, forma_pago, importe, comprobante, eliminado, pendiente, importe_liquidado, fecha_primer_pago, fecha_segundo_pago, pagos_fraccionados) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, 0, ?, ?, ?, '', ?)", (_fecha_m, m_tipo, m_cuenta, m_partida, m_proveedor.strip(), m_factura.strip(), m_concepto.strip(), _obs_m, m_pago, _total_m, n_arc, 1 if _pen_m > 0 else 0, _liq_m, _f1_m, serializar_pagos(_pagos_m)))
                    registrar_auditoria(quien_opera, "NUEVO ASIENTO MÓVIL PARCIAL", f"{m_tipo} total {_total_m:.2f} € en {m_cuenta}: liquidado {_liq_m:.2f} €, pendiente {_pen_m:.2f} €, en un solo asiento ({m_partida} - {m_concepto.strip()[:40]})")
                else:
                    cur.execute("INSERT INTO contabilidad (fecha, tipo, origen_destino, partida, proveedor, num_factura, concepto, observaciones, forma_pago, importe, comprobante, eliminado, pendiente, importe_liquidado) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, 0, 0, ?)", (_fecha_m, m_tipo, m_cuenta, m_partida, m_proveedor.strip(), m_factura.strip(), m_concepto.strip(), _obs_base_m.strip(), m_pago, m_importe, n_arc, round(float(m_importe), 2)))
                    registrar_auditoria(quien_opera, "NUEVO ASIENTO MÓVIL", f"{m_tipo} de {float(m_importe):.2f} € en {m_cuenta} ({m_partida} - {m_concepto.strip()[:40]})")
                conn.commit(); conn.sync()
                for _k in ("m_prov", "m_fac", "m_con", "m_obs", "m_imp", "m_liquidado", "m_parcial", "m_detalle", "m_cantidad", "m_precio", "m_foto"):
                    st.session_state.pop(_k, None)
                datos_actualizados()
                aviso_ok("✅ Asiento parcial registrado en un solo asiento: lo liquidado mueve el saldo y lo que falta queda pendiente en el mismo asiento." if m_es_parcial else "✅ Apunte registrado correctamente."); st.rerun()
    st.markdown("---")
    with st.expander("🍻 Cierre rápido de La Taskilla Sixtina", expanded=False):
        _tm_acto = st.text_input("Acto / fecha del cierre:", value="Taskilla Sixtina", key="tm_acto")
        _tm_ef = st.number_input("Efectivo contado en caja (€):", min_value=0.0, step=1.0, format="%.2f", key="tm_ef")
        _tm_tpv = st.number_input("Cobros tarjeta / Bizum (€):", min_value=0.0, step=1.0, format="%.2f", key="tm_tpv")
        _tm_gas = st.number_input("Gastos pagados de caja (€):", min_value=0.0, step=1.0, format="%.2f", key="tm_gas")
        if st.button("✅ ASENTAR CIERRE TASKILLA", use_container_width=True, disabled=es_solo_lectura, key="taskilla_movil"):
            _conn = conectar_bd(); _cur = _conn.cursor(); _fecha = ahora_madrid().strftime("%Y-%m-%d %H:%M")
            if _tm_ef > 0:
                _cur.execute("INSERT INTO contabilidad (fecha, tipo, origen_destino, partida, proveedor, num_factura, concepto, forma_pago, importe, comprobante, eliminado, pendiente) VALUES (?, 'Ingreso', 'Caja', 'IH2 - Otros ingresos de actividades económicas', '', '', ?, 'Efectivo', ?, '', 0, 0)", (_fecha, f"Cierre Taskilla {_tm_acto}", _tm_ef))
            if _tm_tpv > 0:
                _cur.execute("INSERT INTO contabilidad (fecha, tipo, origen_destino, partida, proveedor, num_factura, concepto, forma_pago, importe, comprobante, eliminado, pendiente) VALUES (?, 'Ingreso', 'Banco', 'IH2 - Otros ingresos de actividades económicas', '', '', ?, 'Tarjeta / TPV', ?, '', 0, 0)", (_fecha, f"Cierre Taskilla {_tm_acto} (tarjeta/Bizum)", _tm_tpv))
            if _tm_gas > 0:
                _cur.execute("INSERT INTO contabilidad (fecha, tipo, origen_destino, partida, proveedor, num_factura, concepto, forma_pago, importe, comprobante, eliminado, pendiente) VALUES (?, 'Gasto', 'Caja', 'QH9 - Otros suministros y conservación', '', '', ?, 'Efectivo', ?, '', 0, 0)", (_fecha, f"Gastos Taskilla {_tm_acto}", _tm_gas))
            _conn.commit(); _conn.sync(); registrar_auditoria(quien_opera, "CIERRE TASKILLA MÓVIL", f"{_tm_acto}: efectivo {_tm_ef:.2f} €, tarjeta {_tm_tpv:.2f} €, gastos {_tm_gas:.2f} €")
            datos_actualizados(); aviso_ok("✅ Cierre de La Taskilla asentado."); st.rerun()
    st.markdown("##### 🕒 Últimos 5 movimientos")
    if not df_global.empty:
        for _, r_m in df_global.head(5).iterrows():
            col_ic = "🟢" if r_m.get('Tipo') == 'Ingreso' else "🔴"
            _falta_m = float(r_m.get('Falta (€)') or 0) if 'Falta (€)' in r_m else 0.0
            _nota_m = f" · ⏳ falta {fmt_eur(_falta_m)}" if _falta_m > 0 else ""
            st.markdown(f"{col_ic} **{fmt_eur(r_m.get('Importe (€)'))}**{_nota_m} — {html.escape(str(r_m.get('Partida')))} ({html.escape(str(r_m.get('Concepto')))}) <br/><small style='color:gray;'>{html.escape(_fecha_hora_es(r_m.get('Fecha')))} | {html.escape(str(r_m.get('Cuenta')))}</small>", unsafe_allow_html=True)
    st.stop()

es_solo_lectura = st.session_state.get("solo_lectura", True)
quien_opera = st.session_state.get("rol_usuario", "Junta")

if es_solo_lectura:
    st.info(f"👁️ **MODO SOLO LECTURA ({quien_opera})**: Puede consultar saldos, filtrar el Libro Diario y descargar informes oficiales en PDF o Excel. Las funciones de grabación y edición están deshabilitadas.")

# 4. Si es ordenador de escritorio, muestra las tarjetas normales y el identificador
mostrar_saldos = st.toggle("👁️ Mostrar saldos", value=False)
_oculto = "**** €"
st.markdown(_tarjetas_saldos_html(s_caja, s_banco, _pend_cobro, _pend_pago, mostrar=mostrar_saldos), unsafe_allow_html=True)
if st.session_state.get("mensaje_ok"):
    st.success(st.session_state.pop("mensaje_ok"))
    st.toast("Hecho correctamente", icon="✅")
if not es_solo_lectura:
    try:
        _ult_copia = str(_CONFIG_SISTEMA.get("ultima_copia_integral", ""))[:10]
        _dias_copia = (date.today() - date.fromisoformat(_ult_copia)).days if _ult_copia else 999
    except Exception:
        _ult_copia, _dias_copia = "", 999
    if _dias_copia >= 30:
        st.warning("🛡️ Hace más de 30 días de la última copia integral registrada. Descárgala en Configuración y Respaldos y guárdala fuera de la app.")
    else:
        st.caption(f"🛡️ Última copia integral registrada: {_fecha_es(_ult_copia)}")
st.caption(f"👤 Sesión iniciada como: **{quien_opera}** ({'Solo Lectura' if es_solo_lectura else 'Control Total Mayordomía'})")
st.markdown("---")
# --- FIN DE LA CABECERA ---

def procesar_panel_remesas(archivo_excel):
    """Importa una remesa bancaria validando todo antes de insertar."""
    try:
        df_r = pd.read_excel(archivo_excel).dropna(how="all")
    except Exception as e:
        st.error(f"No se pudo leer el Excel de la remesa: {e}")
        return
    columnas = {"Referencia", "Hermano", "Importe", "Vencimiento", "Estado"}
    if not columnas.issubset(df_r.columns):
        st.error("Faltan columnas obligatorias. La remesa debe tener: Referencia, Hermano, Importe, Vencimiento y Estado.")
        return
    st.dataframe(fmt_tabla_eur(df_r), use_container_width=True, hide_index=True)
    partida_remesa = st.selectbox("Partida para las cuotas de la remesa:", obtener_partidas_una_vez("Ingreso"), key="partida_remesa")
    referencias_existentes = set()
    if not df_global.empty and "Nº Factura" in df_global.columns:
        referencias_existentes = {str(x).strip() for x in df_global["Nº Factura"].dropna() if str(x).strip()}
    filas = []
    errores = []
    duplicadas = []
    vistas = set()
    for n_fila, (_, fila) in enumerate(df_r.iterrows(), 2):
        estado = str(fila.get("Estado", "")).strip().lower()
        if estado not in ("pagado", "cobrado", "abonado"):
            continue
        referencia = str(fila.get("Referencia", "")).strip()
        hermano = str(fila.get("Hermano", "")).strip()
        try:
            importe_r = float(str(fila.get("Importe", 0)).replace(",", "."))
            _venc = fila.get("Vencimiento")
            _venc_iso = _fecha_iso(_venc) or pd.to_datetime(_venc, dayfirst=True).strftime("%Y-%m-%d")
            fecha_r = f"{_venc_iso} 12:00"
        except Exception:
            errores.append(n_fila)
            continue
        if not referencia or not hermano or importe_r <= 0:
            errores.append(n_fila)
        elif referencia in referencias_existentes or referencia in vistas:
            duplicadas.append(referencia)
        else:
            vistas.add(referencia)
            filas.append((fecha_r, hermano, referencia, importe_r))
    if errores:
        st.error(f"No se importará nada. Revisa las filas del Excel: {errores}")
    if duplicadas:
        st.warning(f"Referencias ya registradas o repetidas, se omitirán: {', '.join(duplicadas)}")
    st.caption(f"Cuotas nuevas listas para importar: {len(filas)} · Total: {fmt_eur(sum(f[3] for f in filas))}. El IBAN no se guarda en la contabilidad.")
    if st.button("🏦 Importar cuotas pagadas de la remesa", use_container_width=True, disabled=es_solo_lectura or bool(errores) or not filas, key="btn_importar_remesa"):
        if comprobar_bloqueo_una_vez(quien_opera):
            st.warning("Otro usuario está operando en este momento. Espera unos segundos.")
            return
        registrar_presencia_usuario(quien_opera, "Importación Remesa")
        conn_r = conectar_bd(); cur_r = conn_r.cursor()
        for fecha_r, hermano, referencia, importe_r in filas:
            cur_r.execute(
                "INSERT INTO contabilidad (fecha, tipo, origen_destino, partida, proveedor, num_factura, concepto, forma_pago, importe, comprobante, eliminado, pendiente) VALUES (?, 'Ingreso', 'Banco', ?, ?, ?, ?, 'Domiciliación Bancaria', ?, '', 0, 0)",
                (fecha_r, partida_remesa, hermano, referencia, f"Cuota remesa {referencia}", importe_r),
            )
        conn_r.commit(); conn_r.sync()
        registrar_auditoria(quien_opera, "IMPORTACIÓN REMESA", f"Importadas {len(filas)} cuotas por {fmt_eur(sum(f[3] for f in filas))}")
        datos_actualizados()
        st.success(f"Remesa importada: {len(filas)} cuotas.")
        st.rerun()

# --- SELECTOR DE APARTADO (idea 4, aprobada por Pablo el 25/12/2026) ---
# Antes eran 4 pestañas y en cada recarga se preparaban las cuatro aunque
# solo se mirara una. Ahora son 4 botones grandes y solo se ejecuta y
# dibuja el apartado elegido; los otros tres no se cargan hasta tocarlos.
_APARTADOS = [
    ("registrar", "📝 Registrar Movimiento"),
    ("libro", "🔍 Libro Diario y Filtros"),
    ("presupuestos", "📊 Presupuestos y Cierre Anual"),
    ("configuracion", "⚙️ Configuración y Respaldos"),
]
if st.session_state.get("apartado_activo") not in {c for c, _ in _APARTADOS}:
    st.session_state["apartado_activo"] = "registrar"

def _cambiar_apartado(clave):
    st.session_state["apartado_activo"] = clave

st.markdown("<div style='font-family:Georgia,serif;font-size:19px;font-weight:700;color:#800020;margin:4px 0 8px 0'>Apartado <span style='font-family:sans-serif;font-size:14px;font-weight:400;color:#4B5563'>(toca uno; solo se prepara el que estás viendo)</span></div>", unsafe_allow_html=True)
# En ordenador, los 4 en una fila; en móvil, grandes de dos en dos.
_filas_ap = [_APARTADOS[:2], _APARTADOS[2:]] if _es_movil else [_APARTADOS]
for _fila_ap in _filas_ap:
    _cols_ap = st.columns(len(_fila_ap))
    for _col_ap, (_clave_ap, _nombre_ap) in zip(_cols_ap, _fila_ap):
        _es_activo = st.session_state["apartado_activo"] == _clave_ap
        _col_ap.button(
            _nombre_ap,
            key=f"apartado_btn_{_clave_ap}" + ("_activo" if _es_activo else ""),
            use_container_width=True,
            on_click=_cambiar_apartado,
            args=(_clave_ap,),
        )
apartado_activo = st.session_state["apartado_activo"]
st.markdown("---")

if apartado_activo == "registrar":
    st.markdown("#### 📝 Registrar Movimiento")
    _fv = st.session_state.get("form_registro_version", 0)

    c_r1, c_r2 = st.columns(2)
    with c_r1:
        tipo = st.radio("Tipo de Apunte:", ["Ingreso", "Gasto"], horizontal=True, key=f"reg_tipo_{_fv}")
        cuenta = st.radio("Destino / Origen del dinero:", ["Caja", "Banco"], horizontal=True, key=f"reg_cuenta_{_fv}")
        forma_pago = st.selectbox("Forma o Canal de Pago:", ["Efectivo", "Tarjeta / TPV Físico"] if cuenta == "Caja" else ["Tarjeta / TPV", "Transferencia Bancaria", "Domiciliación Bancaria", "Cargo / Comisión Bancaria"], key=f"reg_pago_{_fv}")
        partida = st.selectbox("Concepto General o Partida:", obtener_partidas_una_vez(tipo), key=f"reg_partida_{_fv}")
    with c_r2:
        if not df_global.empty:
            s_provs = df_global['Proveedor'].dropna().str.strip()
            s_provs = s_provs[s_provs != ""]
            conteo_p = s_provs.value_counts()
            provs_frecuentes = sorted(conteo_p[conteo_p >= 3].index.tolist())
            todos_provs = sorted(conteo_p.index.tolist())
        else:
            provs_frecuentes, todos_provs = [], []

        prov_frec = st.selectbox("Proveedor / Hermano frecuente (opcional):", options=[""] + provs_frecuentes, format_func=lambda x: "— Escribir nombre abajo o elegir frecuente —" if x == "" else x, key=f"reg_provfrec_{_fv}")
        prov_escrito = st.text_input("Nombre del Proveedor / Hermano:", value=prov_frec, placeholder="Ej: Cerería Bellido o Juan Pérez...", key=f"reg_prov_{_fv}")
        coincidencia = next((p for p in todos_provs if prov_escrito.strip() and p.lower().startswith(prov_escrito.strip().lower())), None)
        proveedor_nuevo = coincidencia if coincidencia else prov_escrito.strip()
        if coincidencia and coincidencia.lower() != prov_escrito.strip().lower():
            st.caption(f"✨ Completado con historial: **{coincidencia}**")
        concepto = st.text_input("Detalle específico:", placeholder="Ej: Compra de cirios para Altar de Cultos", key=f"reg_concepto_{_fv}")
        observaciones = st.text_area("Observaciones (opcional):", placeholder="Algo más específico que dejar claro...", key=f"reg_observaciones_{_fv}")
        es_detalle = st.checkbox("🧮 Más detalle: cantidad × precio por unidad", value=False, key=f"reg_detalle_{_fv}")
        cantidad_det = precio_det = 0.0
        if es_detalle:
            c_det1, c_det2 = st.columns(2)
            with c_det1:
                cantidad_det = st.number_input("Cantidad:", value=0.0, step=1.0, format="%.2f", key=f"reg_cantidad_{_fv}")
            with c_det2:
                precio_det = st.number_input("Precio por unidad (€):", value=0.0, step=0.5, format="%.2f", key=f"reg_precio_{_fv}")
            st.caption(f"Total calculado: **{fmt_eur(total_cantidad(cantidad_det, precio_det))}** (ese será el importe del apunte)")
        es_parcial = st.checkbox("💶 Pago/cobro parcial (queda un resto pendiente)", value=False, key=f"reg_parcial_{_fv}")
        c_sub1, c_sub2 = st.columns(2)
        with c_sub1:
            num_factura = st.text_input("Nº Ticket / Factura:", placeholder="Ej: FAC-2026/089", key=f"reg_factura_{_fv}")
        with c_sub2:
            if es_detalle:
                importe = total_cantidad(cantidad_det, precio_det)
                st.metric("Importe TOTAL calculado" if es_parcial else "Importe calculado", fmt_eur(importe))
            else:
                importe = st.number_input("Importe TOTAL (€):" if es_parcial else "Importe (€):", value=0.0, step=5.0, format="%.2f", key=f"reg_importe_{_fv}")
        if es_parcial:
            c_par1, c_par2 = st.columns(2)
            with c_par1:
                importe_liquidado = st.number_input("Pagado/cobrado ahora (€):", value=0.0, step=5.0, format="%.2f", key=f"reg_liquidado_{_fv}")
            _desglose = desglose_parcial(importe, importe_liquidado)
            with c_par2:
                if _desglose:
                    st.metric("⏳ Falta por pagar/cobrar", fmt_eur(_desglose[2]))
                else:
                    st.caption("⚠️ Lo pagado/cobrado debe estar entre 0 y el total.")
            st.caption("Se guarda en un solo asiento con el importe total y la fecha del primer pago: solo lo pagado/cobrado ahora mueve el saldo. Después puedes añadir el 2º, el 3º y los pagos que hagan falta en ese mismo asiento, cada uno con su importe y su fecha, hasta dejarlo liquidado sin crear otro.")
            es_pendiente = False
        else:
            importe_liquidado = importe
            es_pendiente = st.checkbox("⏳ Marcar como OPERACIÓN PENDIENTE (No altera el saldo todavía)", value=False, key=f"reg_pendiente_{_fv}")

    up_file = st.file_uploader("📷 Adjuntar foto del Ticket o Recibo (Opcional):", type=["png", "jpg", "jpeg", "pdf"], key=f"reg_file_{_fv}", disabled=es_solo_lectura)

    bloqueo_msg = comprobar_bloqueo_una_vez(quien_opera)
    if bloqueo_msg:
        st.warning(bloqueo_msg)
        st.button("🔒 GUARDADO DESACTIVADO TEMPORALMENTE", disabled=True, use_container_width=True)
    else:
        if st.button("Asentar Asiento Contable", use_container_width=True, disabled=es_solo_lectura):
            _desglose = desglose_parcial(importe, importe_liquidado) if es_parcial else None
            if es_detalle and not total_cantidad(cantidad_det, precio_det):
                st.error("Revisa la cantidad y el precio por unidad: deben ser mayores que cero. No se ha guardado nada.")
            elif not importe_valido(importe):
                st.error("El importe debe ser mayor que cero. No se ha guardado nada.")
            elif es_parcial and not _desglose:
                st.error("Revisa el parcial: lo pagado/cobrado debe estar entre 0 y el importe total. No se ha guardado nada.")
            elif not concepto.strip():
                st.error("Por favor, añada una descripción o detalle antes de guardar.")
            else:
                registrar_presencia_usuario(quien_opera, "Registro Manual")
                n_arc = ""
                if up_file is not None:
                    n_arc = nombre_archivo_seguro(up_file.name)
                    guardar_archivo_nube(n_arc, up_file.getbuffer())
                conn = conectar_bd(); cursor = conn.cursor()
                _fecha_reg = ahora_madrid().strftime("%Y-%m-%d %H:%M")
                _obs_base = (observaciones.strip() + " " if observaciones.strip() else "") + (nota_cantidad(cantidad_det, precio_det) + " " if es_detalle else "")
                if es_parcial:
                    _total, _liquidado, _pendiente_resto = _desglose
                    _f1_reg = _fecha_reg[:10] if _liquidado > 0 else ""
                    _pagos_reg = [{"importe": _liquidado, "fecha": _f1_reg}] if _liquidado > 0 else []
                    _obs_parcial = _obs_base + (nota_parcial(tipo, _total, _liquidado, _pendiente_resto, _f1_reg, pagos=_pagos_reg) if _pendiente_resto > 0 else nota_parcial_liquidado(tipo, _total, _liquidado, _pendiente_resto, _f1_reg, "", pagos=_pagos_reg))
                    # UN solo asiento: importe total, lo liquidado aparte y
                    # pendiente solo si falta algo. No se crea asiento-resto.
                    cursor.execute("INSERT INTO contabilidad (fecha, tipo, origen_destino, partida, proveedor, num_factura, concepto, observaciones, forma_pago, importe, comprobante, eliminado, pendiente, importe_liquidado, fecha_primer_pago, fecha_segundo_pago, pagos_fraccionados) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, 0, ?, ?, ?, '', ?)", (_fecha_reg, tipo, cuenta, partida, proveedor_nuevo.strip(), num_factura.strip(), concepto.strip(), _obs_parcial, forma_pago, _total, n_arc, 1 if _pendiente_resto > 0 else 0, _liquidado, _f1_reg, serializar_pagos(_pagos_reg)))
                    conn.commit(); conn.sync()
                    registrar_auditoria(quien_opera, "NUEVO ASIENTO PARCIAL", f"{tipo} total {_total:.2f} € en {cuenta}: liquidado {_liquidado:.2f} €, pendiente {_pendiente_resto:.2f} €, en un solo asiento ({partida} - {concepto[:40]})")
                    _mensaje_ok = f"✅ Asiento parcial grabado en un solo asiento: total {fmt_eur(_total)}, liquidado {fmt_eur(_liquidado)} y pendiente {fmt_eur(_pendiente_resto)}."
                else:
                    cursor.execute("INSERT INTO contabilidad (fecha, tipo, origen_destino, partida, proveedor, num_factura, concepto, observaciones, forma_pago, importe, comprobante, eliminado, pendiente, importe_liquidado) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, 0, ?, ?)", (_fecha_reg, tipo, cuenta, partida, proveedor_nuevo.strip(), num_factura.strip(), concepto.strip(), _obs_base.strip(), forma_pago, importe, n_arc, 1 if es_pendiente else 0, 0.0 if es_pendiente else round(float(importe), 2)))
                    conn.commit(); conn.sync()
                    registrar_auditoria(quien_opera, "NUEVO ASIENTO", f"{tipo} de {float(importe):.2f} € en {cuenta} ({partida} - {concepto[:40]})")
                    _mensaje_ok = "✅ Asiento grabado correctamente."
                st.session_state["form_registro_version"] = _fv + 1
                datos_actualizados()
                aviso_ok(_mensaje_ok); st.rerun()

    st.markdown("---")
    with st.expander("🍻 Cierre Rápido de Ambigú 'Taskilla Sixtina' (Asiento Automático del Día)", expanded=False):
        _tkv = st.session_state.get("form_taskilla_version", 0)
        st.caption("Introduce los totales del cuadro inferior de tu hoja de arqueo de la Taskilla Sixtina para asentarlos automáticamente en un clic.")
        ct1, ct2 = st.columns(2)
        with ct1:
            tsk_acto = st.text_input("Acto / Día de apertura:", placeholder="Ej: Cabildo General / Ensayo Costaleros", key=f"tsk_acto_{_tkv}")
            tsk_efectivo = st.number_input("Total cobrado en EFECTIVO (€):", min_value=0.0, step=5.0, format="%.2f", key=f"tsk_efec_{_tkv}")
            tsk_tarjeta = st.number_input("Total cobrado por TARJETA / TPV (€):", min_value=0.0, step=5.0, format="%.2f", key=f"tsk_tarj_{_tkv}")
        with ct2:
            p_ing_disp = obtener_partidas_una_vez("Ingreso")
            idx_tsk_i = next((i for i, p in enumerate(p_ing_disp) if p.startswith("IH2") or p.startswith("EH3")), 0)
            tsk_part_ing = st.selectbox("Partida oficial para Ingresos Ambigú:", p_ing_disp, index=idx_tsk_i, key=f"tsk_pi_{_tkv}")
            tsk_gastos = st.number_input("Gastos menores pagados de caja (€) (Hielo, pan...):", min_value=0.0, step=1.0, format="%.2f", key=f"tsk_gas_{_tkv}")
            p_gas_disp = obtener_partidas_una_vez("Gasto")
            idx_tsk_g = next((i for i, p in enumerate(p_gas_disp) if p.startswith("LH1") or p.startswith("SH")), 0)
            tsk_part_gas = st.selectbox("Partida oficial para Gastos Menores:", p_gas_disp, index=idx_tsk_g, key=f"tsk_pg_{_tkv}")
            
        tsk_foto = st.file_uploader("📸 Adjuntar foto de la Hoja de Arqueo rellena (Opcional):", type=["png", "jpg", "jpeg", "pdf"], key=f"tsk_foto_{_tkv}", disabled=es_solo_lectura)
        
        bloqueo_tsk = comprobar_bloqueo_una_vez(quien_opera)
        if bloqueo_tsk:
            st.warning(bloqueo_tsk)
            st.button("🔒 GUARDADO DESACTIVADO TEMPORALMENTE", disabled=True, use_container_width=True, key="tsk_lock")
        else:
            if st.button("✅ ASENTAR CIERRE DE TASKILLA SIXTINA AHORA", use_container_width=True, disabled=es_solo_lectura, key="btn_save_tsk"):
                if min(float(tsk_efectivo), float(tsk_tarjeta), float(tsk_gastos)) < 0:
                    st.error("Los importes no pueden ser negativos. No se ha guardado nada.")
                elif tsk_efectivo == 0 and tsk_tarjeta == 0 and tsk_gastos == 0:
                    st.error("Introduce al menos un importe en Efectivo, Tarjeta o Gastos menores.")
                else:
                    registrar_presencia_usuario(quien_opera, "Cierre Taskilla Sixtina")
                    f_ahora = ahora_madrid().strftime("%Y-%m-%d %H:%M")
                    desc_acto = tsk_acto.strip() if tsk_acto.strip() else ahora_madrid().strftime("%d/%m/%Y")
                    n_arc = ""
                    if tsk_foto is not None:
                        n_arc = nombre_archivo_seguro(tsk_foto.name)
                        guardar_archivo_nube(n_arc, tsk_foto.getbuffer())
                    
                    conn = conectar_bd(); cur = conn.cursor()
                    if tsk_efectivo > 0:
                        cur.execute("INSERT INTO contabilidad (fecha, tipo, origen_destino, partida, proveedor, num_factura, concepto, forma_pago, importe, comprobante, eliminado, pendiente) VALUES (?, 'Ingreso', 'Caja', ?, 'Ambigú Taskilla Sixtina', '', ?, 'Efectivo', ?, ?, 0, 0)", (f_ahora, tsk_part_ing, f"Recaudación Efectivo Taskilla Sixtina ({desc_acto})", tsk_efectivo, n_arc))
                    if tsk_tarjeta > 0:
                        cur.execute("INSERT INTO contabilidad (fecha, tipo, origen_destino, partida, proveedor, num_factura, concepto, forma_pago, importe, comprobante, eliminado, pendiente) VALUES (?, 'Ingreso', 'Banco', ?, 'Ambigú Taskilla Sixtina', '', ?, 'Tarjeta / TPV Físico', ?, ?, 0, 0)", (f_ahora, tsk_part_ing, f"Recaudación Tarjeta/TPV Taskilla Sixtina ({desc_acto})", tsk_tarjeta, n_arc))
                    if tsk_gastos > 0:
                        cur.execute("INSERT INTO contabilidad (fecha, tipo, origen_destino, partida, proveedor, num_factura, concepto, forma_pago, importe, comprobante, eliminado, pendiente) VALUES (?, 'Gasto', 'Caja', ?, 'Ambigú Taskilla Sixtina', '', ?, 'Efectivo', ?, ?, 0, 0)", (f_ahora, tsk_part_gas, f"Gastos menores barra Taskilla Sixtina ({desc_acto})", tsk_gastos, n_arc))
                    
                    conn.commit(); conn.sync()
                    registrar_auditoria(quien_opera, "CIERRE TASKILLA", f"Arqueo {desc_acto} (Efec: {float(tsk_efectivo):.2f} €, Tarj: {float(tsk_tarjeta):.2f} €, Gas: {float(tsk_gastos):.2f} €)")
                    st.session_state["form_taskilla_version"] = _tkv + 1
                    datos_actualizados()
                    aviso_ok("✅ Cierre de La Taskilla Sixtina asentado en caja y banco."); st.rerun()

    with st.expander("🏦 Importar Remesa de Cuotas desde Excel del Banco (.xlsx / .xls)", expanded=False):
        st.caption("Sube el archivo Excel exportado por tu banco para registrar automáticamente cada hermano junto con su cuota abonada en la cuenta Banco.")
        df_plantilla = pd.DataFrame([
            {"Referencia": "REM-2026-001", "Hermano": "Manuel García López", "IBAN": "ES0000000000000000000000", "Importe": 35.00, "Vencimiento": "05/11/2026", "Estado": "Pagado"}
        ])
        boton_archivo_preparado(
            "plantilla_remesa", "📥 Preparar Plantilla Excel de Ejemplo (.xlsx)",
            "⬇️ Descargar Plantilla Excel de Ejemplo (.xlsx)",
            lambda: generar_excel(df_plantilla), "Plantilla_Remesa_Ejemplo.xlsx",
            "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
        archivo_excel = st.file_uploader("Seleccionar archivo Excel de remesa bancaria:", type=["xlsx", "xls"], key="up_remesa_banco", disabled=es_solo_lectura)
        if archivo_excel is not None:
            procesar_panel_remesas(archivo_excel)

    st.markdown("---")
    with st.expander("🔄 Registrar Traspaso Interno de Fondos (Mover dinero de Caja a Banco o viceversa)", expanded=False):
        st.caption("Esta acción traspasa dinero real entre tus cuentas de tesorería, manteniendo los informes del Cabildo limpios de falsos ingresos o gastos.")
        _tv = st.session_state.get("form_traspaso_version", 0)
        t_origen = st.radio("Cuenta de ORIGEN (De dónde sale el dinero):", ["Caja", "Banco"], horizontal=True, key=f"t_ori_{_tv}")
        t_destino = "Banco" if t_origen == "Caja" else "Caja"
        st.markdown(f"➡️ **Cuenta de DESTINO (A dónde entra el dinero):** `{t_destino}`")
        t_importe = st.number_input("Cantidad a traspasar (€):", value=0.0, step=10.0, format="%.2f", key=f"t_imp_{_tv}")
        t_concepto = st.text_input("Motivo o nota del traspaso:", value="Traspaso interno de fondos para necesidades de caja", key=f"t_con_{_tv}")

        bloqueo_traspaso = comprobar_bloqueo_una_vez(quien_opera)
        if bloqueo_traspaso:
            st.warning(bloqueo_traspaso)
            st.button("🔒 TRASPASO DESACTIVADO TEMPORALMENTE", disabled=True, use_container_width=True)
        else:
            if st.button("Confirmar y Registrar Traspaso Interno", use_container_width=True, disabled=es_solo_lectura):
              if not importe_valido(t_importe) or not t_concepto.strip():
                st.error("El importe debe ser mayor que cero y el motivo no puede estar vacío.")
              else:
                registrar_presencia_usuario(quien_opera, "Traspaso de Fondos")
                conn = conectar_bd(); cur = conn.cursor()
                cur.execute("INSERT INTO traspasos_internos (fecha, origen, destino, importe, concepto) VALUES (?, ?, ?, ?, ?)", (ahora_madrid().strftime("%Y-%m-%d %H:%M"), t_origen, t_destino, t_importe, t_concepto.strip()))
                conn.commit(); conn.sync()
                registrar_auditoria(quien_opera, "NUEVO TRASPASO", f"{t_origen} → {t_destino}: {float(t_importe):.2f} € ({t_concepto.strip()[:60]})")
                st.session_state["form_traspaso_version"] = _tv + 1
                datos_actualizados()
                st.success("¡Traspaso interno asentado en las cuentas!"); st.rerun()
    st.markdown("---")
    with st.expander("📋 Importar Borrador de Mayordomía desde Excel (Pasar Hojas de Papel en Bloque)", expanded=False):
        st.caption("Descarga la plantilla, rellena en Excel los apuntes anotados a mano en Mayordomía y súbelos todos de golpe.")
        
        df_plantilla_borrador = pd.DataFrame([{
            "Fecha (DD/MM/AAAA)": ahora_madrid().strftime("%d/%m/%Y"),
            "Tipo (Ingreso/Gasto)": "Ingreso",
            "Cuenta (Caja/Banco)": "Caja",
            "Partida": "DH1 - Cuota de Hermanos",
            "Proveedor_Hermano": "Juan Pérez Gómez",
            "Num_Factura": "",
            "Detalle": "Cuota anual 2026",
            "Forma_Pago": "Efectivo",
            "Importe": 25.00
        }])
        def _generar_plantilla_borrador():
            buf_pb = io.BytesIO()
            with pd.ExcelWriter(buf_pb, engine="openpyxl") as writer:
                df_plantilla_borrador.to_excel(writer, index=False, sheet_name="Borrador_Mayordomia")
            return buf_pb.getvalue()
        boton_archivo_preparado(
            "plantilla_borrador", "📥 Preparar Plantilla Excel para Borrador de Mayordomía",
            "⬇️ Descargar Plantilla Excel para Borrador de Mayordomía",
            _generar_plantilla_borrador, "Plantilla_Borrador_Mayordomia.xlsx",
            "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")

        excel_borrador = st.file_uploader("Subir archivo Excel del borrador cumplimentado (.xlsx):", type=["xlsx"], key="up_excel_borrador", disabled=es_solo_lectura)
        if excel_borrador is not None:
            try:
                df_b = pd.read_excel(excel_borrador).dropna(how="all")
                st.dataframe(fmt_tabla_eur(df_b), use_container_width=True, hide_index=True)
                if st.button(f"🚀 Volcar {len(df_b)} apuntes del borrador a la Contabilidad", use_container_width=True, key="btn_volcar_borrador", disabled=es_solo_lectura):
                    if comprobar_bloqueo_una_vez(quien_opera):
                        st.warning("Otro usuario está operando en este momento. Espera unos segundos.")
                    else:
                        registrar_presencia_usuario(quien_opera, "Importación Borrador Excel")
                        # Validar todo antes de insertar la primera fila.
                        filas_validadas = []
                        errores_importacion = []
                        for n_fila, (_, fila) in enumerate(df_b.iterrows(), 2):
                            try:
                                imp_tmp = float(str(fila.get("Importe", 0)).replace(",", "."))
                                tipo_tmp = str(fila.get("Tipo (Ingreso/Gasto)", "")).strip().capitalize()
                                cuenta_tmp = str(fila.get("Cuenta (Caja/Banco)", "")).strip().capitalize()
                                partida_tmp = str(fila.get("Partida", "")).strip()
                                if imp_tmp <= 0 or tipo_tmp not in ("Ingreso", "Gasto") or cuenta_tmp not in ("Caja", "Banco") or partida_tmp not in obtener_partidas_una_vez(tipo_tmp):
                                    errores_importacion.append(n_fila)
                                else:
                                    filas_validadas.append(fila)
                            except Exception:
                                errores_importacion.append(n_fila)
                        if errores_importacion:
                            st.error(f"No se ha importado nada. Revisa las filas del Excel (importe, tipo, cuenta y partida vinculada a Palacio): {errores_importacion}")
                            st.stop()
                        existentes_borrador = set()
                        if not df_global.empty:
                            for _, _r in df_global.iterrows():
                                existentes_borrador.add((str(_r.get("Nº Factura", "")).strip(), str(_r.get("Concepto", "")).strip(), round(float(_r.get("Importe (€)", 0)), 2)))
                        filas_sin_duplicar = []
                        duplicadas_borrador = 0
                        for fila in filas_validadas:
                            clave_b = (str(fila.get("Num_Factura", "") if pd.notna(fila.get("Num_Factura")) else "").strip(), str(fila.get("Detalle", "") if pd.notna(fila.get("Detalle")) else "").strip(), round(float(str(fila.get("Importe", 0)).replace(",", ".")), 2))
                            if clave_b in existentes_borrador:
                                duplicadas_borrador += 1
                            else:
                                filas_sin_duplicar.append(fila)
                        if duplicadas_borrador:
                            st.warning(f"Se omitirán {duplicadas_borrador} apuntes ya registrados del borrador.")
                        filas_validadas = filas_sin_duplicar
                        if not filas_validadas:
                            st.info("No hay apuntes nuevos que importar del borrador.")
                            st.stop()
                        conn = conectar_bd(); cursor = conn.cursor()
                        insertados = 0
                        for fila in filas_validadas:
                            imp_val = float(str(fila.get("Importe", 0)).replace(",", "."))
                            if imp_val <= 0:
                                continue
                            _f_borr = fila.get("Fecha (DD/MM/AAAA)", fila.get("Fecha (AAAA-MM-DD)", ""))
                            f_str = (_fecha_iso(_f_borr) or ahora_madrid().strftime("%Y-%m-%d")) + " 12:00"
                            t_val = str(fila.get("Tipo (Ingreso/Gasto)", "Ingreso")).strip().capitalize()
                            c_val = str(fila.get("Cuenta (Caja/Banco)", "Caja")).strip().capitalize()
                            p_val = str(fila.get("Partida", "DH1 - Cuota de Hermanos")).strip()
                            pr_val = str(fila.get("Proveedor_Hermano", "") if pd.notna(fila.get("Proveedor_Hermano")) else "").strip()
                            nf_val = str(fila.get("Num_Factura", "") if pd.notna(fila.get("Num_Factura")) else "").strip()
                            dt_val = str(fila.get("Detalle", "") if pd.notna(fila.get("Detalle")) else "").strip() or p_val
                            fp_val = str(fila.get("Forma_Pago", "Efectivo")).strip()
                            cursor.execute(
                                "INSERT INTO contabilidad (fecha, tipo, origen_destino, partida, proveedor, num_factura, concepto, forma_pago, importe, comprobante, eliminado, pendiente) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, '', 0, 0)",
                                (f_str, t_val, c_val, p_val, pr_val, nf_val, dt_val, fp_val, imp_val)
                            )
                            insertados += 1
                        conn.commit(); conn.sync()
                        registrar_auditoria(quien_opera, "IMPORTACIÓN BORRADOR EXCEL", f"Importados {insertados} apuntes desde borrador Excel")
                        datos_actualizados()
                        st.success(f"¡{insertados} apuntes grabados correctamente!")
                        st.rerun()
            except Exception as e:
                st.error(f"Error al leer el Excel del borrador: {e}")

if apartado_activo == "libro":
    st.markdown("#### 🔍 Libro Diario y Filtros")
    _df_pendientes = df_global[df_global["Falta (€)"] > 0] if not df_global.empty else df_global.iloc[0:0]
    with st.expander(f"⏳ Pendientes de pago/cobro ({len(_df_pendientes) + len(_restos_sin_apunte)}): aquí se añaden los pagos de un fraccionado", expanded=not _df_pendientes.empty or bool(_restos_sin_apunte)):
        if _df_pendientes.empty and not _restos_sin_apunte:
            st.caption("No hay nada pendiente de pago ni de cobro.")
        else:
            st.caption("Cada fraccionado es un solo asiento con su lista de pagos y lo que falta: no lo metas de nuevo como movimiento. Mientras no esté liquidado sale solo aquí, en Pendientes, y no se repite en el listado de movimientos; cuando completes el total aparecerá en el listado ya liquidado, con todos los pagos y sus fechas, sin crear otro asiento. Cada vez que pagues o cobres una parte, escribe el importe y la fecha y pulsa «➕ Añadir pago/cobro a este asiento» (vale para el 2º, el 3º y los que hagan falta); solo ese importe mueve el saldo de caja/banco.")
            if not _df_pendientes.empty:
                dibujar_tabla_movimientos(_df_pendientes, prefijo="pendientes")
            dibujar_restos_sin_apunte(_restos_sin_apunte, prefijo="diario")
    f_texto = st.text_input("🔎 Buscar apunte:", placeholder="Ej: cerveza, cuota, factura, nombre...", key="f_texto")
    with st.expander("⚙️ Filtros avanzados", expanded=False):
        cf1, cf2, cf3 = st.columns(3)
        with cf1: f_cuenta = st.selectbox("Cuenta:", ["Todas", "Caja", "Banco"], key="f_cuenta"); f_tipo = st.selectbox("Tipo:", ["Todos", "Ingreso", "Gasto"], key="f_tipo")
        with cf2: f_pago = st.selectbox("Forma Pago:", ["Todas", "Efectivo", "Tarjeta / TPV Físico", "Domiciliación Bancaria", "Transferencia Bancaria", "Cargo / Comisión Bancaria"], key="f_pago")
        with cf3:
            try: r_fechas = st.date_input("Rango Fechas:", value=(date.today().replace(month=1, day=1), date.today()), key="f_fechas", format="DD/MM/YYYY")
            except: r_fechas = date.today()
        col_f1, col_f2 = st.columns(2)
        with col_f1:
            partidas_disponibles = sorted(list(df_global['Partida'].dropna().unique())) if not df_global.empty else []
            f_partidas = st.multiselect("Filtrar por Partidas / Conceptos específicos (vacío = todas):", partidas_disponibles, default=[], key="f_partidas")
        with col_f2:
            proveedores_disp = sorted([p for p in df_global['Proveedor'].dropna().unique() if str(p).strip() != ""]) if not df_global.empty else []
            f_proveedor = st.selectbox("Filtrar por Proveedor / Hermano:", ["Todos"] + proveedores_disp, key="f_proveedor")
        agrupar_conceptos = st.checkbox("📊 Agrupar informe por Conceptos / Partidas (con subtotales en PDF y hoja resumen en Excel)", value=False, key="f_agrupar")
        def _restablecer_filtros():
            st.session_state["f_texto"] = ""
            st.session_state["f_cuenta"] = "Todas"
            st.session_state["f_tipo"] = "Todos"
            st.session_state["f_pago"] = "Todas"
            st.session_state["f_fechas"] = (date.today().replace(month=1, day=1), date.today())
            st.session_state["f_partidas"] = []
            st.session_state["f_proveedor"] = "Todos"
            st.session_state["f_agrupar"] = False
        st.button("↩️ RESTABLECER FILTROS", on_click=_restablecer_filtros, use_container_width=True)

    df_f = df_global.copy()
    if f_cuenta != "Todas": df_f = df_f.loc[df_f['Cuenta'] == f_cuenta]
    if f_tipo != "Todos": df_f = df_f.loc[df_f['Tipo'] == f_tipo]
    if f_pago != "Todas": df_f = df_f.loc[df_f['Forma Pago'] == f_pago]
    if f_partidas: df_f = df_f.loc[df_f['Partida'].isin(f_partidas)]
    if f_proveedor != "Todos": df_f = df_f.loc[df_f['Proveedor'] == f_proveedor]
    if f_texto: df_f = df_f.loc[df_f['Concepto'].str.contains(f_texto, case=False) | df_f['Partida'].str.contains(f_texto, case=False) | df_f['Proveedor'].str.contains(f_texto, case=False) | df_f['Nº Factura'].str.contains(f_texto, case=False) | df_f['Observaciones'].str.contains(f_texto, case=False)]
    if isinstance(r_fechas, tuple) and len(r_fechas) == 2:
        f_ini_d, f_fin_d = r_fechas
        df_f = df_f.loc[(df_f['Fecha'] >= f_ini_d.strftime("%Y-%m-%d")) & (df_f['Fecha'] <= (f_fin_d.strftime("%Y-%m-%d") + " 23:59"))]

    if not df_f.empty:
        v_ing = df_f.loc[df_f['Tipo'] == 'Ingreso', 'Liquidado (€)'].sum(); v_gas = df_f.loc[df_f['Tipo'] == 'Gasto', 'Liquidado (€)'].sum()
        v_ing_pen = df_f.loc[df_f['Tipo'] == 'Ingreso', 'Falta (€)'].sum(); v_gas_pen = df_f.loc[df_f['Tipo'] == 'Gasto', 'Falta (€)'].sum()
        with st.container(border=True):
            ct1, ct2, ct3 = st.columns(3)
            ct1.markdown(f"**Suma Ingresos:** <font color='green'><b>{fmt_eur(v_ing) if mostrar_saldos else _oculto}</b></font>", unsafe_allow_html=True)
            _gas_txt = ("-" + fmt_eur(v_gas)) if mostrar_saldos else _oculto
            ct2.markdown(f"**Suma Gastos:** <font color='red'><b>{_gas_txt}</b></font>", unsafe_allow_html=True)
            ct3.markdown(f"**Rendimiento Neto liquidado:** <b>{fmt_eur((v_ing - v_gas)) if mostrar_saldos else _oculto}</b>", unsafe_allow_html=True)
            if v_ing_pen or v_gas_pen:
                st.caption(f"Lo que falta por cobrar/pagar no está incluido en los totales liquidados: ingresos {fmt_eur(v_ing_pen)} · gastos {fmt_eur(v_gas_pen)}")
        cb1, cb2 = st.columns(2)
        subtitulo_pdf = f"Filtro ({f_cuenta} | {f_tipo})" + (" - Agrupado por Conceptos" if agrupar_conceptos else "")
        # Firma de los filtros: si cambian, lo preparado antes no se ofrece.
        _firma_extracto = __import__("hashlib").sha1(repr((f_cuenta, f_tipo, f_pago, tuple(f_partidas), f_proveedor, f_texto, str(r_fechas), agrupar_conceptos, len(df_f), round(float(df_f['Liquidado (€)'].sum()), 2))).encode()).hexdigest()[:10]
        with cb1:
            boton_archivo_preparado(
                f"extracto_pdf_{_firma_extracto}", "👑 Preparar Extracto Horizontal en PDF",
                "⬇️ Imprimir Extracto Horizontal en PDF",
                lambda: generar_pdf_resumen(df_f, subtitulo_pdf, agrupar=agrupar_conceptos),
                "Extracto_Horizontal_Desamparados.pdf", "application/pdf")
        with cb2:
            boton_archivo_preparado(
                f"extracto_xlsx_{_firma_extracto}", "📊 Preparar Tabla a Excel (.xlsx)",
                "⬇️ Exportar Tabla a Excel (.xlsx)",
                lambda: generar_excel(df_f, agrupar=agrupar_conceptos),
                "Contabilidad_Desamparados.xlsx",
                "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
        # Solo para dibujar el listado: los fraccionados sin liquidar ya
        # están arriba en «Pendientes de pago/cobro» y no se repiten aquí.
        # df_f queda intacto, así que totales, filtros y Excel/PDF siguen
        # contando lo ya pagado/cobrado de esos asientos como hasta ahora.
        _es_frac_sin_liq = df_f.apply(es_fraccionado_sin_liquidar, axis=1)
        df_listado = df_f.loc[~_es_frac_sin_liq]
        _n_frac_ocultos = int(_es_frac_sin_liq.sum())
        _titulo_listado = f"📋 Desplegar / Ocultar Listado de Movimientos ({len(df_listado)} apuntes)"
        if _n_frac_ocultos:
            _titulo_listado += f" · {_n_frac_ocultos} fraccionado{'s' if _n_frac_ocultos != 1 else ''} sin liquidar en Pendientes"
        with st.expander(_titulo_listado, expanded=False):
            if _n_frac_ocultos:
                st.caption("Los fraccionados sin liquidar no salen en este listado para no duplicarlos: están arriba, en «⏳ Pendientes de pago/cobro», donde se les añaden los pagos. Cuando queden liquidados del todo aparecerán aquí. Los totales de arriba y el Excel/PDF no cambian: siguen contando lo ya pagado/cobrado de esos asientos.")
            if df_listado.empty:
                st.caption("No hay movimientos liquidados que coincidan con los filtros seleccionados.")
            else:
                dibujar_tabla_movimientos(df_listado)

    else:
        st.info("No hay movimientos que coincidan con los filtros seleccionados.")

    st.markdown("---")

    st.markdown("#### 🔄 Auditoría de Movimientos Internos de Tesorería")
    df_t_vista = df_traspasos_todos
    with st.expander(f"📋 Ver Historial de Traspasos Internos de Fondos ({len(df_t_vista)} movimientos registrados)", expanded=False):
        dibujar_tabla_traspasos(df_t_vista)
if apartado_activo == "presupuestos":
    st.markdown("#### 📊 Control Presupuestario del Ejercicio en Curso")
    df_pres = leer_tabla_turso("SELECT partida, importe_presupuestado FROM presupuestos")
    dict_pres = dict(zip(df_pres['partida'], df_pres['importe_presupuestado']))
    col_p1, col_p2 = st.columns((1, 2.3))
    with col_p1:
        st.markdown("**Asignar Presupuesto Anual**")
        p_tipo_sel = st.radio("Tipo de Partida:", ["Ingreso", "Gasto"], horizontal=True, key="pres_tipo")
        p_sel = st.selectbox("Seleccione Partida:", obtener_partidas_una_vez(p_tipo_sel), key="pres_part")
        val_actual_p = float(dict_pres.get(p_sel, 0.0))
        nuevo_pres = st.number_input("Presupuesto Asignado (€):", min_value=0.0, value=val_actual_p, step=50.0, format="%.2f")
        if st.button("💾 Fijar Presupuesto", use_container_width=True, disabled=es_solo_lectura):
            conn = conectar_bd(); cur = conn.cursor()
            cur.execute("INSERT OR REPLACE INTO presupuestos (partida, tipo, importe_presupuestado) VALUES (?, ?, ?)", (p_sel, p_tipo_sel, nuevo_pres))
            conn.commit(); conn.sync()
            registrar_auditoria(quien_opera, "PRESUPUESTO", f"{p_tipo_sel} {p_sel}: {float(nuevo_pres):.2f} €")
            datos_actualizados()
            st.success("Presupuesto actualizado."); st.rerun()
        st.markdown("---")
        st.markdown("**🔒 Cierre de Ejercicio Anual**")
        st.warning("Genera el Acta Oficial en PDF y Excel del año, limpia el libro diario y traspasa el saldo final como fondo inicial del nuevo curso.")
        anio_cierre = st.text_input("Nombre del Ejercicio a cerrar:", value=str(date.today().year))
        confirma_cierre = st.text_input("Escribe CERRAR para confirmar el cierre anual:", key="confirma_cierre_anual")
        st.caption("Antes de cerrar, descarga la copia integral desde Configuración y Respaldos y guárdala fuera de la app.")
        if st.button("⚠️ EJECUTAR CIERRE ANUAL", use_container_width=True, disabled=es_solo_lectura or confirma_cierre.strip().upper() != "CERRAR"):
            if not df_global.empty:
                _pdf_cierre = generar_pdf_cierre(df_global, anio_cierre, caja_ini, banco_ini, s_caja, s_banco)
                pdf_cierre_bytes = _pdf_cierre.getvalue() if hasattr(_pdf_cierre, "getvalue") else _pdf_cierre
                st.session_state["ultimo_pdf_cierre"] = pdf_cierre_bytes
                _excel_cierre = generar_excel(df_global)
                st.session_state["ultimo_excel_cierre"] = _excel_cierre.getvalue() if hasattr(_excel_cierre, "getvalue") else _excel_cierre
                st.session_state["ultimo_anio_cierre"] = anio_cierre
                conn = conectar_bd(); cur = conn.cursor()
                cur.execute("UPDATE saldos_iniciales SET caja_inicio=?, banco_inicio=? WHERE id=1", (s_caja, s_banco))
                cur.execute("DELETE FROM contabilidad")
                cur.execute("DELETE FROM archivos_nube")
                cur.execute("DELETE FROM traspasos_internos")
                conn.commit(); conn.sync()
                registrar_auditoria(quien_opera, "CIERRE ANUAL", f"Cerrado ejercicio {anio_cierre}; saldo traspasado caja {s_caja:.2f} €, banco {s_banco:.2f} €")
                datos_actualizados()
                st.rerun()
            else:
                st.error("No hay apuntes que cerrar.")
        if "ultimo_pdf_cierre" in st.session_state:
            st.success(f"✅ Ejercicio {st.session_state['ultimo_anio_cierre']} cerrado. Descarga tus actas:")
            st.download_button(label=f"🖨️ DESCARGAR ACTA DE CIERRE {st.session_state['ultimo_anio_cierre']} (PDF)", data=st.session_state["ultimo_pdf_cierre"], file_name=f"Acta_Cierre_{st.session_state['ultimo_anio_cierre']}.pdf", mime="application/pdf", use_container_width=True)
            st.download_button(label=f"📊 DESCARGAR LIBRO DIARIO {st.session_state['ultimo_anio_cierre']} (EXCEL)", data=st.session_state["ultimo_excel_cierre"], file_name=f"Cierre_{st.session_state['ultimo_anio_cierre']}.xlsx", mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", use_container_width=True)
    with col_p2:
        tablas_tot = dict()
        for tipo_comp in ["Ingreso", "Gasto"]:
            icono_t = "📈" if tipo_comp == "Ingreso" else "📉"
            datos_comp = list()
            tot_p, tot_e = 0.0, 0.0
            todas_partidas = obtener_partidas_una_vez(tipo_comp)
            for part in todas_partidas:
                cod_p = str(part).split(" - ")[0].strip()
                pres_directo = float(dict_pres.get(part, 0.0))
                ejec_directo = float(df_global.loc[(df_global['Tipo'] == tipo_comp) & (df_global['Partida'] == part), 'Liquidado (€)'].sum()) if not df_global.empty else 0.0
                tot_p += pres_directo
                tot_e += ejec_directo

                if len(cod_p) == 2 and cod_p.isalpha():
                    pres_v = sum(float(dict_pres.get(x, 0.0)) for x in todas_partidas if str(x).split(" - ")[0].strip().startswith(cod_p))
                    ejec_v = float(df_global.loc[(df_global['Tipo'] == tipo_comp) & (df_global['Partida'].str.startswith(cod_p)), 'Liquidado (€)'].sum()) if not df_global.empty else 0.0
                else:
                    pres_v = pres_directo
                    ejec_v = ejec_directo

                dif_v = (ejec_v - pres_v) if tipo_comp == "Ingreso" else (pres_v - ejec_v)
                _pct = (ejec_v / pres_v * 100) if pres_v else 0
                _estado = "⚪ Sin presupuesto" if not pres_v else ("🔴 Superado" if (tipo_comp == "Gasto" and _pct > 100) else ("🟠 Cerca del límite" if (tipo_comp == "Gasto" and _pct >= 85) else "🟢 En curso"))
                datos_comp.append({"Partida": part, "Presupuestado (€)": pres_v, "Ejecutado (€)": ejec_v, "Diferencia (€)": dif_v, "% Ejecutado": round(_pct, 1), "Estado": _estado})
            
            df_comp = pd.DataFrame(datos_comp)
            tot_d = (tot_e - tot_p) if tipo_comp == "Ingreso" else (tot_p - tot_e)
            df_tot = pd.concat([df_comp, pd.DataFrame([{"Partida": f"TOTAL {tipo_comp.upper()}S", "Presupuestado (€)": tot_p, "Ejecutado (€)": tot_e, "Diferencia (€)": tot_d, "% Ejecutado": round((tot_e / tot_p * 100) if tot_p else 0, 1), "Estado": ""}])], ignore_index=True)
            tablas_tot[tipo_comp] = df_tot

            with st.expander(f"{icono_t} Comparativa Presupuestado vs Ejecutado ({tipo_comp}s) — Total Ejecutado: {fmt_eur(tot_e)}", expanded=False):
                st.dataframe(fmt_tabla_eur(df_tot), use_container_width=True, hide_index=True)
                _part_ver = st.selectbox(f"🔎 Ver movimientos de una partida de {tipo_comp.lower()}s:", options=["— Elegir partida —"] + todas_partidas, key=f"ver_mov_{tipo_comp}")
                if _part_ver != "— Elegir partida —":
                    _cod_ver = str(_part_ver).split(" - ")[0].strip()
                    if df_global.empty:
                        _df_ver = df_global
                    elif len(_cod_ver) == 2 and _cod_ver.isalpha():
                        _df_ver = df_global.loc[(df_global['Tipo'] == tipo_comp) & (df_global['Partida'].str.startswith(_cod_ver))]
                    else:
                        _df_ver = df_global.loc[(df_global['Tipo'] == tipo_comp) & (df_global['Partida'] == _part_ver)]
                    if _df_ver.empty:
                        st.caption(f"Sin movimientos en {_part_ver} todavía.")
                    else:
                        _liq_ver = float(_df_ver['Liquidado (€)'].sum())
                        _pen_ver = float(_df_ver['Falta (€)'].sum())
                        _txt_liq = fmt_eur(_liq_ver) if mostrar_saldos else _oculto
                        _txt_pen = fmt_eur(_pen_ver) if mostrar_saldos else _oculto
                        st.markdown(f"**Movimientos de {_part_ver}:** {len(_df_ver)} apunte(s) · liquidado {_txt_liq}" + (f" · ⏳ pendiente {_txt_pen}" if _pen_ver else ""))
                        _cols_ver = [c for c in ["Fecha", "Cuenta", "Proveedor", "Nº Factura", "Concepto", "Observaciones", "Forma Pago", "Importe (€)", "Liquidado (€)", "Falta (€)"] if c in _df_ver.columns]
                        _tabla_ver = _df_ver[_cols_ver].copy()
                        _tabla_ver["Estado"] = ["⏳ Parcial" if falta_v > 0 and liq_v > 0 else ("⏳ Pendiente" if falta_v > 0 else "✅ Liquidado") for liq_v, falta_v in zip(_df_ver['Liquidado (€)'], _df_ver['Falta (€)'])]
                        if mostrar_saldos:
                            st.dataframe(fmt_tabla_eur(_tabla_ver), use_container_width=True, hide_index=True)
                        else:
                            for _col_oc in ("Importe (€)", "Liquidado (€)", "Falta (€)"):
                                if _col_oc in _tabla_ver.columns:
                                    _tabla_ver[_col_oc] = _oculto
                            st.dataframe(_tabla_ver, use_container_width=True, hide_index=True)
                c_pdf, c_ex, c_gr = st.columns((1, 1, 1.5))
                with c_pdf:
                    boton_archivo_preparado(
                        f"presupuesto_pdf_{tipo_comp}", f"📄 Preparar PDF {tipo_comp}s",
                        f"⬇️ PDF {tipo_comp}s",
                        lambda df_tot=df_tot, tipo_comp=tipo_comp: generar_pdf_presupuesto(df_tot, tipo_comp),
                        f"Presupuestos_{tipo_comp}s.pdf", "application/pdf")
                with c_ex:
                    boton_archivo_preparado(
                        f"presupuesto_xlsx_{tipo_comp}", f"📥 Preparar Excel {tipo_comp}s",
                        f"⬇️ Excel {tipo_comp}s",
                        lambda df_tot=df_tot: generar_excel(df_tot),
                        f"Presupuestos_{tipo_comp}s.xlsx",
                        "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
                with st.expander(f"📊 Ver Gráfico de {tipo_comp}s", expanded=False):
                    st.bar_chart(df_comp.set_index("Partida")[["Presupuestado (€)", "Ejecutado (€)"]])

        # Conclusión presupuestaria (punto 10): totales a día de hoy
        _hoy_txt = date.today().strftime("%d/%m/%Y")
        def _total_pres(_tipo, _col):
            _df = tablas_tot.get(_tipo)
            if _df is None or _df.empty:
                return 0.0
            _fila = _df[_df["Partida"] == f"TOTAL {_tipo.upper()}S"]
            return float(_fila.iloc[0][_col]) if not _fila.empty else 0.0
        _gas_pres, _gas_hoy = _total_pres("Gasto", "Presupuestado (€)"), _total_pres("Gasto", "Ejecutado (€)")
        _ing_pres, _ing_hoy = _total_pres("Ingreso", "Presupuestado (€)"), _total_pres("Ingreso", "Ejecutado (€)")
        _dif_gas = _gas_pres - _gas_hoy
        _dif_ing = _ing_hoy - _ing_pres
        _v = lambda x: fmt_eur(x) if mostrar_saldos else _oculto
        st.markdown(f"<div style='background:#800020;color:#FFFFFF;border-radius:8px;padding:10px 14px;margin:14px 0 10px 0;font-family:Georgia,serif;font-size:18px;font-weight:700'>📌 Conclusión presupuestaria a día de hoy ({_hoy_txt})</div>", unsafe_allow_html=True)
        _cg1, _cg2, _cg3 = st.columns(3)
        _cg1.metric("Gasto presupuestado", _v(_gas_pres))
        _cg2.metric(f"Gasto a día de hoy ({_hoy_txt})", _v(_gas_hoy))
        _cg3.metric("Diferencia gasto", _v(_dif_gas))
        _ci1, _ci2, _ci3 = st.columns(3)
        _ci1.metric("Ingreso presupuestado", _v(_ing_pres))
        _ci2.metric(f"Ingreso a día de hoy ({_hoy_txt})", _v(_ing_hoy))
        _ci3.metric("Diferencia ingreso", _v(_dif_ing))
        st.caption("Diferencia gasto = presupuestado − gastado (positivo: aún queda margen; negativo: gasto superado). Diferencia ingreso = ingresado − presupuestado (positivo: ya se ha superado lo previsto). Solo cuenta lo liquidado de cada asiento; lo que falta de un parcial no cuenta hasta pagarlo/cobrarlo.")

        boton_archivo_preparado(
            "informe_cabildo_pdf", "👑 Preparar INFORME PRESUPUESTARIO GLOBAL (CABILDO GENERAL - PDF)",
            "⬇️ IMPRIMIR INFORME PRESUPUESTARIO GLOBAL (CABILDO GENERAL - PDF)",
            lambda: generar_pdf_presupuesto_global(tablas_tot["Ingreso"], tablas_tot["Gasto"]),
            "Informe_Presupuestario_Global_Cabildo.pdf", "application/pdf")
        st.markdown("---")
        with st.expander("⛪ Impreso oficial de rendición de cuentas (Archidiócesis de Sevilla)", expanded=False):
            st.caption("Reproduce el impreso oficial de Administración General: resumen, desglose de gastos e ingresos, estado financiero a 31 de diciembre y Anexo I, con el logotipo de la Archidiócesis arriba a la derecha y sin escudo ni marca de agua de la hermandad. El Anexo I sale en blanco para rellenarlo a mano (subsidio del sacerdote, compra/venta de bienes patrimoniales y préstamos). Los datos de cabecera se toman de Configuración > Datos Legales y Canónicos.")
            # En pantalla solo las tablas; el Excel y los PDF del impreso
            # oficial se fabrican cuando se preparan para descargar.
            df_r3, df_d8 = generar_informe_arzobispado(df_global, dict_pres, solo_tablas=True)[:2]
            cp_arz1, cp_arz2, cp_arz3 = st.columns(3)
            with cp_arz1:
                boton_archivo_preparado(
                    "palacio_resumen_pdf", "📄 Preparar PDF Resumen (impreso oficial, pág. 1)",
                    "⬇️ PDF Resumen (impreso oficial, pág. 1)",
                    lambda: generar_informe_arzobispado(df_global, dict_pres)[3],
                    f"Palacio_Resumen_Cuentas_{date.today().year}.pdf", "application/pdf")
            with cp_arz2:
                boton_archivo_preparado(
                    "palacio_completo_pdf", "📑 Preparar PDF Impreso oficial completo (5 págs.)",
                    "⬇️ PDF Impreso oficial completo (5 págs.)",
                    lambda: generar_informe_arzobispado(df_global, dict_pres)[4],
                    f"Palacio_Rendicion_Cuentas_{date.today().year}.pdf", "application/pdf")
            with cp_arz3:
                boton_archivo_preparado(
                    "palacio_excel", "📊 Preparar Excel Oficial Palacio (Letras)",
                    "⬇️ Excel Oficial Palacio (Letras)",
                    lambda: generar_informe_arzobispado(df_global, dict_pres)[2],
                    f"Cuentas_Palacio_Arzobispal_Sevilla_{date.today().year}.xlsx",
                    "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
            st.markdown("**1. Resumen Oficial Agrupado por Grupos Principales (2 letras):**")
            st.dataframe(fmt_tabla_eur(df_r3), use_container_width=True, hide_index=True)
            st.markdown("**2. Desglose Específico por Subcuentas (2 letras + número):**")
            st.dataframe(fmt_tabla_eur(df_d8), use_container_width=True, hide_index=True)

if apartado_activo == "configuracion":
    st.markdown("#### ⚙️ Configuración y Respaldos")
    col_c1, col_c2 = st.columns(2)
    with col_c1:
        st.markdown("**💰 Fondos Iniciales de Apertura**")
        caja_inf = st.number_input("Dinero inicial en Caja Física (€):", min_value=0.0, value=float(caja_ini), step=50.0, format="%.2f")
        banco_inf = st.number_input("Dinero inicial en Cuenta Bancaria (€):", min_value=0.0, value=float(banco_ini), step=50.0, format="%.2f")
        if st.button("💾 Guardar Saldos Iniciales", use_container_width=True, disabled=es_solo_lectura):
            conn = conectar_bd(); cur = conn.cursor()
            cur.execute("UPDATE saldos_iniciales SET caja_inicio = ?, banco_inicio = ? WHERE id = 1", (caja_inf, banco_inf))
            conn.commit(); conn.sync()
            registrar_auditoria(quien_opera, "SALDOS INICIALES", f"Caja {float(caja_inf):.2f} €, banco {float(banco_inf):.2f} €")
            datos_actualizados()
            st.success("Saldos actualizados."); st.rerun()
        mostrar_panel_respaldos(df_global)
        st.markdown("---")
        with st.expander("🏛️ Datos Legales y Canónicos (Cabecera Oficial Arzobispado)", expanded=False):
            st.caption("Se imprimen automáticamente en el encabezado del Resumen de Cuentas para Palacio Arzobispal.")
            dict_leg = {k: v for k, v in _CONFIG_SISTEMA.items() if str(k).startswith("leg_")}
            l_cif = st.text_input("CIF de la Hermandad:", value=dict_leg.get("leg_cif", ""), placeholder="Ej: R4100000A")
            l_loc = st.text_input("Localidad:", value=dict_leg.get("leg_loc", "Sevilla"))
            l_par = st.text_input("Parroquia / Sede Canónica:", value=dict_leg.get("leg_par", ""))
            l_reg = st.text_input("Nº Inscripción Registro Entidades Religiosas:", value=dict_leg.get("leg_reg", ""))
            l_ley = st.selectbox("¿Acogida a Ley 49/2002 (Mecenazgo)?", ["NO", "SI"], index=1 if dict_leg.get("leg_ley") == "SI" else 0)
            if st.button("💾 Guardar Datos Canónicos", use_container_width=True, disabled=es_solo_lectura, key="btn_sv_leg"):
                conn = conectar_bd(); cur = conn.cursor()
                for k_l, v_l in [("leg_cif", l_cif.strip()), ("leg_loc", l_loc.strip()), ("leg_par", l_par.strip()), ("leg_reg", l_reg.strip()), ("leg_ley", l_ley)]:
                    cur.execute("INSERT OR REPLACE INTO config_sistema (clave, valor) VALUES (?, ?)", (k_l, v_l))
                conn.commit(); conn.sync()
                datos_actualizados()
                st.success("Datos canónicos guardados."); st.rerun()
    with col_c2:
        st.markdown("**🎨 Crear Nuevas Partidas / Conceptos**")
        with st.expander("⛪ Cargar Plan Oficial Archidiócesis de Sevilla (Letras AH - VH)", expanded=False):
            st.caption("Carga los grupos principales (2 letras) y todas las subcuentas oficiales exigidas por Palacio Arzobispal.")
            if st.button("📥 Cargar Catálogo Oficial Palacio (Letras)", use_container_width=True, disabled=es_solo_lectura, key="btn_plan_sevilla"):
                plan_palacio = [
                    # GASTOS (LH a VH)
                    ("Gasto", "LH - COMPRAS (para vender)"),
                    ("Gasto", "LH1 - Velones, velas, lamparillas, medallas, etc."),
                    ("Gasto", "LH2 - Publicaciones: folletos, libros, etc."),
                    ("Gasto", "LH3 - Otros (Compras)"),
                    ("Gasto", "MH - GASTOS DE PERSONAL"),
                    ("Gasto", "MH1 - Personal seglar habitual"),
                    ("Gasto", "MH2 - Seguridad Social del personal seglar"),
                    ("Gasto", "MH3 - Suplencias del personal seglar habitual"),
                    ("Gasto", "MH4 - Desplazamientos"),
                    ("Gasto", "MH5 - Cobranza"),
                    ("Gasto", "MH6 - Costaleros"),
                    ("Gasto", "NH - SUBSIDIO DEL SACERDOTE"),
                    ("Gasto", "NH1 - Subsidio del Sacerdote (Estipendio)"),
                    ("Gasto", "OH - GASTOS FINANCIEROS"),
                    ("Gasto", "OH1 - Intereses de préstamos recibidos"),
                    ("Gasto", "OH2 - Comisiones bancarias"),
                    ("Gasto", "OH3 - Otros gastos financieros"),
                    ("Gasto", "PH - IMPUESTOS Y TASAS"),
                    ("Gasto", "PH1 - De organismos estatales / autonómicos"),
                    ("Gasto", "PH2 - De organismos locales: Ayuntamiento, etc."),
                    ("Gasto", "PH3 - Otros impuestos o Tasas"),
                    ("Gasto", "QH - SUMINISTROS Y CONSERVACIÓN"),
                    ("Gasto", "QH1 - Agua, gas, electricidad"),
                    ("Gasto", "QH2 - Material de limpieza"),
                    ("Gasto", "QH3 - Reparaciones: obras en inmuebles y locales"),
                    ("Gasto", "QH4 - Asistencia técnica maquinaria: servicios y reparaciones"),
                    ("Gasto", "QH5 - Seguros: responsabilidad civil, multierriesgo, accidente y similares"),
                    ("Gasto", "QH6 - Cuotas alquiler de arrendamientos"),
                    ("Gasto", "QH7 - Portes mercancías"),
                    ("Gasto", "QH8 - Mantenimiento: Pasos, enseres..."),
                    ("Gasto", "QH9 - Otros suministros y conservación"),
                    ("Gasto", "RH - SALIDA DE LA COFRADÍA"),
                    ("Gasto", "RH1 - Cera"),
                    ("Gasto", "RH2 - Música"),
                    ("Gasto", "RH3 - Flores"),
                    ("Gasto", "RH4 - Otros gastos salida"),
                    ("Gasto", "RH5 - Salidas Extraordinarias de la Cofradía"),
                    ("Gasto", "SH - GASTOS DE FUNCIONAMIENTO"),
                    ("Gasto", "SH1 - Material de oficina: papelería, impresos oficiales, etc."),
                    ("Gasto", "SH2 - Correos y teléfono"),
                    ("Gasto", "SH3 - Atenciones a personas ajenas (no de caridad)"),
                    ("Gasto", "SH4 - Material de publicidad o propaganda"),
                    ("Gasto", "SH5 - Actos jurídicos: abogados, notarios, etc."),
                    ("Gasto", "TH - ACTIVIDADES PASTORALES Y ASISTENCIALES"),
                    ("Gasto", "TH1 - Material para culto: hostias, vino, cera, libros litúrgicos..."),
                    ("Gasto", "TH2 - Actividades de evangelización: catequesis y cultos"),
                    ("Gasto", "TH3 - Actividades asistenciales sociales (Bolsa de Caridad)"),
                    ("Gasto", "TH4 - Actividades culturales: conferencias, cursillos, etc."),
                    ("Gasto", "TH5 - Actividades Pastorales extraordinarias"),
                    ("Gasto", "TH6 - Obras asistenciales extraordinarias"),
                    ("Gasto", "UH - OTROS"),
                    ("Gasto", "UH1 - Obras extraordinarias"),
                    ("Gasto", "UH2 - Otros gastos: compra de mobiliario, etc."),
                    ("Gasto", "UH3 - Amortizaciones"),
                    ("Gasto", "UH4 - Provisiones"),
                    ("Gasto", "UH5 - Cuotas Incobrables"),
                    ("Gasto", "VH - COMUNICACIÓN DE BIENES"),
                    ("Gasto", "VH1 - Fondo Común Diocesano"),
                    ("Gasto", "VH2 - Cuotas a entidades diocesanas (Seminario, Casa Sacerdotal...)"),
                    ("Gasto", "VH3 - Ayudas a parroquias"),
                    ("Gasto", "VH4 - Ayudas a entidades extradiocesanas (Conventos, Manos Unidas, OMP...)"),
                    # INGRESOS (AH a IH)
                    ("Ingreso", "AH - POR SERVICIOS"),
                    ("Ingreso", "AH1 - Venta de cera y objetos religiosos, fotos, medallas, etc."),
                    ("Ingreso", "AH2 - Venta libros, publicaciones"),
                    ("Ingreso", "AH3 - Otros Ingresos por Servicios"),
                    ("Ingreso", "AH4 - Subvención Consejo Cofradías"),
                    ("Ingreso", "BH - RENTAS DEL PATRIMONIO INMOBILIARIO"),
                    ("Ingreso", "BH1 - Rentas de fincas, locales, etc."),
                    ("Ingreso", "CH - RENTAS DEL PATRIMONIO MOBILIARIO"),
                    ("Ingreso", "CH1 - Intereses de inversiones: acciones, IPF, etc."),
                    ("Ingreso", "CH2 - Intereses de cuentas en Bancos o Cajas"),
                    ("Ingreso", "CH3 - Intereses de préstamos concedidos"),
                    ("Ingreso", "DH - APORTACIÓN DE LOS FIELES"),
                    ("Ingreso", "DH1 - Cuota de Hermanos"),
                    ("Ingreso", "DH2 - Papeleta de Sitio"),
                    ("Ingreso", "EH - DONATIVOS Y LIMOSNAS"),
                    ("Ingreso", "EH1 - Cepillos"),
                    ("Ingreso", "EH2 - Otros donativos sin finalidad específica"),
                    ("Ingreso", "EH3 - Rifas, lotería y otros"),
                    ("Ingreso", "EH4 - Recibido con ocasión de Sacramentos y Sacramentales"),
                    ("Ingreso", "IH - ACTIVIDADES ECONOMICAS"),
                    ("Ingreso", "IH1 - Cuotas de museos, exposiciones artísticas"),
                    ("Ingreso", "IH2 - Otros ingresos de actividades económicas"),
                    ("Ingreso", "FH - SUBVENCIONES"),
                    ("Ingreso", "FH1 - De entidades no oficiales: Bancos, otras"),
                    ("Ingreso", "FH2 - De entidades oficiales: Estado, Autonomía, Locales"),
                    ("Ingreso", "GH - OBRAS ASISTENCIALES"),
                    ("Ingreso", "GH1 - OBRAS ASISTENCIALES: caridad o promoción (NO CÁRITAS)"),
                    ("Ingreso", "HH - OTROS INGRESOS"),
                    ("Ingreso", "HH1 - Donativos y cuotas con destino determinado"),
                    ("Ingreso", "HH2 - Colectas para casos parroquiales extraordinarios")
                ]
                conn = conectar_bd(); cur = conn.cursor()
                for t_s, n_s in plan_palacio:
                    cur.execute("INSERT OR IGNORE INTO partidas_personalizadas (tipo, nombre) VALUES (?, ?)", (t_s, n_s))
                conn.commit(); conn.sync()
                datos_actualizados()
                st.success("Catálogo oficial con letras (AH - VH) cargado."); st.rerun()
            st.markdown("---")
            if st.button("🧹 Limpiar Partidas Antiguas (Numéricas / Iniciales)", use_container_width=True, disabled=es_solo_lectura, key="btn_limpiar_antiguas"):
                codigos_validos = ("AH", "BH", "CH", "DH", "EH", "FH", "GH", "HH", "IH", "LH", "MH", "NH", "OH", "PH", "QH", "RH", "SH", "TH", "UH", "VH")
                df_todas_p = leer_tabla_turso("SELECT id, nombre FROM partidas_personalizadas")
                if not df_todas_p.empty:
                    conn = conectar_bd(); cur = conn.cursor()
                    borradas = 0
                    for _, rp in df_todas_p.iterrows():
                        nom_p = str(rp.get('nombre', '')).strip()
                        if not nom_p.startswith(codigos_validos):
                            cur.execute("DELETE FROM partidas_personalizadas WHERE id = ?", (int(rp.get('id')),))
                            borradas += 1
                    conn.commit(); conn.sync()
                    datos_actualizados()
                    st.success(f"Se han eliminado {borradas} partidas antiguas."); st.rerun()
        c_tipo = st.selectbox("Asociar nueva partida a:", ["Ingreso", "Gasto"], key="new_part_tipo")
        grupos_palacio = sorted(GRUPOS_PALACIO[c_tipo])
        c_grupo = st.selectbox("Partida de Palacio a la que se vincula (obligatorio):", grupos_palacio, key="new_part_grupo")
        c_detalle = st.text_input("Detalle de la nueva subpartida:", placeholder="Ej: Cuota extraordinaria de hermanos")
        if st.button("Guardar Nueva Partida", use_container_width=True,disabled=es_solo_lectura):
            detalle_limpio = re.sub(r"^[A-Z]{2}[0-9]*\s*-\s*", "", c_detalle.strip())
            if not detalle_limpio:
                st.error("Escriba el detalle de la partida y elija su grupo de Palacio.")
            else:
                existentes_grupo = [nombre for nombre in obtener_partidas_una_vez(c_tipo) if nombre.startswith(c_grupo)]
                numeros = []
                for nombre_existente in existentes_grupo:
                    m_num = re.match(r"^[A-Z]{2}([0-9]+)\s*-", nombre_existente)
                    if m_num:
                        numeros.append(int(m_num.group(1)))
                c_nombre = f"{c_grupo}{max(numeros, default=0) + 1} - {detalle_limpio}"
                if not partida_vinculada_palacio(c_tipo, c_nombre):
                    st.error("La partida debe estar vinculada a un grupo oficial de Palacio.")
                else:
                    try:
                        conn = conectar_bd(); cur = conn.cursor()
                        cur.execute("INSERT INTO partidas_personalizadas (tipo, nombre) VALUES (?, ?)", (c_tipo, c_nombre))
                        conn.commit(); conn.sync()
                        datos_actualizados()
                        st.success(f"Partida añadida y vinculada a Palacio: {c_nombre}"); st.rerun()
                    except:
                        st.error("Este concepto ya existe.")
        st.markdown("---")
        st.markdown("**📋 Gestionar Todos los Conceptos (Predeterminados y Nuevos)**")
        df_p = _df_partidas_todas
        if df_p.empty:
            st.caption("No hay partidas registradas.")
        else:
            with st.expander("Desplegar / Ocultar Catálogo de Conceptos", expanded=False):
                for _, r_p in df_p.iterrows():
                    pid = r_p.get('id'); ptipo = r_p.get('tipo'); pnom = r_p.get('nombre')
                    with st.container(border=True):
                        cp1, cp2, cp3 = st.columns((3, 1, 1))
                        cp1.markdown(f"**{html.escape(str(pnom))}** <small style='color:gray;'>({html.escape(str(ptipo))})</small>", unsafe_allow_html=True)
                        with cp2:
                            with st.popover("✏️", use_container_width=True):
                                nuevo_nom = st.text_input("Nuevo nombre:", value=pnom, key=f"ed_p_{pid}")
                                if st.button("Guardar", key=f"sv_p_{pid}", use_container_width=True, disabled=es_solo_lectura):
                                    if nuevo_nom.strip() and not partida_vinculada_palacio(ptipo, nuevo_nom.strip()):
                                        st.error("La partida debe mantener un código vinculado a Palacio, por ejemplo DH1 - Cuota de Hermanos.")
                                    elif nuevo_nom.strip() and nuevo_nom.strip() != pnom:
                                        try:
                                            conn = conectar_bd(); cur = conn.cursor()
                                            cur.execute("UPDATE partidas_personalizadas SET nombre = ? WHERE id = ?", (nuevo_nom.strip(), pid))
                                            cur.execute("UPDATE contabilidad SET partida = ? WHERE partida = ? AND tipo = ?", (nuevo_nom.strip(), pnom, ptipo))
                                            cur.execute("UPDATE presupuestos SET partida = ? WHERE partida = ? AND tipo = ?", (nuevo_nom.strip(), pnom, ptipo))
                                            conn.commit(); conn.sync()
                                            datos_actualizados(); st.rerun()
                                        except:
                                            st.error("Ya existe un concepto con ese nombre.")
                        with cp3:
                            if st.button("❌", key=f"dl_p_{pid}", use_container_width=True, disabled=es_solo_lectura):
                                usos = int(((df_global['Partida'] == pnom) & (df_global['Tipo'] == ptipo)).sum()) if not df_global.empty else 0
                                if usos:
                                    st.error(f"No se puede borrar: esta partida tiene {usos} movimientos. Reasígnalos antes a otra partida de Palacio.")
                                else:
                                    conn = conectar_bd(); cur = conn.cursor()
                                    cur.execute("DELETE FROM partidas_personalizadas WHERE id = ?", (pid,))
                                    conn.commit(); conn.sync()
                                    datos_actualizados(); st.rerun()
        st.divider()
        with st.expander("🛡️ Registro de Auditoría y Trazabilidad (Control Fiscal)", expanded=False):
            # La auditoría solo se consulta cuando se pide verla.
            _ver_auditoria = st.checkbox("Ver registro de auditoría", key="ver_auditoria")
            df_aud = leer_tabla_turso("SELECT fecha_hora AS 'Fecha y Hora', usuario AS 'Cargo', accion AS 'Acción', detalle AS 'Detalle' FROM auditoria ORDER BY id DESC LIMIT 100") if _ver_auditoria else pd.DataFrame()
            if not _ver_auditoria:
                st.caption("Marca «Ver registro de auditoría» para consultarlo.")
            elif not df_aud.empty:
                st.dataframe(fmt_tabla_eur(df_aud), use_container_width=True, hide_index=True)
            else:
                st.info("Aún no hay eventos registrados en la auditoría.")

        st.divider()
        with st.expander("🧹 Puesta a Cero tras Pruebas (Iniciar Nuevo Curso desde #1)", expanded=False):
            st.warning("⚠️ Esta acción borrará TODOS los movimientos, traspasos internos y tickets subidos, reiniciando la numeración de asientos al **#1**. Se conservarán tus partidas, presupuestos, datos legales y saldos iniciales.")
            confirm_reset = st.checkbox("Confirmo que deseo vaciar los apuntes de prueba e iniciar desde el asiento #1", key="chk_reset_pruebas", disabled=es_solo_lectura)
            confirma_reset_txt = st.text_input("Escribe VACIAR para confirmar la puesta a cero:", key="confirma_reset_txt", disabled=es_solo_lectura)
            if st.button("🗑️ VACIAR MOVIMIENTOS Y REINICIAR CONTADOR AL #1", disabled=es_solo_lectura or not confirm_reset or confirma_reset_txt.strip().upper() != "VACIAR", use_container_width=True, key="btn_reset_pruebas"):
                conn = conectar_bd(); cur = conn.cursor()
                cur.execute("DELETE FROM contabilidad")
                cur.execute("DELETE FROM traspasos_internos")
                cur.execute("DELETE FROM archivos_nube")
                cur.execute("DELETE FROM sqlite_sequence WHERE name IN ('contabilidad', 'traspasos_internos')")
                conn.commit(); conn.sync()
                registrar_auditoria(quien_opera, "PUESTA A CERO", "Movimientos, traspasos y tickets de prueba vaciados")
                datos_actualizados()
                st.success("✅ Sistema limpio y contador reiniciado al #1. Ya puedes fijar los saldos iniciales reales y empezar el curso.")
                st.rerun()


        st.divider()
        st.subheader("🕰️ Visor Histórico de Ejercicios Anteriores (Solo Lectura)")
        st.caption("Sube el archivo 'datos_hermandad.json' o el '.ZIP' de copia de seguridad para consultarlo sin alterar la contabilidad actual.")
        arch_hist = st.file_uploader("Seleccionar respaldo (.json o .zip)", type=["json", "zip"], key="visor_hist_up")

        if arch_hist is not None:

            try:
                if arch_hist.name.endswith(".zip"):
                    with zipfile.ZipFile(arch_hist, "r") as zf:
                        datos_h = json.loads(zf.read("datos_hermandad.json").decode("utf-8"))
                else:
                    datos_h = json.loads(arch_hist.read().decode("utf-8"))

                if "contabilidad" in datos_h:
                    df_h = pd.DataFrame(datos_h["contabilidad"]["rows"], columns=datos_h["contabilidad"]["cols"])
                    if "eliminado" in df_h.columns:
                        df_h = df_h[df_h["eliminado"].fillna(0) == 0]

                    if not df_h.empty and "importe_liquidado" in df_h.columns:
                        _liq_h = pd.to_numeric(df_h["importe_liquidado"], errors="coerce")
                        _imp_h = pd.to_numeric(df_h["importe"], errors="coerce").fillna(0)
                        _pen_h = pd.to_numeric(df_h.get("pendiente", 0), errors="coerce").fillna(0)
                        df_h["_liquidado_hist"] = [float(l) if pd.notna(l) and float(l) >= 0 else (0.0 if int(pn or 0) == 1 else float(im)) for l, im, pn in zip(_liq_h, _imp_h, _pen_h)]
                    elif not df_h.empty:
                        _pen_h = pd.to_numeric(df_h.get("pendiente", 0), errors="coerce").fillna(0)
                        df_h["_liquidado_hist"] = [0.0 if int(pn or 0) == 1 else float(im) for im, pn in zip(pd.to_numeric(df_h["importe"], errors="coerce").fillna(0), _pen_h)]
                    ing_h = df_h[df_h["tipo"] == "Ingreso"]["_liquidado_hist"].astype(float).sum() if not df_h.empty else 0.0
                    gas_h = df_h[df_h["tipo"] == "Gasto"]["_liquidado_hist"].astype(float).sum() if not df_h.empty else 0.0

                    c_h1, c_h2, c_h3 = st.columns(3)
                    c_h1.metric("Ingresos Históricos", f"{fmt_eur(ing_h)}")
                    c_h2.metric("Gastos Históricos", f"{fmt_eur(gas_h)}")
                    c_h3.metric("Resultado Neto", f"{fmt_eur((ing_h - gas_h))}")

                    filtro_h = st.text_input("🔍 Filtrar apuntes históricos (por concepto, proveedor o partida):", key="filtro_hist")
                    if filtro_h and not df_h.empty:
                        mask = df_h.astype(str).apply(lambda x: x.str.contains(filtro_h, case=False, na=False)).any(axis=1)
                        df_h = df_h[mask]

                    cols_ver = [c for c in ["id", "fecha", "tipo", "origen_destino", "partida", "proveedor", "concepto", "forma_pago", "importe"] if c in df_h.columns]
                    st.dataframe(fmt_tabla_eur(df_h[cols_ver]), use_container_width=True, hide_index=True)

                if "traspasos_internos" in datos_h and len(datos_h["traspasos_internos"].get("rows", [])) > 0:
                    with st.expander("🔄 Movimientos Internos de Tesorería del Respaldo (Caja ↔ Banco)", expanded=True):
                        df_th = pd.DataFrame(datos_h["traspasos_internos"]["rows"], columns=datos_h["traspasos_internos"]["cols"])
                        for _, ft in df_th.iterrows():
                            with st.container(border=True):
                                ct1, ct2, ct3, ct4 = st.columns([1.2, 2.5, 4, 1.5])
                                ct1.markdown(f"**#{ft.get('id', '')}** · `{_fecha_hora_es(ft.get('fecha', ''))}`")
                                ct2.markdown(f"**{ft.get('origen', '')}** ➡️ **{ft.get('destino', '')}**")
                                ct3.write(str(ft.get('concepto', '')))
                                ct4.markdown(f"<div style='text-align:right; color:#800020; font-weight:bold; font-size:1.05em;'>{fmt_eur(float(ft.get('importe', 0)))}</div>", unsafe_allow_html=True)
            except Exception as e:
                st.error(f"No se pudo leer el archivo histórico: {e}")