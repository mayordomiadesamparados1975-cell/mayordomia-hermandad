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
        and _funcion_al_dia(_generadores_pdf, "generar_informe_arzobispado", "solo_tablas")
        and _funcion_al_dia(_generadores_pdf, "generar_informe_cabildo_anual")
        and _funcion_al_dia(_generadores_pdf, "generar_pdf_presupuesto_global",
                            "formato_profesional")
        and _funcion_al_dia(_generadores_pdf, "generar_pdf_resumen",
                            "formato_profesional")
        and _funcion_al_dia(_generadores_pdf, "generar_pdf_recibo",
                            "beneficiario_simplificado")
        and _funcion_al_dia(_generadores_pdf, "generar_manual_mayordomia")):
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
def generar_informe_cabildo_anual(df_global, caja_ini, banco_ini, s_caja, s_banco, anio=None):
    """Informe anual de cabildo, robusto frente a generadores_pdf en cache."""
    _f = getattr(_generadores_pdf, "generar_informe_cabildo_anual", None)
    if _f is None:
        _importlib.reload(_generadores_pdf)
        _f = _generadores_pdf.generar_informe_cabildo_anual
        globals().update({k: v for k, v in vars(_generadores_pdf).items()
                          if not k.startswith("__")
                          and k not in ("generar_informe_arzobispado",
                                        "generar_informe_cabildo_anual")})
    return _f(df_global, caja_ini, banco_ini, s_caja, s_banco, anio=anio)
def generar_manual_mayordomia():
    """Manual breve, robusto frente a generadores_pdf en cache."""
    _f = getattr(_generadores_pdf, "generar_manual_mayordomia", None)
    if _f is None:
        _importlib.reload(_generadores_pdf)
        _f = _generadores_pdf.generar_manual_mayordomia
        globals().update({k: v for k, v in vars(_generadores_pdf).items()
                          if not k.startswith("__")
                          and k not in ("generar_informe_arzobispado",
                                        "generar_informe_cabildo_anual",
                                        "generar_manual_mayordomia")})
    return _f()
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

def _acabado_excel_profesional(ws, datos, titulo, subtitulo, plantilla=False):
    """Acabado moderno y serio de los Excel internos (línea fijada por
    Pablo el 26/12/2026, la misma de los PDF): cabecera blanca con el
    escudo burdeos y el nombre de la hermandad, línea dorada, tabla con
    cabecera burdeos, filas alternas y totales en barra burdeos, para
    imprimir en folio blanco normal sin gastar tinta en fondos.
    Devuelve (fila_cabecera_tabla, primera_fila_datos). En las
    plantillas que se vuelven a subir a la app la cabecera de la tabla
    sigue en la fila 1, para que la importación no se rompa."""
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    from openpyxl.utils import get_column_letter
    burdeos, dorado = "800020", "C9A227"
    rosa_suave, gris_texto, verde = "F7F0F2", "2B2B2B", "1E7A34"
    n_cols = max(1, len(datos.columns))
    ultima = get_column_letter(n_cols)
    ws.sheet_properties.tabColor = burdeos
    ws.sheet_view.showGridLines = False
    # Anchos según la columna: concepto/partida anchos, importes justos.
    for i, col in enumerate(datos.columns, 1):
        nombre = str(col).lower()
        if any(k in nombre for k in ("concepto", "detalle")):
            ancho = 30
        elif any(k in nombre for k in ("observaciones", "pagos")):
            ancho = 24
        elif "partida" in nombre:
            ancho = 28
        elif any(k in nombre for k in ("proveedor", "hermano")):
            ancho = 20
        elif "forma" in nombre:
            ancho = 19
        elif "€" in nombre or nombre in ("importe", "presupuestado", "ejecutado", "diferencia"):
            ancho = 16
        elif "fecha" in nombre or "vencimiento" in nombre:
            ancho = 13
        elif "%" in nombre:
            ancho = 13
        else:
            ancho = min(22, max(12, len(str(col)) + 3))
        ws.column_dimensions[get_column_letter(i)].width = ancho
    fila_tabla = 1 if plantilla else 5
    if not plantilla:
        ws.row_dimensions[1].height = 28
        ws.row_dimensions[2].height = 22
        ws.row_dimensions[3].height = 18
        ws.row_dimensions[4].height = 6
        # Título desde la columna A (con hueco para el escudo) para que
        # en hojas estrechas, como el resumen por partida, no se corte.
        _ancho_total = sum(ws.column_dimensions[get_column_letter(i)].width or 10
                           for i in range(1, n_cols + 1))
        _tam_nombre = 16 if _ancho_total >= 95 else (13 if _ancho_total >= 70 else 11)
        for fila, texto, fuente in (
                (1, "Hermandad de Nuestra Señora de los Desamparados",
                 Font(name="Georgia", size=_tam_nombre, bold=True, color=burdeos)),
                (2, titulo, Font(name="Georgia", size=max(10, _tam_nombre - 3),
                                 bold=True, color=gris_texto)),
                (3, subtitulo, Font(name="Calibri", size=10, color="666666"))):
            if n_cols > 1:
                ws.merge_cells(f"A{fila}:{ultima}{fila}")
            celda = ws.cell(row=fila, column=1,
                            value=" " * (18 if _ancho_total < 70 else 12) + texto)
            celda.font = fuente
            celda.alignment = Alignment(vertical="center", wrap_text=True)
        for col in range(1, n_cols + 1):
            ws.cell(row=4, column=col).fill = PatternFill("solid", fgColor=dorado)
        # Escudo burdeos sólido en la cabecera (el mismo de los PDF).
        try:
            from openpyxl.drawing.image import Image as XLImage
            _b64_esc = getattr(_generadores_pdf, "_ESCUDO_BURDEOS_B64", "")
            if _b64_esc:
                _img = XLImage(io.BytesIO(base64.b64decode(_b64_esc)))
                _img.width, _img.height = 52, 60
                ws.add_image(_img, "A1")
        except Exception:
            pass
    # Cabecera de la tabla y filas alternas blanco / rosa muy suave.
    borde_fino = Border(bottom=Side(style="thin", color="E3D5D9"))
    ws.row_dimensions[fila_tabla].height = 24
    for col in range(1, n_cols + 1):
        celda = ws.cell(row=fila_tabla, column=col)
        celda.font = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
        celda.fill = PatternFill("solid", fgColor=burdeos)
        celda.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        celda.border = Border(bottom=Side(style="medium", color=dorado))
    fmt_eur_xl = '[$-C0A]#,##0.00 "€"'
    for f in range(len(datos)):
        fila = fila_tabla + 1 + f
        # Alto según el texto que se parte en varias líneas, para que
        # al imprimir no se solape (forma de pago, partida larga...).
        _lineas = 1
        for col_idx, col in enumerate(datos.columns, 1):
            _valor = datos.iloc[f, col_idx - 1]
            if isinstance(_valor, str) and _valor:
                _ancho_col = ws.column_dimensions[get_column_letter(col_idx)].width or 12
                _lineas = max(_lineas, -(-len(_valor) // max(8, int(_ancho_col))))
        ws.row_dimensions[fila].height = min(48, 20 + 13 * (_lineas - 1))
        fondo = PatternFill("solid", fgColor="FFFFFF" if f % 2 == 0 else rosa_suave)
        for col_idx, col in enumerate(datos.columns, 1):
            celda = ws.cell(row=fila, column=col_idx)
            nombre = str(col).lower()
            es_importe = "€" in nombre or nombre in ("importe", "presupuestado", "ejecutado", "diferencia")
            celda.fill = fondo
            celda.border = borde_fino
            celda.font = Font(name="Calibri", size=10, color=gris_texto)
            if es_importe:
                celda.number_format = fmt_eur_xl
                celda.alignment = Alignment(horizontal="right", vertical="center")
                if nombre.startswith("ingreso"):
                    celda.font = Font(name="Calibri", size=10, bold=True, color=verde)
                elif nombre.startswith("gasto"):
                    celda.font = Font(name="Calibri", size=10, bold=True, color=burdeos)
            elif "%" in nombre:
                celda.number_format = '[$-C0A]0.0%'
                celda.alignment = Alignment(horizontal="center", vertical="center")
            elif any(k in nombre for k in ("concepto", "detalle", "partida", "proveedor", "hermano", "observaciones", "pagos")):
                celda.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
            else:
                celda.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    # Impresión: fondo blanco, cabecera repetida y pie con página/total.
    ws.freeze_panes = f"A{fila_tabla + 1}"
    ws.auto_filter.ref = f"A{fila_tabla}:{ultima}{fila_tabla + len(datos)}"
    ws.print_title_rows = f"1:{fila_tabla}"
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.orientation = "landscape" if n_cols > 6 else "portrait"
    _ancho_total = sum(ws.column_dimensions[get_column_letter(i)].width or 10
                       for i in range(1, n_cols + 1))
    if _ancho_total > 75:
        ws.page_setup.fitToWidth = 1
        ws.page_setup.fitToHeight = 0
        ws.sheet_properties.pageSetUpPr.fitToPage = True
    else:
        # Hoja estrecha: a tamaño natural, sin ampliarla al folio.
        ws.page_setup.scale = 100
        ws.sheet_properties.pageSetUpPr.fitToPage = False
    ws.page_margins.left = ws.page_margins.right = 0.35
    ws.page_margins.top = ws.page_margins.bottom = 0.4
    ws.oddFooter.center.text = ("Hermandad de Nuestra Señora de los Desamparados"
                                " · Área de Mayordomía  —  Página &P de &N")
    ws.oddFooter.center.size = 9
    ws.oddFooter.center.font = "Calibri"
    ws.oddFooter.center.color = "666666"
    return fila_tabla, fila_tabla + 1


def _barra_total_excel(ws, fila, n_cols, etiqueta, formulas):
    """Fila de totales en barra burdeos con fórmulas (editable)."""
    from openpyxl.styles import Font, PatternFill, Alignment
    from openpyxl.utils import get_column_letter
    ws.row_dimensions[fila].height = 22
    for col in range(1, n_cols + 1):
        celda = ws.cell(row=fila, column=col)
        celda.fill = PatternFill("solid", fgColor="800020")
        celda.font = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
        celda.alignment = Alignment(vertical="center")
    ws.cell(row=fila, column=1, value=etiqueta)
    for col_idx, formula in formulas.items():
        celda = ws.cell(row=fila, column=col_idx, value=formula)
        celda.number_format = '[$-C0A]#,##0.00 "€"'
        celda.alignment = Alignment(horizontal="right", vertical="center")


def generar_excel(df, agrupar=False, titulo=None, subtitulo=None,
                  plantilla=False, hoja="Contabilidad", tipo_presupuesto=None):
    """Excel interno con el acabado profesional aprobado por Pablo:
    cabecera con escudo burdeos, línea dorada, filas alternas, totales
    en barra burdeos con fórmulas y formato español 1.234,56 €.
    Editable y sin bloquear: si se cambia un importe, los totales
    recalculan solos. Las plantillas que se vuelven a subir mantienen
    la cabecera de la tabla en la fila 1 para no romper la importación."""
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
    if datos.empty and not len(datos.columns):
        datos = pd.DataFrame(columns=["Sin movimientos"])
    _anio = ahora_madrid().year
    titulo = titulo or f"Libro Diario · Movimientos — Ejercicio {_anio}"
    subtitulo = subtitulo or ("Área de Mayordomía · Fondo blanco para imprimir en "
                              "folio normal · Cabecera repetida en cada página")
    from openpyxl.utils import get_column_letter
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as writer:
        _fila_tabla = 1 if plantilla else 5
        datos.to_excel(writer, index=False, sheet_name=hoja, startrow=_fila_tabla - 1)
        ws = writer.sheets[hoja]
        fila_tabla, primera = _acabado_excel_profesional(
            ws, datos, titulo, subtitulo, plantilla=plantilla)
        ultima_datos = primera + len(datos) - 1
        columnas = list(datos.columns)
        # Presupuestos: diferencia y % como fórmulas por fila, y la fila
        # TOTAL suma el detalle (sin contarse a sí misma).
        if {"Presupuestado (€)", "Ejecutado (€)", "Diferencia (€)"}.issubset(columnas):
            i_pres = columnas.index("Presupuestado (€)") + 1
            i_ejec = columnas.index("Ejecutado (€)") + 1
            i_dif = columnas.index("Diferencia (€)") + 1
            i_pct = columnas.index("% Ejecutado") + 1 if "% Ejecutado" in columnas else None
            l_pres, l_ejec = get_column_letter(i_pres), get_column_letter(i_ejec)
            tipo_p = tipo_presupuesto
            fila_total_pres = None
            for f in range(len(datos)):
                fila = primera + f
                etiqueta = str(datos.iloc[f].iloc[0] or "")
                if etiqueta.upper().startswith("TOTAL"):
                    fila_total_pres = fila
                    if tipo_p is None:
                        tipo_p = "Ingreso" if "INGRESO" in etiqueta.upper() else "Gasto"
                    continue
                # Misma semántica que en pantalla: en ingresos diferencia
                # = ejecutado - presupuestado; en gastos, al revés.
                if tipo_p == "Ingreso":
                    ws.cell(row=fila, column=i_dif).value = f"={l_ejec}{fila}-{l_pres}{fila}"
                else:
                    ws.cell(row=fila, column=i_dif).value = f"={l_pres}{fila}-{l_ejec}{fila}"
                if i_pct:
                    ws.cell(row=fila, column=i_pct).value = (
                        f"=IF({l_pres}{fila}=0,0,{l_ejec}{fila}/{l_pres}{fila})")
            if fila_total_pres and fila_total_pres > primera:
                fin = fila_total_pres - 1
                formulas = {
                    i_pres: f"=SUM({l_pres}{primera}:{l_pres}{fin})",
                    i_ejec: f"=SUM({l_ejec}{primera}:{l_ejec}{fin})",
                    i_dif: (f"={l_ejec}{fila_total_pres}-{l_pres}{fila_total_pres}"
                            if tipo_p == "Ingreso" else
                            f"={l_pres}{fila_total_pres}-{l_ejec}{fila_total_pres}"),
                }
                _barra_total_excel(ws, fila_total_pres, len(columnas),
                                   str(datos.iloc[fila_total_pres - primera].iloc[0]),
                                   formulas)
                if i_pct:
                    celda_pct = ws.cell(row=fila_total_pres, column=i_pct)
                    celda_pct.value = (f"=IF({l_pres}{fila_total_pres}=0,0,"
                                       f"{l_ejec}{fila_total_pres}/{l_pres}{fila_total_pres})")
                    celda_pct.number_format = '[$-C0A]0.0%'
                    from openpyxl.styles import Alignment as _Al
                    celda_pct.alignment = _Al(horizontal="center", vertical="center")
            ws.print_area = f"A1:{get_column_letter(len(columnas))}{primera + len(datos) - 1}"
        elif {"Gasto €", "Ingreso €"}.issubset(columnas):
            i_gasto = columnas.index("Gasto €") + 1
            i_ing = columnas.index("Ingreso €") + 1
            l_gasto, l_ing = get_column_letter(i_gasto), get_column_letter(i_ing)
            fila_total = ultima_datos + 1 if len(datos) else primera
            if len(datos):
                _barra_total_excel(ws, fila_total, len(columnas),
                                   "TOTALES DEL PERIODO", {
                                       i_gasto: f"=SUM({l_gasto}{primera}:{l_gasto}{ultima_datos})",
                                       i_ing: f"=SUM({l_ing}{primera}:{l_ing}{ultima_datos})",
                                   })
                # Resultado neto con fórmula, en burdeos sobre blanco.
                from openpyxl.styles import Font, Alignment
                fila_neto = fila_total + 1
                ws.row_dimensions[fila_neto].height = 22
                if i_ing > 2:
                    ws.merge_cells(start_row=fila_neto, start_column=1,
                                   end_row=fila_neto, end_column=i_ing - 1)
                celda_et = ws.cell(row=fila_neto, column=1,
                                   value="RESULTADO NETO (ingresos − gastos)")
                celda_et.font = Font(name="Calibri", size=10, bold=True, color="800020")
                celda_et.alignment = Alignment(vertical="center")
                celda_neto = ws.cell(row=fila_neto, column=i_ing,
                                     value=f"={l_ing}{fila_total}-{l_gasto}{fila_total}")
                celda_neto.font = Font(name="Calibri", size=11, bold=True, color="800020")
                celda_neto.number_format = '[$-C0A]#,##0.00 "€"'
                celda_neto.alignment = Alignment(horizontal="right", vertical="center")
                ws.print_area = f"A1:{get_column_letter(len(columnas))}{fila_neto}"
                # Agrupado: hoja resumen por partida con SUMIF sobre el
                # detalle, para que también recalcule si se edita.
                if agrupar and "Partida" in columnas:
                    i_part = columnas.index("Partida") + 1
                    l_part = get_column_letter(i_part)
                    partidas = sorted({str(x) for x in datos["Partida"].dropna().unique()})
                    resumen = pd.DataFrame({"Partida": partidas,
                                            "Ingreso €": [None] * len(partidas),
                                            "Gasto €": [None] * len(partidas)})
                    resumen.to_excel(writer, index=False,
                                     sheet_name="Resumen_por_partida", startrow=4)
                    ws_r = writer.sheets["Resumen_por_partida"]
                    _acabado_excel_profesional(
                        ws_r, resumen, "Resumen por partida",
                        "Subtotales con fórmulas sobre la hoja de movimientos")
                    for f in range(len(partidas)):
                        fila_r = 6 + f
                        ws_r.cell(row=fila_r, column=2).value = (
                            f"=SUMIF({hoja}!${l_part}${primera}:${l_part}${ultima_datos},"
                            f"$A{fila_r},{hoja}!${l_ing}${primera}:${l_ing}${ultima_datos})")
                        ws_r.cell(row=fila_r, column=3).value = (
                            f"=SUMIF({hoja}!${l_part}${primera}:${l_part}${ultima_datos},"
                            f"$A{fila_r},{hoja}!${l_gasto}${primera}:${l_gasto}${ultima_datos})")
                    if partidas:
                        _barra_total_excel(ws_r, 6 + len(partidas), 3,
                                           "TOTALES DEL PERIODO", {
                                               2: f"=SUM(B6:B{5 + len(partidas)})",
                                               3: f"=SUM(C6:C{5 + len(partidas)})",
                                           })
                        ws_r.print_area = f"A1:C{6 + len(partidas)}"
            else:
                ws.print_area = f"A1:{get_column_letter(len(columnas))}{fila_tabla}"
        else:
            ws.print_area = f"A1:{get_column_letter(len(columnas))}{max(fila_tabla, ultima_datos)}"
        # Editable de verdad: sin protección de hoja ni de libro.
        ws.protection.sheet = False
        writer.book.properties.creator = "Hermandad de Nuestra Señora de los Desamparados · Área de Mayordomía"
        writer.book.properties.title = titulo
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

def calculo_cierre_taskilla(fondo, contado, tarjeta, gastos):
    """Arqueo Taskilla descontando el fondo de cambio.

    El fondo ya esta en caja (es dinero de la hermandad de antes): no
    entra ni sale, no genera asiento y se queda para el proximo jueves.
    Venta en efectivo = contado - fondo + gastos de caja.
    Devuelve dict con cifras redondeadas y error ('' si cuadra)."""
    try:
        fondo = round(float(fondo), 2)
        contado = round(float(contado), 2)
        tarjeta = round(float(tarjeta), 2)
        gastos = round(float(gastos), 2)
    except Exception:
        return {"error": "Revisa las cantidades: deben ser numeros. No se ha guardado nada."}
    if min(fondo, contado, tarjeta, gastos) < 0:
        return {"error": "Las cantidades no pueden ser negativas. No se ha guardado nada."}
    venta_efectivo = round(contado - fondo + gastos, 2)
    if venta_efectivo < 0:
        falta = round(-venta_efectivo, 2)
        return {"fondo": fondo, "contado": contado, "tarjeta": tarjeta,
                "gastos": gastos, "venta_efectivo": venta_efectivo,
                "venta_total": round(venta_efectivo + tarjeta, 2),
                "falta_fondo": falta,
                "error": f"No cuadra: faltan {fmt_eur(falta)} para completar el fondo de cambio. Revisa el efectivo contado y los gastos de caja. No se ha guardado nada."}
    if venta_efectivo == 0 and tarjeta == 0 and gastos == 0:
        return {"fondo": fondo, "contado": contado, "tarjeta": tarjeta,
                "gastos": gastos, "venta_efectivo": 0.0, "venta_total": 0.0,
                "falta_fondo": 0.0,
                "error": "Introduce al menos la venta en efectivo, la tarjeta/Bizum o los gastos de caja. No se ha guardado nada."}
    return {"fondo": fondo, "contado": contado, "tarjeta": tarjeta,
            "gastos": gastos, "venta_efectivo": venta_efectivo,
            "venta_total": round(venta_efectivo + tarjeta, 2),
            "falta_fondo": 0.0, "error": ""}

def fondo_taskilla_recordado():
    """Fondo de cambio recordado (config_sistema); 90 € de partida."""
    try:
        valor = round(float(str(_CONFIG_SISTEMA.get("fondo_taskilla", "90")).replace(",", ".")), 2)
        return valor if valor >= 0 else 90.0
    except Exception:
        return 90.0

def mostrar_calculo_cierre_taskilla(calculo):
    """La noche de un vistazo, antes de guardar (movil y ordenador)."""
    if calculo.get("error"):
        st.error("⚠️ " + calculo["error"])
        return
    st.markdown(
        f"**Venta en efectivo:** {fmt_eur(calculo['contado'])} contado "
        f"− {fmt_eur(calculo['fondo'])} de fondo + {fmt_eur(calculo['gastos'])} "
        f"de gastos = **{fmt_eur(calculo['venta_efectivo'])}**  \n"
        f"**Tarjeta / Bizum:** {fmt_eur(calculo['tarjeta'])}  \n"
        f"**Venta total de la noche:** **{fmt_eur(calculo['venta_total'])}**")
    st.success(
        f"✅ Cuadra: en caja quedan {fmt_eur(calculo['contado'])} "
        f"({fmt_eur(calculo['fondo'])} de fondo para el proximo jueves, sin asiento, "
        f"+ {fmt_eur(round(calculo['venta_efectivo'] - calculo['gastos'], 2))} de la noche). "
        "El fondo ni entra ni sale de la hermandad: ya estaba en caja.")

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

def chip_estado_html(row):
    """Chip de estado junto a la etiqueta Ingreso/Gasto (26/12/2026).

    Ámbar si falta algo: «Pendiente de cobrar/pagar» en un pendiente
    ordinario entero, «Fraccionado · quedan X €» si ya hay parte liquidada
    o consta como fraccionado. Verde si un fraccionado ya quedó liquidado.
    Solo dibuja con datos de la fila; no toca saldos ni velocidad.
    """
    _liq, _falta = liquidado_y_falta_fila(row)
    if _falta > 0.005:
        if _liq > 0.005 or es_fraccionado_sin_liquidar(row):
            _txt = f"Fraccionado · quedan {fmt_eur(_falta)}"
        else:
            _txt = "Pendiente de cobrar" if str(row.get("Tipo", "") or "") == "Ingreso" else "Pendiente de pagar"
        return f" <span class='chip-estado chip-pendiente'>⏳ {_txt}</span>"
    _nota = parse_nota_parcial(row.get("Observaciones", "")) if hasattr(row, "get") else None
    if _nota and _nota.get("estado") == "liquidado":
        return " <span class='chip-estado chip-liquidado'>✅ Fraccionado liquidado</span>"
    return ""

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

st.set_page_config(page_title="Mayordomía · Desamparados", page_icon="escudo.png", layout="wide")
ESCUDO_COLOR_B64 = "/9j/4AAQSkZJRgABAQAAAQABAAD/2wBDAAYEBAUEBAYFBQUGBgYHCQ4JCQgICRINDQoOFRIWFhUSFBQXGiEcFxgfGRQUHScdHyIjJSUlFhwpLCgkKyEkJST/2wBDAQYGBgkICREJCREkGBQYJCQkJCQkJCQkJCQkJCQkJCQkJCQkJCQkJCQkJCQkJCQkJCQkJCQkJCQkJCQkJCQkJCT/wAARCAFAAUADASIAAhEBAxEB/8QAHQABAAMBAQEBAQEAAAAAAAAAAAUGBwQDCAIBCf/EAEkQAAEDAwIEBAQDBAcFBgcBAAECAwQABREGIQcSMUETIlFhFHGBkSMyQggVocEWM1JigrHRF3KSorMlZZOy4fAmNUNVZHTS4v/EABsBAQADAAMBAAAAAAAAAAAAAAAEBQYBAgMH/8QANBEAAgEDAQUFBwUBAAMAAAAAAAECAwQRIQUSMUFREyJhcaEGFDKBkbHwI0LB0eEVM2Lx/9oADAMBAAIRAxEAPwD6ppSlAKUpQClKUApSlAKUpQClKUApSlAKUpQClKUApSlAKUpQClKUApSlAKUpQClKUApSlAKUpQClKUApSlAKUpQClKUApSlAKUpQClKUApSlAKUpQClKUApSlAKUpQClKUApSlAKUpQClKUApSlAKUpQClKUApSlAKUpQClKUApSlAKUpQClKUApSlAKUpQClKUApSlAKUpQClKUApSlAKUqsXfiVpeyvqjP3IPPoOFNxkKdKT6HlBAPtmgLPSqxaOJel70+mMxcgy+s4S3JQpoqPoOYAE+2as9AKUpQClKUApSlAKUpQClKUApSlAKUpQClKUApSlAKUpQClKUApSlAKUpQClKUApSlAKUpQClKUApSqtqzX8LTTwgssqn3JQ5hGbVgNg9CtX6R7bk+lAQHFTVEpDzWm7a8tlTzfiy3kHCktkkBAPbODn2+dUjTGkLnqNTqLOxHZix1ci5T5IRzdeVIAJJqQmOyLpPmXe4IabkyQMobJ5UBKQABn5Vd+EVzhSdLiAytAlQ3nEvt582VLKgrHoQRv7H0oDOtTaOuWny23eGI70Z9XIiSwSUc39kggEGrnwp1RLU+7pm5vKeUy34sN5ZypTYIBQT35cjHsfapTizcoUfTJgPLQZUx1tLDefN5VhRV8gAd/cetUWK5ItVwh3i3oackxQrCHCeVYUkgg4+dAbhSqrpLiBC1M8YL7Krfc0jmMZxWQ4B1KFfqHtsR6VaqAUpSgFKUoBSlKAUpSgFKUoBSlKAUpSgFKUoBSlKAUpSgFKUoBSlKAUpSgFKUoBSlKA8pcpiDGdlSXUtMMoK3FqOAlIGSao54sx33D8BZ5chnOzi1pbKh6hJyfvipviFapt60bdINuTzynGgptGceIUqCuX64x9aq9g4cWc6OYmzVy2bi5GDzshxxaDHXy5I5DsAk7YI7UBYU8QbbIsNyuLKXG5EBlTjkV4YWDjy9NiCdsiswt7a0Mu3GYsuy5BLzzquqlHc1xXX4qRb2FMg/EvtKS4lPVaAnnUP+TP0rpVOYfsxKXE+ZvA39qAtGktBnVUJN2vMh9qI/vHisK5CpHZS1dd+wHaq5xJ0ZYNJlU7T1+lQbw0nm+DQ+ta3E+yk+ZB77nBq6WnW7A4Wpn25xtU2Cw3CU2Ny09sgEj06KHqKqdosKC2ZEoqefdPO44s5UtR6kms17Qe0MdmKMUsyf2Jdrautl50Ofhto6wasKZuob/KnXh1PMIa31oW2n3KvMs99jgVZtVaE/ovCVdbRIkOxGd5EZ5XOUo7qSrrt3BztVcvtgSlsSohUy+0edtxs4UhQ6EGrhP1yy7wr/AHhcnG0zZzC4Yb6F17dBIHp1UfQV22Bt+O01JNYkhdWro46FKujSyy1cYay1LjEPMup6pUNxWn/7Qbczp+23J5LjkiewlxEVkZWTjzddgAcjJrLVzmGLLlTifK3jr7VzWr4uNanVPJPxLDKUoQofkQU86R/zZ+taMiGkDizGYcHx9nlx2e7iFpcKR6lIwftmrxElsTorUqM6l1h5AW2tJyFJIyDWdX3hzZ0aOfmwlS37giMXmpDbi1mQvlyByA4IUdsAd6tHDu0zbJoy1wbinklNtlTiM58MqUVcv0zj6UBYqUpQClKUApSlAKUpQClKUApSlAKUpQClKUApSlAKUpQClKUApSlAKVEal1Va9KQ0ybi8UlZ5WmkDLjp9Ej+fQVSDxdmy3MQ7ZDZR2Eh8lR+gGB/GgNOqLvupbbp1pKprx8Rf9Ww2OZxz5D+Z2qrReJUrwnBKtKfE5CW1sO8ySrGwUCAQM996qLDN0v8AeVMx8S7s+Od+Q5s3HR6n0SOgSOv3oCyz+JdyWCYsGLCb7LlLK1f8IwB9zVRvWtFz21G5XZ6a2k7sMp5Ws9shPX65rumq09Y1KjQo7epLsjPjTJnmjMHvhP5Tj0H1VVGu+q0TIyHojouE6Ul0WxTjJTBfdbBKmWyjASrykAYGSOpqivtu0qEuzpLfl4cF5v18kyTTtpSWZaIs2nNRiNPN4XbXJb7aFIjMKIQ0yCMFa1HqcbYAwATv6VZ23wHbg20Z5Bnl52LDhqLiSlGVKShQ2PKNsE56V+hKh650BPhtuOLlyo6pkJxRbJbIwWwSjCUqCwRynfAOc1HWu0SIEiE87cGYz0a4i5MRW2w+tDjjRTIQSnlCgtaiR1wAPpl622LyvvqdTcabW6l4aa6t68fBPngmxt6ccYWfE67TdbXCsyr7Z7PNuLB8BS0Muo8VaVqOPICSVDGeVWDvtU07xOR8Pb5dvjxZcCbOXDbdaW4tQSGPFCigIzzbFJR1BFVHUMG56Is9qTAi3NmOZCw2uYgspUefxQByhJVhXTJOBkdzUV++bm66Hxa7S2v4pU0FpDiMPqTylwcqxhRAxn5+pqNV2XGvLtK0W+OMt5xyyn9f4ZJpKbXcNKb1+4vUcawTrezGck+ClC1OK5HypHMvwlcvKSg7FBIUd9q5r3b7JN1XF08sPKmusOvtqB/Db5eUlGc7KIUFYHbfvWfR71dLc408xbbYksPfEoSUuqSl7HL4nKV458Ejm61PaI/eOpJAvr9smOSLRNW4JEFor5i4jzpdJ5lEYOwzttjoK8FsmVBurbZWI/tby5cnz04ZR2nvJfqdfQlE2Jlu+LtjMtUt+D4b78F3m5VNndIJx0VgjY+tWXUepg/P/ehtb0KQtIbksA87TvKMBSTsQQNsEYwBv61WU3dFI1Qq03OK3c72cl15KmnY4S1yIbQN/wDiJGOYnFRtzl3HTj75sttVDtjFuaQhmSEqXJLSwqQ8kFWC4G1EDmOV4J3xVhZbWvqclHtFLhpLrhZ10a1bxo9E2yJUoU2s4x5GgWbWa4DaTbLu7CbUchh5PM1n2Cun0xVtgcS7mgJMuBEmt91xXChXz5TkH7is2ZuKbRa7VdxNbiru7gbjpQ0VtyQoFTfO0QeqACRg8pPXvVot8nTt9KIs6O1py7L/AKmbD2ivn3T+UZ9D9FVptne0FC6e5Puy4a8HjR4ZDq2soarVGqWLU1t1E0pUJ4+Ij+sYcHK4380/zG1SlYpJjXWwXdLbvLEu0cc7D7e7b6Pb1SehB6farbI4mSy02ItoSHOQFxch3lQleNwkAEkZ77VfkUv1KzAcXpsR3Ey2Q3kd/h3yFD6KG/8ACrxprVdr1XDVJtrxUWzyutLGHGleih/PoaAl6UpQClKUApSlAKUpQClKUApSlAKUpQClKUApSlAK8J9wiWqE9NnSG48ZhJW464cJSB3Ne9ZFxxmvS5EGzcxERtKZT6Qdlkr5Rn5AKP1oDtuui5WuLwvUikR58ZaA3BjSZLjDTTY6lSUpKioqySMp7DeoN6Q7py6Ktl80LpxTKEhwmG2eZbZ25kKV1Ox2ONxVrsuurfp+83ywXlbkdUea47GWG1KStpzCwPKDggqP0xUBqvULd4nvXVSFMxGWfBZDgwpQySVEdsnt7UBM3HQNsm2gXnS1wMBLjXjJS8sqjqTjO+d0fMdPSqENSJtmnDHfmotkN4ly4TCo80pfdKSN/DSNtuu52Brti3qRd7Da9OtuhmEjPiZVgyXCpS+QeqUjt3wT0FUaRebhcLjDkRbJPsuoYC1sNulfj26U0CPFZdII5RjB/LkEDrWM2vtmVacrW2eEvillLrovDTVpPHTBYW9uopTn8jot2sHHZCZFhuURZiXNEV60FCD8TEWoBEhpf5j5Tz5B5cAjAxvJR9Ph7UkxizNvXFD84XJi3NIHhxpHIUqdKv0gkk42Gd6ltCaFkX9luFbUpg2eMtwOTEtgElSytTbQPYFRHokY6natusOnbbpqCIdsjJZb6qV1W4f7SldSai7O2E7mTq/BTenLMl9Po+OuMs9K1zuLd4v7FB09wc/BbN9lpbaTumBA/DaT7FQ3P0x86v8AadO2iwt+HbLdGijuW0DmPzV1P1NSNeb8huMnndUEp9TWxtrChbLFKKXjz+pXzqyn8TMd/aWGbTp4f/nL/wCmax0DAArX/wBpN0OWvTfIoALnqSFHp/VmsZ8bmbT2JISfaqLa6/X+RebNaVE9lDKSK1/9mMYtWo//AN9H/TFY0t4pbV1JyUj3rY/2aXEsWvU/OsEIuCUlQ6HDYrnY/wD5vkNptOka5dtPWm+N8lyt8aUOyloHMPkrqPoaod/4QgNLNkkpcbO5gTx4javYKIJH1z860ll9uQjnbUFJPcGv3V5dbPt7pYqxT8ef1KOFWcPhZ8z6qtF1N0VKcbejX+HDWxbo0pzw2Y7iiPxm1JG5wMdSCNsgZrjtXJAl2DR0C2KTHkNvvS5U8/jOJQklx0pB8mXCOvY7DG9fSd80/btRQjEuUZLzfVKuimz6pPUGsX1loR/TsxDssqeiqHgsXJKfMEkg+C8B1QSBkdFY7GsbtPYs7Sn3O9TWfOOjw8Lik3n5vqWFG4U3ro/uRzGrf3hp0x25P7whR3VpgyyfPEeQeUtqPds9PYEEZAFaHbtAWyJaDeNUXD94JQ14ykMrKY6U4ztjdfzOx9KwNl2To4eBLnyloipWxb7UFt890dWedyS7gcqGsk+YnIwcnbFX20azzpCRBae8ezTQTGWFcwjuoc8yMjYoJSRttncbGrLZW1JUpKjWlmD0jL7Jvnpz4ZyuTPGvQUu9Fa80TLUlzUN3TabFoXTiWlpLmZjZ5m2xtzLUnodxsMnJqdtWi5Oh7wjUqER4EZCC3OjRZLj7TrZ6FKVJCgoKwQMq7jao7TV+RY7q1dktqfiPs+C+GxlSRkEKA74Pb0NT9615btQXqx2CzOOSVSJrbslZbUlKGm8rI8wGSeUfTNawgl6t9wiXWGzNgyG5EZ5IW262cpUPauisj4KzXYFzuFi5iYbjZlsJPRBC+VWPmCk/StcoBSlKAUpSgFKUoBSlKAUpSgFKUoBSlKAUpSgFZlxTtYdvMR9wfgy4yo2fRSSSB9Qo/atNqt8QP3d/Rx0XALJKh8OG8eJ436eXP1z7ZoCowdOQ+IMBiV8au36gt7aYslaUhYdCfyqUk4yCNwQR3Haq/q7SqLM4xbpd2Vcpzw8RSQgNNR2h+ojJJJ6DJwME46V+WpFzYurT9mkJjTYrJelyFDLTbI3V4g/UDjZPUnpjrUDqOVcNUOy4/wAFDuFyuzKn1xZExcUKYSQnkbUkE5GwxkAdzvVBt/aHu9FU4PEp8+i5vVpepKtaW/LL4Ig9Z2q8O3GBAmWuC3DblJVb5UWatmW2SMKKVY5ef9XKcdOqhmrfobRs7VU1cWVOdkx21JXdJ4HIZLnKByIA2SSAM4+Z3NVzTUC7XQ26MqXLmSnyqPb2p6UqkQAdnkuOD+s5Sg4V/ZHvX0hp2wxNNWiPbIafw2h5lnq4o/mUfcmqTYuznctdrhwh0zq8+P1fJy66Mk3Fbc+HizshQo9uitRIjKGGGUhCG0DASB2Fe1KHpW5SxoisPGY+Y0dboSVFIzgd6gHZ8XVNqeaRkKIKVIVspJ7gj1rzuWpnrZNW1NiqEQ9HhuPr6VGTmEpdF3sziSsjK2wdnB/r6GvGU86LXqvz8fI7JGVca57z1gs1vkqJkRZywSeqh4Zwqs8UvmcB6c6kuD64J/jmtH4uLRqxy1xLVDW/cFrWo8owWCE9V9gknIJPqKgLZwruE1phUm64cbyFJhR1PJ65wVnA236VlNrXVGlVxUny83jk9MlzZyxT4FXSsB/PUNlTp+mSP44q/wDBCY+LNerZFUQ/JnoGR1A8MZVUVceFdxhtSFRbnzOu4CUTY6mU4zkgLGRvgdameErqdHfveJcoTjFzDiCOYZLxUnqjsUg4AI9KbIuqNWq4058vJ45vX6C9lmnwNqXd4elLazGOVKSAlLad1KPYAdyasMR8yI6HSgoKgDynqKoNrhpQ6b1e3E+LjLbZOzQ/19TU5adSv3acluHEUYY/M+ryj/CO/wDlWsjPGj06L8/EUzRaK8ZkOPPiuxZTKHmHUlC21jIUDXsOlK9Wk9GdTAeIWgE2xxy2vqfVAloW3DkoeU2sA7qjrWnflOBn1G/UVQ7ZLvLcy63LUK4ca1Q1fCTV+MG40YJaC0NMNYytYW5grz5t9ulfVOoLHF1FaX7dLT5HR5Vjq2odFD3Br5w1TY5FvuYlOxLY5drc4I63bmtZixgfyyvDGylY5QCexG4xWG2ts9Wk+6v058P/AFfh0zy468nwdlQq7614r1LVorTqL+l63RLuqBNZSHW8oDrUlk9FAZGCMgHBwcg461Z3dKwuH8R+Yqau4X6c2qNHcUkIDST+ZSUjOMDqST2Hes1sU666akQn5MvxbxGR8akOlsOOtq/rElDZICAVYG/Qj0q1y37nKkuyblITJlymQ9FkJGG3GTunkHYDO46g9c9avdhX/vFHs5vMo8+q5MjXNLcllcGTnCyAHNS3CW0PwIUVMQK9VqIUR9AkfcVqVVbht+6xpdlNsDgIWr4oO48Tx/1c2Ppj2xVpq9IwpSlAKUpQClKUApSlAKUpQClKUApSlAKUpQCsz4iXHxb+lhSvwbfH8Qjtzrzk/wDCB960vnTzcvMObrjO9Y/xJSU3i+n+0w2R/wCHj+VAeUxk2zRlvh4xO1E6Jck9wynBSn5YKPuqqDd4kK4zn7TetN3iRcWpYchylJWYiWeYedt1JAbHhjChsSodzirzq+Y7cb+6iDLixXIsRqJDckJ5mkulHPuMjO5xgHtVOZmaqbE1u+3cSZCEhpMJqEGUJUs+RYUCecEA432zvg7D5tti6nWv5uDXcwlq0+PLC4Z0eWvsXFvBRpLPM03g9YG1Kl6gLKUNjMOEgDZDafzEfM4H+E+tafVDhautOkrdFsMKPIuDkFtLLymAAgOD83mJGTnOcZqcsGtrZfpHwaQ9EmYKgxISAVgdeUgkH75re2FqrahGkuS9eZV1Z78nIwC7caeIjWortDi3OGiPGmvstJMNBIQlZAGe+wryVxm4lDGbxDA7kQWzj6VXbgP/AImvx/7yk/8AVVXk6spGxA9zVBXv68ajipF/Ts6TpptE9I4u8Q5SShV4tb6T2MJtCvsoD+FRLfEbWttfKC8jMohtLbcZKDzk4BSMYzk1HKIX1U0f8Kv9K69KoCtY2Vn4kBtUjmLQKgFkAkbYx1ArwqbQrRg5yed1N/RdTpK2ppaI2rRWlHX2+Sc98SsEfFPcoT8S732HRCegFduvdWv6MnaaiWhFtktXSemA/wCICos+ZIyOVQ3wrofSrTolttu1sK23TzE+53P+dYXqjy3uEptAUf6fSSEg45t4+N652LZQlQ96q96c3ltnWhBVazg/hSenyZpmgtVSdZz9Uxbs1bo7FnmfBtqbSU+IOZacqKlEZ8o2964tZaYcQz/2c8GHd1Q3wkL8BzsBnYpV0xVE06mWhrXN0ithyRatRN3FUM+YSENqeLjfv5Co/wCGtclNQRoy3fu5wOREw2jHWNsoCQUH7YrptyzhCh73S7s4aprzO9ekqdXdXwvCx8k/5PnhziJrW4yE/joUYxLam3IyV+YHBKhjGf8AKpiPxe4ixgEC8WthI7CE2pX2SD/GoPVCEp1ZeGhISptMklLZ5sJyATtjHUmuNKgjotof4Vf6V2p7QrSgpxeN5J/U4ja0mtUXAcZuJRBxeIZHYmC2M16WrjZxEXqO0Q5dzhrjyprDDqRDQCUKcAOD22NVRpRUN8H3Ff2GB/SjT5/7zjf9VNe9vf15VFFyO9W0pKm2on2VWbcWrE3mPew3ltY+DmAbczashKj8iSM/3h6Var9rW22F/wCEUl6VLxzFiOkEpB6cxJAH+dQUvWdo1VBkWGbHk252c2WmVSAChTh/L5gTg5xjOKvtoWiuredF81p58igpT3JqRiE2GnS0256inS7LCZUpqJGZU+lTy4qMFQ8xH4iyecnzKPlFaLYB+89HXC3555dgd+KiqHUsLySn5bL/AOWqHdIrZfjSosfTsK7SWltSLreB/UIbAHK3uDznmPQjAT7VZOGd4aausJxDkdyLNhvwFOMKUpl7wweVaCrcpPh7Ek9ep61idiXMqdzTlL93df0wvVPi8vV4XOyuIJwaXLUtnDyd8Fq12IlX4FyjeKB28RGN/qkn7CtSrHdDgq1dYTjpHeUf/Dx/Oth5083LzDm64zvX0MqT+0pSgFKUoBSlKAUpSgFKUoBSlKAUpSgFQOurpKtGl5kqGrkkeRtC/wCwVKCeb6ZqerhvlpbvlolW51RQl9BSFDqk9QfoQD9KAy3hrom33W7T7vcX5bs+G8gNcshaVJynm8QkHKsnI322NOIz7bt1vS0qBShlDRIP6gncfxrklQbrYpRROg3FiQkcnxMJKyh5PspHb2O9dFn0ncdSyGw/AkQbO0rxX1yElC5GN+RKTvuepPbPegKNcrPc9U2EJjWm13RT7inHmbi6pCB5ClJSQD5gTkZGNvlXlZbO5ZY7Udqym0PB9yUqImUZIT4TeQoLPY8mcdqsNquLjMBtllxLBWkuuukfkTnsPXr9q/UWcId1YuEaQ8ZzSVKbTNSSh5JBChg9iCRt618/2XY3VxUVWo4qm5tpNvMsPXTOPTJaVqsILdXHH0JXh7YWdWvSWXZr7EaG22eWOoJW6pedySDsOX7mvPUcV7TFzkMIkLcdty25UZ9WAop6gHHyIPrX4dPD3TMeLqpV5u9qcfCsWmFJPOtSThTQAHNy59VAYx0qr6s1TqPXN5kzbLpx+NDdaSyky1hK1JTnfA6Zz03reuok8EOna1Jx3uC6tpL1KLPubJ1Je1FQSFz5CgM9MuKNHLhHA2cRk+p2q+/Eyorin7pwk01N5jzOOMDlcWeqlHOck/51Y9OX7g9eZAg3TSNvsE45/CuEZKUHfYBzpk+hxVFU2YpzcnLGfAuo16kYYjHex0afotTFlTmCSDJSfZtOf4nFfiNdBCukKbCj+PIjPJdAKipWAd+mANs9a+iLvoDTT0wwrZoq0pxjL64wCBn09fpXHM4daQsFvcZk2eFIdfI5mg0AFK7AJH+VdHsrim9OfT/fzUhyv01wJjTc633yyO29bviwZ7CkpUheOdpYIOCO4yRVI4jaXgaVmaLiW1T74d1AZ8g8ufDClNDOB+VACQBn03NcVzdf4XohFuEBapC3FqYaVgxMDOUfMkDl6EmrPYuLlqmx0qYusfzbcr5LSwfQgjH2qjo3VfZGbavByhya6ePRnvRqZfawfXTlwwR3Cq2C43rXAXKfgrF3cfZV4YIdSoPtk4UMKThzO3fFWe8SLbpXTca2NPFMC2R0oK3VDPIgbZPTJI/jUTfOLlqhx1KeujKuXYpYJdXnsMDYdO9VyyOu8T0znX4KHLXFcbU3GdVzfFApzzL9wcjHYiuta4r7YxbUYONPm30546sVquJOtPjpovBYMtk3P4q4ypU1jwZEh1TqgFFKsE7dcg7Y3FfpE6PkASUp9nU4/iM/yrfWeG2kb7b20wrPCZWwThlTQIQruCk/5V1WbQGmESxCueirSSc4eTGBQcevp9avY7K4JPTl0/z81PGO0ElojAEXCPjdxGR6HavxDuTP9J7GpKgoIuEdWPk4k1seo77wes0gwbVpGBqCcMfhW+KlaBvuC50yMds1XfHlyHEyLXwj01C5TzNOP+ZxCuqVDGMEf516UtmKE1JSzjwJcq9SUMSju56tL0epZrQw/qe+RYJkqZcuCnJUp9GOcJG5Cc99wB6V68RtORtLJZZamvvR5TSyA+oFbakY3BAG2/3FU7S+qNR6J1BGud7069IitMqYX8IoKUlKsb4PXGOm3WrWx/s91THk6nTebvdVsBPNaZsk8yFKPlbII5uXPoSOvWr1VE3gpalrUhHf4rqmmvQq14gyrpaXULtSro4HG5q4QS2S8Vtc4GHNscy0k9DjOK54NvvmmrFDN1cdXJjFpaVLcQrCigeIlISAEoCiQlPYCrLLuHxt1kTXpD4mLCS6ISSG2UgYSMDsAB19K4L/AHB52EtiQ4l5SEh1p4DHOnPceo2+9YK/2fc29V1abjKCmm8fFHL08Pzw0mUqsJx3XnOPky06JfbY1TZHFqAQ6y4ylR6cxRkD64xXpxJ0RbrZPi3e3vy2p8p1XiKMhalEgZ5wScpwcDbbcV/L/pSdZHV+FAkTrU4rxWXI6StbGd+VSRuMdiKjm4l6v73w1ugXF99Y8MypqVhDKfUqX2HoN6+gFWabw+u8u+aSgzJyueT52luYx4hQsp5vrirFUfp+zNaessO1sKK0RmwjnPVauqlfUkn61IUApSlAKUpQClKUApSlAKUpQClKUArhvl1bsdplXF1JWlhBUEjqo9APqSBXdUBrq1yrvpeZFhJ55HkcQjP5ylQVy/XFAZpLudzvcomZNuEiQoc/w0MrCGk+yUdvc711WbVtw0+82p+c/NtDqvCeRIUVrYztzJUd9j1B7Zr+cM9a261XWfabgxLanzHkFoCOtSlYHL4ZAGU4OTvtua/vEVhtm7XpKUgIWyh0gf2inc/wzQFOVAmO2tD0Nlb+EFl1De6hg5BA7jrUZqXUslDqHZtneZlvtKYit8+F+McYcAIyEg469c4q4aOQuKy5Ddz4jR5Tnr61C2WH/TDihNkrBVGtZEVkHpz/AKj981842RWq3F8rOcV+i5NS1yk3w44+qL5UoRpyry4Y1XXoS/DbhKFqF0u4+Jnvedbi9wknsK2KFpuDEbCQ0k49q92BEs1v8R91qOy2nK3HFBKUj3J2FZnrH9pHSWn/ABI9mLmoJqdgIp5WEn3dOx/whVfQ24U1roVkYV7yp3U5P8+iNKkWiAppRcbQlKQSVHYAetYPr/WnC6XeEWJx/wCMC1eG5NYbCo8dR23cz9ynIFZprfirqziAVtXOd8Lb1Ha3w8oaI/vnqv6nHsKpbvgNtFK+VKcdKg1b9Z3YLJprL2Xmo9pcT3Xyxy+Z9A27Ut/4OvCJMU7ddMOnyKJCnIfMRhSVdVJ9unpjvpFht6LiwjUcx9uQh5AdjlCuZAQdxg9/nWPcCLpcdbWK56XuMRyXb7cwFxZy0khKSceAVd/UegBHTFWDQcuTpfUD/D25SXG7bcSpdseUVKLTndoE7AEZI9/nUhYwpcuniUdxScpSg/jjzX7l/f3XjxiuN0h+fBt00rUmIuYptCB0XyoJz9+nyrP9O2W53bUjcW1tNKDMfL/iqwlOTzffJx9K2D9om2swNP6ZiNgIaE5QOOw8Oss0fqVemdTOuljxhNaPMgKAwQcjr8zWb20qkFPs1mWOfX84fI72yTpLPDJx3qy3K06jkRLo22kvR/wfDOUkJ823vkY+tX7gTLft8W6SStSoaZqW1IPRHMgHP3/zqnaq1IvUmpEygz4QhJSEoJByc5O4+lad+zva2LhYdURF4W1+8EhJ9U+H/pTYvaTUe0WJYz8/z+RdJKjpwL/e4abQ05qKI+3HaZQXJBWrlQUDc5PY+hrN7hqG/wDGaSY0EvWnSyDhRSeV2aQTlRUN0p9unz7e+uZUjVuoI/Dy3SXHLXbCldzeHMlTznZokbEAYJ9/lXdxJ0lc4un7HarUDFtz7ykz30oJSyhKMoKwP0bK9s8ua1NCkqs8N4T4+fP85shVanudLfSzUfDwXL5vj4L0t2jOHditUJKYSIq0JwFFpQVk+5Hf51cW7PDbTgMp+1fKGkZWodLRk6st7gDUaYmM4EZSl0lAXyLHQgjIz2OPavq+zXaNfLTEukRXNHlspeQT2ChnB9xU+5tewxh5RUWt97zlyWJceuc8zmnaagzWyktJ39qxniRwoMdZutoHw05k86Fo25sdjW3Wi9wL9Hdk22QmSw28tguo/KpaDhWD3AORkehr9XSEidEW2pIO1RJRT0kWFGtKnLfgz5s0tqaQppS4NndflMNhmW2FgrDwzlwgDJSTnp0xiveZDmi3KfmMrj5QllpDmyjk7kjt2r1uMY6N4nxHk5TGuhMZ4DGCr9J++KmNaIXMXHgtZK3nAkAfc/5V872nVq220HZwiv1mm5a5aT4ccceiLqVOEqca8eGNF06k/qDVsy7OLLc5+Fa21eEy2wooW/jbmJG5yegFRzVxu9id8eBNuMeQgeJ8NNKyh5PoUr7H1G9dmimG5GqrIhxIUhplx5KT05gjAP0zmv3xL1xbblOiWmAxLenxXVeIkx1pUCRjkAIyrJwdtthX0UoTTtP3lrUFlh3RhJQiS2F8h6oV0KfoQR9KkKrnD20S7HpKDDnJ5JPndW3nPhlayrl+Yzj51Y6AUpSgFKUoBSlKAUpSgFKUoBSlKAUpSgP5yJ5ublHN0zjesf4kkqvF9H9lhsD/AMPP862Gsy4i2/wdQIfUn8G4R/Dz/fRnI/4SPsaAi700mz6uK0YDE2I1JQRuDhHKf/Ln61lds1Je9J8PJmo7EGUy37iQ6+tsLDKFqI5gk7ZzyjfpmtNuLhuuioEvJM7T7vwckfqLCsBKvlsjf2VVV4Y2ZvVOgr5ppzHO+l9hGd8OZ5kHPsrl3rN2dl2G0riS/ek1659S6o1o+6pzWUpRz5amQXzUV81U6Hr/AHibclZyEvuEoT8kDyj6CowustEJKkpJ6DNdml7De9Y3huwWWEp64ElLoVsiOAcKU4f0gH/QZNfWWguCGm9Haeft8uMxdZ05oomzH2wS5kflQD+VA7Ab9zvUqna1KzbmzWXe2rWwioUIpvotD5RscKFdNQ2m33GWuHBly22H30Yy2hSsZGdh8+2c19b6e4FcPtOFDjOno8x9O/jTyZCs+uF5SPoBXyBeLO9abjcbLKyHoMhyMo98pUQD9cA19ecEdeDXehor0h0KukDESaD1K0jZf+JOD88+le9jupuDWqKz2mdWUadxTk9xovjUZmOyGWWm2mkjAQhISkD2ArGOOel3HLeblDTyy4axIZWOoKTnatrqs68hIl2Z0KSCCkg1YyipLDMhRqulNVFxRk3GXUDeqdAaLvaOkt4uKynGFeGQoY/3gayK0QP3tc5Sv3ZKnBoAJW20VoR6jbvUvf5y2+F9vtnOEm3X+SwOuUpLfMCR9VdKtunNRXOz2hiHA0w+phCdlpSrzn1O25NY3b9zUpd6mstrHHBdbkY5pLhl/TkZ9coJtVyY/wCzJMFLiTzLdaKEr9Bv3rVuCuoG9K6B1vel9Ib4cSAnOV+EAkY/3iKidSajud3tL8Sdpl5DK07rUlXk9xtsaqmnZa3eGdxtgWCblqGKweuVIDfMTjv0HWns/cVKuZTWGljjkOEZ7tJ8M+nM1/gZpdce1C4zU80uYsyXlnqVKOd6luOmsE2XTosUVRM25jkUlH5ks5wr6qPlHrk+lVy7cUVaHlwrFAbjNJQ2lyXIdQVkDlylptIIHMRgZJwM+xqI0zMjXO+vcRtbyUNxUOFUGN+ZUlxOyQ2jqUI7HoVbk7GvoNrauCU5LRcPF8jJ7Rv+3nKEX3pN5fJLn/SLyxoBNp4LzLNLShE1cZc54k7JkDzgZ9uVKfpWP2/iRfE6Fa0vHCokdCnFOOJJ8RTK1ZCD/ZGSR75A+cprniTd9fFSAVW2woXyhCd/EUOx6eIv+6PKnue9UdlU+JEksxn3TAdcQ5LCinzqAX4We+3n2G38Ks7ahLDdXV5z5f6Ul3cxbUaOUlHGeq/rxN94da30tozhzZo1wusduQppbyo7WXHAVuKVulOSOo64qQY496NfkhhxVwYbJwX3Y/kT7nBJA+lQGi+DGkrXpSLftQvSJwXETNdDznhstAo5yOVOCcZ7k59Ky3USE6ndl3m2W1u0WmCsNRWYcMkuKP5WzyDzLUN1FRwkdOwMSFGhVlJ6+ZPnXuKMYxWPBat4XXoXfjwln4WHdIzjbiEPtPtuJPMlQzkEY6jepnT7Kb3rdLisFiDEekrJ6AlPKP8AzE/Ss71bHn2zhzZrXckLalLeylleymkKcKkpPoQPt0rRNNg2vRtwuKsiZf3fhY4J3DCMpUr5br+6axm0bGNXatGS13FJ/bBrKVZ/8+Law239ke2hyU6usIB6x3kn5eHn+VbDyJ5ublHN643rLuHcH47Vz0tKfwLZG8IK7eIsjb6JB+4rUqvitFKUoBSlKAUpSgFKUoBSlKAUpSgFKUoBSlKAVXNfptp066biVghaTHLeOfxv08ufrn2zVjrMeKt3DF3isOH8KJGVJx6qUSB9gk/egKy23cn7u1Fs0dMqZKaLMqOo4acYOyvEP6QM7HqD0z0MFodMrQnEm7aen+Ralh9s42WD+oH0ORV/td/h8PrexFMRU/UFxbTKlICgkNBX5UqUc4AGwAB7nvVI4r3lV4+A1Km1LgXi2KA5m1eKiQyTuknAIIySNsbmo9Wn3lVXFfYmWkk96jLhJY+fFf18zd7Pa7VE8aZb7fDivTFeJIcYZShTyvVRA8x+dSVUPhtrSNfrUwtDoIWkdTuPar4DkZFe68CJJNPEuJ8p/tJaXNi1+3eGkYi3pkLJA2D7YCVD6p5D96rPCfX6+G+sWrg8pX7pmgR7ggdkZ8rmPVBOfkVCvpDjnopWtNATG4zfPcLefjYoA3UpAPMgf7ySofPFfHSJDL7IJUnChVVcqVKsqkeZvNjVKd/YO1qvVaf0f6CMvNyGkPMrS424kKQtJyFA7gg+lQ+rVpRaXeb0NYp+zPxUXJWNA3RxTq2W1OW147/hp3U0o/3Ruk+mR2FaPxU1CzarLIWtYAQgnrVnCopR3kYu5tZ0Kzovj9z57ujPxGmJayCWXNSOhO/lyGN8d87jP0ru0dr69Wtt21eAxLixgA246spWn+7sNx71132zuWfhLpWTJTyP3K5vzlhScKwpBCc+vlAOfQ1UrZp66325/F2yBMdiJBQ44ysICj2AJIzWQ23Ro1U1XxjGdevoXNR4y4cU8fTQsertd3i7IbtamWIkZ8HnW0sqUvHbcbCo+xt+Dp6M4OYMt6mZCt/LksbZ752OPrUfO0/dbHPVKukGW1HXhLTjygvl9iQTjerNpyzu3bhPqyTGSVv2y6MTkBKcqwlACsenlJOfQVzsSjRpLdoYxjOnX1OYP4XPi3j66Glar4PjXbDF1tsyPHmlpLbzUhJLTwH5TkbpUBt0Odq/Om/2ewH239VXb41DYCUxInMlBSOiVLPm5fYBNW/hjqBm72OO4hYIcQFDB9qu9bmN3VUNxPQyU7Ci6jnKOv8APkfOFqgWbU2vbs9fnGINgsKFluEnDaC2hZShoD02JUBuon3qmPR1v2C63dLXhR3bg2whIGEhXhvLKR8gpP3rd9TcCbJqK+O3VFxmwPiF+I+yyEFKlHqpJUDyk9+u9R/F3R0Cw8Lo8GzxfCiW6W26oDckK5kKWo9SSVgkmrGldQcoxjzwvL/6yprWNRQnKSWm8/F5/pEbxV1G5E4f6a05CJU/corCloT1U2lKQlP+JZT9jWkaS0+xobR8W2pKfFab533B/wDUeVutX36ewFfODmumXdRW67ykhf7it7Iajug4dcZaHKn5F05z6DNbZxD17Ft1g+K5yhK2UuBJ/N5hnHz3qLdxdKnGD4at+f8AiJ1g1XqyqLV6JeX+sy7WzcrX3Ei16ft/mX4hdWrGyAP1E+gANWuYzc4sh2JcY6YsuKyGYrCTlttkDCeQ/qBxuepPXHSoPhNc1WNudqVdqXOvFzJHM4rwkR2Qdkg4JJOATt0A96vkrU0LX0N+H8GqDfoLapMdClBYdSn8yUq2zkdQQOx7VU0od51Hxf2L67klu0VwisfPi/XT5Fl4bItadLsm2FxRK1GUXceIX/1c2Ppj2xVprLOFdxxqS4REH8GZFTKCfRaVBJP1Ch9hWp17kMUpSgFKUoBSlKAUpSgFKUoBSlKAUpSgFKUoBWQ8coLsSTAvPKTDcSmK+oDZBC+YZ+YKh9K16ue4W+JdYT0KdHbkxn0lDjTgylQPrQFEs2grdqK9Xy/3pDslUia41GQHVIShpvCAfKRkkpP0xUDqfTzdkuD1qW4p+G+z4rJdOVJTkgpJ74Pf0NSdy1jK0VeF6aK48COhAcgyJUdx9t1s9QpSVBQUFZBOFdjtUFJtk7U11Vcr5rbTyI60hB+CWrmQ2N+VCVdDudznc1wCoRrTd+G9vhart6HJGnphPxSEjeG4FlPNgblBABz749M7Lo/iBAvkNpaH0LCgCCDXHcNZWuDZhZtOwBNaQz4CS+ghhKcY3zuv5d/Wshc0FeLVAOoNJyi2WVctwg4JSwsfrCRvyEbj03HQV4Tn2K3sZj9v8J6lC50m8T68n59H48+fU+m2323k5QsHPvVWlcKdAynXHpGkbGpxxRWtXwiAVE9TsKxm18VtTWxpPx1lluoAB8WL+Ik/apB7jbcZSfCjWa7OunI5RHV1HX7V5q+tpx3lNY8wrC6i+7F/L+0aUzpvRGg3nbjZrFbLfMLZbLzLQCuXuAe3Ssvn/GcYNZtafhc5tcdwO3GQM8iUA/1eR+pXQf8ApUDcrrqTUMpkX9UiwWh1QDrqUFx8pI6JSO5/hV00omJw5yrT9wanwiPFe5FbyEDrzp6ocA/942rildUrjSlJNeH59Tu4O2faVHmfJcceLf2R+P2oWEQtMabjR0+Ew1KU2kJ/QgN4AHyFQmn5uqotojM26zxDESgeGQRuPX81WL9peZHfsum+U+J40tSkJSMlQLe2B9ay3TeqNV2J5NtjRJfwBBKTIiOK8I+gOOlZf2ot5VniKi8a4l+cT1tHimpNlv1FO1VJtElq5WiImKpB8QkjYf8AFU5+y+w3M01qaPIT4rLstLakq/UktYIPzFZpqHU+qb845Alw5YgpwSWIjiQ789ulaf8AsxymWrLqYqPhhualSkqGCkBoZ2+lPZe2lRbUlFN64jwF48095MjbWuXwg1i7p2cVi1yHC7bZBzyKQTnw8n9Seh/9a3C0X2NcmEqS4nJHrWQaxTG4iPhu+XBqBDQPGQpat46DsPDT1W4f/e2BVQtl41NpyS8mwqf1BaGllLTqk+G+AB0Uk9x/GtRUu6VtpVkkvPh5/wAHi6Xvffh8fNdfFPh5rrwPqIKB6EVyXNqFLhPRZ6G3ozyC262sZC0kbg1hLfG+4Rk+FJst3ad2HKqOc5PT71FXjixqW5sq+Cs8ppBB/Fk/hpH3rtK/t4rec19Tz/5tw9HDHnovUktTaG0NpiQucuZOdjNHnEN51JbyNwCccyh7E7+9Q/7ku3EeHL1XckOR9PwyPhW1AZlr5wnOOyACd/bHrjxjcP7xdoA1DquQpYdPLb4JBAfX/bKTuGwNz67Doa2K3aztk2zmz6hgCE2pnwFFhBLBTjG2N0fLt6179vO6SlNvd8eZ0p06FkmqGN981wXl1fjy5dSt6d0+m/3dm0JcVHgsMeM+WjhSk5ASgHtk9/QVYbzoG3advVjv9kbcjKjzW2pKC6paVtOZQT5icEFQ+maq7Nrm6bvCbrY9a6fUyhJbxNWrmW2d+VaU9TsNxjcVO23WUrWt5RpkORp8daC5OkRY7jDbTY6BKlKKioqwAcJ7neu5FI/gnCen3S433lIhtoMNhR6LJXzKx8gEj61r1c9vt8S1QmYUGO3GjMpCG2mxhKR7CuiuQKUpQClKUApSlAKUpQClKUApSlAKUpQClKUApSlAQ+p9J2vVsJMa4tKJbPM082eVxpXqk/yOxqkHhPd4a8Qb1Dea7fExyFj6pOD9hWn0oDOo3C24LbcXPv2XeRXhIjM8iErxsVEkkjPYYqtW+4XKw3dQwId2j+R9hzdD6f5pPUEf61tVRGodK2rUzKUT2D4rf9U+2eV1r5K/kcj2oDNLhAsd4cM61ykacuxOXIsg8sZ5XqFDYZ9R9RXA3f5dreTFu7KmFn8q+YKbc90rGx+hqzTeGd7jBXwF0iTmuzcxsoV8uZOQfsKq1409JtzakXuyOxGFHBkNELZz2ypPT64rN7W9mLW+zLG7LqiXQvJ09OKOi7RmL9FaLKm1rbVzhKjgK2xjPY+hqt3WPcfE/dsGJ8PImJKFyJK0gBI645etTNh0q1KnC3NXR6A+4lS4zqvxGnMDJSoHBBxvkHGAdvWszb8txx1mXGM2O0spRJbSeVwA45hncA1Q0Nn7V2XDsqMVOKzh4y45444EqVWhWe9J4Z+2NGayRJYlO3iLJcj/ANR47ynEs7Y8mQcbbVL/ALv4g/8A3S2/b/8AzULAmWeeVpYjylqbGVpbCzyD1OOldgdsqNlSZbfsXVjH8az1373OWbiOX4wz/JKh2aXdfqdxt/EDH/zS2/Y//wA1Dr0XrJuQ/Jj3iJFXJIL4ZeU2l7bHmwBnbauou2Vewky3P7virOf41xXCZaIJQl6PKSpwZQlwLHOPUZ61zZ+9wlm3jhvpDH8ie413n6kjbW5zzio0uGXpcMeF40daSlQ6jPN0qfs7DNgivLkrbS68vxChByEDGAM9z6mqbE1A62tpiNHMGO6tKVyXEnlbBOOYgbkCrPfdIsRJxt790fnvtpSuS6n8NpvIyEpAyScb5JxgjatDX2ftTakOyrRjCLxl4xKWOGSLGrQovMXlno7qGZdnlRbOwp9Y2UvmCW2/dSzsn6mpC2WuxWVxM+7Sm9R3cHLcWOeaMwr1Kjscep+gqPs+n5VxaSixWJyUwk4Eh0hDOe+FK6/TNWiHwyvssD94XWJAaPVuG2Vrx6cysAfY1fbK9mrWwxLG9LqyLXvJ1dOCIG5XK5367IQkCZd5A5GGG9kMJ/kkdST/AKVZpHC24NtNqg378XkSHUSWedCl43KSCCAT23q3ad0patMMqRb2D4rn9bIcPM67/vK/kMD2qXrRkQy//ZNd5y8Tr1EZa7/DRyVn5FRwPsau+l9JWvSMJUa2sqBcPM884eZx5Xqo/wAhsKmaUApSlAKUpQClKUApSlAKUpQClKUApSlAKUpQClKUApSlAKUpQClKUBXuIN1mWXR1znQFckltsJQvGfDKlBPN9M5+lV2wa6tR0axEmJkvzURvBdZcQpZfXy4JKzsQo75J71fpcRifFdiymkvMPIKHG1DIUkjBBqgr4PssrIt9/nxY56NLQlwpHoFHB++aAzy6qkRYTDEZRMiO0pTi0ndCOXkJ/wCbH1rsXEZYsxCW0+VvI29q01jhxbIWn7lbWFOuybgyW3Jb55nCceXoMAA74ArNbe4tTTtvmILUuOSy80rqlQ2NAafw2sEOxaSgfDNoDstpMl90Ddxaxnc+2cD2FWZTSF/mQlXzGay/SmvP6LQk2q8R5DkRjaPJZTzlKOyVJ67diM7Vxa04xIu0N6x6Rh3CVOlILan0sKBaQdiUpHmKvfAAoDXUtNo/KhKfkKrXEeww75pOd8S2guxGlSWHCN21pGdj74wfY1R9FcYkWmEzY9XQ7hFnRUBtL6mFEuoGwKknzBWO+CD1ru1Vrv8ApRCVarOw+3Ee2kSXk8hUj+ylPXfuT2oCqrhMSLNhTaRzN56e1clpVJl211mSo/EPspUhaj+dATyA/wDLj6V13V9aWmrbCQXpkkhllpPVSjsK05zhzbJWnrZbH1utSbewltuWweVYOPN12IJ3waAib9rq1J0a/Ehpkx5q4vgtMNoUgsL5cAhQ2ASdwQe1WHh5dpl80ba59wVzynGylxeMeIUqKeb64z9arw4PsyFhNxv0+THHVpCEt8w9CoZP2xV+hxGIEVmJFaSywygNttpGAlIGABQHrSlKAUpSgFKUoBSlKAUpSgFKUoBSlKAUpSgFKUoBSlKAUpSgFKUoBSlKAUpSgFKUoBVV1bw/hamdE1l5UC5JHKJLachYHQLT+oe+x96tVKAw+WzJtc6ZZ7itp2TGCcrbB5VhSQQRn51eOENqhRNLieyhBlTHnFPuY82UrKQnPoABt7n1qP4qaYlqfa1LbWVPKZb8KYygZUpsEkLA74yc+3yqk6b1jctOqdcs78d6LIVzrjPglHN/aBBBBoDR+LlrhStMGe8hAlQ3W1MOY83mWElOfQgnb2HpVDiIk3a4QrLbVtNSZIV+I4DyoCUkknHyrh1RrW5ahLa7u/HZjMHnRGYBCOb+0SSSTV14TaVltvO6mubKmVvN+FDZWMKS2SCVkdubAx7D3oCwaQ4eQdMPGe88q4XNaeUyXE4DYPUIT+ke+5PrVspSgFKUoBSlKAUpSgFKUoBSlKAUpSgFKUoBSlKAUpSgFKUoBSlKAUpSgFKUoBSlKAUpSgFKUoBSlKAVV7xw00ten1SH7aGX1nKnIy1NFR9SEkAn3xVopQFXs/DLS1lkJksWxL0hByl2StTpSfUcxIB9wKtFKUApSlAKUpQClKUApSlAKUpQClKUApSlAKUpQClKUApSlAKUpQClKUApSlAKUpQClKUApSlAKUpQClKUApSlAKUpQClKUApSlAKUpQClKUApSlAKUpQClKUApSlAKUpQClKUApSlAKUpQClKUApSlAKUpQClKUApSlAKUpQClKUApSlAKUpQClKUApSlAKUpQClKUApSlAKUpQClKUApSlAf/9k="
ESCUDO_COLOR_BYTES = base64.b64decode(ESCUDO_COLOR_B64)
# Escudo en blanco puro (255,255,255) y opaco, fondo transparente
# (WebP, alto 320 px, unos 28 KB). Pablo envió su escudo blanco el
# 25/12/2026 («Este es blanco blanco»); el archivo llegó todo blanco
# porque se perdió la transparencia al enviarlo, así que la forma se
# toma de su monocolor blanco sobre burdeos y se pinta en blanco puro.
# Va directamente sobre la cabecera burdeos oscuro, sin medallón.
ESCUDO_BLANCO_B64 = (
    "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"
    "AAAAAAAAAA=="
)
# Escudo monocolor burdeos pequeño (WebP, alto 96 px, unos 7 KB), la misma
# forma que el blanco de la cabecera pintada en burdeos #800020. Va en el
# pie de página y en el estado vacío, sobre el fondo crema.
ESCUDO_BURDEOS_B64 = (
    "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"
)

# --- Tres toques profesionales aprobados por Pablo el 26/12/2026 (maqueta):
# pie discreto, confirmación en burdeos al guardar y estado vacío cuidado.
# Solo acabado: no cambia contabilidad, datos ni velocidad. ---
def pie_pagina():
    """Pie discreto abajo: línea fina, escudo burdeos en pequeño y nombre.
    En pantallas estrechas se ve la versión corta."""
    _anio = ahora_madrid().year
    st.markdown(
        "<div class='pie-hermandad'>"
        f"<img src='data:image/webp;base64,{ESCUDO_BURDEOS_B64}' alt=''>"
        f"<span class='pie-largo'>Hermandad de Nuestra Señora de los Desamparados · Área de Mayordomía · {_anio}</span>"
        f"<span class='pie-corto'>Desamparados · Mayordomía · {_anio}</span>"
        "</div>",
        unsafe_allow_html=True,
    )

def mostrar_aviso_ok():
    """Confirmación en burdeos con el estilo de la hermandad, en vez del
    aviso genérico. Devuelve True si había aviso que mostrar."""
    _mensaje = st.session_state.pop("mensaje_ok", None)
    if not _mensaje:
        return False
    st.markdown(
        "<div class='aviso-burdeos'>" + html.escape(str(_mensaje)) + "</div>",
        unsafe_allow_html=True,
    )
    return True

def estado_vacio_movimientos():
    """Cuando no hay movimientos: escudo en tono suave y texto cuidado,
    en vez de un hueco en blanco o un aviso genérico."""
    st.markdown(
        "<div class='estado-vacio'>"
        f"<img src='data:image/webp;base64,{ESCUDO_BURDEOS_B64}' alt=''>"
        "<div class='estado-vacio-titulo'>Todavía no hay movimientos en este periodo.</div>"
        "<div>Cuando registres el primer asiento, aparecerá aquí.</div>"
        "</div>",
        unsafe_allow_html=True,
    )

# --- Tres toques de confianza aprobados por Pablo el 26/12/2026 (maqueta):
# saludo con fecha y cargo, ayuda breve «?» en cada apartado y tarjeta de
# última copia. Solo dibujan datos que la app ya tiene: sin consultas
# nuevas, sin tocar contabilidad ni velocidad. ---
_DIAS_ES = ["Lunes", "Martes", "Miércoles", "Jueves", "Viernes", "Sábado", "Domingo"]
_MESES_ES = ["enero", "febrero", "marzo", "abril", "mayo", "junio", "julio",
             "agosto", "septiembre", "octubre", "noviembre", "diciembre"]

def fecha_larga_es(fecha):
    """«Sábado 26 de diciembre de 2026» desde una fecha, en español."""
    return (f"{_DIAS_ES[fecha.weekday()]} {fecha.day} de "
            f"{_MESES_ES[fecha.month - 1]} de {fecha.year}")

def saludo_fecha_cargo(cargo):
    """Línea fina bajo la cabecera: fecha de hoy en Madrid y cargo."""
    _cargo = html.escape(str(cargo or "Junta").strip() or "Junta")
    st.markdown(
        "<div class='saludo-fecha'>"
        f"<b>{fecha_larga_es(ahora_madrid().date())}</b>"
        f"<span class='saludo-cargo'> · {_cargo}</span></div>",
        unsafe_allow_html=True,
    )

def titulo_con_ayuda(titulo, ayuda):
    """Título del apartado con su ayuda breve «?» plegada: solo se abre
    si se toca, para quien entra por primera vez o en solo lectura."""
    st.markdown(f"<div class='titulo-apartado'>{html.escape(titulo)}</div>", unsafe_allow_html=True)
    with st.expander("❓ ¿Para qué sirve este apartado?", expanded=False):
        st.markdown(
            "<div class='ayuda-apartado'><span class='ayuda-signo'>?</span>"
            f"<span>{html.escape(ayuda)}</span></div>",
            unsafe_allow_html=True,
        )

def tarjeta_ultima_copia_html(fecha_guardada, hoy=None):
    """Tarjeta de última copia de la maqueta: verde si es reciente
    (un mes o menos) y ámbar si hace más de un mes o no consta ninguna.
    Usa la fecha ya guardada al descargar la copia integral."""
    _hoy = hoy or ahora_madrid().date()
    _txt = str(fecha_guardada or "").strip()[:10]
    try:
        _fecha = datetime.strptime(_txt, "%Y-%m-%d").date()
    except Exception:
        _fecha = None
    if _fecha is None:
        return (
            "<div class='tarjeta-copia copia-aviso'>"
            "<div><div class='copia-etiqueta'>Última copia de seguridad</div>"
            "<div class='copia-fecha'>Sin copia registrada</div>"
            "<div class='copia-estado'>⚠ Todavía no consta ninguna copia — conviene hacer una</div></div>"
            "<div class='copia-pastilla'>Toca hacer copia</div></div>"
        )
    _dias = (_hoy - _fecha).days
    if _dias > 30:
        return (
            "<div class='tarjeta-copia copia-aviso'>"
            "<div><div class='copia-etiqueta'>Última copia de seguridad</div>"
            f"<div class='copia-fecha'>{_fecha_es(_txt)}</div>"
            "<div class='copia-estado'>⚠ Hace más de un mes — conviene hacer una copia</div></div>"
            "<div class='copia-pastilla'>Toca hacer copia</div></div>"
        )
    return (
        "<div class='tarjeta-copia copia-ok'>"
        "<div><div class='copia-etiqueta'>Última copia de seguridad</div>"
        f"<div class='copia-fecha'>{_fecha_es(_txt)}</div>"
        "<div class='copia-estado'>✓ Reciente — estás cubierto</div></div>"
        "<div class='copia-pastilla'>Al día</div></div>"
    )

def _id_ultimo_asiento(conn):
    """Nº del asiento recién guardado, para la confirmación. Si no se puede
    leer, devuelve None y la confirmación sale sin número, sin romperse."""
    try:
        _cur_id = conn.cursor()
        _cur_id.execute("SELECT MAX(id) FROM contabilidad")
        _fila_id = _cur_id.fetchone()
        return int(_fila_id[0]) if _fila_id and _fila_id[0] is not None else None
    except Exception:
        return None

def mensaje_asiento_guardado(id_asiento, importe, concepto, cuenta, forma_pago, fecha_es, pendiente=0):
    """Confirmación como la de la maqueta: ✓ Asiento nº 48 guardado ·
    115,00 € · Taskilla · Caja · Efectivo · 26/12/2026"""
    _cabecera = f"✓ Asiento nº {id_asiento} guardado" if id_asiento else "✓ Asiento guardado"
    _partes = [_cabecera, fmt_eur(importe)]
    if str(concepto or "").strip():
        _partes.append(str(concepto).strip())
    _partes += [str(cuenta), str(forma_pago), str(fecha_es)]
    _mensaje = " · ".join(_partes)
    if pendiente and float(pendiente) > 0:
        _mensaje += f" · ⏳ pendiente {fmt_eur(pendiente)} en este mismo asiento"
    return _mensaje

# Icono en pantalla de inicio (Android): el <link> inyectado con
# st.markdown cae en el cuerpo de la pagina, no en el <head>, y Chrome
# lo ignora al crear el acceso directo (salia el icono de Streamlit).
# Se inyecta con un componente que escribe en el <head> del padre:
# manifiesto propio (static/manifest.json, servido con
# enableStaticServing) con el escudo burdeos, icono y color burdeos.
# Streamlit Cloud puede imponer su propio manifiesto; si lo hace, el
# acceso saldra con su icono y habra que usar un acceso personalizado.
# Solo aspecto: no toca contabilidad ni datos.
try:
    import streamlit.components.v1 as _components
    _components.html(
        """
        <script>
        (function () {
          try {
            var doc = window.parent.document;
            doc.title = "Mayordom\\u00eda \\u00b7 Desamparados";
            doc.querySelectorAll('link[rel="manifest"]').forEach(function (l) { l.remove(); });
            var man = doc.createElement("link");
            man.rel = "manifest";
            man.href = "/app/static/manifest.json";
            doc.head.appendChild(man);
            [["icon", "/app/static/icon.svg"], ["apple-touch-icon", "/app/static/icon.svg"]].forEach(function (par) {
              var l = doc.createElement("link");
              l.rel = par[0]; l.href = par[1];
              doc.head.appendChild(l);
            });
            var meta = doc.querySelector('meta[name="theme-color"]');
            if (!meta) { meta = doc.createElement("meta"); meta.name = "theme-color"; doc.head.appendChild(meta); }
            meta.content = "#800020";
          } catch (e) { /* sin acceso al padre: se queda el icono de Streamlit */ }
        })();
        </script>
        """,
        height=0,
    )
except Exception:
    pass
st.markdown("""
<style>
/* Aspecto profesional aprobado por Pablo el 25/12/2026 (maqueta) y
   fondo blanco aprobado el 29/12/2026: fondo blanco verdadero,
   cabecera burdeos oscuro con línea dorada, escudo en blanco sin
   medallón, marca de agua suave centrada y tarjetas blancas con
   borde fino dorado/burdeos y sombra para no perderse sobre blanco.
   Solo aspecto: no cambia datos, apartados ni velocidad. */
.stApp, [data-testid="stAppViewContainer"] { background-color: #FFFFFF; }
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
    border: 1px solid #D8C49A !important; border-radius: 14px;
    min-height: 62px; font-size: 16px; font-weight: 700;
    box-shadow: 0 3px 8px rgba(74, 0, 19, 0.10); }
div[class*="st-key-apartado_btn_"] button:hover { background: #F7E8EC !important; color: #800020 !important; }
div[class*="st-key-apartado_btn_"][class*="_activo"] button {
    background: linear-gradient(180deg, #8A0023, #6E001B) !important;
    color: #FFFFFF !important; border-color: #6E001B !important; }
div[class*="st-key-apartado_btn_"][class*="_activo"] button:hover {
    background: linear-gradient(180deg, #6E001B, #5C0017) !important; color: #FFFFFF !important; }
/* Idea 4 (26/12/2026): icono de apartado dentro de un circulito */
div[class*="st-key-apartado_btn_"] button [data-testid="stIconMaterial"] {
    background: #F7E8EC; color: #800020; border-radius: 50%;
    padding: 8px; font-size: 22px !important; line-height: 1; flex: none; }
div[class*="st-key-apartado_btn_"][class*="_activo"] button [data-testid="stIconMaterial"] {
    background: rgba(255,255,255,0.20); color: #FFFFFF; }
/* Idea 2 (26/12/2026): etiqueta de color en la tarjeta del asiento */
.etiqueta-asiento {
    display: inline-block; border-radius: 999px; padding: 3px 12px;
    font-size: 13.5px; font-weight: 700; margin-top: 6px; }
.etiqueta-ingreso { background: #DCF2E3; color: #1E7A46; }
.etiqueta-gasto { background: #F7E8EC; color: #800020; }
/* Chip de estado (26/12/2026): ámbar pendiente/fraccionado junto a la etiqueta */
.chip-estado {
    display: inline-block; border-radius: 999px; padding: 3px 12px;
    font-size: 13.5px; font-weight: 700; margin-top: 6px; margin-left: 6px; }
.chip-pendiente { background: #FEF3C7; color: #92400E; border: 1px solid #F59E0B; }
.chip-liquidado { background: #DCFCE7; color: #166534; }
.importe-ingreso { color: #1E7A46; }
.importe-gasto { color: #800020; }
/* Ideas 2 y 3 ultimas ideas (26/12/2026): buscador protagonista en el
   Libro Diario e importes alineados como en un banco (columna a la
   derecha, digitos tabulares para que los centimos queden en columna). */
.importe-asiento {
    text-align: right; margin: 0; white-space: nowrap;
    font-size: 22px; font-weight: 800; line-height: 1.25;
    font-variant-numeric: tabular-nums;
    font-feature-settings: "tnum" 1; }
.importe-desglose {
    text-align: right; color: #4B5563; font-size: 13px;
    font-variant-numeric: tabular-nums;
    font-feature-settings: "tnum" 1; }
.ultimo-movil {
    display: flex; justify-content: space-between; align-items: baseline;
    gap: 12px; }
.ultimo-movil .importe-asiento { font-size: 19px; flex: none; }
div[class*="st-key-f_texto"] div[data-baseweb="input"] {
    border: 2px solid #800020; border-radius: 14px;
    background: #FFFFFF; min-height: 58px;
    box-shadow: 0 3px 10px rgba(74, 0, 19, 0.10); }
div[class*="st-key-f_texto"] input {
    font-size: 18px !important; min-height: 54px; color: #2B2B2B; }
div[class*="st-key-f_texto"] [data-testid="stIconMaterial"] {
    color: #800020; font-size: 30px !important; }
div[class*="st-key-btn_filtros_diario"] button {
    background: #F7E8EC !important; color: #800020 !important;
    border: 1px solid #E3C4CC !important; border-radius: 12px;
    min-height: 58px; font-size: 16px; box-shadow: none; }
div[class*="st-key-btn_filtros_diario"] button:hover {
    background: #F1D6DD !important; color: #5C0017 !important; }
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
    padding: 34px 24px 28px 24px; margin-bottom: 18px; text-align: center;
    box-shadow: 0 6px 18px rgba(74, 0, 19, 0.28); }
/* Acceso como puerta de la hermandad: escudo blanco grande sobre burdeos */
.escudo-acceso {
    height: 215px; display: flex; align-items: center; justify-content: center; }
.escudo-acceso img { height: 100%; width: auto; max-width: 100%; object-fit: contain; }
.linea-dorada-acceso {
    width: 150px; height: 2px; background: #C9A227; margin: 16px auto 0 auto; }
.cabecera-ejercicio {
    background: #FFFFFF; border: 1px solid #D8C49A; border-left: 6px solid #C9A227;
    border-radius: 16px; padding: 14px 18px; margin: 4px 0 14px 0;
    box-shadow: 0 3px 10px rgba(74, 0, 19, 0.08); }
.cabecera-ejercicio .titulo-ej {
    font-family: Georgia, "Times New Roman", serif; font-size: 23px;
    font-weight: 700; color: #5C0017; line-height: 1.2; }
.cabecera-ejercicio .sub-ej { font-size: 14px; color: #6B5D54; margin-top: 4px; }
.semaforos-ej { display: flex; flex-wrap: wrap; gap: 8px; margin-top: 12px; }
.semaforo-ej {
    display: inline-flex; align-items: center; gap: 7px; font-size: 13px;
    font-weight: 700; color: #4A0013; background: #F7F3F0;
    border: 1px solid #E7DDD8; border-radius: 999px; padding: 5px 12px; }
.semaforo-ej .punto { width: 11px; height: 11px; border-radius: 50%; display: inline-block; }
@media (max-width: 700px) { .escudo-acceso { height: 168px; } }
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
    background: #FFFFFF; border: 1px solid #D8C49A; border-left: 6px solid #800020;
    border-radius: 16px; padding: 16px 20px; box-shadow: 0 4px 14px rgba(74, 0, 19, 0.12); }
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
    background: #FFFFFF; border: 1px solid #D8C49A !important;
    border-radius: 16px; box-shadow: 0 4px 14px rgba(74, 0, 19, 0.11);
    padding: 6px 10px; margin-bottom: 12px; }
div[data-testid="stExpander"] {
    background: #FFFFFF; border: 1px solid #D8C49A; border-radius: 14px;
    box-shadow: 0 3px 10px rgba(74, 0, 19, 0.09); }
div[data-testid="stExpander"] summary { font-weight: 700; color: #4A0013; }
/* Campos de formulario */
div[data-baseweb="input"], div[data-baseweb="select"] > div, div[data-baseweb="textarea"] {
    background: #FFFFFF; border-radius: 12px; border-color: #E3D5CC; }
div[data-testid="stMetric"] {
    background: #FFFFFF; border: 1px solid #D8C49A; border-left: 6px solid #800020;
    border-radius: 16px; padding: 14px 18px; box-shadow: 0 4px 14px rgba(74, 0, 19, 0.12); }
div[data-testid="stMetricValue"] { font-size: 28px; font-weight: 800; color: #4A0013; }
div[data-testid="stMetricLabel"] { font-size: 13px; font-weight: 700; letter-spacing: 1px; color: #6B7280; text-transform: uppercase; }
.stRadio > label, .stCheckbox > label, .stToggle > label { font-weight: 700; color: #4A0013; }
div[data-testid="stAlert"] { border-radius: 14px; }
hr { border-color: #E3D5CC; }
/* Tres toques profesionales (26/12/2026): aviso burdeos, pie y estado vacío */
.aviso-burdeos {
    background: linear-gradient(135deg, #5C0017, #800020); color: #FFFFFF;
    border-left: 6px solid #C9A227; border-radius: 14px;
    padding: 14px 18px; margin: 6px 0 14px 0; font-size: 16px; font-weight: 700;
    box-shadow: 0 3px 10px rgba(74, 0, 19, 0.22); }
.pie-hermandad {
    border-top: 1px solid #E3D5CC; margin-top: 34px; padding-top: 14px;
    display: flex; align-items: center; justify-content: center; gap: 10px;
    color: #8A6D5A; font-size: 13.5px; letter-spacing: 0.3px; text-align: center; }
.pie-hermandad img { height: 30px; width: auto; opacity: 0.9; }
.pie-corto { display: none; }
.estado-vacio {
    background: #FFFFFF; border: 1px dashed #E3C4CC; border-radius: 16px;
    padding: 30px 20px; margin: 10px 0; text-align: center; color: #6B7280;
    font-size: 15px; }
.estado-vacio img { height: 74px; width: auto; opacity: 0.32; margin-bottom: 12px; }
.estado-vacio-titulo {
    font-family: Georgia, "Times New Roman", serif; font-size: 19px;
    font-weight: 700; color: #800020; margin-bottom: 6px; }
/* Tres toques de confianza (26/12/2026): saludo, ayuda y última copia */
.saludo-fecha {
    border-bottom: 1px solid #E3D5CC; padding: 2px 2px 10px 2px;
    margin: 0 0 14px 0; font-size: 16.5px; color: #800020; }
.saludo-cargo { color: #6B7280; font-weight: 400; }
.ayuda-apartado { display: flex; gap: 12px; align-items: flex-start;
    font-size: 15.5px; color: #2B2B2B; line-height: 1.45; }
.ayuda-signo {
    flex: none; width: 30px; height: 30px; border-radius: 50%;
    background: #800020; color: #FFFFFF; font-weight: 800;
    display: flex; align-items: center; justify-content: center; }
.tarjeta-copia {
    background: #FFFFFF; border-radius: 16px; padding: 16px 20px;
    margin: 8px 0 14px 0; display: flex; align-items: center;
    justify-content: space-between; gap: 14px; flex-wrap: wrap;
    box-shadow: 0 3px 10px rgba(74, 0, 19, 0.08); }
.copia-ok { border: 1px solid #A7D8B8; border-left: 7px solid #1E7A46; }
.copia-aviso { border: 1px solid #EBCB7A; border-left: 7px solid #B45309; }
.copia-etiqueta { font-size: 13px; font-weight: 700; letter-spacing: 1.2px;
    color: #6B7280; text-transform: uppercase; }
.copia-fecha { font-size: 30px; font-weight: 800; color: #2B2B2B; margin-top: 2px; }
.copia-estado { font-size: 15.5px; font-weight: 700; margin-top: 2px; }
.copia-ok .copia-estado { color: #1E7A46; }
.copia-aviso .copia-estado { color: #92400E; }
.copia-pastilla { border-radius: 999px; padding: 8px 22px;
    font-size: 15px; font-weight: 800; white-space: nowrap; }
.copia-ok .copia-pastilla { background: #DCF2E3; color: #1E7A46; }
.copia-aviso .copia-pastilla { background: #FEF3C7; color: #92400E; }
@media (max-width: 700px) {
    .saludo-fecha { font-size: 15px; }
    .copia-fecha { font-size: 25px; }
    .pie-largo { display: none; }
    .pie-corto { display: inline; }
    .pie-hermandad { font-size: 12.5px; }
    .aviso-burdeos { font-size: 15px; }
}
/* Giro serio aprobado por Pablo el 26/12/2026 (maqueta): portada de
   inicio, titulos serif con linea dorada y tarjetas con acabado
   bancario. Solo aspecto y navegacion: sin consultas nuevas. */
.titulo-apartado {
    font-family: Georgia, "Times New Roman", serif; font-size: 27px;
    font-weight: 700; color: #4A0013; line-height: 1.2;
    display: inline-block; border-bottom: 3px solid #C9A227;
    padding-bottom: 5px; margin: 6px 0 12px 0; }
.titulo-inicio {
    font-family: Georgia, "Times New Roman", serif; font-size: 46px;
    font-weight: 700; color: #5C0017; line-height: 1.1;
    display: inline-block; border-bottom: 4px solid #C9A227;
    padding-bottom: 8px; margin: 4px 0 16px 0; }
.titulo-inicio .ejercicio { color: #6B5B52; font-size: 30px; font-weight: 400; }
.titulo-apartados-inicio {
    font-family: Georgia, "Times New Roman", serif; font-size: 30px;
    font-weight: 700; color: #5C0017; display: inline-block;
    border-bottom: 3px solid #C9A227; padding-bottom: 5px;
    margin: 18px 0 14px 0; }
.tarjeta-total { background: linear-gradient(135deg, #5C0017, #4A0013);
    border: 1px solid #C9A227; border-left: 1px solid #C9A227;
    box-shadow: 0 6px 16px rgba(74, 0, 19, 0.25); }
.tarjeta-total .etiqueta { color: #E8C96A; }
.tarjeta-total .cantidad { color: #FFFFFF; }
.pendientes-ambar {
    background: #FEF3C7; border: 1px solid #EBCB7A; border-radius: 14px;
    padding: 15px 20px; margin: 4px 0 8px 0; color: #92400E;
    font-size: 17px; font-weight: 700;
    box-shadow: 0 3px 10px rgba(146, 64, 14, 0.14); }
div[class*="st-key-inicio_card_"] button {
    background: #FFFFFF !important; color: #2B2B2B !important;
    border: 1px solid #D8C49A !important; border-radius: 16px;
    min-height: 112px; text-align: left;
    box-shadow: 0 6px 16px rgba(74, 0, 19, 0.13); }
div[class*="st-key-inicio_card_"] button:hover {
    background: #FDF8F2 !important; color: #5C0017 !important;
    border-color: #C9A227 !important; }
div[class*="st-key-inicio_card_"] button p {
    font-family: Georgia, "Times New Roman", serif; font-size: 21px;
    font-weight: 700; line-height: 1.35; }
div[class*="st-key-inicio_card_"] button [data-testid="stIconMaterial"] {
    background: #F7E8EC; color: #800020; border: 1px solid #C9A227;
    border-radius: 50%; padding: 11px; font-size: 26px !important;
    line-height: 1; flex: none; }
div[class*="st-key-inicio_card_registrar"] button {
    border: 2px solid #C9A227 !important; }
div[class*="st-key-inicio_card_registrar"] button [data-testid="stIconMaterial"] {
    background: #5C0017; color: #FFFFFF; }
div[class*="st-key-apartado_btn_"][class*="_activo"] button {
    border: 2px solid #C9A227 !important;
    box-shadow: 0 6px 16px rgba(74, 0, 19, 0.25); }
@media (max-width: 700px) {
    .titulo-inicio { font-size: 40px; }
    .titulo-inicio .ejercicio { display: block; font-size: 26px; margin-top: 4px; }
    div[class*="st-key-inicio_card_"] button { min-height: 104px; }
    div[class*="st-key-inicio_card_"] button p { font-size: 18px; }
}
/* Desplegables serios en TODA la app (26/12/2026, lista completa
   aprobada por Pablo): las 23 secciones desplegables, los 24
   selectores, el panel de filtros, calendarios y casillas que
   despliegan campos llevan el mismo acabado que el resto. Solo se
   viste el marco de los controles de serie de Streamlit (la lista
   que se abre no se rehace por dentro): no cambia comportamiento,
   contabilidad ni velocidad. Punto de vuelta si en el movil algo
   se comporta raro: commit 12f4446. */
/* Secciones desplegables: historial, ZIP, filtros, ayuda, etc. */
div[data-testid="stExpander"] {
    border: 1px solid #D8C49A; border-left: 5px solid #C9A227;
    border-radius: 14px; background: #FFFFFF; overflow: hidden; }
div[data-testid="stExpander"] details > summary {
    padding: 14px 16px; min-height: 52px; cursor: pointer;
    font-weight: 700; color: #4A0013; background: #FFFFFF;
    list-style: none; }
div[data-testid="stExpander"] details > summary:hover { background: #FDF6F8; }
div[data-testid="stExpander"] details[open] > summary {
    background: #F7E8EC; border-bottom: 2px solid #C9A227; }
div[data-testid="stExpander"] summary [data-testid="stIconMaterial"],
div[data-testid="stExpander"] summary svg {
    color: #800020 !important; background: #F7E8EC;
    border: 1px solid #E3C4CC; border-radius: 50%; padding: 3px; }
div[data-testid="stExpander"] details[open] summary [data-testid="stIconMaterial"],
div[data-testid="stExpander"] details[open] summary svg {
    background: #800020; color: #FFFFFF !important; border-color: #800020; }
div[data-testid="stExpanderDetails"] { padding: 8px 16px 16px 16px; }
/* Etiquetas de campo: burdeos en mayusculas con linea dorada */
div[data-testid="stSelectbox"] [data-testid="stWidgetLabel"] p,
div[data-testid="stMultiSelect"] [data-testid="stWidgetLabel"] p,
div[data-testid="stDateInput"] [data-testid="stWidgetLabel"] p,
div[data-testid="stNumberInput"] [data-testid="stWidgetLabel"] p,
div[data-testid="stTextInput"] [data-testid="stWidgetLabel"] p,
div[data-testid="stTextArea"] [data-testid="stWidgetLabel"] p,
div[data-testid="stFileUploader"] [data-testid="stWidgetLabel"] p,
div[data-testid="stRadio"] [data-testid="stWidgetLabel"] p {
    color: #800020; font-size: 13px; font-weight: 800;
    letter-spacing: 0.8px; text-transform: uppercase;
    border-bottom: 2px solid #C9A227; display: inline-block;
    padding-bottom: 3px; margin-bottom: 6px; }
/* Selectores, multiselect, fechas y campos: borde fino, fondo
   blanco, valor en negrita y flecha burdeos */
div[data-testid="stSelectbox"] div[data-baseweb="select"] > div,
div[data-testid="stMultiSelect"] div[data-baseweb="select"] > div,
div[data-testid="stDateInput"] div[data-baseweb="input"],
div[data-testid="stNumberInput"] div[data-baseweb="input"],
div[data-testid="stTextInput"] div[data-baseweb="input"],
div[data-testid="stTextArea"] div[data-baseweb="textarea"] {
    background: #FFFFFF; border: 1px solid #D9C7BE; border-radius: 12px;
    min-height: 50px; box-shadow: 0 2px 6px rgba(74, 0, 19, 0.05); }
div[data-testid="stSelectbox"] div[data-baseweb="select"] > div:focus-within,
div[data-testid="stMultiSelect"] div[data-baseweb="select"] > div:focus-within,
div[data-testid="stDateInput"] div[data-baseweb="input"]:focus-within,
div[data-testid="stNumberInput"] div[data-baseweb="input"]:focus-within,
div[data-testid="stTextInput"] div[data-baseweb="input"]:focus-within,
div[data-testid="stTextArea"] div[data-baseweb="textarea"]:focus-within {
    border-color: #800020; box-shadow: 0 0 0 3px rgba(201, 162, 39, 0.35); }
div[data-testid="stSelectbox"] div[data-baseweb="select"] div[value],
div[data-testid="stSelectbox"] input,
div[data-testid="stMultiSelect"] input,
div[data-testid="stDateInput"] input {
    font-weight: 700; color: #2B2B2B; font-size: 16px; }
div[data-testid="stSelectbox"] svg, div[data-testid="stMultiSelect"] svg,
div[data-testid="stDateInput"] svg { color: #800020; }
div[data-testid="stMultiSelect"] span[data-baseweb="tag"] {
    background: #800020; border-radius: 999px; font-weight: 700; }
/* Lista que se abre al desplegar (popover de serie, solo vestida) */
div[data-baseweb="popover"] ul[role="listbox"],
div[data-baseweb="menu"] ul {
    border: 1px solid #E3C4CC; border-top: 3px solid #C9A227;
    border-radius: 12px; box-shadow: 0 10px 26px rgba(74, 0, 19, 0.20); }
div[data-baseweb="popover"] li[role="option"]:hover,
div[data-baseweb="menu"] li:hover { background: #F7E8EC; }
/* Calendario desplegable */
div[data-baseweb="calendar"] {
    border: 1px solid #E3C4CC; border-top: 3px solid #C9A227;
    border-radius: 14px; box-shadow: 0 10px 26px rgba(74, 0, 19, 0.20); }
div[data-baseweb="calendar"] div[aria-selected="true"] {
    background: #800020 !important; color: #FFFFFF !important;
    border-radius: 50%; }
/* Casillas, interruptores y opciones que despliegan campos */
.stCheckbox > label, .stToggle > label, .stRadio > label {
    min-height: 44px; align-items: center; }
div[data-testid="stCheckbox"] input, div[data-testid="stRadio"] input {
    accent-color: #800020; width: 20px; height: 20px; }
div[data-testid="stCheckbox"] label[data-baseweb="checkbox"] > span:first-child,
div[data-testid="stRadio"] label[data-baseweb="radio"] > div:first-child {
    border-color: #800020 !important; }
div[data-testid="stToggle"] label[data-baseweb="checkbox"] > div:first-child {
    background-color: #D9C7BE; }
div[data-testid="stToggle"] input:checked + div,
div[data-testid="stToggle"] label[data-baseweb="checkbox"]:has(input:checked) > div:first-child {
    background-color: #800020 !important; }
/* Subir archivos (remesa, borrador, restaurar ZIP, ticket) */
div[data-testid="stFileUploaderDropzone"] {
    background: #FFFFFF; border: 2px dashed #E3C4CC; border-radius: 14px;
    padding: 14px; }
div[data-testid="stFileUploaderDropzone"]:hover {
    border-color: #800020; background: #FDF6F8; }
div[data-testid="stFileUploaderDropzone"] button {
    background: #F7E8EC !important; color: #800020 !important;
    border: 1px solid #E3C4CC !important; box-shadow: none; }
/* Ventana de editar concepto y demas dialogos */
div[data-testid="stDialog"] div[role="dialog"] {
    border: 1px solid #E3C4CC; border-top: 5px solid #C9A227;
    border-radius: 18px; box-shadow: 0 16px 40px rgba(74, 0, 19, 0.28); }
/* Tablas del historial y visores */
div[data-testid="stDataFrame"], div[data-testid="stTable"] {
    border: 1px solid #E7DDD8; border-top: 3px solid #C9A227;
    border-radius: 14px; overflow: hidden; background: #FFFFFF; }
@media (max-width: 700px) {
    div[data-testid="stExpander"] details > summary { padding: 14px 12px; }
    div[data-testid="stExpanderDetails"] { padding: 8px 12px 14px 12px; }
    div[data-testid="stSelectbox"] div[data-baseweb="select"] > div,
    div[data-testid="stMultiSelect"] div[data-baseweb="select"] > div,
    div[data-testid="stDateInput"] div[data-baseweb="input"] { min-height: 54px; }
}
/* Ultimo pulido botones y mensajes (26/12/2026, maqueta aprobada por
   Pablo): principal burdeos solido, secundario blanco con borde
   burdeos, descargar blanco con borde dorado, peligro rojo suave
   (nunca burdeos, mismas confirmaciones) y mensajes en tarjeta
   blanca con franja lateral. Solo se viste el control de serie:
   no cambia comportamiento, contabilidad ni velocidad. Punto de
   vuelta si en el movil algo se comporta raro: commit 847395d. */
/* Secundarios (cancelar, volver, preparar, editar, anterior...):
   blanco con borde burdeos */
.stButton > button[kind="secondary"],
button[data-testid="stBaseButton-secondary"] {
    background: #FFFFFF; color: #800020;
    border: 1.5px solid #800020; border-radius: 12px;
    box-shadow: 0 2px 6px rgba(74, 0, 19, 0.08); }
.stButton > button[kind="secondary"]:hover,
button[data-testid="stBaseButton-secondary"]:hover {
    background: #F7E8EC; color: #5C0017; border-color: #5C0017; }
.stButton > button[kind="secondary"]:active,
button[data-testid="stBaseButton-secondary"]:active {
    background: #F1D6DD; color: #5C0017; }
/* Principales (guardar, registrar, cerrar Taskilla, confirmar):
   burdeos solido con texto blanco */
.stButton > button[kind="primary"],
button[data-testid="stBaseButton-primary"] {
    background: linear-gradient(180deg, #8A0023, #800020) !important;
    color: #FFFFFF !important; border: 1.5px solid #800020 !important;
    border-radius: 12px;
    box-shadow: 0 3px 10px rgba(74, 0, 19, 0.28); }
.stButton > button[kind="primary"]:hover,
button[data-testid="stBaseButton-primary"]:hover {
    background: linear-gradient(180deg, #6E001B, #5C0017) !important;
    color: #FFFFFF !important; border-color: #5C0017 !important; }
.stButton > button:disabled, .stDownloadButton > button:disabled {
    background: #EDE6E0 !important; border-color: #D8CFC8 !important;
    color: #9A8B82 !important; box-shadow: none !important; }
/* Descargar: blanco con borde dorado, distinto de «Preparar» */
.stDownloadButton > button {
    background: #FFFFFF !important; color: #800020 !important;
    border: 2px solid #C9A227 !important; border-radius: 12px;
    box-shadow: 0 2px 8px rgba(201, 162, 39, 0.30); }
.stDownloadButton > button:hover {
    background: #FDF6E3 !important; color: #5C0017 !important;
    border-color: #A9871F !important; }
/* Peligro (eliminar, puesta a cero, restaurar, cierre anual):
   rojo suave, nunca burdeos */
div[class*="st-key-btn_peligro_"] button,
div[class*="st-key-btn_reset_pruebas"] button,
div[class*="st-key-btn_limpiar_antiguas"] button,
div[class*="st-key-pdel_"] button,
div[class*="_del_"] button,
div[class*="st-key-trasp_del_"] button,
div[class*="st-key-dl_p_"] button {
    background: #FDECEC !important; color: #B42318 !important;
    border: 1.5px solid #F1B8B2 !important; border-radius: 12px;
    box-shadow: none !important; }
div[class*="st-key-btn_peligro_"] button:hover,
div[class*="st-key-btn_reset_pruebas"] button:hover,
div[class*="st-key-btn_limpiar_antiguas"] button:hover,
div[class*="st-key-pdel_"] button:hover,
div[class*="_del_"] button:hover,
div[class*="st-key-trasp_del_"] button:hover,
div[class*="st-key-dl_p_"] button:hover {
    background: #FBD9D5 !important; color: #8F1D13 !important;
    border-color: #E58B81 !important; }
/* Mensajes: tarjeta blanca con franja lateral y texto claro */
div[data-testid="stAlert"] {
    background: #FFFFFF !important; border: 1px solid #D8C49A;
    border-left: 7px solid #800020; border-radius: 14px;
    box-shadow: 0 3px 10px rgba(74, 0, 19, 0.10);
    padding: 14px 18px; color: #2B2B2B; }
div[data-testid="stAlert"] > div { background: transparent !important; }
div[data-testid="stAlert"]:has([data-testid="stAlertContentSuccess"]) {
    border-left-color: #1E7A46; }
div[data-testid="stAlert"]:has([data-testid="stAlertContentWarning"]) {
    border-left-color: #B45309; }
div[data-testid="stAlert"]:has([data-testid="stAlertContentError"]) {
    border-left-color: #B42318; }
div[data-testid="stAlert"]:has([data-testid="stAlertContentInfo"]) {
    border-left-color: #800020; }
div[data-testid="stAlertContentSuccess"] { color: #166534; font-weight: 600; }
div[data-testid="stAlertContentWarning"] { color: #92400E; font-weight: 600; }
div[data-testid="stAlertContentError"] { color: #8F1D13; font-weight: 600; }
div[data-testid="stAlertContentInfo"] { color: #5C0017; font-weight: 600; }
/* Aviso flotante (toast) en el mismo idioma */
div[data-testid="stToast"] {
    background: #FFFFFF !important; color: #166534 !important;
    border: 1px solid #A7D8B8; border-left: 7px solid #1E7A46;
    border-radius: 14px; box-shadow: 0 8px 24px rgba(74, 0, 19, 0.22);
    font-weight: 700; }
@media (max-width: 700px) {
    .stButton > button, .stDownloadButton > button { min-height: 52px; }
    div[data-testid="stAlert"] { padding: 13px 15px; }
}
</style>
""", unsafe_allow_html=True)
# Marca de agua del escudo burdeos, como el papel oficial (giro serio,
# 26/12/2026). Pablo no la veía en el móvil: estaba al 5,5 % de opacidad,
# recortada abajo a la derecha y tapada por las tarjetas blancas. Ahora
# va centrada, más presente (8 %; 9 % en móvil, un pelín más suave a
# petición de Pablo) y sobre el fondo blanco como en el papel, sin tapar la
# lectura (pointer-events none). Imagen ligera ya incrustada, sin consultas.
st.markdown(
    "<style>.stApp::before { content: ''; position: fixed; "
    "left: 50%; top: 56%; transform: translate(-50%, -50%); "
    "width: min(78vw, 540px); height: min(78vw, 540px); "
    f"background-image: url(data:image/webp;base64,{ESCUDO_BURDEOS_B64}); "
    "background-repeat: no-repeat; background-size: contain; "
    "background-position: center; "
    "opacity: 0.08; pointer-events: none; z-index: 1; } "
    "@media (max-width: 700px) { .stApp::before { "
    "width: 92vw; height: 92vw; top: 58%; opacity: 0.09; } }</style>",
    unsafe_allow_html=True,
)

def _tarjetas_saldos_html(s_caja, s_banco, pend_cobro, pend_pago, mostrar=True, pendientes_ambar=False, n_pendientes=0):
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
    if pendientes_ambar and n_pendientes > 0:
        _ptotal = fmt_eur(pend_cobro + pend_pago) if mostrar else _oculto
        _pendientes_html = (
            f"<div class='pendientes-ambar'>⏳ Pendientes: {n_pendientes} "
            f"por cobrar/pagar · {_ptotal}</div>"
        )
    elif pendientes_ambar:
        _pendientes_html = ""
    else:
        _pendientes_html = f"<div class='pendientes-saldos'>Pendiente de cobro {_pc} · Pendiente de pago {_pp}</div>"
    return (
        "<div class='tarjetas-saldos'>"
        f"<div class='tarjeta-saldo'><div class='etiqueta'>Caja</div><div class='cantidad'>{_caja}</div></div>"
        f"<div class='tarjeta-saldo'><div class='etiqueta'>Banco</div><div class='cantidad'>{_banco}</div></div>"
        f"<div class='tarjeta-saldo tarjeta-total'><div class='etiqueta'>Total</div><div class='cantidad'>{_total}</div></div>"
        "</div>" + _pendientes_html
    )


# --- Giro serio (26/12/2026): portada de inicio al entrar. Solo dibuja
# saldos y pendientes que ya se leen: no anade consultas. Registrar
# pasa a ser un toque mas desde el inicio, como en la maqueta. ---
_APARTADOS_INICIO = [
    ("registrar", "Registrar", "Nuevo movimiento", ":material/edit:"),
    ("libro", "Libro Diario", "Buscar y editar", ":material/search:"),
    ("presupuestos", "Presupuestos", "Cierre y Palacio", ":material/bar_chart:"),
    ("configuracion", "Configuración", "Copias y datos", ":material/settings:"),
]

def _ir_a_apartado(clave):
    # Navegar entre apartados NUNCA apaga la vista movil (26/12/2026,
    # Pablo: al pulsar una pestana se le desactivaba y no podia llegar
    # al apunte rapido). Solo se apaga si el toca el interruptor.
    st.session_state["apartado_activo"] = clave

def titulo_inicio():
    st.markdown(
        f"<div class='titulo-inicio'>Inicio <span class='ejercicio'>· Ejercicio {ahora_madrid().year}</span></div>",
        unsafe_allow_html=True,
    )

def dibujar_tarjetas_inicio(es_movil):
    """Los 4 apartados como tarjetas grandes de la portada."""
    st.markdown("<div class='titulo-apartados-inicio'>Apartados</div>", unsafe_allow_html=True)
    _filas = [_APARTADOS_INICIO[:2], _APARTADOS_INICIO[2:]] if es_movil else [_APARTADOS_INICIO]
    for _fila in _filas:
        _cols = st.columns(len(_fila))
        for _col, (_clave, _nombre, _sub, _icono) in zip(_cols, _fila):
            _col.button(
                f"**{_nombre}**\n\n{_sub}",
                icon=_icono,
                key=f"inicio_card_{_clave}",
                use_container_width=True,
                on_click=_ir_a_apartado,
                # En movil, Registrar abre el apunte rapido y el resto
                # abre su apartado completo SIN apagar la vista movil:
                # desde alli el boton de apunte rapido sigue a mano.
                args=(_clave,),
            )

if "autenticado" not in st.session_state:
    st.session_state.autenticado = False
if "rol_usuario" not in st.session_state:
    st.session_state.rol_usuario = ""
if "solo_lectura" not in st.session_state:
    st.session_state.solo_lectura = True
if st.session_state.get("apartado_activo") not in ("inicio", "registrar", "libro", "presupuestos", "configuracion"):
    st.session_state["apartado_activo"] = "inicio"

if not st.session_state.autenticado:
    col1, col2, col3 = st.columns([1, 2, 1])
    with col2:
        st.markdown(
            "<div class='panel-acceso'>"
            "<div class='escudo-acceso'>"
            f"<img src='data:image/webp;base64,{ESCUDO_BLANCO_B64}' alt='Escudo de la hermandad'></div>"
            "<div style='margin-top:18px'>"
            "<div style='font-family:Georgia,serif;font-size:34px;font-weight:700;color:#FFFFFF;line-height:1.2'>"
            "Hermandad de Nuestra Señora<br>de los Desamparados</div>"
            "<div style='font-family:Georgia,serif;font-size:16px;color:#EAD3D9;margin-top:8px'>Parque Alcosa · Sevilla</div>"
            "<div class='linea-dorada-acceso'></div>"
            "<div style='font-size:16px;color:#EAD3D9;margin-top:14px'>Acceso Junta de Gobierno — Área de Mayordomía</div></div></div>",
            unsafe_allow_html=True,
        )
        cargos_mayordomia = ["Mayordomo 1º", "Mayordomo 2º"]
        cargos_consulta = ["Hermano Mayor", "Teniente Hermano Mayor", "Fiscal", "Secretaría"]
        cargo_sel = st.selectbox("Seleccione su Cargo en Junta:", cargos_mayordomia + cargos_consulta)
        clave = st.text_input("Contraseña de acceso:", type="password")
        st.caption("¿Olvidaste la contraseña? Contacta con Mayordomía para recuperarla.")
        if st.button("Entrar", use_container_width=True, type="primary"):
            pass_may = st.secrets.get("password_hermandad", "")
            pass_con = st.secrets.get("password_consulta", "")
            if cargo_sel in cargos_mayordomia and bool(pass_may) and hmac.compare_digest(clave, pass_may):
                st.session_state.autenticado = True
                st.session_state.rol_usuario = cargo_sel
                st.session_state.solo_lectura = False
                st.session_state["apartado_activo"] = "inicio"
                st.rerun()
            elif cargo_sel in cargos_consulta and bool(pass_con) and hmac.compare_digest(clave, pass_con):
                st.session_state.autenticado = True
                st.session_state.rol_usuario = cargo_sel
                st.session_state.solo_lectura = True
                st.session_state["apartado_activo"] = "inicio"
                st.rerun()
            else:
                st.error("Contraseña incorrecta para el cargo seleccionado.")
    pie_pagina()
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

# Menos toques (26/12/2026): Registrar recuerda la última cuenta, forma de
# pago y partida usadas en la sesión (la partida, por tipo, para que siempre
# sea válida). Solo vive en la sesión: no se guarda en la base de datos.
def _ultimo_registro():
    _u = st.session_state.get("ultimo_registro") or {}
    return _u if isinstance(_u, dict) else {}

def _recordar_registro(tipo, cuenta, forma_pago, partida):
    _u = _ultimo_registro()
    _partidas = dict(_u.get("partidas") or {})
    _partidas[tipo] = partida
    st.session_state["ultimo_registro"] = {
        "cuenta": cuenta, "forma_pago": forma_pago, "partidas": _partidas,
    }

def _indice_recordado(opciones, valor):
    return opciones.index(valor) if valor in opciones else 0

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
    st.markdown(tarjeta_ultima_copia_html(_CONFIG_SISTEMA.get("ultima_copia_integral", "")), unsafe_allow_html=True)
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
        "movimientos_xlsx_v2", "📊 Preparar Solo Movimientos (.XLSX)",
        "⬇️ Exportar Solo Movimientos (.XLSX)",
        lambda: generar_excel(df_global, hoja="Movimientos"), "Movimientos_Mayordomia.xlsx",
        "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
    with st.expander("⏪ Restaurar Base de Datos desde Backup (.ZIP)", expanded=False):
        st.warning("⚠️ Atención: Al restaurar un archivo .ZIP se reemplazarán todos los datos actuales por los de la copia.")
        zip_subido = st.file_uploader("Selecciona el archivo Backup_Integral (.zip):", type=["zip"], key="up_zip_restore", disabled=es_solo_lectura)
        if zip_subido is not None:
            confirma_restore = st.text_input("Escribe RESTAURAR para confirmar que se reemplazarán los datos actuales:", key="confirma_restore")
            if st.button("🔄 CONFIRMAR Y RESTAURAR AHORA", use_container_width=True, key="btn_peligro_restaurar", disabled=es_solo_lectura or confirma_restore.strip().upper() != "RESTAURAR"):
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
    
    # Menos toques (26/12/2026): Anterior/Siguiente con un toque, sin
    # teclear el número de página. La página se recuerda en la sesión y se
    # ajusta si los filtros dejan menos páginas de las que había.
    _clave_pagina = f"pagina_{prefijo}"
    pagina_actual = int(st.session_state.get(_clave_pagina, 1) or 1)
    pagina_actual = min(max(pagina_actual, 1), total_paginas)
    st.session_state[_clave_pagina] = pagina_actual
    if total_paginas > 1:
        def _ir_a_pagina(delta, _clave=_clave_pagina, _total=total_paginas):
            st.session_state[_clave] = min(max(int(st.session_state.get(_clave, 1) or 1) + delta, 1), _total)
        col_ant, col_pag, col_sig = st.columns((1, 2, 1))
        with col_ant:
            st.button("⬅️ Anterior", key=f"pag_ant_{prefijo}", use_container_width=True,
                      disabled=pagina_actual <= 1, on_click=_ir_a_pagina, args=(-1,))
        with col_pag:
            _desde = (pagina_actual - 1) * por_pagina + 1
            _hasta = min(pagina_actual * por_pagina, total_regs)
            st.markdown(f"<div style='text-align:center; padding-top:8px;'><b>Página {pagina_actual} de {total_paginas}</b> · asientos {_desde}–{_hasta} de {total_regs}</div>", unsafe_allow_html=True)
        with col_sig:
            st.button("Siguiente ➡️", key=f"pag_sig_{prefijo}", use_container_width=True,
                      disabled=pagina_actual >= total_paginas, on_click=_ir_a_pagina, args=(1,))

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
            # Chip de estado ámbar junto a la etiqueta (sustituye al aviso
            # pequeño que iba junto al concepto).
            txt_p = chip_estado_html(row)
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
            # Idea 2 (26/12/2026): pastillita verde Ingreso / burdeos
            # Gasto con la partida, e importe en su color con signo.
            _es_ingreso = r_tipo == 'Ingreso'
            _clase_etiqueta = "etiqueta-ingreso" if _es_ingreso else "etiqueta-gasto"
            _txt_etiqueta = f"<br/><span class='etiqueta-asiento {_clase_etiqueta}'>{'Ingreso' if _es_ingreso else 'Gasto'} · {html.escape(str(r_par))}</span>"
            cb.markdown(f"**{html.escape(str(r_con))}**{txt_prov}{txt_fac}<br/><small style='color:gray;'>{html.escape(_fecha_hora_es(r_fec))} | {html.escape(str(r_pag))} ({html.escape(str(r_cue))})</small>{_txt_etiqueta}{txt_p}{txt_obs}{txt_fechas}", unsafe_allow_html=True)
            _clase_importe = "importe-ingreso" if _es_ingreso else "importe-gasto"
            _signo_importe = "+" if _es_ingreso else "−"
            _desglose_txt = f"<div class='importe-desglose'>{'cobrado' if _es_ingreso else 'pagado'} {fmt_eur(r_liq)} · falta {fmt_eur(r_falta)}</div>" if r_falta > 0 else ""
            # Idea 3: importe en columna a la derecha, digitos tabulares.
            cc.markdown(f"<div class='importe-asiento {_clase_importe}'>{_signo_importe}{fmt_eur(abs(r_imp))}</div>{_desglose_txt}", unsafe_allow_html=True)
            
            _clave_edicion = f"{prefijo}:{r_id}"
            _editando_este = st.session_state.get("asiento_en_edicion") == _clave_edicion
            if cd.button("✖️ Cerrar edición" if _editando_este else "✏️ Editar", key=f"{prefijo}_editar_{r_id}", disabled=es_solo_lectura, use_container_width=True):
                if _editando_este:
                    st.session_state.pop("asiento_en_edicion", None)
                else:
                    st.session_state["asiento_en_edicion"] = _clave_edicion
                st.rerun()
            txt_b = "📥 Preparar Justificante" if r_tipo == 'Ingreso' else "📄 Preparar Recibí"
            # Clave versionada (v6 = ejemplar del beneficiario/donante simplificado sin datos internos, hermandad completo abajo, aprobado el
            # 26/12/2026, dos ejemplares en un A4 con linea de corte,
            # cantidad en letras en negrita burdeos sobre fondo blanco y nombre
            # de descarga con fecha y hora): un PDF preparado en sesion con
            # una version anterior de la app no se ofrece para descargar;
            # hay que volver a prepararlo. El nombre con fecha y hora evita
            # abrir por error una descarga vieja con el mismo nombre.
            _clave_pdf = f"pdf_recibo_v6_{r_id}"
            st.session_state.pop(f"pdf_listo_{r_id}", None)
            st.session_state.pop(f"pdf_recibo_v2_{r_id}", None)
            st.session_state.pop(f"pdf_recibo_v3_{r_id}", None)
            st.session_state.pop(f"pdf_recibo_v4_{r_id}", None)
            st.session_state.pop(f"pdf_recibo_v5_{r_id}", None)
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
            st.session_state["apartado_activo"] = "inicio"
            st.rerun()
        st.caption(quien_opera)

saludo_fecha_cargo(quien_opera)
mostrar_aviso_ok()

# 2. DETECTOR DE MÓVIL (Fuerza la vista simplificada de forma automática)
_ua = st.context.headers.get("User-Agent", "").lower() if hasattr(st, "context") else ""
_es_movil = any(k in _ua for k in ("android", "iphone", "ipad", "mobile"))
# La vista movil es una preferencia de la sesion: nace encendida si el
# aparato es un movil y se mantiene al navegar entre Inicio y los
# apartados. Solo cambia cuando Pablo toca este interruptor.
if "modo_movil_toggle" not in st.session_state:
    st.session_state["modo_movil_toggle"] = _es_movil
modo_movil = st.toggle("📱 Activar Vista Móvil Simplificada (Registro Rápido)", key="modo_movil_toggle")
if modo_movil:
    st.caption("📱 Vista móvil activada: se mantiene aunque cambies de apartado. El apunte rápido está en Registrar; apaga el interruptor solo si quieres el formulario completo.")

# 3. Si es móvil, se muestra la vista móvil simplificada y se detiene aquí la carga
_n_pendientes = (int((df_global["Falta (€)"] > 0).sum()) if not df_global.empty else 0) + len(_restos_sin_apunte)
if modo_movil and st.session_state.get("apartado_activo") == "inicio":
    titulo_inicio()
    _mostrar_inicio_m = st.toggle("👁️ Mostrar saldos", value=False, key="mostrar_saldos")
    st.markdown(_tarjetas_saldos_html(s_caja, s_banco, _pend_cobro, _pend_pago, mostrar=_mostrar_inicio_m, pendientes_ambar=True, n_pendientes=_n_pendientes), unsafe_allow_html=True)
    mostrar_aviso_ok()
    dibujar_tarjetas_inicio(es_movil=True)
    pie_pagina()
    st.stop()
# El apunte rapido es la pantalla de Registrar en vista movil. Los
# demas apartados se ven completos sin apagar la vista movil.
if modo_movil and st.session_state.get("apartado_activo") == "registrar":
    _nav_m1, _nav_m2 = st.columns(2)
    _nav_m1.button("⌂ Inicio", key="btn_inicio_movil", use_container_width=True, on_click=_ir_a_apartado, args=("inicio",))
    _nav_m2.button("🔍 Libro Diario", key="btn_movil_libro", use_container_width=True, on_click=_ir_a_apartado, args=("libro",))
    _nav_m3, _nav_m4 = st.columns(2)
    _nav_m3.button("📊 Presupuestos", key="btn_movil_presupuestos", use_container_width=True, on_click=_ir_a_apartado, args=("presupuestos",))
    _nav_m4.button("⚙️ Configuración", key="btn_movil_configuracion", use_container_width=True, on_click=_ir_a_apartado, args=("configuracion",))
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
    _rec_m = _ultimo_registro()
    m_tipo = st.radio("Operación:", ["Gasto", "Ingreso"], horizontal=True, key="m_tipo")
    m_fecha_mov = st.date_input("Fecha del movimiento:", value=ahora_madrid().date(), format="DD/MM/YYYY", key="m_fecha_mov", help="El día en que el dinero entró o salió de verdad. Si el banco lo cargó el 5 y lo apuntas el 10, pon el 5.")
    st.caption("📅 Pon el día en que el dinero entró o salió de verdad, aunque lo apuntes hoy. Ejemplo: cargo del banco del 5, apuntado el 10 → fecha 05/01.")
    _m_cuentas = ["Caja", "Banco"]
    m_cuenta = st.radio("Cuenta:", _m_cuentas, index=_indice_recordado(_m_cuentas, _rec_m.get("cuenta")), horizontal=True, key="m_cuenta")
    _m_partidas = obtener_partidas_una_vez(m_tipo)
    m_partida = st.selectbox("Concepto / Partida:", _m_partidas, index=_indice_recordado(_m_partidas, (_rec_m.get("partidas") or {}).get(m_tipo)), key="m_part")
    _m_formas = ["Efectivo", "Tarjeta / TPV Físico"] if m_cuenta == "Caja" else ["Transferencia Bancaria", "Domiciliación Bancaria", "Cargo / Comisión Bancaria"]
    m_pago = st.selectbox("Forma de Pago:", _m_formas, index=_indice_recordado(_m_formas, _rec_m.get("forma_pago")), key="m_pago")
    if _rec_m and m_cuenta == _rec_m.get("cuenta") and m_pago == _rec_m.get("forma_pago") and m_partida == (_rec_m.get("partidas") or {}).get(m_tipo):
        st.caption("↩️ Cuenta, forma de pago y partida recordadas de tu último apunte: solo te falta el detalle y el importe.")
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
        if st.button("✅ GUARDAR APUNTE AHORA", use_container_width=True, disabled=es_solo_lectura, key="m_btn_save", type="primary"):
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
                _ahora_m = ahora_madrid()
                _fecha_m = f"{m_fecha_mov.isoformat()} {_ahora_m.strftime('%H:%M') if m_fecha_mov == _ahora_m.date() else '12:00'}"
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
                _recordar_registro(m_tipo, m_cuenta, m_pago, m_partida)
                for _k in ("m_fecha_mov", "m_prov", "m_fac", "m_con", "m_obs", "m_imp", "m_liquidado", "m_parcial", "m_detalle", "m_cantidad", "m_precio", "m_foto"):
                    st.session_state.pop(_k, None)
                datos_actualizados()
                aviso_ok(mensaje_asiento_guardado(_id_ultimo_asiento(conn), m_importe, m_concepto, m_cuenta, m_pago, _fecha_es(_fecha_m[:10]), pendiente=(_pen_m if m_es_parcial else 0))); st.rerun()
    st.markdown("---")
    with st.expander("🍻 Cierre rápido de La Taskilla Sixtina", expanded=False):
        _tmv = st.session_state.get("form_taskilla_movil_version", 0)
        st.caption("Cuenta todo el efectivo junto, incluido el fondo de cambio: la app lo descuenta sola. El fondo ya está en caja, ni entra ni sale, y no genera asiento.")
        _tm_acto = st.text_input("Acto / fecha del cierre:", value="Taskilla Sixtina", key=f"tm_acto_{_tmv}")
        _tm_fondo = st.number_input("Fondo de cambio al abrir (€) (se recuerda):", min_value=0.0, value=fondo_taskilla_recordado(), step=1.0, format="%.2f", key=f"tm_fondo_{_tmv}")
        _tm_ef = st.number_input("Efectivo contado en caja al cerrar (€) (incluido el fondo):", min_value=0.0, step=1.0, format="%.2f", key=f"tm_ef_{_tmv}")
        _tm_tpv = st.number_input("Cobros tarjeta / Bizum (€):", min_value=0.0, step=1.0, format="%.2f", key=f"tm_tpv_{_tmv}")
        _tm_gas = st.number_input("Gastos pagados de caja (€):", min_value=0.0, step=1.0, format="%.2f", key=f"tm_gas_{_tmv}")
        _tm_calculo = calculo_cierre_taskilla(_tm_fondo, _tm_ef, _tm_tpv, _tm_gas)
        mostrar_calculo_cierre_taskilla(_tm_calculo)
        if st.button("✅ ASENTAR CIERRE TASKILLA", use_container_width=True, disabled=es_solo_lectura, key="taskilla_movil", type="primary"):
            if _tm_calculo.get("error"):
                st.error("⚠️ " + _tm_calculo["error"])
            else:
                _conn = conectar_bd(); _cur = _conn.cursor(); _fecha = ahora_madrid().strftime("%Y-%m-%d %H:%M")
                _obs_tm = (f"Arqueo Taskilla: fondo de cambio {fmt_eur(_tm_calculo['fondo'])} ya en caja (sin asiento, queda para el próximo jueves), "
                           f"efectivo contado {fmt_eur(_tm_calculo['contado'])}, gastos de caja {fmt_eur(_tm_calculo['gastos'])}; "
                           f"venta en efectivo {fmt_eur(_tm_calculo['venta_efectivo'])}, tarjeta/Bizum {fmt_eur(_tm_calculo['tarjeta'])}, "
                           f"venta total {fmt_eur(_tm_calculo['venta_total'])}.")
                if _tm_calculo["venta_efectivo"] > 0:
                    _cur.execute("INSERT INTO contabilidad (fecha, tipo, origen_destino, partida, proveedor, num_factura, concepto, observaciones, forma_pago, importe, comprobante, eliminado, pendiente, importe_liquidado) VALUES (?, 'Ingreso', 'Caja', 'IH2 - Otros ingresos de actividades económicas', '', '', ?, ?, 'Efectivo', ?, '', 0, 0, ?)", (_fecha, f"Cierre Taskilla {_tm_acto} (venta en efectivo)", _obs_tm, _tm_calculo["venta_efectivo"], _tm_calculo["venta_efectivo"]))
                if _tm_calculo["tarjeta"] > 0:
                    _cur.execute("INSERT INTO contabilidad (fecha, tipo, origen_destino, partida, proveedor, num_factura, concepto, observaciones, forma_pago, importe, comprobante, eliminado, pendiente, importe_liquidado) VALUES (?, 'Ingreso', 'Banco', 'IH2 - Otros ingresos de actividades económicas', '', '', ?, ?, 'Tarjeta / TPV', ?, '', 0, 0, ?)", (_fecha, f"Cierre Taskilla {_tm_acto} (tarjeta/Bizum)", _obs_tm, _tm_calculo["tarjeta"], _tm_calculo["tarjeta"]))
                if _tm_calculo["gastos"] > 0:
                    _cur.execute("INSERT INTO contabilidad (fecha, tipo, origen_destino, partida, proveedor, num_factura, concepto, observaciones, forma_pago, importe, comprobante, eliminado, pendiente, importe_liquidado) VALUES (?, 'Gasto', 'Caja', 'QH9 - Otros suministros y conservación', '', '', ?, ?, 'Efectivo', ?, '', 0, 0, ?)", (_fecha, f"Gastos Taskilla {_tm_acto}", _obs_tm, _tm_calculo["gastos"], _tm_calculo["gastos"]))
                _conn.commit(); _conn.sync()
                try:
                    ejecutar_turso_http("INSERT OR REPLACE INTO config_sistema (clave, valor) VALUES ('fondo_taskilla', ?)", (f"{_tm_calculo['fondo']:.2f}",))
                except Exception:
                    pass
                registrar_auditoria(quien_opera, "CIERRE TASKILLA MÓVIL", f"{_tm_acto}: fondo {_tm_calculo['fondo']:.2f} € sin asiento, contado {_tm_calculo['contado']:.2f} €, venta efectivo {_tm_calculo['venta_efectivo']:.2f} €, tarjeta {_tm_calculo['tarjeta']:.2f} €, gastos {_tm_calculo['gastos']:.2f} €, venta total {_tm_calculo['venta_total']:.2f} €")
                st.session_state["form_taskilla_movil_version"] = _tmv + 1
                datos_actualizados(); aviso_ok(f"✅ Cierre de La Taskilla asentado: venta total {fmt_eur(_tm_calculo['venta_total'])}. El fondo de {fmt_eur(_tm_calculo['fondo'])} queda en caja para el próximo jueves, sin asiento."); st.rerun()
    st.markdown("##### 🕒 Últimos 5 movimientos")
    if df_global.empty:
        estado_vacio_movimientos()
    if not df_global.empty:
        for _, r_m in df_global.head(5).iterrows():
            _es_ing_m = r_m.get('Tipo') == 'Ingreso'
            _chip_m = chip_estado_html(r_m)
            _clase_m = "etiqueta-ingreso" if _es_ing_m else "etiqueta-gasto"
            _clase_imp_m = "importe-ingreso" if _es_ing_m else "importe-gasto"
            _signo_m = "+" if _es_ing_m else "−"
            # Idea 3 tambien en movil: concepto a la izquierda e importe
            # alineado a la derecha con digitos tabulares.
            st.markdown(f"<div class='ultimo-movil'><span><b>{html.escape(str(r_m.get('Concepto')))}</b></span><span class='importe-asiento {_clase_imp_m}'>{_signo_m}{fmt_eur(abs(float(r_m.get('Importe (€)') or 0)))}</span></div><span class='etiqueta-asiento {_clase_m}'>{'Ingreso' if _es_ing_m else 'Gasto'} · {html.escape(str(r_m.get('Partida')))}</span>{_chip_m}<br/><small style='color:gray;'>{html.escape(_fecha_hora_es(r_m.get('Fecha')))} | {html.escape(str(r_m.get('Cuenta')))}</small>", unsafe_allow_html=True)
    pie_pagina()
    st.stop()

es_solo_lectura = st.session_state.get("solo_lectura", True)
quien_opera = st.session_state.get("rol_usuario", "Junta")

if es_solo_lectura:
    st.info(f"👁️ **MODO SOLO LECTURA ({quien_opera})**: Puede consultar saldos, filtrar el Libro Diario y descargar informes oficiales en PDF o Excel. Las funciones de grabación y edición están deshabilitadas.")

# 4. Si es ordenador de escritorio, muestra las tarjetas normales y el identificador
_en_inicio = st.session_state.get("apartado_activo") == "inicio"
if _en_inicio:
    # Solo en ordenador: el interruptor va a la derecha del titulo, en
    # la misma linea, sin la fila suelta entre la linea dorada y las
    # tarjetas. En la vista movil queda como estaba (arriba, en su
    # fila) y en el resto de apartados tampoco cambia de sitio.
    _col_titulo_inicio, _col_mostrar_saldos = st.columns([3, 1], vertical_alignment="center")
    with _col_titulo_inicio:
        titulo_inicio()
    with _col_mostrar_saldos:
        mostrar_saldos = st.toggle("👁️ Mostrar saldos", value=False, key="mostrar_saldos")
else:
    mostrar_saldos = st.toggle("👁️ Mostrar saldos", value=False, key="mostrar_saldos")
_oculto = "**** €"
st.markdown(_tarjetas_saldos_html(s_caja, s_banco, _pend_cobro, _pend_pago, mostrar=mostrar_saldos, pendientes_ambar=_en_inicio, n_pendientes=_n_pendientes), unsafe_allow_html=True)
if mostrar_aviso_ok():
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
    if st.button("🏦 Importar cuotas pagadas de la remesa", use_container_width=True, disabled=es_solo_lectura or bool(errores) or not filas, key="btn_importar_remesa", type="primary"):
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
# Idea 4 (26/12/2026): icono en circulito en cada botón de apartado,
# con el nombre corto de la maqueta; el título de cada apartado sigue
# con su nombre completo.
_APARTADOS = [
    ("registrar", "Registrar", ":material/edit:"),
    ("libro", "Libro Diario", ":material/search:"),
    ("presupuestos", "Presupuestos", ":material/bar_chart:"),
    ("configuracion", "Configuración", ":material/settings:"),
]
if st.session_state.get("apartado_activo") not in {c for c, _, _ in _APARTADOS} | {"inicio"}:
    st.session_state["apartado_activo"] = "inicio"
if st.session_state["apartado_activo"] == "inicio":
    dibujar_tarjetas_inicio(es_movil=_es_movil)
    pie_pagina()
    st.stop()

def _cambiar_apartado(clave):
    st.session_state["apartado_activo"] = clave

st.markdown("<div style='font-family:Georgia,serif;font-size:19px;font-weight:700;color:#800020;margin:4px 0 8px 0'>Apartado <span style='font-family:sans-serif;font-size:14px;font-weight:400;color:#4B5563'>(toca uno; solo se prepara el que estás viendo)</span></div>", unsafe_allow_html=True)
# En ordenador, los 4 en una fila; en móvil, grandes de dos en dos.
_APARTADOS_NAV = [("inicio", "Inicio", ":material/home:")] + _APARTADOS
_filas_ap = [_APARTADOS_NAV[:2], _APARTADOS_NAV[2:4], _APARTADOS_NAV[4:]] if _es_movil else [_APARTADOS_NAV]
for _fila_ap in _filas_ap:
    _cols_ap = st.columns(len(_fila_ap))
    for _col_ap, (_clave_ap, _nombre_ap, _icono_ap) in zip(_cols_ap, _fila_ap):
        _es_activo = st.session_state["apartado_activo"] == _clave_ap
        _col_ap.button(
            _nombre_ap,
            icon=_icono_ap,
            key=f"apartado_btn_{_clave_ap}" + ("_activo" if _es_activo else ""),
            use_container_width=True,
            on_click=_cambiar_apartado,
            args=(_clave_ap,),
        )
apartado_activo = st.session_state["apartado_activo"]
if modo_movil:
    st.button("⚡ Apunte rápido", key="btn_apunte_rapido_movil", use_container_width=True, on_click=_ir_a_apartado, args=("registrar",), type="primary")
st.markdown("---")

if apartado_activo == "registrar":
    titulo_con_ayuda("📝 Registrar Movimiento",
        "Aquí se apunta cada ingreso y cada gasto de la hermandad, siempre vinculado a una partida de Palacio. Si se paga o se cobra a plazos, el resto queda pendiente en este mismo asiento, sin crear otro.")
    _fv = st.session_state.get("form_registro_version", 0)

    _rec = _ultimo_registro()
    c_r1, c_r2 = st.columns(2)
    with c_r1:
        tipo = st.radio("Tipo de Apunte:", ["Ingreso", "Gasto"], horizontal=True, key=f"reg_tipo_{_fv}")
        fecha_movimiento = st.date_input("Fecha del movimiento:", value=ahora_madrid().date(), format="DD/MM/YYYY", key=f"reg_fecha_mov_{_fv}", help="El día en que el dinero entró o salió de verdad. Si el banco lo cargó el 5 y lo apuntas el 10, pon el 5.")
        st.caption("📅 Pon el día en que el dinero entró o salió de verdad, aunque lo apuntes hoy. Ejemplo: cargo del banco del 5, apuntado el 10 → fecha 05/01.")
        _cuentas = ["Caja", "Banco"]
        cuenta = st.radio("Destino / Origen del dinero:", _cuentas, index=_indice_recordado(_cuentas, _rec.get("cuenta")), horizontal=True, key=f"reg_cuenta_{_fv}")
        _formas = ["Efectivo", "Tarjeta / TPV Físico"] if cuenta == "Caja" else ["Tarjeta / TPV", "Transferencia Bancaria", "Domiciliación Bancaria", "Cargo / Comisión Bancaria"]
        forma_pago = st.selectbox("Forma o Canal de Pago:", _formas, index=_indice_recordado(_formas, _rec.get("forma_pago")), key=f"reg_pago_{_fv}")
        _partidas_tipo = obtener_partidas_una_vez(tipo)
        partida = st.selectbox("Concepto General o Partida:", _partidas_tipo, index=_indice_recordado(_partidas_tipo, (_rec.get("partidas") or {}).get(tipo)), key=f"reg_partida_{_fv}")
        if _rec and cuenta == _rec.get("cuenta") and forma_pago == _rec.get("forma_pago") and partida == (_rec.get("partidas") or {}).get(tipo):
            st.caption("↩️ Cuenta, forma de pago y partida recordadas de tu último apunte: solo te falta el detalle y el importe.")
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
        if st.button("Asentar Asiento Contable", use_container_width=True, disabled=es_solo_lectura, type="primary"):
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
                _ahora_reg = ahora_madrid()
                _fecha_reg = f"{fecha_movimiento.isoformat()} {_ahora_reg.strftime('%H:%M') if fecha_movimiento == _ahora_reg.date() else '12:00'}"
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
                    _mensaje_ok = mensaje_asiento_guardado(_id_ultimo_asiento(conn), _total, concepto, cuenta, forma_pago, _fecha_es(_fecha_reg[:10]), pendiente=_pendiente_resto)
                else:
                    cursor.execute("INSERT INTO contabilidad (fecha, tipo, origen_destino, partida, proveedor, num_factura, concepto, observaciones, forma_pago, importe, comprobante, eliminado, pendiente, importe_liquidado) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, 0, ?, ?)", (_fecha_reg, tipo, cuenta, partida, proveedor_nuevo.strip(), num_factura.strip(), concepto.strip(), _obs_base.strip(), forma_pago, importe, n_arc, 1 if es_pendiente else 0, 0.0 if es_pendiente else round(float(importe), 2)))
                    conn.commit(); conn.sync()
                    registrar_auditoria(quien_opera, "NUEVO ASIENTO", f"{tipo} de {float(importe):.2f} € en {cuenta} ({partida} - {concepto[:40]})")
                    _mensaje_ok = mensaje_asiento_guardado(_id_ultimo_asiento(conn), importe, concepto, cuenta, forma_pago, _fecha_es(_fecha_reg[:10]))
                _recordar_registro(tipo, cuenta, forma_pago, partida)
                st.session_state["form_registro_version"] = _fv + 1
                datos_actualizados()
                aviso_ok(_mensaje_ok); st.rerun()

    st.markdown("---")
    with st.expander("🍻 Cierre Rápido de Ambigú 'Taskilla Sixtina' (Asiento Automático del Día)", expanded=False):
        _tkv = st.session_state.get("form_taskilla_version", 0)
        st.caption("Cuenta todo el efectivo junto, incluido el fondo de cambio: la app lo descuenta sola. El fondo ya está en caja, ni entra ni sale de la hermandad, no genera asiento y se queda para el próximo jueves.")
        ct1, ct2 = st.columns(2)
        with ct1:
            tsk_acto = st.text_input("Acto / Día de apertura:", placeholder="Ej: Cabildo General / Ensayo Costaleros", key=f"tsk_acto_{_tkv}")
            tsk_fondo = st.number_input("Fondo de cambio al abrir (€) (se recuerda):", min_value=0.0, value=fondo_taskilla_recordado(), step=1.0, format="%.2f", key=f"tsk_fondo_{_tkv}")
            tsk_contado = st.number_input("Efectivo contado en caja al cerrar (€) (incluido el fondo):", min_value=0.0, step=5.0, format="%.2f", key=f"tsk_contado_{_tkv}")
            tsk_tarjeta = st.number_input("Total cobrado por TARJETA / TPV / Bizum (€):", min_value=0.0, step=5.0, format="%.2f", key=f"tsk_tarj_{_tkv}")
        with ct2:
            p_ing_disp = obtener_partidas_una_vez("Ingreso")
            idx_tsk_i = next((i for i, p in enumerate(p_ing_disp) if p.startswith("IH2")), 0)
            tsk_part_ing = st.selectbox("Partida oficial para Ingresos Ambigú:", p_ing_disp, index=idx_tsk_i, key=f"tsk_pi_{_tkv}")
            tsk_gastos = st.number_input("Gastos menores pagados de caja (€) (Hielo, pan...):", min_value=0.0, step=1.0, format="%.2f", key=f"tsk_gas_{_tkv}")
            p_gas_disp = obtener_partidas_una_vez("Gasto")
            idx_tsk_g = next((i for i, p in enumerate(p_gas_disp) if p.startswith("QH9")), 0)
            tsk_part_gas = st.selectbox("Partida oficial para Gastos Menores:", p_gas_disp, index=idx_tsk_g, key=f"tsk_pg_{_tkv}")

        tsk_calculo = calculo_cierre_taskilla(tsk_fondo, tsk_contado, tsk_tarjeta, tsk_gastos)
        mostrar_calculo_cierre_taskilla(tsk_calculo)
        tsk_foto = st.file_uploader("📸 Adjuntar foto de la Hoja de Arqueo rellena (Opcional):", type=["png", "jpg", "jpeg", "pdf"], key=f"tsk_foto_{_tkv}", disabled=es_solo_lectura)

        bloqueo_tsk = comprobar_bloqueo_una_vez(quien_opera)
        if bloqueo_tsk:
            st.warning(bloqueo_tsk)
            st.button("🔒 GUARDADO DESACTIVADO TEMPORALMENTE", disabled=True, use_container_width=True, key="tsk_lock")
        else:
            if st.button("✅ ASENTAR CIERRE DE TASKILLA SIXTINA AHORA", use_container_width=True, disabled=es_solo_lectura, key="btn_save_tsk", type="primary"):
                if tsk_calculo.get("error"):
                    st.error("⚠️ " + tsk_calculo["error"])
                else:
                    registrar_presencia_usuario(quien_opera, "Cierre Taskilla Sixtina")
                    f_ahora = ahora_madrid().strftime("%Y-%m-%d %H:%M")
                    desc_acto = tsk_acto.strip() if tsk_acto.strip() else ahora_madrid().strftime("%d/%m/%Y")
                    n_arc = ""
                    if tsk_foto is not None:
                        n_arc = nombre_archivo_seguro(tsk_foto.name)
                        guardar_archivo_nube(n_arc, tsk_foto.getbuffer())
                    obs_tsk = (f"Arqueo Taskilla: fondo de cambio {fmt_eur(tsk_calculo['fondo'])} ya en caja (sin asiento, queda para el próximo jueves), "
                               f"efectivo contado {fmt_eur(tsk_calculo['contado'])}, gastos de caja {fmt_eur(tsk_calculo['gastos'])}; "
                               f"venta en efectivo {fmt_eur(tsk_calculo['venta_efectivo'])}, tarjeta/Bizum {fmt_eur(tsk_calculo['tarjeta'])}, "
                               f"venta total {fmt_eur(tsk_calculo['venta_total'])}.")
                    conn = conectar_bd(); cur = conn.cursor()
                    if tsk_calculo["venta_efectivo"] > 0:
                        cur.execute("INSERT INTO contabilidad (fecha, tipo, origen_destino, partida, proveedor, num_factura, concepto, observaciones, forma_pago, importe, comprobante, eliminado, pendiente, importe_liquidado) VALUES (?, 'Ingreso', 'Caja', ?, 'Ambigú Taskilla Sixtina', '', ?, ?, 'Efectivo', ?, ?, 0, 0, ?)", (f_ahora, tsk_part_ing, f"Recaudación Efectivo Taskilla Sixtina ({desc_acto})", obs_tsk, tsk_calculo["venta_efectivo"], n_arc, tsk_calculo["venta_efectivo"]))
                    if tsk_calculo["tarjeta"] > 0:
                        cur.execute("INSERT INTO contabilidad (fecha, tipo, origen_destino, partida, proveedor, num_factura, concepto, observaciones, forma_pago, importe, comprobante, eliminado, pendiente, importe_liquidado) VALUES (?, 'Ingreso', 'Banco', ?, 'Ambigú Taskilla Sixtina', '', ?, ?, 'Tarjeta / TPV Físico', ?, ?, 0, 0, ?)", (f_ahora, tsk_part_ing, f"Recaudación Tarjeta/TPV Taskilla Sixtina ({desc_acto})", obs_tsk, tsk_calculo["tarjeta"], n_arc, tsk_calculo["tarjeta"]))
                    if tsk_calculo["gastos"] > 0:
                        cur.execute("INSERT INTO contabilidad (fecha, tipo, origen_destino, partida, proveedor, num_factura, concepto, observaciones, forma_pago, importe, comprobante, eliminado, pendiente, importe_liquidado) VALUES (?, 'Gasto', 'Caja', ?, 'Ambigú Taskilla Sixtina', '', ?, ?, 'Efectivo', ?, ?, 0, 0, ?)", (f_ahora, tsk_part_gas, f"Gastos menores barra Taskilla Sixtina ({desc_acto})", obs_tsk, tsk_calculo["gastos"], n_arc, tsk_calculo["gastos"]))
                    conn.commit(); conn.sync()
                    try:
                        ejecutar_turso_http("INSERT OR REPLACE INTO config_sistema (clave, valor) VALUES ('fondo_taskilla', ?)", (f"{tsk_calculo['fondo']:.2f}",))
                    except Exception:
                        pass
                    registrar_auditoria(quien_opera, "CIERRE TASKILLA", f"Arqueo {desc_acto} (Fondo {tsk_calculo['fondo']:.2f} € sin asiento, Contado {tsk_calculo['contado']:.2f} €, Venta efectivo {tsk_calculo['venta_efectivo']:.2f} €, Tarj {tsk_calculo['tarjeta']:.2f} €, Gas {tsk_calculo['gastos']:.2f} €, Venta total {tsk_calculo['venta_total']:.2f} €)")
                    st.session_state["form_taskilla_version"] = _tkv + 1
                    datos_actualizados()
                    aviso_ok(f"✅ Cierre de La Taskilla Sixtina asentado: venta total {fmt_eur(tsk_calculo['venta_total'])}. El fondo de {fmt_eur(tsk_calculo['fondo'])} queda en caja para el próximo jueves, sin asiento."); st.rerun()

    with st.expander("🏦 Importar Remesa de Cuotas desde Excel del Banco (.xlsx / .xls)", expanded=False):
        st.caption("Sube el archivo Excel exportado por tu banco para registrar automáticamente cada hermano junto con su cuota abonada en la cuenta Banco.")
        df_plantilla = pd.DataFrame([
            {"Referencia": "REM-2026-001", "Hermano": "Manuel García López", "IBAN": "ES0000000000000000000000", "Importe": 35.00, "Vencimiento": "05/11/2026", "Estado": "Pagado"}
        ])
        boton_archivo_preparado(
            "plantilla_remesa_v2", "📥 Preparar Plantilla Excel de Ejemplo (.xlsx)",
            "⬇️ Descargar Plantilla Excel de Ejemplo (.xlsx)",
            lambda: generar_excel(df_plantilla, plantilla=True, hoja="Plantilla_Remesa"), "Plantilla_Remesa_Ejemplo.xlsx",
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
            if st.button("Confirmar y Registrar Traspaso Interno", use_container_width=True, disabled=es_solo_lectura, type="primary"):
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
            return generar_excel(df_plantilla_borrador, plantilla=True,
                                 hoja="Borrador_Mayordomia")
        boton_archivo_preparado(
            "plantilla_borrador_v2", "📥 Preparar Plantilla Excel para Borrador de Mayordomía",
            "⬇️ Descargar Plantilla Excel para Borrador de Mayordomía",
            _generar_plantilla_borrador, "Plantilla_Borrador_Mayordomia.xlsx",
            "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")

        excel_borrador = st.file_uploader("Subir archivo Excel del borrador cumplimentado (.xlsx):", type=["xlsx"], key="up_excel_borrador", disabled=es_solo_lectura)
        if excel_borrador is not None:
            try:
                df_b = pd.read_excel(excel_borrador).dropna(how="all")
                st.dataframe(fmt_tabla_eur(df_b), use_container_width=True, hide_index=True)
                if st.button(f"🚀 Volcar {len(df_b)} apuntes del borrador a la Contabilidad", use_container_width=True, key="btn_volcar_borrador", disabled=es_solo_lectura, type="primary"):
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
    titulo_con_ayuda("🔍 Libro Diario y Filtros",
        "Aquí están todos los asientos. Se puede buscar, filtrar por fechas o partida, editar cada asiento en su propia tarjeta y preparar su recibo o justificante. Los pendientes y fraccionados se ven con su chip ámbar.")
    _df_pendientes = df_global[df_global["Falta (€)"] > 0] if not df_global.empty else df_global.iloc[0:0]
    with st.expander(f"⏳ Pendientes de pago/cobro ({len(_df_pendientes) + len(_restos_sin_apunte)}): aquí se añaden los pagos de un fraccionado", expanded=not _df_pendientes.empty or bool(_restos_sin_apunte)):
        if _df_pendientes.empty and not _restos_sin_apunte:
            st.caption("No hay nada pendiente de pago ni de cobro.")
        else:
            st.caption("Cada fraccionado es un solo asiento con su lista de pagos y lo que falta: no lo metas de nuevo como movimiento. Mientras no esté liquidado sale solo aquí, en Pendientes, y no se repite en el listado de movimientos; cuando completes el total aparecerá en el listado ya liquidado, con todos los pagos y sus fechas, sin crear otro asiento. Cada vez que pagues o cobres una parte, escribe el importe y la fecha y pulsa «➕ Añadir pago/cobro a este asiento» (vale para el 2º, el 3º y los que hagan falta); solo ese importe mueve el saldo de caja/banco.")
            if not _df_pendientes.empty:
                dibujar_tabla_movimientos(_df_pendientes, prefijo="pendientes")
            dibujar_restos_sin_apunte(_restos_sin_apunte, prefijo="diario")
    # Idea 2 ultimas ideas (26/12/2026): buscador protagonista con lupa
    # grande y Filtros como pastilla a la derecha en ordenador y como
    # boton a todo el ancho debajo en movil (segun maqueta). El panel de
    # filtros se abre a todo el ancho para que no quede estrecho, con los
    # mismos filtros de siempre.
    def _buscador_diario():
        try:
            return st.text_input("Buscar en el Libro Diario", placeholder="Buscar por concepto, partida o importe…", key="f_texto", label_visibility="collapsed", icon=":material/search:")
        except TypeError:
            return st.text_input("🔍 Buscar en el Libro Diario", placeholder="Buscar por concepto, partida o importe…", key="f_texto", label_visibility="collapsed")
    def _alternar_filtros_diario():
        st.session_state["ver_filtros_diario"] = not st.session_state.get("ver_filtros_diario", False)
    if _es_movil:
        f_texto = _buscador_diario()
        st.button("⚙️ Filtros y fechas", key="btn_filtros_diario", use_container_width=True, on_click=_alternar_filtros_diario)
    else:
        _col_buscar, _col_filtros = st.columns((4.2, 1))
        with _col_buscar:
            f_texto = _buscador_diario()
        with _col_filtros:
            st.button("⚙️ Filtros", key="btn_filtros_diario", use_container_width=True, on_click=_alternar_filtros_diario)
    # Valores vigentes aunque el panel este cerrado (los widgets del
    # panel usan las mismas claves y los actualizan al abrirlo).
    f_cuenta = st.session_state.get("f_cuenta", "Todas")
    f_tipo = st.session_state.get("f_tipo", "Todos")
    f_pago = st.session_state.get("f_pago", "Todas")
    r_fechas = st.session_state.get("f_fechas", (date.today().replace(month=1, day=1), date.today()))
    f_partidas = st.session_state.get("f_partidas", [])
    f_proveedor = st.session_state.get("f_proveedor", "Todos")
    agrupar_conceptos = st.session_state.get("f_agrupar", False)
    if st.session_state.get("ver_filtros_diario", False):
        with st.container(border=True):
            st.markdown("**⚙️ Filtros y fechas**")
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
    if f_texto:
        # Buscador protagonista: concepto, partida, proveedor, factura,
        # observaciones y tambien importe (como dice su texto de ayuda),
        # aceptando 115, 115,00, 1.000 o 1000.
        _busca = str(f_texto).strip()
        _busca_imp = _busca.replace("€", "").replace(" ", "").replace(".", "").replace(",", ".")
        _imp_txt = df_f['Importe (€)'].apply(lambda v: f"{abs(float(v or 0)):.2f}")
        _coincide = (df_f['Concepto'].astype(str).str.contains(_busca, case=False, regex=False)
                     | df_f['Partida'].astype(str).str.contains(_busca, case=False, regex=False)
                     | df_f['Proveedor'].astype(str).str.contains(_busca, case=False, regex=False)
                     | df_f['Nº Factura'].astype(str).str.contains(_busca, case=False, regex=False)
                     | df_f['Observaciones'].astype(str).str.contains(_busca, case=False, regex=False)
                     | _imp_txt.str.contains(_busca_imp, regex=False))
        df_f = df_f.loc[_coincide]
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
                f"extracto_xlsx_v2_{_firma_extracto}", "📊 Preparar Tabla a Excel (.xlsx)",
                "⬇️ Exportar Tabla a Excel (.xlsx)",
                lambda: generar_excel(df_f, agrupar=agrupar_conceptos, titulo=f"Extracto del Libro Diario — Ejercicio {ahora_madrid().year}", hoja="Extracto"),
                "Contabilidad_Desamparados.xlsx",
                "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
        # Solo para dibujar el listado: los fraccionados sin liquidar ya
        # están arriba en «Pendientes de pago/cobro» y no se repiten aquí.
        # df_f queda intacto, así que totales, filtros y Excel/PDF siguen
        # contando lo ya pagado/cobrado de esos asientos como hasta ahora.
        _es_frac_sin_liq = df_f.apply(es_fraccionado_sin_liquidar, axis=1)
        df_listado = df_f.loc[~_es_frac_sin_liq]
        _n_frac_ocultos = int(_es_frac_sin_liq.sum())
        # Diario plegado al abrir (26/12/2026, a petición de Pablo): el
        # listado sale cerrado por defecto y se despliega con un toque.
        # Una vez desplegado, Anterior/Siguiente como en «menos toques»,
        # paginado de 10 en 10 para no ralentizar.
        _titulo_listado = f"📋 Listado de Movimientos ({len(df_listado)} apuntes): pulsa aquí para desplegarlo"
        if _n_frac_ocultos:
            _titulo_listado += f" · {_n_frac_ocultos} fraccionado{'s' if _n_frac_ocultos != 1 else ''} sin liquidar en Pendientes"
        with st.expander(_titulo_listado, expanded=False):
            if _n_frac_ocultos:
                st.caption("Los fraccionados sin liquidar no salen en este listado para no duplicarlos: están arriba, en «⏳ Pendientes de pago/cobro», donde se les añaden los pagos. Cuando queden liquidados del todo aparecerán aquí. Los totales de arriba y el Excel/PDF no cambian: siguen contando lo ya pagado/cobrado de esos asientos.")
            if df_listado.empty:
                estado_vacio_movimientos()
            else:
                dibujar_tabla_movimientos(df_listado)

    else:
        estado_vacio_movimientos()

    st.markdown("---")

    st.markdown("#### 🔄 Auditoría de Movimientos Internos de Tesorería")
    df_t_vista = df_traspasos_todos
    with st.expander(f"📋 Ver Historial de Traspasos Internos de Fondos ({len(df_t_vista)} movimientos registrados)", expanded=False):
        dibujar_tabla_traspasos(df_t_vista)
if apartado_activo == "presupuestos":
    titulo_con_ayuda("📊 Control Presupuestario del Ejercicio en Curso",
        "Aquí se ve cómo va el ejercicio frente a lo presupuestado y se prepara el informe anual para el Cabildo General y el impreso oficial de rendición de cuentas para Palacio. El cierre anual también está aquí: antes de cerrarlo, descarga la copia integral en Configuración.")
    _anio_pres = ahora_madrid().year
    st.markdown(
        "<div class='cabecera-ejercicio'>"
        f"<div class='titulo-ej'>Presupuesto del ejercicio {_anio_pres}</div>"
        "<div class='sub-ej'>Comparativa de lo presupuestado frente a lo ejecutado, partida a partida. "
        "El semáforo avisa de un vistazo: verde si va bien, ámbar si se acerca al límite y burdeos si se pasa.</div>"
        "<div class='semaforos-ej'>"
        "<span class='semaforo-ej'><span class='punto' style='background:#1B6B3A'></span>En curso</span>"
        "<span class='semaforo-ej'><span class='punto' style='background:#D97706'></span>Cerca del límite</span>"
        "<span class='semaforo-ej'><span class='punto' style='background:#800020'></span>Superado</span>"
        "<span class='semaforo-ej'><span class='punto' style='background:#9CA3AF'></span>Sin presupuesto</span>"
        "</div></div>",
        unsafe_allow_html=True,
    )
    df_pres = leer_tabla_turso("SELECT partida, importe_presupuestado FROM presupuestos")
    dict_pres = dict(zip(df_pres['partida'], df_pres['importe_presupuestado']))
    col_p1, col_p2 = st.columns((1, 2.3))
    with col_p1:
        st.markdown("**Asignar Presupuesto Anual**")
        p_tipo_sel = st.radio("Tipo de Partida:", ["Ingreso", "Gasto"], horizontal=True, key="pres_tipo")
        p_sel = st.selectbox("Seleccione Partida:", obtener_partidas_una_vez(p_tipo_sel), key="pres_part")
        val_actual_p = float(dict_pres.get(p_sel, 0.0))
        nuevo_pres = st.number_input("Presupuesto Asignado (€):", min_value=0.0, value=val_actual_p, step=50.0, format="%.2f")
        if st.button("💾 Fijar Presupuesto", use_container_width=True, disabled=es_solo_lectura, type="primary"):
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
        if st.button("⚠️ EJECUTAR CIERRE ANUAL", use_container_width=True, key="btn_peligro_cierre_anual", disabled=es_solo_lectura or confirma_cierre.strip().upper() != "CERRAR"):
            if not df_global.empty:
                _pdf_cierre = generar_pdf_cierre(df_global, anio_cierre, caja_ini, banco_ini, s_caja, s_banco)
                pdf_cierre_bytes = _pdf_cierre.getvalue() if hasattr(_pdf_cierre, "getvalue") else _pdf_cierre
                st.session_state["ultimo_pdf_cierre"] = pdf_cierre_bytes
                _excel_cierre = generar_excel(df_global, titulo=f"Libro Diario · Cierre del ejercicio {ahora_madrid().year}", hoja="Libro_Diario")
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
                _estado = "⚪ Sin presupuesto" if not pres_v else ("🔴 Superado" if (tipo_comp == "Gasto" and _pct > 100) else ("🟠 Cerca del límite" if (tipo_comp == "Gasto" and _pct >= 85) else "🟢 En curso"))  # semáforo fino por partida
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
                        f"presupuesto_xlsx_v2_{tipo_comp}", f"📥 Preparar Excel {tipo_comp}s",
                        f"⬇️ Excel {tipo_comp}s",
                        lambda df_tot=df_tot, tipo_comp=tipo_comp: generar_excel(df_tot, titulo=f"Presupuesto del ejercicio {ahora_madrid().year} · {tipo_comp}s", subtitulo="Área de Mayordomía · Presupuestado, ejecutado y diferencia por partida", hoja=f"Presupuestos_{tipo_comp}s", tipo_presupuesto=tipo_comp),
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

        st.markdown("**👑 Informe anual para el Cabildo General de Hermanos**")
        st.caption("Rendición de cuentas del ejercicio en PDF con fondo blanco, para imprimir en folio blanco normal: portada con el escudo en burdeos, resumen, desglose por partidas y pendientes con firmas. Solo se fabrica cuando lo preparas. El impreso oficial de Palacio va aparte, abajo, en su formato.")
        boton_archivo_preparado(
            "informe_anual_cabildo_pdf", "👑 Preparar INFORME ANUAL CABILDO GENERAL (PDF fondo blanco)",
            "⬇️ IMPRIMIR INFORME ANUAL CABILDO GENERAL (PDF)",
            lambda: generar_informe_cabildo_anual(df_global, caja_ini, banco_ini, s_caja, s_banco, anio=ahora_madrid().year),
            f"Informe_Anual_Cabildo_General_{ahora_madrid().year}.pdf", "application/pdf")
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
    titulo_con_ayuda("⚙️ Configuración y Respaldos",
        "Aquí se guardan las copias de seguridad y los datos de la hermandad. Si algo fallara, desde aquí se puede recuperar todo.")
    # Manual breve (26/12/2026): solo se fabrica al prepararlo, sin
    # consultas nuevas. Tambien lo puede descargar el modo solo lectura,
    # para que la junta tenga el procedimiento a mano.
    st.markdown("**📖 Manual de mayordomía**")
    st.caption("Guía breve de la aplicación, en lenguaje llano: entrar, registrar, cierre de La Taskilla, informes, copia de seguridad y qué no tocar.")
    boton_archivo_preparado(
        "manual_mayordomia", "📖 Preparar MANUAL DE MAYORDOMÍA (PDF)",
        "⬇️ DESCARGAR MANUAL DE MAYORDOMÍA (PDF)",
        generar_manual_mayordomia, "Manual_Mayordomia_Desamparados.pdf",
        "application/pdf")
    st.markdown("---")
    col_c1, col_c2 = st.columns(2)
    with col_c1:
        st.markdown("**💰 Fondos Iniciales de Apertura**")
        caja_inf = st.number_input("Dinero inicial en Caja Física (€):", min_value=0.0, value=float(caja_ini), step=50.0, format="%.2f")
        banco_inf = st.number_input("Dinero inicial en Cuenta Bancaria (€):", min_value=0.0, value=float(banco_ini), step=50.0, format="%.2f")
        if st.button("💾 Guardar Saldos Iniciales", use_container_width=True, disabled=es_solo_lectura, type="primary"):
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
            if st.button("💾 Guardar Datos Canónicos", use_container_width=True, disabled=es_solo_lectura, key="btn_sv_leg", type="primary"):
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
        if st.button("Guardar Nueva Partida", use_container_width=True,disabled=es_solo_lectura, type="primary"):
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
                                if st.button("Guardar", key=f"sv_p_{pid}", use_container_width=True, disabled=es_solo_lectura, type="primary"):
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

# Pie discreto de la hermandad, abajo del todo (26/12/2026).
pie_pagina()
