import io
import os
import pandas as pd
from datetime import datetime, date
from zoneinfo import ZoneInfo
import html as _html

def _ahora():
    return datetime.now(ZoneInfo("Europe/Madrid"))

def fmt_eur(valor):
    try:
        v = float(valor)
    except Exception:
        v = 0.0
    return f"{v:,.2f} €".replace(",", "X").replace(".", ",").replace("X", ".")

def _cardinal_es(n, apocope=False):
    """Cardinal en español (masculino) para 0 <= n < 1.000.000.000.

    Con apocope=True, «uno» final se acorta a «un» (un euro, veintiún mil).
    """
    unidades = ["cero", "uno", "dos", "tres", "cuatro", "cinco", "seis",
                "siete", "ocho", "nueve", "diez", "once", "doce", "trece",
                "catorce", "quince", "dieciséis", "diecisiete", "dieciocho",
                "diecinueve", "veinte", "veintiuno", "veintidós", "veintitrés",
                "veinticuatro", "veinticinco", "veintiséis", "veintisiete",
                "veintiocho", "veintinueve"]
    decenas = {30: "treinta", 40: "cuarenta", 50: "cincuenta", 60: "sesenta",
               70: "setenta", 80: "ochenta", 90: "noventa"}
    centenas = {100: "ciento", 200: "doscientos", 300: "trescientos",
                400: "cuatrocientos", 500: "quinientos", 600: "seiscientos",
                700: "setecientos", 800: "ochocientos", 900: "novecientos"}

    def menor_100(x):
        if x < 30:
            return unidades[x]
        d, u = divmod(x, 10)
        return decenas[d * 10] + (f" y {unidades[u]}" if u else "")

    def menor_1000(x):
        if x == 100:
            return "cien"
        c, resto = divmod(x, 100)
        partes = []
        if c:
            partes.append(centenas[c * 100])
        if resto:
            partes.append(menor_100(resto))
        return " ".join(partes) if partes else "cero"

    def acortar(txt):
        # uno -> un, veintiuno -> veintiún, también tras «y» o centenas.
        if txt.endswith("veintiuno"):
            return txt[:-len("veintiuno")] + "veintiún"
        if txt == "uno" or txt.endswith(" uno"):
            return txt[:-3] + "un"
        return txt

    if n >= 1000000:
        millones, resto = divmod(n, 1000000)
        if millones == 1:
            cabeza = "un millón"
        else:
            cabeza = f"{acortar(_cardinal_es(millones))} millones"
        return cabeza + (f" {_cardinal_es(resto, apocope=apocope)}" if resto else "")
    if n >= 1000:
        miles, resto = divmod(n, 1000)
        cabeza = "mil" if miles == 1 else f"{acortar(menor_1000(miles))} mil"
        return cabeza + (f" {acortar(menor_1000(resto)) if apocope else menor_1000(resto)}" if resto else "")
    txt = menor_1000(n)
    return acortar(txt) if apocope else txt

def importe_en_letras(valor):
    """Cantidad en letras: 1.234,56 € -> «mil doscientos treinta y cuatro
    euros con cincuenta y seis céntimos»."""
    from decimal import Decimal, ROUND_HALF_UP
    try:
        total_centimos = int((Decimal(repr(abs(float(valor)))) * 100).quantize(
            Decimal("1"), rounding=ROUND_HALF_UP))
    except Exception:
        total_centimos = 0
    euros, centimos = divmod(total_centimos, 100)
    if euros == 0 and centimos:
        return f"{_cardinal_es(centimos, apocope=True)} " + ("céntimo" if centimos == 1 else "céntimos")
    _de = " de" if euros >= 1000000 and euros % 1000000 == 0 else ""
    txt = f"{_cardinal_es(euros, apocope=True)}{_de} " + ("euro" if euros == 1 else "euros")
    if centimos:
        txt += f" con {_cardinal_es(centimos, apocope=True)} " + ("céntimo" if centimos == 1 else "céntimos")
    return txt

def _fecha_es(valor):
    """Fecha guardada (AAAA-MM-DD[ HH:MM]) como DD/MM/AAAA [HH:MM] en los PDF."""
    txt = str(valor or "").strip()
    if not txt or txt.lower() in ("nan", "none", "nat"):
        return ""
    for fmt in ("%Y-%m-%d %H:%M:%S", "%Y-%m-%d %H:%M", "%Y-%m-%d",
                "%d/%m/%Y %H:%M:%S", "%d/%m/%Y %H:%M", "%d/%m/%Y"):
        try:
            dt = datetime.strptime(txt, fmt)
            return dt.strftime("%d/%m/%Y %H:%M" if "%H" in fmt else "%d/%m/%Y")
        except Exception:
            pass
    return txt

def _esc(valor):
    return _html.escape("" if valor is None else str(valor), quote=False)

def _liquidado_fila(f):
    """Lo pagado/cobrado de un asiento: un parcial cuenta solo por eso."""
    try:
        total = float(f.get('Importe (€)', 0) or 0)
    except Exception:
        total = 0.0
    if 'Liquidado (€)' in f:
        try:
            _liq = float(f.get('Liquidado (€)'))
            if _liq == _liq:  # no NaN
                return min(max(_liq, 0.0), total)
        except Exception:
            pass
    try:
        es_pend = int(float(f.get('Pendiente', 0) or 0)) == 1
    except Exception:
        es_pend = False
    return 0.0 if es_pend else total

def _falta_fila(f):
    if 'Falta (€)' in f:
        try:
            _falta = float(f.get('Falta (€)'))
            if _falta == _falta:  # no NaN
                return max(_falta, 0.0)
        except Exception:
            pass
    try:
        return max(float(f.get('Importe (€)', 0) or 0) - _liquidado_fila(f), 0.0)
    except Exception:
        return 0.0

def _serie_liquidado(df):
    if df is None or getattr(df, "empty", True):
        return pd.Series(dtype=float)
    return df.apply(_liquidado_fila, axis=1)

def _nota_falta(f):
    falta = _falta_fila(f)
    if falta <= 0:
        return ""
    try:
        total = float(f.get('Importe (€)', 0) or 0)
    except Exception:
        total = 0.0
    return f" (total {fmt_eur(total)}; falta {fmt_eur(falta)})"

def _df_seguro(df):
    if df is None or getattr(df, "empty", True):
        return df
    salida = df.copy()
    for col in salida.select_dtypes(include=["object"]).columns:
        salida[col] = salida[col].map(lambda v: _esc(v) if isinstance(v, str) else v)
    return salida
from reportlab.lib.pagesizes import letter, landscape
from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Table as RLTable, TableStyle, Image as RLImage, PageBreak
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib import colors
from db_turso import leer_tabla_turso, obtener_partidas

# Logotipo de la Archidiócesis de Sevilla con «Administración General» debajo,
# extraído del propio impreso oficial de rendición de cuentas (pág. 1),
# reducido a 320 px para que el código no se hinche.
_LOGO_ARCHIDIOCESIS_B64 = (
    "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"
)

def _logo_archidiocesis(ancho=66):
    """Logotipo oficial para la esquina superior derecha del impreso."""
    import base64 as _b64
    datos = io.BytesIO(_b64.b64decode(_LOGO_ARCHIDIOCESIS_B64))
    img = RLImage(datos, width=ancho, height=ancho * 287 / 320)
    img.hAlign = 'RIGHT'
    return img

def marca_agua_vertical(canvas, doc):
    if os.path.exists("escudo.png"):
        canvas.saveState(); canvas.setFillAlpha(0.08); canvas.setStrokeAlpha(0.08)
        canvas.drawImage("escudo.png", 156, 246, width=300, height=300, mask='auto'); canvas.restoreState()

def marca_agua_horizontal(canvas, doc):
    if os.path.exists("escudo.png"):
        canvas.saveState(); canvas.setFillAlpha(0.08); canvas.setStrokeAlpha(0.08)
        canvas.drawImage("escudo.png", 266, 176, width=260, height=260, mask='auto'); canvas.restoreState()

def generar_pdf_recibo(row):
    row = {k: (_esc(v) if isinstance(v, str) else v) for k, v in dict(row).items()}
    buf = io.BytesIO(); doc = SimpleDocTemplate(buf, pagesize=letter, rightMargin=50, leftMargin=50, topMargin=35, bottomMargin=35); story = list(); styles = getSampleStyleSheet(); burdeos = colors.HexColor("#800020")
    t_st = ParagraphStyle('T', parent=styles['Heading1'], fontSize=15, leading=18, alignment=1, textColor=burdeos); n_st = ParagraphStyle('N', parent=styles['Normal'], fontSize=10, leading=14)
    for i, ej in enumerate(["EJEMPLAR PARA EL INTERESADO", "EJEMPLAR PARA LA HERMANDAD"]):
        if os.path.exists("escudo.png"):
            try: img = RLImage("escudo.png", width=95, height=95); img.hAlign = 'CENTER'; story.append(img); story.append(Spacer(1, 8))
            except: pass
        story.append(Paragraph("<b>HERMANDAD DE NUESTRA SEÑORA DE LOS DESAMPARADOS</b>", t_st))
        story.append(Paragraph(f"<b>{ej}</b>", ParagraphStyle('SubE', alignment=1, fontSize=10, textColor=burdeos)))
        if row.get('Tipo') == 'Ingreso':
            sub = "JUSTIFICANTE OFICIAL DE RECAUDACIÓN"
        else:
            sub = "ORDEN DE PAGO A PROVEEDOR / ACREEDOR"
        story.append(Paragraph(sub, ParagraphStyle('S', alignment=1, fontSize=11, textColor=colors.gray))); story.append(Spacer(1, 15))
        importe_positivo = abs(float(row.get('Importe (€)', 0.0)))
        prov_txt = str(row.get('Proveedor', '') or '').strip() or "No especificado"
        fac_txt = str(row.get('Nº Factura', '') or '').strip() or "S/N"
        t_data = [
            [Paragraph(f"<b>Nº Asiento:</b> #{row.get('id')}", n_st), Paragraph(f"<b>Fecha:</b> {_fecha_es(row.get('Fecha'))}", n_st)], 
            [Paragraph(f"<b>Tipo Operación:</b> {row.get('Tipo')}", n_st), Paragraph(f"<b>Cuenta Asignada:</b> {row.get('Cuenta')}", n_st)], 
            [Paragraph(f"<b>Partida Contable:</b> {row.get('Partida')}", n_st), Paragraph(f"<b>Forma Pago:</b> {row.get('Forma Pago')}", n_st)], 
            [Paragraph(f"<b>Proveedor / Interesado:</b> {prov_txt}", n_st), Paragraph(f"<b>Nº Factura / Ticket:</b> {fac_txt}", n_st)], 
            [Paragraph(f"<b>Concepto / Detalle:</b> {row.get('Concepto')}", n_st), Paragraph(f"<b>IMPORTE TOTAL:</b> <font color='#800020'><b>{fmt_eur(importe_positivo)}</b></font>", n_st)],
            [Paragraph(f"<b>Cantidad en letras:</b> {importe_en_letras(importe_positivo).capitalize()}", n_st), ""]
        ]
        if _falta_fila(row) > 0:
            verbo_rec = "Cobrado" if row.get('Tipo') == 'Ingreso' else "Pagado"
            t_data.append([Paragraph(f"<b>{verbo_rec}:</b> {fmt_eur(_liquidado_fila(row))}", n_st), Paragraph(f"<b>Pendiente:</b> {fmt_eur(_falta_fila(row))}", n_st)])
        t = RLTable(t_data, colWidths=(250, 250)); t.setStyle(TableStyle([('GRID', (0,0), (-1,-1), 0.5, colors.grey), ('PADDING', (0,0), (-1,-1), 8), ('VALIGN', (0,0), (-1,-1), 'MIDDLE'), ('SPAN', (0,5), (1,5))])); story.append(t); story.append(Spacer(1, 35))
        if row.get('Tipo') == 'Ingreso': story.append(Paragraph("<b>___________________________</b><br/>Firma y Sello del Mayordomo", ParagraphStyle('F', alignment=1, fontSize=10)))
        else:
            tf = RLTable([[Paragraph("<b>___________________________</b><br/>Páguese, El Mayordomo", ParagraphStyle('F1', alignment=1, fontSize=10)), Paragraph("<b>___________________________</b><br/>Recibí, El Beneficiario / Perceptor", ParagraphStyle('F2', alignment=1, fontSize=10))]], colWidths=(250, 250)); tf.setStyle(TableStyle([('ALIGN', (0,0), (-1,-1), 'CENTER')])); story.append(tf)
        if i == 0: story.append(PageBreak())
    doc.build(story, onFirstPage=marca_agua_vertical, onLaterPages=marca_agua_vertical); buf.seek(0); return buf
def generar_pdf_resumen(df, titulo_reporte, agrupar=False):
    titulo_reporte = _esc(titulo_reporte)
    df = _df_seguro(df)
    buf = io.BytesIO(); doc = SimpleDocTemplate(buf, pagesize=landscape(letter), rightMargin=30, leftMargin=30, topMargin=30, bottomMargin=30); story = list(); styles = getSampleStyleSheet(); burdeos = colors.HexColor("#800020")
    t_st = ParagraphStyle('T', parent=styles['Heading1'], fontSize=15, leading=18, alignment=1, textColor=burdeos); s_st = ParagraphStyle('S', parent=styles['Normal'], fontSize=9, leading=12, alignment=1, textColor=colors.gray); n_st = ParagraphStyle('N', parent=styles['Normal'], fontSize=8, leading=11)
    if os.path.exists("escudo.png"):
        try: img = RLImage("escudo.png", width=55, height=55); img.hAlign = 'CENTER'; story.append(img); story.append(Spacer(1, 6))
        except: pass
    story.append(Paragraph("<b>HERMANDAD DE NUESTRA SEÑORA DE LOS DESAMPARADOS</b>", t_st)); story.append(Paragraph(f"Extracto de Cuentas Oficial - {titulo_reporte} | Emitido: {_ahora().strftime('%d/%m/%Y %H:%M')}", s_st)); story.append(Spacer(1, 14))
    t_datos = [[Paragraph("<b><font color='white'>Fecha</font></b>", n_st), Paragraph("<b><font color='white'>Tipo</font></b>", n_st), Paragraph("<b><font color='white'>Cuenta</font></b>", n_st), Paragraph("<b><font color='white'>Partida</font></b>", n_st), Paragraph("<b><font color='white'>Concepto / Detalle</font></b>", n_st), Paragraph("<b><font color='white'>Forma Pago</font></b>", n_st), Paragraph("<b><font color='white'>Importe</font></b>", n_st)]]
    t_ing, t_gas = 0.0, 0.0
    if agrupar:
        df_proc = df.sort_values(by=['Partida', 'Fecha'], ascending=[True, True])
        for part_nom, grupo in df_proc.groupby('Partida', sort=False):
            sub_ing, sub_gas = 0.0, 0.0
            for _, f in grupo.iterrows():
                v = _liquidado_fila(f); v_str = f"-{fmt_eur(v)}" if f.get('Tipo') == 'Gasto' else f"{fmt_eur(v)}"
                if f.get('Tipo') == 'Gasto': t_gas += v; sub_gas += v
                else: t_ing += v; sub_ing += v
                prov_txt = str(f.get('Proveedor', '') or '').strip()
                det_completo = f"<b>[{prov_txt}]</b> {f.get('Concepto')}" if prov_txt else str(f.get('Concepto'))
                t_datos.append([Paragraph(_fecha_es(f.get('Fecha')), n_st), Paragraph(str(f.get('Tipo')), n_st), Paragraph(str(f.get('Cuenta')), n_st), Paragraph(str(f.get('Partida'))[:28], n_st), Paragraph(det_completo[:70] + _nota_falta(f), n_st), Paragraph(str(f.get('Forma Pago')), n_st), Paragraph(v_str, n_st)])
            sub_neto = sub_ing - sub_gas
            sub_str = f"-{fmt_eur(abs(sub_neto))}" if sub_neto < 0 else f"{fmt_eur(sub_neto)}"
            t_datos.append([Paragraph(f"<b>SUBTOTAL {str(part_nom).upper()}</b>", n_st), "", "", "", "", "", Paragraph(f"<b>{sub_str}</b>", n_st)])
    else:
        for _, f in df.iterrows():
            v = _liquidado_fila(f); v_str = f"-{fmt_eur(v)}" if f.get('Tipo') == 'Gasto' else f"{fmt_eur(v)}"
            if f.get('Tipo') == 'Gasto': t_gas += v
            else: t_ing += v
            prov_txt = str(f.get('Proveedor', '') or '').strip()
            det_completo = f"<b>[{prov_txt}]</b> {f.get('Concepto')}" if prov_txt else str(f.get('Concepto'))
            t_datos.append([Paragraph(_fecha_es(f.get('Fecha')), n_st), Paragraph(str(f.get('Tipo')), n_st), Paragraph(str(f.get('Cuenta')), n_st), Paragraph(str(f.get('Partida'))[:28], n_st), Paragraph(det_completo[:70] + _nota_falta(f), n_st), Paragraph(str(f.get('Forma Pago')), n_st), Paragraph(v_str, n_st)])

    t_datos.append([Paragraph("<b>TOTAL INGRESOS FILTRADOS</b>", n_st), "", "", "", "", "", Paragraph(f"<b>{fmt_eur(t_ing)}</b>", n_st)])
    t_datos.append([Paragraph("<b>TOTAL GASTOS FILTRADOS</b>", n_st), "", "", "", "", "", Paragraph(f"<b>-{fmt_eur(t_gas)}</b>", n_st)])
    t_datos.append([Paragraph("<b>RESULTADO NETO DEL EXTRACTO</b>", n_st), "", "", "", "", "", Paragraph(f"<b>{fmt_eur((t_ing - t_gas))}</b>", n_st)])
    t = RLTable(t_datos, colWidths=(75, 45, 45, 120, 250, 115, 70)); t.setStyle(TableStyle([('BACKGROUND', (0,0), (-1,0), burdeos), ('BOTTOMPADDING', (0,0), (-1,-1), 4), ('TOPPADDING', (0,0), (-1,-1), 4), ('GRID', (0,0), (-1,-1), 0.5, colors.grey), ('VALIGN', (0,0), (-1,-1), 'MIDDLE'), ('LINEABOVE', (0,-3), (-1,-3), 1.2, burdeos)])); story.append(t)

    try:
        df_t_pdf = leer_tabla_turso("SELECT id, fecha, origen, destino, importe, concepto FROM traspasos_internos ORDER BY id ASC")
        if not df_t_pdf.empty:
            story.append(Spacer(1, 18))
            story.append(Paragraph("<b>MOVIMIENTOS INTERNOS DE TESORERÍA (TRASPASOS ENTRE CAJA Y BANCO)</b>", ParagraphStyle('SubT', parent=styles['Normal'], fontSize=9, textColor=burdeos)))
            story.append(Spacer(1, 6))
            t_trasp = [[Paragraph("<b><font color='white'>Nº</font></b>", n_st), Paragraph("<b><font color='white'>Fecha</font></b>", n_st), Paragraph("<b><font color='white'>Origen</font></b>", n_st), Paragraph("<b><font color='white'>Destino</font></b>", n_st), Paragraph("<b><font color='white'>Motivo / Concepto</font></b>", n_st), Paragraph("<b><font color='white'>Importe</font></b>", n_st)]]
            for _, ft in df_t_pdf.iterrows():
                t_trasp.append([Paragraph(f"#{ft.get('id')}", n_st), Paragraph(_fecha_es(ft.get('fecha')), n_st), Paragraph(str(ft.get('origen')), n_st), Paragraph(str(ft.get('destino')), n_st), Paragraph(str(ft.get('concepto'))[:65], n_st), Paragraph(f"{fmt_eur(float(ft.get('importe')))}", n_st)])
            tt = RLTable(t_trasp, colWidths=(45, 85, 75, 75, 360, 80)); tt.setStyle(TableStyle([('BACKGROUND', (0,0), (-1,0), burdeos), ('BOTTOMPADDING', (0,0), (-1,-1), 4), ('TOPPADDING', (0,0), (-1,-1), 4), ('GRID', (0,0), (-1,-1), 0.5, colors.grey), ('VALIGN', (0,0), (-1,-1), 'MIDDLE')])); story.append(tt)
    except:
        pass
    doc.build(story, onFirstPage=marca_agua_horizontal, onLaterPages=marca_agua_horizontal); buf.seek(0); return buf
def generar_pdf_cierre(df, anio, c_ini, b_ini, c_fin, b_fin):
    anio = _esc(anio)
    df = _df_seguro(df)
    buf = io.BytesIO(); doc = SimpleDocTemplate(buf, pagesize=landscape(letter), rightMargin=30, leftMargin=30, topMargin=30, bottomMargin=30); story = list(); styles = getSampleStyleSheet(); burdeos = colors.HexColor("#800020")
    t_st = ParagraphStyle('T', parent=styles['Heading1'], fontSize=16, leading=20, alignment=1, textColor=burdeos); s_st = ParagraphStyle('S', parent=styles['Normal'], fontSize=10, leading=13, alignment=1, textColor=colors.gray); n_st = ParagraphStyle('N', parent=styles['Normal'], fontSize=8, leading=11); b_st = ParagraphStyle('B', parent=styles['Normal'], fontSize=9, leading=12)
    if os.path.exists("escudo.png"):
        try: img = RLImage("escudo.png", width=65, height=65); img.hAlign = 'CENTER'; story.append(img); story.append(Spacer(1, 6))
        except: pass
    story.append(Paragraph("<b>HERMANDAD DE NUESTRA SEÑORA DE LOS DESAMPARADOS</b>", t_st))
    story.append(Paragraph(f"<b>ACTA OFICIAL DE CIERRE DE EJERCICIO CONTABLE — AÑO {anio}</b>", ParagraphStyle('SubC', alignment=1, fontSize=11, textColor=burdeos)))
    story.append(Paragraph(f"Documento emitido el: {_ahora().strftime('%d/%m/%Y %H:%M')}", s_st)); story.append(Spacer(1, 14))
    _liq_cierre = _serie_liquidado(df)
    t_ing = _liq_cierre[df['Tipo'] == 'Ingreso'].sum(); t_gas = _liq_cierre[df['Tipo'] == 'Gasto'].sum()
    ing_c = _liq_cierre[(df['Cuenta']=='Caja') & (df['Tipo']=='Ingreso')].sum(); ing_b = _liq_cierre[(df['Cuenta']=='Banco') & (df['Tipo']=='Ingreso')].sum()
    gas_c = _liq_cierre[(df['Cuenta']=='Caja') & (df['Tipo']=='Gasto')].sum(); gas_b = _liq_cierre[(df['Cuenta']=='Banco') & (df['Tipo']=='Gasto')].sum()
    res_data = [[Paragraph("<b><font color='white'>CONCEPTO DE TESORERÍA</font></b>", b_st), Paragraph("<b><font color='white'>CAJA FÍSICA</font></b>", b_st), Paragraph("<b><font color='white'>CUENTA BANCARIA</font></b>", b_st), Paragraph("<b><font color='white'>TOTAL COFRADÍA</font></b>", b_st)], [Paragraph("Saldo Inicial de Apertura", b_st), Paragraph(f"{fmt_eur(c_ini)}", b_st), Paragraph(f"{fmt_eur(b_ini)}", b_st), Paragraph(f"{fmt_eur((c_ini + b_ini))}", b_st)], [Paragraph("Total Ingresos del Ejercicio", b_st), Paragraph(f"+{fmt_eur(ing_c)}", b_st), Paragraph(f"+{fmt_eur(ing_b)}", b_st), Paragraph(f"+{fmt_eur(t_ing)}", b_st)], [Paragraph("Total Gastos del Ejercicio", b_st), Paragraph(f"-{fmt_eur(gas_c)}", b_st), Paragraph(f"-{fmt_eur(gas_b)}", b_st), Paragraph(f"-{fmt_eur(t_gas)}", b_st)], [Paragraph("<b>SALDO FINAL AL CIERRE (Traspasado a Nuevo Curso)</b>", b_st), Paragraph(f"<b>{fmt_eur(c_fin)}</b>", b_st), Paragraph(f"<b>{fmt_eur(b_fin)}</b>", b_st), Paragraph(f"<b>{fmt_eur((c_fin + b_fin))}</b>", b_st)]]
    tr = RLTable(res_data, colWidths=(280, 145, 145, 150)); tr.setStyle(TableStyle([('BACKGROUND', (0,0), (-1,0), burdeos), ('GRID', (0,0), (-1,-1), 0.6, colors.grey), ('PADDING', (0,0), (-1,-1), 6), ('LINEABOVE', (0,-1), (-1,-1), 1.5, burdeos)])); story.append(tr); story.append(Spacer(1, 18))
    story.append(Paragraph("<b>DETALLE COMPLETO DE MOVIMIENTOS DEL EJERCICIO CERRADO</b>", b_st)); story.append(Spacer(1, 6))
    t_datos = [[Paragraph("<b><font color='white'>Fecha</font></b>", n_st), Paragraph("<b><font color='white'>Tipo</font></b>", n_st), Paragraph("<b><font color='white'>Cuenta</font></b>", n_st), Paragraph("<b><font color='white'>Partida</font></b>", n_st), Paragraph("<b><font color='white'>Concepto / Detalle</font></b>", n_st), Paragraph("<b><font color='white'>Forma Pago</font></b>", n_st), Paragraph("<b><font color='white'>Importe</font></b>", n_st)]]
    for _, f in df.sort_values(by="id", ascending=True).iterrows():
        v = _liquidado_fila(f); v_str = f"-{fmt_eur(v)}" if f.get('Tipo') == 'Gasto' else f"{fmt_eur(v)}"
        t_datos.append([Paragraph(_fecha_es(f.get('Fecha')), n_st), Paragraph(str(f.get('Tipo')), n_st), Paragraph(str(f.get('Cuenta')), n_st), Paragraph(str(f.get('Partida'))[:26], n_st), Paragraph(str(f.get('Concepto'))[:45] + _nota_falta(f), n_st), Paragraph(str(f.get('Forma Pago')), n_st), Paragraph(v_str, n_st)])
    tm = RLTable(t_datos, colWidths=(75, 45, 45, 120, 250, 115, 70)); tm.setStyle(TableStyle([('BACKGROUND', (0,0), (-1,0), burdeos), ('PADDING', (0,0), (-1,-1), 4), ('GRID', (0,0), (-1,-1), 0.5, colors.grey), ('VALIGN', (0,0), (-1,-1), 'MIDDLE')])); story.append(tm); story.append(Spacer(1, 35))
    tf = RLTable([[Paragraph("<b>___________________________</b><br/>Vº Bº El Hermano Mayor", ParagraphStyle('F1', alignment=1, fontSize=9)), Paragraph("<b>___________________________</b><br/>El Mayordomo", ParagraphStyle('F2', alignment=1, fontSize=9)), Paragraph("<b>___________________________</b><br/>El Secretario", ParagraphStyle('F3', alignment=1, fontSize=9))]], colWidths=(240, 240, 240)); tf.setStyle(TableStyle([('ALIGN', (0,0), (-1,-1), 'CENTER')])); story.append(tf)
    doc.build(story, onFirstPage=marca_agua_horizontal, onLaterPages=marca_agua_horizontal); buf.seek(0); return buf
def generar_pdf_presupuesto(df, tipo_comp):
    df = _df_seguro(df); tipo_comp = _esc(tipo_comp)
    buf = io.BytesIO(); doc = SimpleDocTemplate(buf, pagesize=letter, rightMargin=40, leftMargin=40, topMargin=35, bottomMargin=35); story = list(); styles = getSampleStyleSheet(); burdeos = colors.HexColor("#800020")
    t_st = ParagraphStyle('T', parent=styles['Heading1'], fontSize=15, leading=18, alignment=1, textColor=burdeos); s_st = ParagraphStyle('S', parent=styles['Normal'], fontSize=9, leading=12, alignment=1, textColor=colors.gray); n_st = ParagraphStyle('N', parent=styles['Normal'], fontSize=9, leading=12)
    if os.path.exists("escudo.png"):
        try: img = RLImage("escudo.png", width=65, height=65); img.hAlign = 'CENTER'; story.append(img); story.append(Spacer(1, 6))
        except: pass
    story.append(Paragraph("<b>HERMANDAD DE NUESTRA SEÑORA DE LOS DESAMPARADOS</b>", t_st))
    story.append(Paragraph(f"Estado Comparativo Presupuestado vs Ejecutado ({tipo_comp}s)", ParagraphStyle('SubP', alignment=1, fontSize=11, textColor=burdeos)))
    story.append(Paragraph(f"Documento emitido el: {_ahora().strftime('%d/%m/%Y %H:%M')}", s_st)); story.append(Spacer(1, 18))
    t_datos = [[Paragraph("<b><font color='white'>Partida / Concepto</font></b>", n_st), Paragraph("<b><font color='white'>Presupuestado</font></b>", n_st), Paragraph("<b><font color='white'>Ejecutado</font></b>", n_st), Paragraph("<b><font color='white'>Diferencia</font></b>", n_st)]]
    for idx, f in df.iterrows():
        es_tot = (idx == len(df) - 1)
        p_txt = f"<b>{f.get('Partida')}</b>" if es_tot else str(f.get('Partida'))
        pr_txt = f"<b>{fmt_eur(f.get('Presupuestado (€)'))}</b>" if es_tot else f"{fmt_eur(f.get('Presupuestado (€)'))}"
        ej_txt = f"<b>{fmt_eur(f.get('Ejecutado (€)'))}</b>" if es_tot else f"{fmt_eur(f.get('Ejecutado (€)'))}"
        df_txt = f"<b>{fmt_eur(f.get('Diferencia (€)'))}</b>" if es_tot else f"{fmt_eur(f.get('Diferencia (€)'))}"
        t_datos.append([Paragraph(p_txt, n_st), Paragraph(pr_txt, n_st), Paragraph(ej_txt, n_st), Paragraph(df_txt, n_st)])
    t = RLTable(t_datos, colWidths=(230, 100, 100, 100)); t.setStyle(TableStyle([('BACKGROUND', (0,0), (-1,0), burdeos), ('PADDING', (0,0), (-1,-1), 6), ('GRID', (0,0), (-1,-1), 0.5, colors.grey), ('VALIGN', (0,0), (-1,-1), 'MIDDLE'), ('LINEABOVE', (0,-1), (-1,-1), 1.5, burdeos)])); story.append(t); story.append(Spacer(1, 45))
    tf = RLTable([[Paragraph("<b>___________________________</b><br/>Vº Bº El Hermano Mayor", ParagraphStyle('F1', alignment=1, fontSize=9)), Paragraph("<b>___________________________</b><br/>El Mayordomo", ParagraphStyle('F2', alignment=1, fontSize=9))]], colWidths=(265, 265)); tf.setStyle(TableStyle([('ALIGN', (0,0), (-1,-1), 'CENTER')])); story.append(tf)
    doc.build(story, onFirstPage=marca_agua_vertical, onLaterPages=marca_agua_vertical); buf.seek(0); return buf

def generar_pdf_presupuesto_global(df_ing, df_gas):
    df_ing = _df_seguro(df_ing); df_gas = _df_seguro(df_gas)
    buf = io.BytesIO(); doc = SimpleDocTemplate(buf, pagesize=letter, rightMargin=40, leftMargin=40, topMargin=30, bottomMargin=30); story = list(); styles = getSampleStyleSheet(); burdeos = colors.HexColor("#800020")
    t_st = ParagraphStyle('T', parent=styles['Heading1'], fontSize=14, leading=17, alignment=1, textColor=burdeos); s_st = ParagraphStyle('S', parent=styles['Normal'], fontSize=8, leading=11, alignment=1, textColor=colors.gray); n_st = ParagraphStyle('N', parent=styles['Normal'], fontSize=8, leading=10); b_st = ParagraphStyle('B', parent=styles['Normal'], fontSize=9, leading=11)
    if os.path.exists("escudo.png"):
        try: img = RLImage("escudo.png", width=55, height=55); img.hAlign = 'CENTER'; story.append(img); story.append(Spacer(1, 4))
        except: pass
    story.append(Paragraph("<b>HERMANDAD DE NUESTRA SEÑORA DE LOS DESAMPARADOS</b>", t_st))
    story.append(Paragraph("<b>ESTADO COMPARATIVO PRESUPUESTARIO GLOBAL (CABILDO GENERAL)</b>", ParagraphStyle('SubPG', alignment=1, fontSize=10, textColor=burdeos)))
    story.append(Paragraph(f"Documento emitido el: {_ahora().strftime('%d/%m/%Y %H:%M')}", s_st)); story.append(Spacer(1, 10))
    for titulo_sec, df_sec in [("1. ESTADO DE INGRESOS", df_ing), ("2. ESTADO DE GASTOS", df_gas)]:
        story.append(Paragraph(f"<b>{titulo_sec}</b>", b_st)); story.append(Spacer(1, 4))
        t_datos = [[Paragraph("<b><font color='white'>Partida / Concepto</font></b>", n_st), Paragraph("<b><font color='white'>Presupuestado</font></b>", n_st), Paragraph("<b><font color='white'>Ejecutado</font></b>", n_st), Paragraph("<b><font color='white'>Diferencia</font></b>", n_st)]]
        for idx, f in df_sec.iterrows():
            es_tot = (idx == len(df_sec) - 1)
            p_txt = f"<b>{f.get('Partida')}</b>" if es_tot else str(f.get('Partida'))
            pr_txt = f"<b>{fmt_eur(f.get('Presupuestado (€)'))}</b>" if es_tot else f"{fmt_eur(f.get('Presupuestado (€)'))}"
            ej_txt = f"<b>{fmt_eur(f.get('Ejecutado (€)'))}</b>" if es_tot else f"{fmt_eur(f.get('Ejecutado (€)'))}"
            df_txt = f"<b>{fmt_eur(f.get('Diferencia (€)'))}</b>" if es_tot else f"{fmt_eur(f.get('Diferencia (€)'))}"
            t_datos.append([Paragraph(p_txt, n_st), Paragraph(pr_txt, n_st), Paragraph(ej_txt, n_st), Paragraph(df_txt, n_st)])
        t = RLTable(t_datos, colWidths=(230, 100, 100, 100)); t.setStyle(TableStyle([('BACKGROUND', (0,0), (-1,0), burdeos), ('PADDING', (0,0), (-1,-1), 4), ('GRID', (0,0), (-1,-1), 0.5, colors.grey), ('VALIGN', (0,0), (-1,-1), 'MIDDLE'), ('LINEABOVE', (0,-1), (-1,-1), 1.2, burdeos)])); story.append(t); story.append(Spacer(1, 12))
    ing_p = float(df_ing.iloc[-1].get('Presupuestado (€)')); ing_e = float(df_ing.iloc[-1].get('Ejecutado (€)'))
    gas_p = float(df_gas.iloc[-1].get('Presupuestado (€)')); gas_e = float(df_gas.iloc[-1].get('Ejecutado (€)'))
    res_p = ing_p - gas_p; res_e = ing_e - gas_e; res_d = res_e - res_p
    story.append(Paragraph("<b>3. RESULTADO PRESUPUESTARIO GLOBAL (INGRESOS - GASTOS)</b>", b_st)); story.append(Spacer(1, 4))
    t_res = [[Paragraph("<b><font color='white'>CONCEPTO</font></b>", n_st), Paragraph("<b><font color='white'>PRESUPUESTADO</font></b>", n_st), Paragraph("<b><font color='white'>EJECUTADO</font></b>", n_st), Paragraph("<b><font color='white'>DESVIACIÓN</font></b>", n_st)], [Paragraph("<b>SUPERÁVIT / DÉFICIT DEL EJERCICIO</b>", n_st), Paragraph(f"<b>{fmt_eur(res_p)}</b>", n_st), Paragraph(f"<b>{fmt_eur(res_e)}</b>", n_st), Paragraph(f"<b>{fmt_eur(res_d)}</b>", n_st)]]
    tr = RLTable(t_res, colWidths=(230, 100, 100, 100)); tr.setStyle(TableStyle([('BACKGROUND', (0,0), (-1,0), burdeos), ('PADDING', (0,0), (-1,-1), 5), ('GRID', (0,0), (-1,-1), 0.6, colors.grey), ('VALIGN', (0,0), (-1,-1), 'MIDDLE')])); story.append(tr); story.append(Spacer(1, 25))
    tf = RLTable([[Paragraph("<b>___________________________</b><br/>Vº Bº El Hermano Mayor", ParagraphStyle('F1', alignment=1, fontSize=8)), Paragraph("<b>___________________________</b><br/>El Mayordomo", ParagraphStyle('F2', alignment=1, fontSize=8)), Paragraph("<b>___________________________</b><br/>El Secretario", ParagraphStyle('F3', alignment=1, fontSize=8))]], colWidths=(176, 176, 176)); tf.setStyle(TableStyle([('ALIGN', (0,0), (-1,-1), 'CENTER')])); story.append(tf)
    doc.build(story, onFirstPage=marca_agua_vertical, onLaterPages=marca_agua_vertical); buf.seek(0); return buf
def generar_informe_arzobispado(df_global, dict_pres, solo_tablas=False):
    """Impreso oficial de rendición de cuentas de la Archidiócesis de Sevilla.

    Reproduce el impreso de Administración General (resumen, desglose de
    gastos, desglose de ingresos, estado financiero a 31 de diciembre y
    Anexo I), con el logotipo de la Archidiócesis arriba a la derecha
    y sin escudo ni marca de agua de la hermandad. Los documentos
    internos (cabildo, libro diario, recibos) no se tocan.
    Devuelve (resumen, desglose, excel, pdf_resumen, pdf_completo).
    Con solo_tablas=True devuelve solo (resumen, desglose) sin fabricar
    el Excel ni los PDF ni consultar saldos/traspasos/datos legales:
    es lo que se enseña en pantalla en cada recarga; los archivos se
    generan solo cuando se preparan para descargar.
    """
    if df_global is not None and not df_global.empty and "Partida" in df_global.columns:
        df_global = df_global.copy()
        df_global['Partida'] = df_global['Partida'].replace({
            "LH1 - Mantenimiento y Suministros": "QH9 - Otros suministros y conservación",
            "AH1 - Cultos y Función Principal": "TH2 - Actividades de evangelización: catequesis y cultos",
            "BH1 - Caridad y Obra Social": "TH3 - Actividades asistenciales sociales (Bolsa de Caridad)",
            "EH1 - Donativos y Limosnas": "EH2 - Otros donativos sin finalidad específica",
            "IH2 - Ambigú / Convivencias": "IH2 - Otros ingresos de actividades económicas",
        })
    if df_global is None:
        df_global = pd.DataFrame(columns=["Tipo", "Cuenta", "Partida", "Importe (€)"])
    dict_pres = dict_pres or {}

    # Grupos y subcuentas tal cual figuran en el impreso oficial.
    gastos_grupos = [
        ("LH", "COMPRAS (para vender)"), ("MH", "GASTOS DE PERSONAL"),
        ("NH", "SUBSIDIO SACERDOTE (Estipendio)"), ("OH", "GASTOS FINANCIEROS"),
        ("PH", "IMPUESTOS Y TASAS"), ("QH", "SUMINISTROS Y CONSERVACIÓN"),
        ("RH", "SALIDA DE LA COFRADÍA"), ("SH", "GASTOS DE FUNCIONAMIENTO"),
        ("TH", "ACTIVIDADES PASTORALES Y ASIST"), ("UH", "OTROS"),
        ("VH", "COMUNICACIÓN DE BIENES"),
    ]
    ing_ord_grupos = [
        ("AH", "POR SERVICIOS"), ("BH", "RENTAS DEL PATRIMONIO INMOB."),
        ("CH", "RENTAS DEL PATRIMONIO MOB."), ("DH", "APORTACIÓN DE LOS FIELES"),
        ("EH", "DONATIVOS Y LIMOSNAS"), ("IH", "ACTIVIDADES ECONOMICAS"),
    ]
    ing_no_ord_grupos = [
        ("FH", "SUBVENCIONES"), ("GH", "OBRAS ASISTENCIALES"), ("HH", "OTROS INGRESOS"),
    ]
    titulos_desglose = {
        "LH": "LH - COMPRAS (para vender)", "MH": "MH - GASTOS DE PERSONAL",
        "NH": "NH - SUBSIDIO DEL SACERDOTE", "OH": "OH - GASTOS FINANCIEROS",
        "PH": "PH - IMPUESTOS Y TASAS", "QH": "QH - SUMINISTROS Y CONSERVACIÓN",
        "RH": "RH - SALIDA DE LA COFRADÍA", "SH": "SH - GASTOS DE FUNCIONAMIENTO",
        "TH": "TH - ACTIVIDADES PASTORALES Y ASISTENCIALES", "UH": "UH - OTROS",
        "VH": "VH - COMUNICACIÓN DE BIENES",
        "AH": "AH - ORDINARIOS - POR SERVICIOS",
        "BH": "BH - ORDINARIOS - RENTAS DEL PATRIMONIO INMOBILIARIO",
        "CH": "CH - ORDINARIOS - RENTAS DEL PATRIMONIO MOBILIARIO",
        "DH": "DH - ORDINARIOS - APORTACIÓN DE LOS FIELES",
        "EH": "EH - ORDINARIOS - DONATIVOS Y LIMOSNAS",
        "IH": "IH - ORDINARIOS - ACTIVIDADES ECONOMICAS",
        "FH": "FH - NO ORDINARIOS - SUBVENCIONES (ayudas financieras no reintegrables)",
        "GH": "GH - NO ORDINARIOS - OBRAS ASISTENCIALES",
        "HH": "HH - NO ORDINARIOS - OTROS INGRESOS",
    }
    subcuentas_oficiales = {
        "LH": [("LH1", "Velones, velas, lamparillas, medallas, etc."),
               ("LH2", "Publicaciones: folletos, libros, etc."), ("LH3", "Otros")],
        "MH": [("MH1", "Personal seglar habitual"),
               ("MH2", "Seguridad Social del personal seglar"),
               ("MH3", "Suplencias del personal seglar habitual"),
               ("MH4", "Desplazamientos"), ("MH5", "Cobranza"), ("MH6", "Costaleros")],
        "NH": [("NH1", "Subsidio del Sacerdote (Estipendio)")],
        "OH": [("OH1", "Intereses de préstamos recibidos"),
               ("OH2", "Comisiones bancarias"), ("OH3", "Otros")],
        "PH": [("PH1", "De organismos estatales / autonómicos"),
               ("PH2", "De organismos locales: Ayuntamiento, etc."),
               ("PH3", "Otros impuestos o Tasas")],
        "QH": [("QH1", "Agua, gas, electricidad"), ("QH2", "Material de limpieza"),
               ("QH3", "Reparaciones: obras en inmuebles y locales"),
               ("QH4", "Asistencia técnica maquinaria: servicios y reparaciones"),
               ("QH5", "Seguros: responsabilidad civil, multierriesgo, accidente y similares"),
               ("QH6", "Cuotas alquiler de arrendamientos"), ("QH7", "Portes mercancías"),
               ("QH8", "Mantenimiento: -Pasos, enseres..."), ("QH9", "Otros")],
        "RH": [("RH1", "Cera"), ("RH2", "Música"), ("RH3", "Flores"), ("RH4", "Otros"),
               ("RH5", "Salidas Extraordinarias de la Cofradía")],
        "SH": [("SH1", "Material de oficina: papelería, impresos oficiales, etc."),
               ("SH2", "Correos y teléfono"),
               ("SH3", "Atenciones a personas ajenas (no de caridad)"),
               ("SH4", "Material de publicidad o propaganda"),
               ("SH5", "Actos jurídicos: abogados, notarios, etc.")],
        "TH": [("TH1", "Material para culto: hostias, vino, cera, libros litúrgicos..."),
               ("TH2", "Actividades de evangelización: catequesis y cultos"),
               ("TH3", "Actividades asistenciales sociales (Bolsa de Caridad)"),
               ("TH4", "Actividades culturales: conferencias, cursillos, etc."),
               ("TH5", "Actividades Pastorales extraordinarias"),
               ("TH6", "Obras asistenciales extraordinarias")],
        "UH": [("UH1", "Obras extraordinarias"),
               ("UH2", "Otros gastos: compra de mobiliario, etc."),
               ("UH3", "Amortizaciones"), ("UH4", "Provisiones"),
               ("UH5", "Cuotas Incobrables")],
        "VH": [("VH1", "Fondo Común Diocesano"),
               ("VH2", "Cuotas a entidades diocesanas (Seminario, Casa Sacerdotal, ...)"),
               ("VH3", "Ayudas a parroquias"),
               ("VH4", "Ayudas a entidades extradiocesanas (Conventos, Manos Unidas, OMP ....)")],
        "AH": [("AH1", "Venta de cera y objetos religiosos, fotos, medallas, etc."),
               ("AH2", "Venta libros, publicaciones"),
               ("AH3", "Otros Ingresos por Servicios"),
               ("AH4", "Subvención Consejo Cofradías")],
        "BH": [("BH1", "Rentas de fincas, locales, etc.")],
        "CH": [("CH1", "Intereses de inversiones: acciones, IPF, etc."),
               ("CH2", "Intereses de cuentas en Bancos o Cajas"),
               ("CH3", "Intereses de préstamos concedidos")],
        "DH": [("DH1", "Cuota de Hermanos"), ("DH2", "Papeleta de Sitio")],
        "EH": [("EH1", "Cepillos"), ("EH2", "Otros donativos sin finalidad específica"),
               ("EH3", "Rifas, lotería y otros"),
               ("EH4", "Recibido con ocasión de Sacramentos y Sacramentales")],
        "IH": [("IH1", "Cuotas de museos, exposiciones artísticas"),
               ("IH2", "Otros ingresos de actividades económicas")],
        "FH": [("FH1", "De entidades no oficiales: Bancos, otras."),
               ("FH2", "De entidades oficiales: Estado, Autonomía, Locales")],
        "GH": [("GH1", "OBRAS ASISTENCIALES: caridad o promoción (NO CÁRITAS)")],
        "HH": [("HH1", "Donativos y cuotas con destino determinado"),
               ("HH2", "Colectas para casos parroquiales extraordinarios")],
    }
    grupos_por_tipo = {
        "Gasto": [c for c, _ in gastos_grupos],
        "Ingreso": [c for c, _ in ing_ord_grupos + ing_no_ord_grupos],
    }
    codigos_oficiales = {cod for subs in subcuentas_oficiales.values() for cod, _ in subs}

    def _codigo_y_nombre(partida):
        texto = str(partida or "").strip()
        partes = texto.split(" - ", 1)
        if len(partes) > 1:
            return partes[0].strip().upper(), partes[1].strip()
        return texto[:3].strip().upper(), texto

    # Importes reales (solo lo liquidado) y presupuestados por subcuenta,
    # sumados directamente de los movimientos: así ninguna partida vinculada
    # a Palacio se queda fuera aunque ya no esté en el catálogo de la app.
    real_por_cuenta = {}
    pres_por_cuenta = {}
    nombre_por_cuenta = {}
    sin_partida_oficial = 0.0
    if not df_global.empty and "Partida" in df_global.columns:
        serie_liq = _serie_liquidado(df_global)
        for idx, fila in df_global.iterrows():
            tipo = str(fila.get("Tipo", "")).strip()
            if tipo not in grupos_por_tipo:
                continue
            cod, nom = _codigo_y_nombre(fila.get("Partida"))
            if cod[:2] not in grupos_por_tipo[tipo]:
                sin_partida_oficial += float(serie_liq.loc[idx])
                continue
            clave = (tipo, cod)
            real_por_cuenta[clave] = real_por_cuenta.get(clave, 0.0) + float(serie_liq.loc[idx])
            nombre_por_cuenta.setdefault(clave, nom)
    for partida_pres, importe_pres in dict_pres.items():
        try:
            importe_pres = float(importe_pres or 0.0)
        except Exception:
            importe_pres = 0.0
        if importe_pres == 0.0:
            continue
        cod, nom = _codigo_y_nombre(partida_pres)
        for tipo in ("Gasto", "Ingreso"):
            if cod[:2] in grupos_por_tipo[tipo]:
                clave = (tipo, cod)
                pres_por_cuenta[clave] = pres_por_cuenta.get(clave, 0.0) + importe_pres
                nombre_por_cuenta.setdefault(clave, nom)
                break

    def _hijos_de_grupo(tipo, grupo):
        hijos = []
        for cod, nom in subcuentas_oficiales.get(grupo, []):
            clave = (tipo, cod)
            hijos.append((cod, nom, real_por_cuenta.get(clave, 0.0),
                          pres_por_cuenta.get(clave, 0.0)))
        extras = sorted(
            cod for (t, cod) in set(real_por_cuenta) | set(pres_por_cuenta)
            if t == tipo and cod[:2] == grupo and cod not in codigos_oficiales
        )
        for cod in extras:
            clave = (tipo, cod)
            nom = nombre_por_cuenta.get(clave, cod)
            if len(cod) == 2:
                nom = f"{nom} (partida general del grupo)"
            hijos.append((cod, nom, real_por_cuenta.get(clave, 0.0),
                          pres_por_cuenta.get(clave, 0.0)))
        return hijos

    subgrupos_data = {}
    filas_detalle = []
    for tipo, lista_grupos in (("Gasto", gastos_grupos),
                               ("Ingreso", ing_ord_grupos + ing_no_ord_grupos)):
        for grupo, _nom_grupo in lista_grupos:
            hijos = _hijos_de_grupo(tipo, grupo)
            subgrupos_data[grupo] = {
                "r": sum(h[2] for h in hijos),
                "p": sum(h[3] for h in hijos),
                "hijos": hijos,
            }
            for cod, nom, real_v, pres_v in hijos:
                filas_detalle.append({
                    "Tipo": tipo.upper(), "Grupo": grupo, "Cuenta": cod,
                    "Nombre": nom, "Presupuesto (€)": pres_v, "Real (€)": real_v,
                })

    filas_resumen = []
    for sec_nom, lista_g in (("GASTOS", gastos_grupos),
                             ("INGRESOS ORDINARIOS", ing_ord_grupos),
                             ("INGRESOS NO ORDINARIOS", ing_no_ord_grupos)):
        for c2, nom2 in lista_g:
            filas_resumen.append({
                "Bloque": sec_nom, "Código": c2, "Concepto Oficial": nom2,
                "Presupuesto (€)": subgrupos_data[c2]["p"],
                "Real (€)": subgrupos_data[c2]["r"],
            })
    df_res3 = pd.DataFrame(filas_resumen)
    df_det = pd.DataFrame(filas_detalle)
    if solo_tablas:
        return df_res3, df_det
    buf_ex = io.BytesIO()
    with pd.ExcelWriter(buf_ex, engine='openpyxl') as writer:
        df_res3.to_excel(writer, index=False, sheet_name='Resumen_Palacio_2_Letras')
        df_det.to_excel(writer, index=False, sheet_name='Desglose_Subcuentas')
    buf_ex.seek(0)

    # Saldos: iniciales, finales de caja/banco y pendientes de cobrar/pagar.
    caja_ini = banco_ini = 0.0
    try:
        df_sal = leer_tabla_turso("SELECT caja_inicio, banco_inicio FROM saldos_iniciales WHERE id = 1")
        if not df_sal.empty:
            caja_ini = float(df_sal.iloc[0]['caja_inicio'])
            banco_ini = float(df_sal.iloc[0]['banco_inicio'])
    except Exception:
        pass
    saldo_caja, saldo_banco = caja_ini, banco_ini
    pendiente_cobrar = pendiente_pagar = 0.0
    if not df_global.empty and "Tipo" in df_global.columns:
        serie_liq = _serie_liquidado(df_global)
        for idx, fila in df_global.iterrows():
            tipo = str(fila.get("Tipo", "")).strip()
            cuenta = str(fila.get("Cuenta", "")).strip()
            importe_liq = float(serie_liq.loc[idx])
            if tipo == "Ingreso":
                pendiente_cobrar += _falta_fila(fila)
                if cuenta == "Caja":
                    saldo_caja += importe_liq
                elif cuenta == "Banco":
                    saldo_banco += importe_liq
            elif tipo == "Gasto":
                pendiente_pagar += _falta_fila(fila)
                if cuenta == "Caja":
                    saldo_caja -= importe_liq
                elif cuenta == "Banco":
                    saldo_banco -= importe_liq
    try:
        df_trasp = leer_tabla_turso("SELECT origen, destino, importe FROM traspasos_internos")
        for _, ft in df_trasp.iterrows():
            importe_tr = float(ft.get('importe') or 0.0)
            if str(ft.get('origen')) == "Caja":
                saldo_caja -= importe_tr
            elif str(ft.get('origen')) == "Banco":
                saldo_banco -= importe_tr
            if str(ft.get('destino')) == "Caja":
                saldo_caja += importe_tr
            elif str(ft.get('destino')) == "Banco":
                saldo_banco += importe_tr
    except Exception:
        pass

    try:
        df_leg = leer_tabla_turso("SELECT clave, valor FROM config_sistema WHERE clave LIKE 'leg_%'")
        d_leg = dict(zip(df_leg['clave'], df_leg['valor'])) if not df_leg.empty else {}
    except Exception:
        d_leg = {}

    tot_gas = sum(subgrupos_data[c]["r"] for c, _ in gastos_grupos)
    tot_ing_ord = sum(subgrupos_data[c]["r"] for c, _ in ing_ord_grupos)
    tot_ing_no = sum(subgrupos_data[c]["r"] for c, _ in ing_no_ord_grupos)
    tot_ing_gen = tot_ing_ord + tot_ing_no
    resultado_anterior = caja_ini + banco_ini
    anio = date.today().year

    def construir_pdf_palacio(desarrollado=False):
        from reportlab.lib.pagesizes import A4
        b_pdf = io.BytesIO()
        doc = SimpleDocTemplate(b_pdf, pagesize=A4, rightMargin=42, leftMargin=42,
                                topMargin=36, bottomMargin=36)
        ancho = A4[0] - 84  # 511 pt útiles
        story = []
        styles = getSampleStyleSheet()
        gris = colors.HexColor("#D9D9D9")
        n_st = ParagraphStyle('PalN', parent=styles['Normal'], fontName='Helvetica',
                              fontSize=8.2, leading=10.5, spaceBefore=0, spaceAfter=0)
        n_der = ParagraphStyle('PalND', parent=n_st, alignment=2)
        n_cen = ParagraphStyle('PalNC', parent=n_st, alignment=1)
        b_st = ParagraphStyle('PalB', parent=n_st, fontName='Helvetica-Bold')
        b_der = ParagraphStyle('PalBD', parent=b_st, alignment=2)
        b_cen = ParagraphStyle('PalBC', parent=b_st, alignment=1)
        titulo_st = ParagraphStyle('PalTit', parent=b_st, fontSize=11, leading=14, alignment=1)

        def _importe(valor, siempre=False):
            if not siempre and abs(float(valor)) < 0.005:
                return ""
            return fmt_eur(valor)

        def _cabecera(completa=True):
            # Logotipo de la Archidiócesis arriba a la derecha, igual que en
            # el impreso oficial (con «Administración General» debajo).
            story.append(_logo_archidiocesis())
            story.append(Spacer(1, 8))
            v_cif = _esc(str(d_leg.get("leg_cif", "") or "").strip()) or "________________"
            v_loc = _esc(str(d_leg.get("leg_loc", "") or "").strip()) or "Sevilla"
            lineas = [
                "<b>HERMANDAD:</b> NUESTRA SEÑORA DE LOS DESAMPARADOS",
                "",
                f"<b>CIF:</b> {v_cif}",
                f"<b>Localidad:</b> {v_loc}",
            ]
            if completa:
                v_par = _esc(str(d_leg.get("leg_par", "") or "").strip()) or "__________________________"
                v_reg = _esc(str(d_leg.get("leg_reg", "") or "").strip()) or "____________"
                if str(d_leg.get("leg_ley", "")).strip().upper() == "SI":
                    marca_ley = "SI <b>X</b> &nbsp; NO __"
                elif "leg_ley" in d_leg and str(d_leg.get("leg_ley", "")).strip() != "":
                    marca_ley = "SI __ &nbsp; NO <b>X</b>"
                else:
                    marca_ley = "SI __ &nbsp; NO __"
                lineas += [
                    f"<b>Parroquia:</b> {v_par}",
                    f"<b>Inscripción Registro Entidad Religiosa nº</b> {v_reg}",
                    "Acogida a Ley 49/2002 entidades sin ánimo de lucro e incentivos "
                    f"fiscales al mecenazgo {marca_ley}",
                ]
            for linea in lineas:
                story.append(Paragraph(linea or "&nbsp;", ParagraphStyle(
                    'PalCab', parent=n_st, fontSize=9, leading=13)))

        def _tabla_resumen(titulo, lista_grupos, total_etiqueta, total_valor):
            r_st = ParagraphStyle('PalRes', parent=n_st, fontSize=7.7, leading=9.5)
            r_der = ParagraphStyle('PalResD', parent=r_st, alignment=2)
            r_cen = ParagraphStyle('PalResC', parent=r_st, alignment=1)
            rb_der = ParagraphStyle('PalResBD', parent=r_der, fontName='Helvetica-Bold')
            filas = [[Paragraph(f"<b>{titulo}</b>", b_cen), "", ""]]
            for cod, nom in lista_grupos:
                filas.append([Paragraph(cod, r_cen), Paragraph(f"<b>{nom}</b>", r_st),
                              Paragraph(_importe(subgrupos_data[cod]["r"], siempre=True), r_der)])
            filas.append(["", Paragraph(f"<b>{total_etiqueta}</b>", rb_der),
                          Paragraph(f"<b>{fmt_eur(total_valor)}</b>", rb_der)])
            tabla = RLTable(filas, colWidths=(24, 144, 80))
            tabla.setStyle(TableStyle([
                ('SPAN', (0, 0), (-1, 0)),
                ('BACKGROUND', (2, 1), (2, -1), gris),
                ('GRID', (0, 0), (-1, -2), 0.5, colors.black),
                ('GRID', (2, -1), (2, -1), 0.5, colors.black),
                ('PADDING', (0, 0), (-1, -1), 3.5),
                ('VALIGN', (0, 0), (-1, -1), 'MIDDLE'),
            ]))
            return tabla

        def _pagina_resumen():
            _cabecera(completa=True)
            story.append(Spacer(1, 42))
            story.append(Paragraph(f"<b>RESUMEN DE CUENTAS EJERCICIO {anio}</b>", titulo_st))
            story.append(Spacer(1, 14))
            tbl_gastos = _tabla_resumen("GASTOS", gastos_grupos, "TOTAL GASTOS", tot_gas)
            tbl_ord = _tabla_resumen("INGRESOS ORDINARIOS", ing_ord_grupos,
                                     "TOTAL INGRESOS ORDINARIOS", tot_ing_ord)
            tbl_no = _tabla_resumen("INGRESOS NO ORDINARIOS", ing_no_ord_grupos,
                                    "TOTAL INGRESOS NO ORDINARIOS", tot_ing_no)
            col_der = RLTable([[tbl_ord], [Spacer(1, 26)], [tbl_no]], colWidths=(248,))
            col_der.setStyle(TableStyle([
                ('LEFTPADDING', (0, 0), (-1, -1), 0), ('RIGHTPADDING', (0, 0), (-1, -1), 0),
                ('TOPPADDING', (0, 0), (-1, -1), 0), ('BOTTOMPADDING', (0, 0), (-1, -1), 0),
            ]))
            paralelo = RLTable([[tbl_gastos, "", col_der]], colWidths=(248, 15, 248))
            paralelo.setStyle(TableStyle([
                ('VALIGN', (0, 0), (-1, -1), 'TOP'),
                ('LEFTPADDING', (0, 0), (-1, -1), 0), ('RIGHTPADDING', (0, 0), (-1, -1), 0),
                ('TOPPADDING', (0, 0), (-1, -1), 0), ('BOTTOMPADDING', (0, 0), (-1, -1), 0),
            ]))
            story.append(paralelo)
            story.append(Spacer(1, 34))
            filas_cuadre = [
                [Paragraph("<b>Resultado del Ejercicio anterior</b>", n_st),
                 Paragraph(fmt_eur(resultado_anterior), n_der)],
                [Paragraph("<b>Total de ingresos</b> (ordinarios + no ordinarios)", n_st),
                 Paragraph(fmt_eur(tot_ing_gen), n_der)],
                [Paragraph("<b>Total de gastos</b>", n_st),
                 Paragraph(fmt_eur(tot_gas), n_der)],
                [Paragraph("<b>Resultado</b> (resultado ejercicio anterior + total ingresos - total gastos)", n_st),
                 Paragraph(fmt_eur(resultado_anterior + tot_ing_gen - tot_gas), n_der)],
            ]
            cuadre = RLTable(filas_cuadre, colWidths=(ancho - 90, 90))
            cuadre.setStyle(TableStyle([
                ('BOX', (0, 0), (-1, -1), 1.1, colors.black),
                ('BACKGROUND', (1, 1), (1, -1), gris),
                ('GRID', (1, 0), (1, -1), 0.5, colors.black),
                ('LEFTPADDING', (0, 0), (0, -1), 26),
                ('PADDING', (0, 0), (-1, -1), 5),
                ('VALIGN', (0, 0), (-1, -1), 'MIDDLE'),
            ]))
            story.append(cuadre)
            if abs(sin_partida_oficial) >= 0.005:
                story.append(Spacer(1, 10))
                story.append(Paragraph(
                    f"Nota: hay {fmt_eur(sin_partida_oficial)} en movimientos sin partida "
                    "oficial de Palacio que no están incluidos en este resumen.",
                    ParagraphStyle('PalNota', parent=n_st, fontSize=7.5, leading=10)))

        def _tabla_desglose(tipo, bloques):
            """bloques: [(lista_grupos, etiqueta_total, valor_total), ...]"""
            d_st = ParagraphStyle('PalDes', parent=n_st, fontSize=7.4, leading=8.7)
            d_der = ParagraphStyle('PalDesD', parent=d_st, alignment=2)
            d_cen = ParagraphStyle('PalDesC', parent=d_st, alignment=1)
            db_st = ParagraphStyle('PalDesB', parent=d_st, fontName='Helvetica-Bold')
            db_der = ParagraphStyle('PalDesBD', parent=d_der, fontName='Helvetica-Bold')
            db_cen = ParagraphStyle('PalDesBC', parent=d_cen, fontName='Helvetica-Bold')
            filas = [[Paragraph(f"<b>{'GASTOS' if tipo == 'Gasto' else 'INGRESOS'}</b>", db_cen),
                      "", Paragraph("<b>Importe</b>", db_cen), ""]]
            estilo = [
                ('SPAN', (0, 0), (1, 0)), ('SPAN', (2, 0), (3, 0)),
                ('BACKGROUND', (0, 0), (-1, 0), gris),
                ('GRID', (0, 0), (-1, -1), 0.4, colors.black),
                ('TOPPADDING', (0, 0), (-1, -1), 1.0),
                ('BOTTOMPADDING', (0, 0), (-1, -1), 1.0),
                ('VALIGN', (0, 0), (-1, -1), 'MIDDLE'),
            ]
            fila_actual = 1
            for lista_grupos, etiqueta_total, valor_total in bloques:
                for grupo, _nom in lista_grupos:
                    filas.append([Paragraph(f"<b>{titulos_desglose[grupo]}</b>", db_st),
                                  "", "", ""])
                    estilo.append(('SPAN', (0, fila_actual), (-1, fila_actual)))
                    fila_actual += 1
                    hijos = subgrupos_data[grupo]["hijos"]
                    primera = fila_actual
                    for i, (cod, nom, real_v, _pres_v) in enumerate(hijos):
                        total_grupo = (Paragraph(
                            f"<b>{_importe(subgrupos_data[grupo]['r'])}</b>", db_der)
                            if i == 0 else "")
                        filas.append([Paragraph(f"<b>{cod}</b>", d_cen),
                                      Paragraph(_esc(nom), d_st),
                                      Paragraph(_importe(real_v), d_der),
                                      total_grupo])
                        fila_actual += 1
                    if hijos:
                        estilo.append(('SPAN', (3, primera), (3, fila_actual - 1)))
                        estilo.append(('BACKGROUND', (3, primera), (3, fila_actual - 1), gris))
                filas.append([Paragraph(f"<b>{etiqueta_total}</b>", db_cen), "",
                              Paragraph(f"<b>{fmt_eur(valor_total)}</b>", db_der), ""])
                estilo.append(('SPAN', (0, fila_actual), (1, fila_actual)))
                estilo.append(('SPAN', (2, fila_actual), (3, fila_actual)))
                estilo.append(('BACKGROUND', (0, fila_actual), (-1, fila_actual), gris))
                fila_actual += 1
            tabla = RLTable(filas, colWidths=(38, ancho - 38 - 144, 72, 72))
            tabla.setStyle(TableStyle(estilo))
            return tabla

        def _pagina_estado_financiero():
            story.append(Spacer(1, 30))
            filas = [[Paragraph(f"<b>ESTADO FINANCIERO AL 31 DE DICIEMBRE {anio}</b>", b_cen),
                      "", "", ""]]
            izquierda = [
                ("Saldo en Caja", fmt_eur(saldo_caja)),
                ("Saldo en Banco", fmt_eur(saldo_banco)),
                ("Depósitos e IPF", ""),
                ("Inversiones en Fondos Públicos (nominal)", ""),
                ("Inversiones en Bolsa de Valores", ""),
                ("Cuentas pendientes de cobrar", _importe(pendiente_cobrar)),
                ("Préstamos concedidos", ""),
            ]
            derecha = [
                ("Préstamos recibidos", ""),
                ("Cuentas Pendientes de pagar", _importe(pendiente_pagar)),
                ("Deuda con Seguridad Social", ""),
                ("Deuda con la Agencia Tributaria", ""),
                ("Deuda con otras entidades públicas", ""),
                ("", ""), ("", ""),
            ]
            for (etq_izq, val_izq), (etq_der, val_der) in zip(izquierda, derecha):
                filas.append([Paragraph(etq_izq, n_st), Paragraph(val_izq, n_der),
                              Paragraph(etq_der, n_st), Paragraph(val_der, n_der)])
            tabla = RLTable(filas, colWidths=(185, 80, 166, 80))
            tabla.setStyle(TableStyle([
                ('SPAN', (0, 0), (-1, 0)),
                ('BOX', (0, 0), (-1, -1), 0.7, colors.black),
                ('GRID', (1, 1), (1, -1), 0.5, colors.black),
                ('GRID', (3, 1), (3, -3), 0.5, colors.black),
                ('LINEBELOW', (0, 0), (-1, 0), 0.7, colors.black),
                ('PADDING', (0, 0), (-1, -1), 4),
                ('VALIGN', (0, 0), (-1, -1), 'MIDDLE'),
            ]))
            story.append(tabla)
            story.append(Spacer(1, 110))
            firmas = RLTable(
                [[Paragraph("Mayordomo", n_cen), Paragraph("Hermano Mayor", n_cen)],
                 [Paragraph("Fdo: ______________________", n_cen),
                  Paragraph("Fdo: ______________________", n_cen)]],
                colWidths=(ancho / 2, ancho / 2), rowHeights=(90, 18))
            firmas.setStyle(TableStyle([('VALIGN', (0, 0), (-1, -1), 'TOP')]))
            story.append(firmas)
            story.append(Spacer(1, 70))
            story.append(Paragraph("Sello de la Hermandad", n_cen))
            story.append(Spacer(1, 80))
            v_loc = _esc(str(d_leg.get("leg_loc", "") or "").strip()) or "Sevilla"
            story.append(Paragraph(
                f"<b>En</b> {v_loc} <b>, el</b> ______ <b>de</b> __________________ "
                "<b>de</b> __________ <b>.</b>",
                ParagraphStyle('PalFecha', parent=n_st, fontSize=10, leading=14)))
            story.append(Spacer(1, 110))
            story.append(Paragraph(
                "<b>Delegado Episcopal Asuntos Jurídicos HH y CC</b><br/>"
                "<b>Protectorado Canónico de la Archidiócesis de Sevilla</b>",
                ParagraphStyle('PalDeleg', parent=b_st, alignment=1, fontSize=9, leading=13)))

        def _tabla_anexo(titulo, columnas, anchos):
            story.append(Spacer(1, 22))
            filas = [[Paragraph(f"<b>{titulo}</b>", b_cen)] + [""] * (len(columnas) - 1),
                     [Paragraph(f"<b>{col}</b>", b_cen) for col in columnas]]
            filas += [[""] * len(columnas) for _ in range(4)]
            tabla = RLTable(filas, colWidths=anchos, rowHeights=[None, None] + [16] * 4)
            tabla.setStyle(TableStyle([
                ('SPAN', (0, 0), (-1, 0)),
                ('BACKGROUND', (0, 0), (-1, 1), gris),
                ('GRID', (0, 0), (-1, -1), 0.5, colors.black),
                ('PADDING', (0, 0), (-1, -1), 3),
                ('VALIGN', (0, 0), (-1, -1), 'MIDDLE'),
            ]))
            story.append(tabla)

        def _pagina_anexo():
            _cabecera(completa=False)
            story.append(Spacer(1, 18))
            barra = RLTable([[Paragraph("<b>ANEXO I</b>", b_cen)]], colWidths=(ancho,))
            barra.setStyle(TableStyle([
                ('BACKGROUND', (0, 0), (-1, -1), gris),
                ('PADDING', (0, 0), (-1, -1), 6),
            ]))
            story.append(barra)
            _tabla_anexo("(NH1) Subsidio del Sacerdote (Estipendio)",
                         ["NOMBRE Y APELLIDOS", "CARGO", "TOTAL ANUAL"],
                         [215, 191, 105])
            _tabla_anexo("VENTA DE BIENES PATRIMONIALES",
                         ["TIPO DE BIEN", "FECHA VENTA", "PRECIO TOTAL"],
                         [215, 191, 105])
            _tabla_anexo("COMPRA DE BIENES PATRIMONIALES",
                         ["TIPO DE BIEN", "FECHA COMPRA",
                          "SOLICITADO PRESTAMO PARA LA COMPRA ( SI / NO)", "PRECIO TOTAL"],
                         [185, 130, 101, 95])
            _tabla_anexo("PRESTAMOS RECIBIDOS",
                         ["ENTIDAD FINANCIERA", "FECHA", "TOTAL DEL PRESTAMO",
                          "PENDIENTE DE AMORTIZAR PRESTAMO"],
                         [185, 110, 108, 108])

        _pagina_resumen()
        if desarrollado:
            story.append(PageBreak())
            story.append(_tabla_desglose(
                "Gasto", [(gastos_grupos, "TOTAL GASTOS", tot_gas)]))
            story.append(PageBreak())
            story.append(Spacer(1, 30))
            story.append(_tabla_desglose("Ingreso", [
                (ing_ord_grupos, "TOTAL INGRESOS ORDINARIOS", tot_ing_ord),
                (ing_no_ord_grupos, "TOTAL INGRESOS NO ORDINARIOS", tot_ing_no),
                ([], "TOTAL INGRESOS", tot_ing_gen),
            ]))
            story.append(PageBreak())
            _pagina_estado_financiero()
            story.append(PageBreak())
            _pagina_anexo()
        # Sin marca de agua ni escudo de la hermandad: es el impreso oficial
        # de la Archidiócesis, con su logotipo en la cabecera.
        doc.build(story)
        b_pdf.seek(0)
        return b_pdf.getvalue()

    return df_res3, df_det, buf_ex.getvalue(), construir_pdf_palacio(False), construir_pdf_palacio(True)
