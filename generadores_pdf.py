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
# Escudo monocolor burdeos sobre blanco para el informe interno de
# cabildo (fondo blanco imprimible), reducido para no hinchar el codigo.
_ESCUDO_BURDEOS_B64 = (
    "/9j/4AAQSkZJRgABAQAAAQABAAD/2wBDAAYEBAUEBAYFBQUGBgYHCQ4JCQgICRINDQoOFRIWFhUSFBQXGiEcFxgfGRQUHScdHyIj"
    "JSUlFhwpLCgkKyEkJST/2wBDAQYGBgkICREJCREkGBQYJCQkJCQkJCQkJCQkJCQkJCQkJCQkJCQkJCQkJCQkJCQkJCQkJCQkJCQk"
    "JCQkJCQkJCT/wAARCAGkAaQDASIAAhEBAxEB/8QAHwAAAQUBAQEBAQEAAAAAAAAAAAECAwQFBgcICQoL/8QAtRAAAgEDAwIEAwUF"
    "BAQAAAF9AQIDAAQRBRIhMUEGE1FhByJxFDKBkaEII0KxwRVS0fAkM2JyggkKFhcYGRolJicoKSo0NTY3ODk6Q0RFRkdISUpTVFVW"
    "V1hZWmNkZWZnaGlqc3R1dnd4eXqDhIWGh4iJipKTlJWWl5iZmqKjpKWmp6ipqrKztLW2t7i5usLDxMXGx8jJytLT1NXW19jZ2uHi"
    "4+Tl5ufo6erx8vP09fb3+Pn6/8QAHwEAAwEBAQEBAQEBAQAAAAAAAAECAwQFBgcICQoL/8QAtREAAgECBAQDBAcFBAQAAQJ3AAEC"
    "AxEEBSExBhJBUQdhcRMiMoEIFEKRobHBCSMzUvAVYnLRChYkNOEl8RcYGRomJygpKjU2Nzg5OkNERUZHSElKU1RVVldYWVpjZGVm"
    "Z2hpanN0dXZ3eHl6goOEhYaHiImKkpOUlZaXmJmaoqOkpaanqKmqsrO0tba3uLm6wsPExcbHyMnK0tPU1dbX2Nna4uPk5ebn6Onq"
    "8vP09fb3+Pn6/9oADAMBAAIRAxEAPwD6pooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooo"
    "oAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKK"
    "KKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKAC"
    "iiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiig"
    "AooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooo"
    "oAKKKKACiiigAooooAKKKKACiiigAopk08VtC808iRRRgs7uwVVA6kk9BXn2rfGrSbeYw6PYXWrFTgyqRFEfox5P5Youa0qFSq7Q"
    "Vz0SivKovjddI+bvwvIseeTDdhmA+hUfzrtvC/jnRPFysNOuSLiMZktZl2SoPXb3HuMildF1MJVprmlHT7/yN+iiimc4UUUUAFFF"
    "FABRRRQAUUUUAFFFFABRRRQAUUUUAFFFFABRRRQAUUUUAFFFFABRRRQAUUUUAFFFFABRRRQAUUUUAFFFFABRRRQAUUUUAFFFFABR"
    "RRQAUUUUAFFFFABRRWH4h8Z6L4cDRXl9GLsrlLdAXkJxx8o5A9zgUFQhKbtFXZ5l8R/Ek/inW5tEt5GXSrB9koU8XEw659VU8Aeo"
    "J9K57S9Pv9YvzpuhWJuZoxmRiQqRD1ZjwPp1NW9N06S30t5ZsmeTLuT1LHkn869K+EFlb2/g2K5iCma7nmknbuWDlQD9AoqN2e5U"
    "qxw9K0Ftp8+5wup+AvFukWrXUtpa3sSDc62khZ1H+6QM/hk1zQieQxappc7W93Ad8U0ZwVP+HqO9fSleJ6xp9vaeNtbtLUKIPNWT"
    "aOisyKzAfiT+dNozwmMlUupLY9L8CeKh4u8PRX7osd1GxhuYx0SVeuPYggj2NdDXj/gHXbDwXq+qQ6rcG1tL3y3ikZCUDjcDkgcZ"
    "BXk+leuW11BewJcWs0c8MgykkbBlYeoI600zz8XR9nN8q917ElFFFM5QooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACi"
    "iigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiuN+IXjtvCi21jYxxy6jdgsvmfchQcbyO/PA"
    "HsfTkNKVOVSSjHc7KivGLfxf4ivZAx8Sssv9xIogv5ba6rwv48vDqMOk6+Ima4Oy3vI12h37K46AnsRx2xSudFTBTgr7jviR41ud"
    "JMeh6M4Gp3Kb5Jhz9mjPGf8AePOPTGfSuF0/RoLJWnnJlnc75JZDuZj3JJ6mi1uTrWv6rq8pLNPcuEz2RTtUf98gVJqEE+q6hYaL"
    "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"
    "LS5vfsqjLXF2yx5HrsXhR9WNVtL0631CKQ20q3cludoWQsqhiMjBI6H1ANZGppcap9j025ktL3TNZgd7O6jhMbW0qruGRk8DgHJz"
    "gn0ObXhfV9TS1t7i6F0plObs3pUA7VKr5QAzzhCcjHB5Oak9LkcYe6/6/q/Yo6Z4oknu7RL4R2NlPJJa3JWCRTbTDIRRLyCx4PbA"
    "zWfPL/xT9q9zIs+raPrHlymVjLJKoJJ+UnJGcDH+ya3LTSoNQ1S4Gn2l9q09xc/azaxKWjWXnDbFHXk8k13WjfCLxnfAuthp2iRy"
    "HcxmcB2J7lYwefqaLDqYilS1bt/X39Tzy/XTL6K10fUI2lijndnu44hbrJ5gf94obGCp8vPUHnrVS9hvZPDeqaTPqFnf3M1zEYrj"
    "7VGvmRqqjc2WznCgc859epsfF3wNceFfF1nYXt+l/LLYrMXWMoF+dxt5Jz06+9c3HoVvt5RfypM3pcsoRnGWj1Om1B4NQZbOaIHT"
    "Vma4Eo1KM3aSnncpLYIHTBOe/YVoaRrc+jeGmW4u4LvUXkby/wB6jsoPCtKQ3zEdTjJPArjDoVsf4F/Ks7U9Jjt4WdFAwM8UXK9j"
    "GaUb/wBfeeh+DkOl+IdYsJZGliuRHcRT7W2SuB85DHqSWz1xxxUuiSJqXiHX9Se8kXS7WRYY1Mn7ksF+dsHjsOnXNdh4e+DniW48"
    "JaPqGl6xYzrcWMMwgnVoyu5AduRuBxnrxWBrPgPWNCfzdZ8KP5SOJGntl3xEjozeWcH/AIEKqxwe3pTlJKWu33eTt2OfOrRX2lnW"
    "rjTUg0lp/JSRpcykbtu/bjGM9s54PXHNvb5GpSR2WpJPcwkiSAT5YY6g4ORj9KoT6UuoaXBYW2oq9pZFpba0kjA3yZJUSPnlQSeM"
    "Dg9e9T6DpMs/iKSI213/AGZ5g1IiePYYLs8FFb+Nee3GAPTlHQ+VJtPv/Wp3XhvULbVnW0HiFtKvz8qwanEGikPosykfkVB+tdHq"
    "2k674fjMms6bHPaD711anzEUerDAZR7kY968lvdXgvtZ1a3SOCXTtNh3zyFgHDjO4IP4xxjtz35Gew8DfFLVPDEEOyV9b0BxgROT"
    "5kQ/2CeeP7p4+lNM4K+Hmvegvl/k/wDM6fSNTvdDYXugXIaFjuktGOYpR9P4T7j9a9T8N+I7PxNp4u7XKOp2TQv96F+6n+h7ivOt"
    "Q0zStS01vFnguVZbT715YIMbO7EJ/Cw7r0I5HvS067ntGmv9Jvjam7iCSMoByM5BGeMjnB9zVXsebWpRrK60f9aM9norwLUL3TGl"
    "23t7cX1y3Z5Wkcn6c1Sa8utLP2ixj1vTh1EiRyov48Y/OjmM1lrf2vw/4J9FUV5P8P8A4wHUNRh0XXZo5JJ28u3vVAXc/ZHA4BPY"
    "jvxivWKadzir4edGXLNBRRRTMQooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigBssscETyyus"
    "caKWZ3OAoHUk9hXnetaJZ/FW7tNUtJ4b3SrFWWGCdnjimlJ5kO0ZZMKABlc88465Hx51+5NvH4ftZGSJojc3W0/fGSEQ+2QSR7Ct"
    "nwVqVvoPiO28NyssSXWh2U1pk4DsgZXA9zwfwNK/Q9GlRlSpe2i/ed7enX+uxW1rR/iJ4f0ySfQtQ0GK1t1LmysNOER2jrt3FsnH"
    "bjNVfCfxO1TzoIfEvkXNldkILpIwhjLcDeBwV98DFeieItdtvD+mS3dwylsFYos/NK/ZQO/9BXierQC18NGBwDKU2gDux7D8aT0N"
    "cNavBqpFetrM9M8TfDLSNUjludN26PfYLCaAYjY/7adCPcYPvXji+J77TNIu9F065jjlnldtS1SJ+JFUkKkbdowozu6ncenfqPiH"
    "4+utYCeFtJnPkRIseoXSH/XOBho1P90Hqe/Tp18ruJ9H8QWb6ZY60dO1C2kykU37tXkU8Bgw+YZHQHjqR2pN9juwNCfJ++1X329f"
    "8iK813Rrc6fFb36PYvcGK9kt5Crxjb8vIwQpPJI7L1rT0OaXSNX1PTzfNqOleUk8Lyy+b5ZbOYy3cEZOPTB71kwTx6xeQ6zqGmR2"
    "s8EUttehlUx3jcKMDkMowTn1wATiu++H/wALL3xmsd3cR/2R4eDZRYUCPc+uwYwF/wBo/hnrUrU9CvOnShebsv1v+f6HI+FvDd1d"
    "XS6Z4btLrU7mMsVZmPl2yuecE8Rqfrk+9eweGfgNaptuvFd62oTHk2kDFIV9i33m/Qe1el6JoOmeHLBLDSrOK0t0/hQcsfUnqT7n"
    "mr9WongYnNalRtU9F+P/AAPkVdN0nT9GtltdNsrezgXpHDGEH6Vaooqjy223dnzL+0kM/EjTv+wWn/o2SvPhxXf/ALST/wDFytPU"
    "Asf7KQ4HoJJCa8980FNwrJ7n2uB/3an6D6oa0P8AQ3+hq1HISRk/eUN+BqlrMm60lCgkKuWPoOn8zSOyC95H2X8OP+SfeGf+wXa/"
    "+ilroq534cHPw+8M/wDYLtf/AEUtdFWqPgq/8SXqzlPE3wx8M+Kd0tzYLbXbf8vVp+7kz6nHDf8AAga8n8UfC/xJ4Tjlmt92taXg"
    "7mhUiZF/2kHP4r+lfQdFDR0UMdVpaXuuzPjO60a3udJtNPsY1bS4bg3FxCihrlh3VGOM8cY68Dk4xV+41jU9Q17RtLgtk060uP3v"
    "lFFdjAq55PRehXaBkYHJzXvvjv4Saf4kMmo6SY9N1f729RiKc/7ajv8A7Q59c14Xqmi3mn63LDepLpGtxJ5MkoAJkiJ5weQcgcOO"
    "R+lQ1Y+hw2Mp4hXW+u/S/Xz9S1oniS48NeIbq48O3gF3ZsEurY8xzL6MB1HOM9QfSu58B+HbXx/qN/dJfNY6THKGOmRP+/RmGSpP"
    "aMHIBHJA7Yrxe3XVrK+udM0lbWLVdRmDNFGvmfZIF+6HYjaAAewJOc5zjPTaN4hn0XX3utFv4Tq2nELcCMYinXjcMZ5XPBHUH8DQ"
    "mXiMO3Fum7Stv/n+jPofWLnRfhxpC/2XpdulxOfLghjXDSt1y7dSB3Jyfzrg9P8AFHxJ8Ua+dO0rUbK2Kr5szNbL5UCZ4zkFiSeA"
    "M/yqTWvF1n4ym0HVrbKJ5U0MsDHJgnBUlT9Rgg9xWn4H1W30LxPdwXbLFFqaRiOZuAJELYUntkMce496o8aFP2dNylG8/PXqS6x8"
    "LdR8SQf8Tp9DlvRymoWMD2k6N2YkFg+D2I/Kux8O+I7PU2fS2vI5NVsURbqPG0scD94oPVCehH0PNXNf1u08O6Pd6peyKkNtGznJ"
    "xuIHCj3J4FeEeIJNR0qXwj4ktHMWp/2THO5HG87ixVvUEPg+1D0MaMJYqPLN27ev+R9DUVU0jUotY0u01GDiK6hSZQewYA4/WrdU"
    "ec007MKKKKBBRRRQAUUUUAFFFFABRRRQAUUUUAFFFFABRRRQAUUUUAFFFFABRRRQAUUUUAeN/EiwN34vvo3H+stIiv0wR/MGq+v+"
    "H7jxh4N0DXtPt2ur3SofsV3BHzIQmBkDuQRuwOcNxXXfE7TWhmsdejUlIf8ARrnHZGOVb6Bsj/gVYHhrxB/wh+rPLKSdHviDORz5"
    "D9BJj0xwfbB7VJ7VKpJ0oyp7r/hmvuOSs/EOlwkPczyyXSDaBOzM6+2G5H0rN8V3up3FzawtFJZmQCWONxtk2dnI6rntnk4zX0H4"
    "g1vStB0W48RTrBLHDFvSRMEyk/dVW9yQB9a+ab7xFbTaz9s8Q3ipd6tI7M5baqDHr/Co4Uf/AFqT0OrBVHWbmo7fMzr/AFC90t7G"
    "XQxaahFHI6XVvHKC7PjhOOh6kepAGDwDVn/sjxFLeXz2bPYTKrbp8pJBNnLxoPfALMD3I7nC6v4R0mz1qC3srNkWVPtImSQqbYBu"
    "WRgTnnGAwPJBBxkV6D8M/Ag8daw19ew7dBsJDlAMLdS5zs/3RnLeucdzU2PQqVqdKHtPx6/8P/WxofC34W/8JIYNf1+38vSkwbOx"
    "IwJwOjMP7noO/wBOvu6qqKERQqqMAAYAFCqqKERQqqMAAYAFLWiVj5TFYqdefNLbouwUUUUzmCuU1nxDeaN4gt0mINhP+66fckzw"
    "SfQjj6iq2tapqfhrV3vJXkn0yUjeMZNsemR6r6+lXdetbXxPo7FGUh0yGU/iCDSOqFNRactUzwP9pC4X/hZOl3CnKjTYifp5kmf0"
    "rztQY1kiJyUJX8q6L4v3txd+LrOK9Vlnt7BYHJHDEO/I+oIP41zDShQjk48yMZ+o+U/yz+NZvc+xwkOWhCPkTIcGM/8ATJaoaox/"
    "s2X/AKbSY/BR/iw/KrEk6oqHcOYlqtrB8u1EfeOIAj/aPzH+f6UjqgtUfV2ieJX0f4a+GY7VRJdSaZaxxJ/ecxqAPp3P0rvtMac2"
    "EJunDzbBvYDAY45OO3NeUfCe0fWdI0XULtStvZWEMEKuOrCMB2/oPxrqvE3i+SCaPTNJjE95IcRxg8D/AGm9FFaJnxeIo3qOnFa3"
    "dztwc9KKy/DdteWulRJfXL3Nwcs8jDGSTngdh2HtWpVHnyVnYK5zxv4G03xtp3kXQ8m7iyba7QfPC39VPcf15ro6KCoTlCSlF2aP"
    "k7xJoGraXdXmjXMjadq8cflrcx9J4iegbGdh7HqD+IrmbSKDQZ3u7oXOnWtrIV0/TTskmuZWjCuWK8kEhTk8c4FfVfxF8CQeNdI2"
    "x7YtTtgXtJz2b+43+yf04NfMXiXQxdxXTTWgt9VgKwXRcfPEiOC7Af3hjr3XI9KzasfV4DGRrxs9O/8AX9WLVveXEOzUIo5LSVGA"
    "urZhzE4GcEewOR7GvQJtZhSyiXWIPLjnjDxSkZimUjhkboR+vrivOLK5s/Pmg8M6bcXGlrK0l/fTP8rcclS3Jx1/pzmvWfgr4oS2"
    "u5PCGoMk1rcZuNPL4Zc9WQZ7EfMPx9aELGLljzpXt99vx2/I5q20K78f38Om6WLqe1DAS3LszQ2ydyCeM46Acmuu8eC2n1iaC3AF"
    "rpdolmmOgIBJH4ZA/CvQfFfiaDw3Zi1tBG2oTLi3gUDCD++w7KP1PHrjyi/tbi/e10GzZpb7UZdrOeSM8vIfoMk09jz6VaVZqbVk"
    "tv1Z6r8NY3i8B6Ir5ybZWGfQ5I/QiulqGytIrCzgtIF2wwRrEg9FUYH6Cpqs8WpLmm5d2FFFFBAUUUUAFFFFABRRRQAUUUUAFFFF"
    "ABRRRQAUUUUAFFFFABRRRQAUUUUAFFFFAGP4s1ay0jQ7iW9hW5SUeStuf+W7MOF+nXPsDXkF7KbTT4rNIDLc3DeXDbx5YszHhRnn"
    "25rrPHd8dQ8UJZk/udOiDEf9NH5z/wB87fzNUvBMdus+seMtQGbXSY3it8/3guZGHvghR9TUs9bDx9lS5n6/5I4HXrG+0ea28Jza"
    "nNcCFhd3dur5ggmYfLGn0U5J6Et0FcfdyarquhvrNrLpmo6UFLT6ZJCAVRc8F/vbwOeox2z3v6vqkkitquo3k1mdSvc3N3CPmh3b"
    "m4ODjkKuccA1Tn0rw22siayaO7L25nmaGfchcMuC4X5fmyTjAGVPFQe9SXKlzb+n3/1uW9A8MPealbeHNFeZpdQl4eUlvs8PXH+6"
    "gJPuSfWvqnQdEs/DmkWulWEey3tkCL6se7H1JOSfc15p8BvDJSyu/Fd2mZr4mG2JH3YVPJH+8w/JRXrVXFHgZriXUqezT0X5/wBa"
    "BRXlnxy+KutfDIaL/Y9lYXR1BphJ9rVzt2bMY2sP7x615kn7TvjtxkaL4f8A+/c3/wAcockiKGVV61NVIWs/M+oK5TxHqeu6TfC4"
    "toFu7LA3RpkSqfUdmHtxXhh/aa8d7gv9j+HVycZZJQB9SZKjuP2k/H/lnzvD+gtH/fWKVl/MSEUcyOink+Ji7tJ/M95sfEmmeJbZ"
    "oiy+YPldGGGU+hB6VzszTeCLhnjLSaRIclBybcnuP9n27V4FqXxo8S6lMLldK0W2uF+7NAkquP8Ax/kexrTtfip4n8bSxaOPsVuu"
    "3NyWiYsqDqysGx+BA5PelzHUspqw1fw9dR/xPjn8b+MXTS1U28NtGwujxHFJubcCe+VxwPQVR0z4a2t1bpHJJqOqMjM263URx5OM"
    "jceo49a9I8IeEF1kRO8WLBD+6iP/AC1/239c9h+NdV4+1mH4W+HINYbSE1CJplt2jWbymUkEgj5SCPlPpSt1NXjZQ5cPR32PHbv4"
    "V2RjUvpeqxhFCho5g2APbJzXN6v4DukuJryznOoIjNK9pImyXd1Ax3Gf0r2/UfigkGseGdI/4RmNpPEVrbXML/bcLCJjgBv3eTjv"
    "iuh8V+BobiPzVTZKoykidVP19KOVCjmNWm17XS/zOT8JeMpH8HaPptmhm1SS1jR4zwQ4Ubi3oAc5rt/Dmi2ugRPe30onvJfmlmbq"
    "x9B6AdhXi+t3Wr+E5J9U0tbSO9tyPtQmRmR4/wC+ApB/yfSuZ1L41eJdYliJtLKW2UfNFIHVJT6kK+ce2TRzWJeAnWu6Wie59GXP"
    "ja81S6NpoFt9pdTtaUnbDGfdu/0Ga7LTRcrYwi8dJLgKPMZF2gnvgc4FfLGm/tFeL7BEt7Lw/wCHsKMKkcEpx+AetI/tLfECNd0m"
    "ieHU5xtZZd35eZmnzI5quT137sYpfPU+nqK+Yf8Ahprx4B/yBPD/AP37m/8AjlQv+1N42hkRZNF8PgMwHEc3/wAcp86MVkmKfRfe"
    "fUleQ/GvwibaSPxfYR4KbYr9VH3l6LJ+HCn2x6V68DkA1De2UGo2c9ndRiWCeNo5EPRlIwRTauefhq7o1FNfP0PjvUtOuryZNLGo"
    "hLBvLNlpqMIVuMv+8RnHPy+nJwRgVdhZ9KujbWdzBHf6XILi1WCUyGCMN8gJPcEYx6Fc9a1tZ8PDR9XvNC1F7j/iWz+YjxMVaWLG"
    "R05IZDgiuX0uO70+3vNbm0YWKXVwvmeYm3yrYcBERQTnuWIA+UVmfYRkpx02/O//AAD1myilWG18RtczX1lrA3faZm3SQzdGic+x"
    "BAPAIHat/wAGalZaL4tK31sm/UgIbe9J5jb/AJ5+gDHuO+Ac8Yxfg9cQ6hFrvgnUDmC4X7Xb88qeA233B2MPxqK/s5p9OubK4JW8"
    "s3aMsOquh+8PyyKo8epFOUqUv6T2/wCCe7UVk+EtZPiDw1p2pPjzJ4R5mO0g+V//AB4GtarPClFxbi+gUUUUEhRRRQAUUUUAFFFF"
    "ABRRRQAUUUUAFFFFABRRRQAUUUUAFFFFABRRRQAUVz/irxzo3g9EGoSyPPINyW8C75GHrjgAe5IrO8H/ABU0LxnePZWcV9bXC52r"
    "cRYV8dQrKSuR6ZzSubLD1HD2ijocfr0jf254glJywnI/AKAP0qr4pu10f4O6JpcLYl1h1eTHVlJMr/rtH0NXfE0YTXtfX1kDfnGt"
    "cT4h1T+0oPC1lvLR2GmZYejF2U/pGKlntUYc/I+is/w0MC58WeG9OWXSdQdppOEkt/s7OCeoHIwe1VrGCz1a2srTQNPFl/ak4iiT"
    "aFZiX2hm6+569KpX/iyCeGOa40jVtL1aFEeOUQZjZv4FfJG5SemRwenNdf4LuotP8WjVLpBOuj2zSqgAHmztiNB7ZLE+2D6VJ6k1"
    "7ODaTv67s+kNJ0230bTLTTbVdsFrEsKD2UYq1Xid/rt/fk3Ota3PDvORDDMYo09gAefqcmrOneIdY0YLd6bqct/bry1tcyGRXX0D"
    "HJU+4/I1pc+blgZvVy1/rqYX7VahpfCY/wBu6/lFXkMMaqg4r1P9o7V7bXbHwXqVoSYZ/tTAHqp/dgqfcEEH6V5cn3B9KzlufR5c"
    "msLBPz/NjJPLxhsVXEccbb4naNvVDg1PLGWORj8RmoDGw6iL/v2KR3IZLKwBMiwz+8i8/wDfQwf1rpvhpp8N1bXdxFC0T3lylofn"
    "3YUctj06n8q5Wd9iH/U/Ty1rtvhXc/8AEuRnQIY9Q5woUYIABx+NC3M8S2qTaPpfwnp0dtZoVQAAAAYrwn4neIdV13wV4qg1O9a6"
    "j03xULO1DIi+XEqPgfKBk89TXtjeJ7Xw34VudYuYbi4itUVjFbJvkckhQFHc5IrwDxlJ5/gnxtOEdFk8YlgHGCMxscH356Vcj5/L"
    "YN1XOS6r8y/rA/4uB8JM/wDQL0r/ANDNem+FvE+t+J9ZuI57zatprN5YXtgYl/dRLG5gIOMgfJySTk+g4ry3ULSC1+IHwp8mPZ5u"
    "naXI/JOWMhyea9Ctbsab8VtF16wK/ZfFlvc2d7GnT7RbZ+fHr8uD/wAC9aEbYqKlBK2vK7fe3+V/uKnj/S44r1HKjbJuhceqkf41"
    "88RxxWV1c2aW6ZglaPdKxcnB9OB+hr6T+Ic6S3MSAjPmA/lz/SvnC7ujNrN+5WJQ9w5UtGMkZ6571Mjuypt03cl3M67XmYJ/cX5V"
    "/IcU+FIU4UCo1Ut0EP8A37WpEib0j/BAKR6LLGAR0FY+tRBTGQP41/nWyBhcVk64flj/AN9f50BT+I+8F+6PpS1xHjLxfeW15/Y2"
    "jyLFOqBrm5KgmIEZCqDxuxzk9AR+HCT36tc7ZvEN+br1+2OGz9M1rc+JpYOU1zN2NL46aN9lvdK8Rwp94/Yrgj8WQ/8AoY/KvHdb"
    "imSOaXxF4rntdNkd1t7W2AWSZPQkAk9cHII6eten6x4gv9T8P6h4a1ef7Z5sJnsLth86yx/OEY98hSAevbnPHmV/cCyktNYOl2uq"
    "MYxbRxzzrGY23EgoGBDE5xxzwKiR7+AUowUJbr026b7djV8C61/YmteGdaFzFLGjpBNJG5YFG/dtkkA5AIJyByK9Z8X2yW3izUAm"
    "ALiGOYj/AGsFT/6CK8Kt2bUbHVJpjYw3Uk+5rS1cN9nwoUbsfxHbyf8A9Q9ffWP7fuIdRLbmk0y1LH/aKZb9SaERjKf7xTXZr8mj"
    "s/hExPhHYTlUvLhV9hvJ/mTXa1wvw6vbXQ/h8dQvHMcCT3EjkKWP+tYYAHJJPAAqrZfHPwxd3Rikt9UtYw20zTQDav8AvAMWH5Va"
    "Z4lahUqVZuEbpM9EopkE8VzCk8EiSxSKHR0OVYHkEHuKfTOIKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKK"
    "APBfGdtPqOr+Ip33NcLO8a+oRRhQPwx+dez+G49Og8P2C6WsSWIgUxBMAbcd/f1981wvxB0a40fV5NehhaXT7pVF1sGTC4GNxH90"
    "gDnsRz1rl4rnTPIbyr1kt35eJZiI2+qg4NTsexOH1ilGz0Ro65fR3l9rOoIwMMsrbGHRlUBQR7HGa8ts4J9UW8hWXyZHhaGOTH3A"
    "QcH8M5r0KysLnx1eJpOko62AYC7vAPkiTuAehY9APxPFczeeVaeJ9aSCLEcV9LDDGvorFVH5AVLPQw7UE4Lf+rGIfDviLTpxJ/wk"
    "C31rI8YuEmt1V2jU9jz24/GtDR4ZI9OvNWYZhOpRWzN6ERuwz+LfyroZNLgSFW1bUBEX6Rq2xR/U1oaJJp/h2wuNKvoIr/w5qUge"
    "5znzIWOAJAw5wMA+oxkehLFzxDcdrv0t/TOj+EenaZrC6nqN3FBdXkc4hVZVDeTHtBBAPTcS3P8As0eN9ItdB8Q2sllDHbwahE5e"
    "KMYUSIRlgOgyGGfpUEnwr8P+EZW1+fxjqun6bEu5ilwIi6f3TIoBYHjgcntXHfE34waTruoadB4Yt7vUUsVkBl8tlRy4TAGfm42n"
    "ORT2WpwU4SrV+ai24vfSyWhw/wAVL0xWGlWxP7u31C7ZM9g6Qk/qP1rk4NXg2AFxXoekeLpYLe5TWfhtb66JJjLC12mTExVQQMoe"
    "ML7Vu6f8Q/hckmzXPhhb6WNow62UcgLdxjCnHvU7nsxqzpwUPZt27Nf53PIJdWgIAEigdz1xVc6jak4DSy/7xCD8hk/rX1l4c8P/"
    "AAl8XwmTRNG8M3u1QzpHax74wem5cZH41T8TeGfh/pEos4vB2izXbjKwx2SFz74A4HuafKc8c3hzcns3c+V21SKMHa0UX+4oz+Zy"
    "a2vBGrNp2rSRX8xjttRCohmf59/8LAHkD36dK940/wCEGk6pOl9f+H9K0+JDvW3t4FB/4E2OfoKo+MPBPhGR/sFh4fsZdQmzhkiG"
    "73YnsBRys0eZ0Z/u0nrv5HQ+DfEkc0H2O92sw+WRD0Pofp3rH+Oejwy/DuDSfDOjTzTTait00FjbNIWOH3yMVB5JYZJOTXn19rcn"
    "gvXRo2rPIhit1nS8X+BCxXDe2R+tdro3j6cwK8E0V1GRkPDIDn8Kd+hwPDSp1I1oarfyZz+sadqreMvhrfpourtbaZpunR3kosZS"
    "Ldo3JcN8vUDrXsGqw+HtHn+32mn2kN0iOqSomCgc5fA6AseSRye9cjN8QLxkI8qRfdmA/rXDeKPiHbxCQT3S3M6qzC1gbcSAMnJ9"
    "MCi9hOjVruKta3Yk8f8AitIIJrtpY0klBhtt7YBY/wAXsPevH4rqawRbe5ldTjIWQh1YeozkEe4r2jQPDNtqVlp/iXxFpkGoWd5C"
    "su2RN4tlYAjA7j1rvbr4TeEta02P7BpVhGgPmII4lK59cdDSs2dkMbRwy5GvmfLx1G3/AIo0+sTlT+XIqSPU7ZcFZ3Jzyrrgj8Qe"
    "a+ibbwp4a0GYQa74L0R4s4+1pZKU/wCBDGV/lXb2/wAOPh9PZreJ4V0DyGTf5n2WPbtxnOcYxQojqZxShvB2+R8jnVrfH3x+dZWp"
    "X0dzJEisD86/zr6P8SeKfgfoEnkReHtG1WcqSFsLGORdw6KX4AJ/GuVfx14ZmkV9O+CunugHLSwoCH7YxH0pWOiljJS95Un82l+Z"
    "u61qsiWur6hn9/LcSnJ/3iAP0FetaL4I0TTdDh06XTbWcmMCeSSMM8zkfMxJ5znP07V8w6r4v1iWKdLrQZ7ZJpnk+UHCksWwMjpz"
    "XtJ8XeD/AIx2kGn2XibU9F1JoyTbLI0LMO6up+SQd+Dn9apM8jGYapGMei6ta27bHD3jRvrVpp1lL9o26osFu2cl083AOe/Fc2+m"
    "36gxWAtmvdNupBGlznYSA6duhGcj6V6x/wAInovwtkt7q3eXV9fn3Lam6ICQDGGfavTrj1OcAjmuVl0rTVvJpbnUjHe3MjSvtk25"
    "djk4HQcmlY6KWIi/h2/P/gHD6Z4Rn0LT4BNJaEx2zxv5UZDu7OGJZu4AAA4rq/h5cNLYyxOeU+Rf90EgU3WoJ7BfKncTRSZ8uXGD"
    "n0OP51p+AfD93qXg2fVNNjM15YahNG8C/emhKo2B/tAkkDvk+1CNa1XmpuU3uz0r4UXqNoE+mswFxZXMgZO+12Lq30OSPwNYPxQ0"
    "+wuPENu0McYuTbN9pKgcjI2bvf734Y9q56LUNPuZvOW4e1uk+VirmORfUHGD+FQy3v22b+y9Eie/1G5OAqncf9527Adyaq+h50aD"
    "jWdVaHoPwallfwg8LsWit7yaKHPZMg4+gJau6rI8JeH18MeHrPSg4keFSZZAPvyMSzH8yfwrXpo8rETU6spR2bCiiimYhRRRQAUU"
    "UUAFFFFABRRRQAUUUUAFFFFABRRRQAUUUUAFFFFAGD4r8XWvhmGNDE13ez58m2Q4LAdWY9l9/wAq81uLy7urj7U3hvwoGJzsex3k"
    "/U5Gfyo8U6wp8Ra5qM3zfZnNvGP7qoMYH47j+NdJpnw5vrvTIrq81iWC9lQSeVHGpjiJGdpzy3ucip3PWpwhQgpS3Zb8JfEG3nuo"
    "NE1LT4tKuH+S3MP+olP91em0+gPX1zxXjmov9l8WaxI/SPVpt3sPMYZ/UV1WsWck9pdW9wvl3lpIVLIfuup+8D+RFcVZ351jV9Qu"
    "blVZrqUvKpHBZvvfrmkzuwtGMXKcdnuXLy7huLq8eZ083A8suR9zHb8ev4VlHV20LwnHfl/tUd7czWscGRlXUKR/wEhv0q5qXh3T"
    "1geeea48mMFijyDYo/LP61n/AAw8JnxVrT6rcRD7PHJthjI4BGOfw/nUnavZqDnJ6L+rGn4d8B6948Nld+J7q4nit4Fgt7YnAijH"
    "Qcf/AK/U17FoHww0/T4FVbaKJfRVArqtE0WHTbdAEG7FatWongYrMalR2jojn18G2AXGxfyrL1X4c2F7Gy+TG+R0Kg1115eW2n20"
    "l1eXENtbxDc8szhEQepJ4FeJeP8A9pvTtP8AMsPBluuqXQypvZgVt4z6qOC5/Ie5puyIwsMTXlald/kZfib4NXGlTHUNAnuNMuo+"
    "UaBygJznnHNavgX4vPBrK6H8QLSKHUJXEUOprEEicdhIeMc9xxzzjrXhTfEHxiniJfEs2t3Vzfq+5lkb90690KDC7D6AD255r2yS"
    "z0D4xeDxqtjEqSj5bi3zl7WbHI+ncHuPxFQn2PcxOHlCCjifeT6rdM9F8WeJnR49M0uMTXM4/dqp4x/eJ7LSaL4dj0GzkvbxvOvJ"
    "RuklbqT6ewHYV5h8G/Ei+FPEzeD/ABKgMs7JHp93sJLHoIyfToB6HivTfG1zcalewaHaErJcZ3kfwRD7zf0H1qr31PJrUXSmqK23"
    "v3R87fGbUjq/i2LEIS3kt1dZO8yq7hT9M7j+NcGsiaXNaJveOOQs7lGIxk4HT2AP416h+0Lp6ab440uzgQKBpUSqo7fvHArivDVh"
    "a6t4wSK6UPDEhKI3RtuAP8aze59RhJxWHjLpYztb1L/R1SK8mklYgDExOB+dQXsYtZWvbcBHJFwhx0yM4+mcivSPHWh6afD88wt4"
    "opIRvR1UA5rze7Yvo8TnqgeFv/Qh/M/lQzahVU4ppH1T8J9Qg1fwhp9jNAtu0dpFti6gIUBXHqMGrzJd+Bb4yRqz6S7ZdBybcnuP"
    "9j1HasPRLKbRfCPhTXrZWIj0y2FwFH3ojGuT+HX867Xxj4w0jw14QfXdVHmQ4CxIg3GZ2HyqPrjP0zWiPkat3VagrqTtbzIfGPj7"
    "w34W0BdW1Rlm83Aht4SrSzk/3Rnp6npXjTp4y+Lkkf26RtI0JGb7PYWgMfynpuH8XHc++AM1F4E8E3njHUv+Em8QpGqkboIMFY7d"
    "ASeAeijqB+NdR/wunSNDuPI0jRDfwIcC4kuBF5vuq7ScehP5Ur33O2nQ9heNBc0116L0Oh8LfB3S9JiUpaRhsDLsMs31JrsYfBen"
    "xrgov5VV8DfEfSPHUcsdostrfQKGltJsbgp43KRwy54yOncDIrq6pJHkYitX52qjdzmL3wLY3CEKi/lXmPjb4L2d0jywwCGYAlZI"
    "hg59/WvdaZNAk6FHUEGhodDG1aUrpnya3iPxJoGqxadr0st6RElpZ3Dn7qj7q59Oec81r/ZoNO1zVLG6uYrgwTNHJJIRh8dT9M5x"
    "XoXxU8AwapYTARgNglGA+6fWvFPClhDez3Gl6huS7snIR1OHZcnPXqAcfmKh6H0NGpCvT9pHTvb8zqtQvll0m0tsksZMrnqFBz/I"
    "V33wW1mz0DwNq+o30hSEam6qFGWdvLjwqjuTXn9xplvp1u8imSWUrjzJWyQPQdhV3wFI13pqwP8A6i2uJZgvYyNgZ/JQPzoRliKc"
    "Z0XHpc7bWvEN14jmMx8N6Eq/wtfQefKR7kEY+nNWNA8dr4YkWDU9C06xsZGAa602Lywnu6c5HuDx6VH4V8O3XjFrm7a9kstPt5TA"
    "nlKC8zgDccngAZA6cnPpVbxRokugXJ065n+1wXEReGVlwxxwVYdMjI596rzOG1Jv2L+7U9gjkSVFkjZXRgGVlOQQehBpa4v4RahJ"
    "eeDYoJWLGxnktASf4VOVH4KwH4V2lUjyatP2c3DsFFFFBmFFFFABRRRQAUUUUAFFFFABRRRQAUUUUAFFFFABRRRQAUUUUAeO/Evw"
    "Nq8N/e6hpNnLf2V+d8sUA3SQyEcnb1IPXjoSa6j4eeLfE2txxWWseF7uzFvHtkv5iYllwMDCMNxY98cdeegruqKVjrli+emqc4p2"
    "2Z5H4oCr4g13b03qfx8tc15qti2l31i7Dat9arcr75d1/wDZa9E8QuZNZ8QN6TkD8EArD8caWLfwf4J1mJcqtt9llb/eUOv6h/zq"
    "Wexhp8qjHvp+ByPj6+aDQltYiplvZBEFxksvU4/QfjXsXwl8Nx6ZpFtGF4jQDJHevEfELfb/ABH4ds8hl3mQqPvDkc59OP0NWPid"
    "8SPGOg6+/hzStQl0mwWCN1a3AWSYMoJbfjcOcjgjpSTtqdNXDTrwjRg7Xu3+R9M+IfF2geE7b7Rrmr2enx4yBNIAz/7q9W/AGvG/"
    "F/7U9lEHtvCGkyXsnQXl6DHEPcIPmb8StfPcqvdTtc3c8t1cOctLM5dmPuTzS/Ko7ChzZeHyOhT1qPmf3I1vFPjHxJ44uPP8RatP"
    "dqDlLcHZDH/uoOPx6+9ZHyRDsopwORnrXpfwG+Gnh34jX+ry+IJZpv7P8oR2UchjDht2WYjkj5ccEe/ap3PTq1KeGpObVorsjyuW"
    "9iGVGWJ4wK9U/Z88LeNIPG9vfw6Zf2ehzI63slxEY4Zo9p2gbvvHdtxjp9M19J+H/AHhXwqFOjaBp9m68CVIQZfxc5Y/nW/VqB8/"
    "is9VSEqdOGj7/wCR4d8YfATXls1zahkuoD5kLodpDD3rrPgz4utvG/hxLm6ijXW9PC2d4WYNJJtA2yHvhufxDV1/iPTlv7BwVyQK"
    "8H8GXI+H/wAaEhldINP1tTbsSvG8/dHt84HP+1T2ZzUpfWcNKm/ijqv1Rn/tJjb8TdOcgnbpiMMevmSY/XFeSyXb6RqNncQSiOVG"
    "wWPQA8HNevftJ/8AJR9P/wCwWn/o2SvHUmtjq7C6G/5fkyMgGolufQ5drhoehp+IPFF3qUENrJfRTxu43BB2/Oqd+qpp06YJDhWU"
    "jsRn+hNPv5dNW1clEPHG1Oc/WoWkL6PliCdlI7IxSSsrH2j8P4IZvhz4bWdVZP7Kts7umPKWvFddu/8Aha3xDFpZqV8N6Gfs8Ecc"
    "mYpmVj84A4wf5KPWu28ReKF8Lfs+aZMkyx3d5pFrZ24K53M8Sg4Hsm459qr/AAP8IjTNFt2liVZZB5snHc84/AYFXvofKUf3MamI"
    "e92l+r/Q7oeEhceFL/S4nEE15aSQLJ/cLKQD+tfNXi/wanhqw02w1C0MWvJBNJe4kDgsZSItpBxjaoI78819a6jqFrpGn3F/dyLD"
    "bW0bSSOeygZr568I2lz8UfiidTvIz9milF/cKeQkaHEMX5hfqA1OSHlleceepJ+6tfn2/rrYpa1pt78IvGmm30BkZIo47lQTkyRE"
    "YmiPrzu/8dNfS9tcw3ltFcwOHhmQSI46MpGQfyry39ojTY28KWutFCW0+4COQM/u5PlP/jwSvMz8TtauvAumeGYw1lHBD5M8u/8A"
    "eToCQqf7K7doPc49OqvYcqEsdShUW60f9f1ue/eHfHOneKte1bTdK/fwaUI1luwfkklct8qeoAXlumTx610leQ/s9wwWPhzXNSme"
    "OGN74RmRyFUBI16k+7Gux1H4seC9Mdo5ddgldeCLZWm/VAR+tUnoefiMM1WdOkm0v8je1qzW8sZFIyQK+YPGdp/wjHj6zv1wkVw3"
    "kylh8oBOCfyP6V9F6B8QPDPiyR7XStUjludpPkOrRyEeoVgCfwzXiPx9shHFHcKMtHMGB/xpS2O7KuaFb2U1a5T8RTeVaPz0Fbfh"
    "PS20nT4YnBDzWcNyf+2i7v61ymqCXW3sbCBg81+8USFRwS5AyPzr1rxVZw2PiR7aAbY4rGFAPQLuA/QCpR2Vp8sVDvd/dY2/h5PP"
    "Z/D5bixs/ttws1wwtxIEMh81sgE8Zx6/pXB+IdS8Z+N9bj8vwnqNmIlMMMUsZVUyeWeRgF5wOnYd69A+ETE+ESp/gvLgD/vsn+td"
    "pVWujyJYhUa03ypu7MDwN4YPhLw7Dp0kqzXLM01xIvRpGOTj2HAH0rfooqjhnNzk5S3YUUUUEhRRRQAUUUUAFFFFABRRRQAUUUUA"
    "FFFFABRRRQAUUUUAFFFFABRRRQB5N4ltfs3izV7dgQtxsuEz3DKAf1BqOwsj4p+FWreHwA19pEjNCvc7T5kePqNyfhXT/EnRZZIr"
    "fXbVC8lkClwqjloTzn/gJ5+hNcbpust4W1uLXYVaWynQRXkackx5yHA7lTz9MjvUns0pOpTTjurfev8AM8jN0JvFPh2Y7SOmBww5"
    "6n2/wNdR+0L4fB0fw/4phT/Vk2FwwHYgvHn8Q/5isP4n6ZD4c8VW91YtFLpsk4vrKRD8rROd2AfRSrL+Vezz+HoviR8Ob7w/50cc"
    "lzErQStyqSKQyk47ZGDjsTU26Hp1q6pyo118PX0f/DnybLdRxpnNew/B74B3HitYvEHi+Ka30lxutrHcUkugejMRyqenc9eBjPT/"
    "AAq/ZqGg6l/a/jOSzv5oGzbWcJLwgj+NywG72XGPXPQe90Rj3MsyzlJeywz9X/l/mfHXxq8B2Xw88ax2ekxSRaXfWwuIEdy4jYEq"
    "yAnkgYB5J+9Wb8K/Gf8Awr/x/Y6rK5SwuP8ARb30ETkfMf8AdIVvwr279qTw0dR8HWWvxJmXSLkeYQOkMuFP/jwj/WvmaWMTw49R"
    "SejPRwFRYvCJVNd0/wCvQ/QIEMAykEHkEd6K8l/Z0+IX/CV+E/7Dvpt2q6KqxNuPMsHRH98Y2n6AnrXrVaJ3PjsRQlQqOlLdCSKH"
    "RlPcYr52+OllLpktrq9oWjuLK5WWN1GdpzwfzAr6Krxf492qyaDeNgnau7j2INKWx15XPlro82/aL1hdR8XaHe2zBxd6LBJG2MAh"
    "3cg47daq+FT4c0SyBe4ga7kGZZXwWY/4e1Y/xOkkv08G3QlaaRfD8ALY2k7ZJFx+G3H4VqeHfD2ga5p6XCSTl/4089sqfQjNR1Pp"
    "YxjDDRg72Xb1N+TXvD8sbJJcWrKRgggc15h4ui0+xuJG0uRWtZgfkU8I3t7V6K3gTRVUkm4AHX9+3+Nec+L7exS5e2015HihzvYy"
    "FgT6c0MvB8nP7rZ6345vG1XSPhf4ZSVjGdNt7yaNV/6ZqqnP0D/5xXqjeM9A+H2lWg1OWV7q6wtvaW0ZkmlJOOFHvxzjmvIIJPtn"
    "jnwbA0jSLaeG7IBcYEZMWfx+9n8fam/FJdU0/wAcSXUUjQXAihmsZT2QJj5T2Ibdz2PNO55c8NGq4UZPSzfrdnUfGH4hv4gkh8Na"
    "VFOIldPtUfBeWfPywfKSDtOM4JG7A7V3HhHTdJ+EHgz7RrlzFDe3J866YfM0kuOI0A5baOBj3PGa8O8HeI7Xwkz6zNp63OrRgraC"
    "dh5Fr6yHHLuegHAAzzk8af8AZfiXx4lx4p1+8ntNHhTdJqNwnVc/ct4uM5PA6Lk9Sad+oVcIlBUb8sFv3b8iXx/8S9Y8eTS2lpbS"
    "R6dbqZhZoRyq875m6fQdM4xk1x1lqn2CwuNOubC3nvdRlQi9JO63iT5jGg92AyeK1rHTrzxBJdWeh2Dx2NlG13PufIjVVJ3zPj55"
    "CAcD6hQADVG3hgk0++uHhRp457VI5CPmRWWYsB6Z2rn6VJ30o06ceSKslbT8rm14K+G3i7xpbyyWqxQaOZ3Mc13OfK3DhikYyScj"
    "GcDp1rrfEnwq8PeA9E/tDxBrmo6hcudlvaWgS3E0mOgyGIA7nPA98CvRfgpGIvhnpBz94zuc+8z15N4kvbz4ufEePT7CVhaFzb27"
    "jkQ26nMk31PUfVRVWsjzliatWvON+WEb3t5Hnsc+oWUpv4xNBHDIXtrxAQIpV52h+5Ax/Wu7+MOqyat4S069uIws93FBM69AGZQT"
    "/OvSdZ+CGi3t3aTXmq6lJpGnxhLfScosKDqRkAEhiMsT8x7mvJvjdfpcajaWKeWq+ZnGcBQOBx6c/pSasdFHE08TWg4bo3fg5o7a"
    "944tLmQK8GkWwnYgfKZCu1B+pb/gNdTrOpLqOqatqu7MLOY4m7FEG0H8cE/jVLwcx8J+CBawHGueIP8ASZcdba3IwhPodvIHqxPa"
    "mf2bLrt/aeGLAMPNwbiRf+WMI+8x/kPcimjkqvnqym9lp8lu/vPRfhXZtaeCbF3BDXTSXJB9Hclf/HcV1tR29vFaW8VvAgSKJAiK"
    "OiqBgD8qkqzwqs+ebl3CiiigzCiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAwvGXiL/hHdJ3xKsl"
    "5cN5NvG3ILHqT7Ac/kO9eU3XnyCDSbOH7Vf3Z2pEoCgk8k8cKo6+gFdD8RdS3+K44Wb93Y2oYD0dyST+SrTPBt5p3hfQZ/GmtFjP"
    "qDmG0jUZcxgnCqPViCxPTAFS9z1qEPZUlJK7f4voYXjf4JPb/Dq4eC6lvdWtCbsoCfK29XSNe3TOepI98VH8CvFa3WlwQPIpkg/d"
    "MAfTp+ldWnxX1WZ/Ni8ORm2/utdfvCP++cV45d6rY+DfiC19paz22lakfMe1kjwbWQk5XI4Kg8gjsfak7LVHbRjWrUpUa2+6/VaH"
    "1arB1DDoeaWue8Ka9Fqdmg3gnHFdDVnz04OLszO8R6HbeJtA1DRrsfuL63eBjj7u4YDD3BwR9K+FJ7G50i+u9KvU2XVlM8Eq+jKc"
    "H+VfflfLn7TXg86F4stvFFtHi01ZfKuCBwtwgxn/AIEuPxVqia6nu5DieWo6L+1t6r/gHnHhHxXfeAvFNn4i0/5jC22eHOBNEfvI"
    "fqOnoQD2r7b0DXbDxNo1nrGmTCazvIxLG/fB6gjsQcgjsQa+Di6Op5GDXpv7P/xWPgzXR4a1SZm0bUpQImPP2WdjgH/dbgH04Prl"
    "Rdj0s3wDr0/awXvR/Ff8A+s68S+Pd8q6Hdp13ALjPuK9ou5hb27yMcYFfN3xevH8R63pvh+3f97f3SRZAJK5YAHA68n9KqWx4OVU"
    "+aupPZHJ/EK2a2PguJ38w/8ACN27Z244LyED8M4/CuJsiYNZkKXUtsduQI3K7/rXrH7Q1ulj470i2BysOjxRg4xwJJB0/CvJ57Gf"
    "Wr9BZWUtyI2Bk2DgD0zWb3PqsFPnoqT2a/U0tRnlNnKG1K5jG3r5x59qy/L26PnbglMkGrOpeGL5Vjkg0O6jVGy5IzkfTNNup45N"
    "NYLwQCCD1FB0RtZcp6m4Nl438EzO+4XHhqy2jGNn7ojr3+6fz9q97uPDGieMtDgttZ0+G8jTlC2Q8Z9VYYK/ga8U+I9k+n+Cvhp4"
    "oQ5W1s7a2kXb2aJWBLf8Bbj3+tez+BNWjvtNjCuGBUEEHrVo+Vx7k6cKsHtdfc2U9I+DfgjR7pbqLRluZkOUN5K84U+yuSPxxWR8"
    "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"
    "D7x1a+Fo5NE1p2hszI0ltdYJVNxyUbHQZyQenJzipR6uJhJ0mqfWz9UetTwRXULwTxJLFIpV0dQVYHqCD1FeGNodv4b8V6ppUI/0"
    "eCQNCDztRlDBfwzj8K9O1X4l+F9LtGmXVbe9kxlILRxK7n046fU4FeQXGrz3l5faze7Unu3MhUHhBjCqPoAB+FNnPgKVRKV1ZP8A"
    "M1wNX1y9k07QbQXE0ahpWZwiRg8Akn6Hpk8V2ngv4XxaHeJq+tXCahqi8xhR+5tz6qDyW/2j+AFVPgrpcy6Xf67OpB1KUCHPeJMg"
    "H8WLfkK9HoS6meLxMoydKG3X9QoooqjzgooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooo"
    "oAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKAOS8e+AYfF8MdzbTLaarbAiGcjKsvXY+Oq579R+YPj+rWe"
    "s6Axg17SLiEA4EyoXib3Djj+tfRtFJo7cPjpUlytXR8vRanZyOEs7d55TwEhjLMT9AK7Hwv8LtZ8T3Edz4ghk0zS1IY27HE9x7Y/"
    "gX1zz6DvXt6oqfdUDPoKWlym9TM5NWpxt57jLeCK1gjt4I1iiiUIiKMBVAwAB6U+iiqPLCiiigAooooAKKKKACiiigAooooAKKKK"
    "ACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACii"
    "igAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAo"
    "oooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooA"
    "KKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKK"
    "ACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACii"
    "igAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAo"
    "oooAKKKKAP/Z"
)

def generar_informe_cabildo_anual(df_global, caja_ini, banco_ini, s_caja, s_banco, anio=None):
    """Informe anual interno para el Cabildo General de Hermanos.

    Fondo blanco verdadero para imprimir en folio blanco normal: portada
    invertida (escudo y titulos en burdeos, linea dorada), resumen del
    ejercicio, desglose por partidas y pendientes/firmas. Solo cuenta lo
    liquidado; lo que falta de un parcial va en pendientes. NO es el
    impreso oficial de Palacio, que no se toca.
    """
    from reportlab.lib.pagesizes import A4
    anio = int(anio or _ahora().year)
    df = df_global.copy() if df_global is not None else pd.DataFrame()
    if not df.empty and 'Fecha' in df.columns:
        _anios = pd.to_datetime(df['Fecha'], errors='coerce').dt.year
        # Si hay asientos del ejercicio pedido, el informe es de ese ano;
        # si no (datos de prueba de otro ano), se informa de todo el libro.
        if (_anios == anio).any():
            df = df[_anios == anio]
    burdeos = colors.HexColor("#800020"); burdeos_osc = colors.HexColor("#5C0017")
    dorado = colors.HexColor("#C9A227"); gris = colors.HexColor("#6B5D54")
    verde = colors.HexColor("#1B6B3A"); ambar = colors.HexColor("#9A6B00")
    fondo_ambar = colors.HexColor("#FFF4D6"); linea = colors.HexColor("#E3D5CC")
    styles = getSampleStyleSheet()
    def est(nombre, **kw):
        base = kw.pop('parent', styles['Normal'])
        return ParagraphStyle(nombre, parent=base, **kw)
    t_portada = est('CabT', fontName='Times-Bold', fontSize=30, leading=34, alignment=1, textColor=burdeos)
    t_nombre = est('CabN', fontName='Helvetica-Bold', fontSize=17, leading=21, alignment=1, textColor=burdeos)
    t_sub = est('CabS', fontName='Times-Roman', fontSize=14, leading=17, alignment=1, textColor=gris)
    t_pag = est('CabP', fontName='Times-Bold', fontSize=24, leading=28, textColor=burdeos)
    t_sec = est('CabSec', fontName='Times-Bold', fontSize=17, leading=20, textColor=burdeos)
    n_st = est('CabNormal', fontName='Helvetica', fontSize=10.5, leading=14, textColor=colors.HexColor("#2B2B2B"))
    peq = est('CabPeq', fontName='Helvetica', fontSize=9, leading=12, textColor=gris)
    der = est('CabDer', parent=n_st, alignment=2)
    der_b = est('CabDerB', parent=der, fontName='Helvetica-Bold')
    meses = ["enero","febrero","marzo","abril","mayo","junio","julio",
             "agosto","septiembre","octubre","noviembre","diciembre"]
    hoy = _ahora()
    fecha_txt = f"Sevilla, {hoy.day} de {meses[hoy.month-1]} de {hoy.year}"

    liq = _serie_liquidado(df) if not df.empty else pd.Series(dtype=float)
    def total(tipo):
        if df.empty or 'Tipo' not in df.columns:
            return 0.0
        return float(liq[df['Tipo'] == tipo].sum())
    t_ing, t_gas = total('Ingreso'), total('Gasto')
    resultado = t_ing - t_gas
    def falta(tipo):
        if df.empty or 'Tipo' not in df.columns:
            return 0.0
        return float(df.loc[df['Tipo'] == tipo].apply(_falta_fila, axis=1).sum())
    pend_cobro, pend_pago = falta('Ingreso'), falta('Gasto')
    ini_tot = float(caja_ini) + float(banco_ini)
    fin_tot = float(s_caja) + float(s_banco)

    def escudo(ancho):
        try:
            import base64 as _b64e
            datos = io.BytesIO(_b64e.b64decode(_ESCUDO_BURDEOS_B64))
            img = RLImage(datos, width=ancho, height=ancho)
            img.hAlign = 'CENTER'
            return img
        except Exception:
            return None

    def cabecera_pagina():
        esc = escudo(58)
        txt = [Paragraph("<b>HERMANDAD DE NUESTRA SEÑORA<br/>DE LOS DESAMPARADOS</b>",
                         est('CabCab', fontName='Helvetica-Bold', fontSize=13.5, leading=17, textColor=burdeos)),
               Paragraph("Parque Alcosa · Sevilla", est('CabCab2', fontName='Times-Roman', fontSize=11.5, leading=14, textColor=gris))]
        celdas = [[esc, txt]] if esc is not None else [[txt]]
        anchos = (74, 400) if esc is not None else (474,)
        t = RLTable(celdas, colWidths=anchos)
        t.setStyle(TableStyle([('VALIGN', (0,0), (-1,-1), 'MIDDLE'),
                               ('LEFTPADDING', (0,0), (-1,-1), 0),
                               ('BOTTOMPADDING', (0,0), (-1,-1), 8),
                               ('LINEBELOW', (0,0), (-1,-1), 1, dorado)]))
        return t

    def marco(canvas, doc):
        canvas.saveState()
        w, h = A4
        canvas.setFillColor(colors.white); canvas.rect(0, 0, w, h, stroke=0, fill=1)
        canvas.setStrokeColor(burdeos); canvas.setLineWidth(1.6)
        canvas.rect(24, 24, w - 48, h - 48, stroke=1, fill=0)
        canvas.setStrokeColor(dorado); canvas.setLineWidth(0.7)
        canvas.rect(29, 29, w - 58, h - 58, stroke=1, fill=0)
        if doc.page > 1:
            canvas.setFont("Helvetica", 8); canvas.setFillColor(gris)
            canvas.drawString(48, 40, "Hermandad de Nuestra Señora de los Desamparados · Área de Mayordomía")
            canvas.drawRightString(w - 48, 40, str(doc.page))
        canvas.restoreState()

    buf = io.BytesIO()
    doc = SimpleDocTemplate(buf, pagesize=A4, rightMargin=48, leftMargin=48,
                            topMargin=46, bottomMargin=52,
                            title=f"Informe anual Cabildo General {anio}",
                            author="Hermandad de Nuestra Señora de los Desamparados")
    story = []
    # --- Portada invertida, fondo blanco ---
    story.append(Spacer(1, 26))
    story.append(Paragraph("HERMANDAD DE NUESTRA SEÑORA<br/>DE LOS DESAMPARADOS", t_nombre))
    story.append(Spacer(1, 8)); story.append(Paragraph("Parque Alcosa · Sevilla", t_sub))
    story.append(Spacer(1, 16))
    linea_t = RLTable([['', '◆', '']], colWidths=(150, 24, 150))
    linea_t.hAlign = 'CENTER'
    linea_t.setStyle(TableStyle([('LINEABOVE', (0,0), (0,0), 1, dorado),
                                 ('LINEABOVE', (2,0), (2,0), 1, dorado),
                                 ('TEXTCOLOR', (1,0), (1,0), dorado),
                                 ('ALIGN', (0,0), (-1,-1), 'CENTER'),
                                 ('VALIGN', (0,0), (-1,-1), 'MIDDLE')]))
    story.append(linea_t); story.append(Spacer(1, 20))
    esc = escudo(235)
    if esc is not None:
        story.append(esc); story.append(Spacer(1, 26))
    story.append(Paragraph("Rendición de cuentas", t_portada))
    story.append(Spacer(1, 8))
    story.append(Paragraph(f"Ejercicio {anio}", est('CabEj', fontName='Times-Roman', fontSize=21, leading=24, alignment=1, textColor=burdeos)))
    story.append(Spacer(1, 16))
    lin2 = RLTable([['']], colWidths=(260,)); lin2.hAlign = 'CENTER'
    lin2.setStyle(TableStyle([('LINEABOVE', (0,0), (-1,-1), 1, dorado)]))
    story.append(lin2); story.append(Spacer(1, 18))
    story.append(Paragraph("Informe anual para el Cabildo General de Hermanos",
                           est('CabInf', parent=n_st, fontSize=12.5, alignment=1, textColor=gris)))
    story.append(Spacer(1, 44)); story.append(Paragraph(fecha_txt, t_sub))
    story.append(Spacer(1, 54))
    story.append(Paragraph("ÁREA DE MAYORDOMÍA",
                           est('CabArea', fontName='Helvetica-Bold', fontSize=14, alignment=1, textColor=burdeos)))
    story.append(PageBreak())

    # --- Resumen ---
    story.append(cabecera_pagina()); story.append(Spacer(1, 18))
    story.append(Paragraph("Resumen del ejercicio", t_pag)); story.append(Spacer(1, 6))
    story.append(Paragraph(f"Del 1 de enero al 31 de diciembre de {anio} · Solo cuenta lo cobrado y pagado; lo pendiente va en la última página.", peq))
    story.append(Spacer(1, 20))
    def tarjeta(etiqueta, valor, color):
        return [Paragraph(f"<b>{etiqueta}</b>", est('CabEt', fontName='Helvetica-Bold', fontSize=10, textColor=gris)),
                Paragraph(f"<b>{valor}</b>", est('CabVal', fontName='Times-Bold', fontSize=24, leading=28, textColor=color))]
    tarjetas = RLTable([[tarjeta("INGRESOS DEL AÑO", fmt_eur(t_ing), verde),
                         tarjeta("GASTOS DEL AÑO", fmt_eur(t_gas), burdeos)]],
                       colWidths=(232, 232), spaceBefore=2, spaceAfter=2)
    tarjetas.setStyle(TableStyle([('BOX', (0,0), (0,0), 0.8, linea), ('BOX', (1,0), (1,0), 0.8, linea),
                                  ('LINEBEFORE', (0,0), (0,0), 5, verde), ('LINEBEFORE', (1,0), (1,0), 5, burdeos),
                                  ('LEFTPADDING', (0,0), (-1,-1), 16), ('TOPPADDING', (0,0), (-1,-1), 12),
                                  ('BOTTOMPADDING', (0,0), (-1,-1), 14), ('VALIGN', (0,0), (-1,-1), 'MIDDLE')]))
    story.append(tarjetas); story.append(Spacer(1, 16))
    signo = "+ " if resultado >= 0 else "− "
    res_t = RLTable([[Paragraph("<b>RESULTADO DEL EJERCICIO</b>",
                                est('CabResEt', fontName='Helvetica-Bold', fontSize=10.5, textColor=colors.HexColor("#F3D9A4"))),
                      Paragraph("Ingresos − gastos", est('CabResNota', parent=n_st, textColor=colors.white, alignment=2))],
                     [Paragraph(f"<b>{signo}{fmt_eur(abs(resultado))}</b>",
                                est('CabResVal', fontName='Times-Bold', fontSize=30, leading=34, textColor=colors.white)), '']],
                    colWidths=(300, 164))
    res_t.setStyle(TableStyle([('BACKGROUND', (0,0), (-1,-1), burdeos_osc),
                               ('BOX', (0,0), (-1,-1), 1, dorado),
                               ('LEFTPADDING', (0,0), (-1,-1), 18), ('RIGHTPADDING', (0,0), (-1,-1), 18),
                               ('TOPPADDING', (0,0), (-1,0), 12), ('BOTTOMPADDING', (0,-1), (-1,-1), 16),
                               ('VALIGN', (0,0), (-1,-1), 'MIDDLE')]))
    story.append(res_t); story.append(Spacer(1, 26))
    story.append(Paragraph("Saldos de tesorería", t_sec)); story.append(Spacer(1, 8))
    filas_saldos = [("Saldo inicial · Caja", caja_ini), ("Saldo inicial · Banco", banco_ini),
                    ("Saldo inicial total", ini_tot), ("Resultado del ejercicio", resultado),
                    ("Saldo final · Caja", s_caja), ("Saldo final · Banco", s_banco)]
    datos_s = [[Paragraph(_esc(nombre), n_st),
                Paragraph(("+ " if nombre.startswith("Resultado") and valor >= 0 else "") + fmt_eur(valor), der)]
               for nombre, valor in filas_saldos]
    datos_s.append([Paragraph("<b>SALDO FINAL TOTAL</b>", est('CabFin', parent=n_st, fontName='Helvetica-Bold', textColor=colors.white)),
                    Paragraph(f"<b>{fmt_eur(fin_tot)}</b>", est('CabFinD', parent=der_b, textColor=colors.white))])
    t_saldos = RLTable(datos_s, colWidths=(320, 144))
    estilo_s = [('LEFTPADDING', (0,0), (-1,-1), 12), ('RIGHTPADDING', (0,0), (-1,-1), 12),
                ('TOPPADDING', (0,0), (-1,-1), 8), ('BOTTOMPADDING', (0,0), (-1,-1), 8),
                ('BACKGROUND', (0,-1), (-1,-1), burdeos_osc),
                ('LINEABOVE', (0,0), (-1,0), 1, dorado)]
    for i in range(0, len(datos_s) - 1, 2):
        estilo_s.append(('BACKGROUND', (0,i), (-1,i), colors.HexColor("#F7F3F0")))
    t_saldos.setStyle(TableStyle(estilo_s))
    story.append(t_saldos); story.append(Spacer(1, 20))
    comp = RLTable([[Paragraph("<b>Comprobación:</b>", est('CabComp', parent=n_st, fontName='Helvetica-Bold', textColor=burdeos)),
                     ],
                    [Paragraph(f"{fmt_eur(ini_tot)} iniciales {'+' if resultado >= 0 else '−'} {fmt_eur(abs(resultado))} de resultado = {fmt_eur(ini_tot + resultado)} finales.", n_st)]],
                   colWidths=(464,))
    comp.setStyle(TableStyle([('BOX', (0,0), (-1,-1), 0.8, linea),
                              ('LEFTPADDING', (0,0), (-1,-1), 16), ('TOPPADDING', (0,0), (-1,0), 12),
                              ('BOTTOMPADDING', (0,-1), (-1,-1), 14)]))
    story.append(comp)
    story.append(PageBreak())

    # --- Desglose por partidas ---
    story.append(cabecera_pagina()); story.append(Spacer(1, 18))
    story.append(Paragraph("Desglose por partidas", t_pag)); story.append(Spacer(1, 6))
    story.append(Paragraph("Agrupadas según las partidas oficiales de Palacio. Solo lo cobrado y pagado.", peq))
    story.append(Spacer(1, 18))
    for tipo, titulo in (("Ingreso", "Ingresos"), ("Gasto", "Gastos")):
        story.append(Paragraph(titulo, t_sec)); story.append(Spacer(1, 8))
        filas = []
        if not df.empty and 'Partida' in df.columns:
            sub = df[df['Tipo'] == tipo]
            if not sub.empty:
                agrupado = liq.loc[sub.index].groupby(sub['Partida'].astype(str)).sum()
                filas = [(str(p), float(v)) for p, v in agrupado.items() if abs(float(v)) > 0.004]
                filas.sort(key=lambda x: x[0])
        datos = [[Paragraph("<b><font color='white'>Partida</font></b>", n_st),
                  Paragraph("<b><font color='white'>Importe</font></b>", der)]]
        for partida, valor in filas:
            datos.append([Paragraph(_esc(partida), n_st), Paragraph(fmt_eur(valor), der)])
        if not filas:
            datos.append([Paragraph("Sin movimientos en el ejercicio.", peq), Paragraph(fmt_eur(0), der)])
        tot = t_ing if tipo == "Ingreso" else t_gas
        datos.append([Paragraph(f"<b>Total {titulo.lower()}</b>", est('CabTot', parent=n_st, fontName='Helvetica-Bold')),
                      Paragraph(f"<b>{fmt_eur(tot)}</b>", der_b)])
        t_des = RLTable(datos, colWidths=(340, 124), repeatRows=1)
        estilo_d = [('BACKGROUND', (0,0), (-1,0), burdeos),
                    ('GRID', (0,0), (-1,-1), 0.5, linea),
                    ('LEFTPADDING', (0,0), (-1,-1), 10), ('RIGHTPADDING', (0,0), (-1,-1), 10),
                    ('TOPPADDING', (0,0), (-1,-1), 6), ('BOTTOMPADDING', (0,0), (-1,-1), 6),
                    ('LINEABOVE', (0,-1), (-1,-1), 1.4, burdeos),
                    ('VALIGN', (0,0), (-1,-1), 'MIDDLE')]
        for i in range(1, len(datos) - 1, 2):
            estilo_d.append(('BACKGROUND', (0,i), (-1,i), colors.HexColor("#F7F3F0")))
        t_des.setStyle(TableStyle(estilo_d))
        story.append(t_des); story.append(Spacer(1, 22))
    story.append(PageBreak())

    # --- Pendientes y firmas ---
    story.append(cabecera_pagina()); story.append(Spacer(1, 18))
    story.append(Paragraph("Pendientes y cierre", t_pag)); story.append(Spacer(1, 18))
    datos_p = [[Paragraph("<b>Pendiente de cobrar</b>", est('CabPen', parent=n_st, fontName='Helvetica-Bold', textColor=ambar)),
                Paragraph(f"<b>{fmt_eur(pend_cobro)}</b>", est('CabPenD', parent=der_b, textColor=ambar))],
               [Paragraph("<b>Pendiente de pagar</b>", est('CabPen2', parent=n_st, fontName='Helvetica-Bold', textColor=ambar)),
                Paragraph(f"<b>{fmt_eur(pend_pago)}</b>", est('CabPenD2', parent=der_b, textColor=ambar))]]
    t_pend = RLTable(datos_p, colWidths=(320, 144))
    t_pend.setStyle(TableStyle([('BACKGROUND', (0,0), (-1,-1), fondo_ambar),
                                ('BOX', (0,0), (-1,-1), 0.8, dorado),
                                ('LEFTPADDING', (0,0), (-1,-1), 14), ('RIGHTPADDING', (0,0), (-1,-1), 14),
                                ('TOPPADDING', (0,0), (-1,-1), 12), ('BOTTOMPADDING', (0,0), (-1,-1), 12)]))
    story.append(t_pend); story.append(Spacer(1, 24))
    story.append(Paragraph("Notas para el Cabildo", t_sec)); story.append(Spacer(1, 10))
    for nota in ("Las cifras de este informe salen del Libro Diario de Mayordomía del ejercicio "
                 f"{anio}: ingresos y gastos cuentan solo por lo cobrado y pagado, y lo que "
                 "falta de cada asiento parcial queda reflejado arriba como pendiente.",
                 "Los traspasos internos entre caja y banco no cuentan como ingreso ni como gasto.",
                 "El impreso oficial de rendición de cuentas para la Archidiócesis se presenta "
                 "aparte, en su formato oficial; este informe es el interno para los hermanos."):
        story.append(Paragraph("·&nbsp;&nbsp;" + nota, n_st)); story.append(Spacer(1, 8))
    story.append(Spacer(1, 30)); story.append(Paragraph(fecha_txt, n_st))
    story.append(Spacer(1, 64))
    firmas = RLTable([[Paragraph("___________________________<br/><b>El Mayordomo</b>",
                                 est('CabF1', parent=n_st, alignment=1)),
                       Paragraph("___________________________<br/><b>Vº Bº El Hermano Mayor</b>",
                                 est('CabF2', parent=n_st, alignment=1))]],
                     colWidths=(232, 232))
    firmas.setStyle(TableStyle([('ALIGN', (0,0), (-1,-1), 'CENTER')]))
    story.append(firmas); story.append(Spacer(1, 36))
    story.append(Paragraph("Sello de la Hermandad", est('CabSello', parent=peq, alignment=1)))
    doc.build(story, onFirstPage=marco, onLaterPages=marco)
    buf.seek(0)
    return buf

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
