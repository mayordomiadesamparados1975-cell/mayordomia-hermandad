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
            [Paragraph(f"<b>Nº Asiento:</b> #{row.get('id')}", n_st), Paragraph(f"<b>Fecha:</b> {row.get('Fecha')}", n_st)], 
            [Paragraph(f"<b>Tipo Operación:</b> {row.get('Tipo')}", n_st), Paragraph(f"<b>Cuenta Asignada:</b> {row.get('Cuenta')}", n_st)], 
            [Paragraph(f"<b>Partida Contable:</b> {row.get('Partida')}", n_st), Paragraph(f"<b>Forma Pago:</b> {row.get('Forma Pago')}", n_st)], 
            [Paragraph(f"<b>Proveedor / Interesado:</b> {prov_txt}", n_st), Paragraph(f"<b>Nº Factura / Ticket:</b> {fac_txt}", n_st)], 
            [Paragraph(f"<b>Concepto / Detalle:</b> {row.get('Concepto')}", n_st), Paragraph(f"<b>IMPORTE TOTAL:</b> <font color='#800020'><b>{fmt_eur(importe_positivo)}</b></font>", n_st)]
        ]
        if _falta_fila(row) > 0:
            verbo_rec = "Cobrado" if row.get('Tipo') == 'Ingreso' else "Pagado"
            t_data.append([Paragraph(f"<b>{verbo_rec}:</b> {fmt_eur(_liquidado_fila(row))}", n_st), Paragraph(f"<b>Pendiente:</b> {fmt_eur(_falta_fila(row))}", n_st)])
        t = RLTable(t_data, colWidths=(250, 250)); t.setStyle(TableStyle([('GRID', (0,0), (-1,-1), 0.5, colors.grey), ('PADDING', (0,0), (-1,-1), 8), ('VALIGN', (0,0), (-1,-1), 'MIDDLE')])); story.append(t); story.append(Spacer(1, 35))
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
                t_datos.append([Paragraph(str(f.get('Fecha'))[:16], n_st), Paragraph(str(f.get('Tipo')), n_st), Paragraph(str(f.get('Cuenta')), n_st), Paragraph(str(f.get('Partida'))[:28], n_st), Paragraph(det_completo[:70] + _nota_falta(f), n_st), Paragraph(str(f.get('Forma Pago')), n_st), Paragraph(v_str, n_st)])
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
            t_datos.append([Paragraph(str(f.get('Fecha'))[:16], n_st), Paragraph(str(f.get('Tipo')), n_st), Paragraph(str(f.get('Cuenta')), n_st), Paragraph(str(f.get('Partida'))[:28], n_st), Paragraph(det_completo[:70] + _nota_falta(f), n_st), Paragraph(str(f.get('Forma Pago')), n_st), Paragraph(v_str, n_st)])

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
                t_trasp.append([Paragraph(f"#{ft.get('id')}", n_st), Paragraph(str(ft.get('fecha'))[:16], n_st), Paragraph(str(ft.get('origen')), n_st), Paragraph(str(ft.get('destino')), n_st), Paragraph(str(ft.get('concepto'))[:65], n_st), Paragraph(f"{fmt_eur(float(ft.get('importe')))}", n_st)])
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
        t_datos.append([Paragraph(str(f.get('Fecha'))[:16], n_st), Paragraph(str(f.get('Tipo')), n_st), Paragraph(str(f.get('Cuenta')), n_st), Paragraph(str(f.get('Partida'))[:26], n_st), Paragraph(str(f.get('Concepto'))[:45] + _nota_falta(f), n_st), Paragraph(str(f.get('Forma Pago')), n_st), Paragraph(v_str, n_st)])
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
def generar_informe_arzobispado(df_global, dict_pres):
    if df_global is not None and not df_global.empty and "Partida" in df_global.columns:
        df_global = df_global.copy()
        df_global['Partida'] = df_global['Partida'].replace({
            "LH1 - Mantenimiento y Suministros": "QH9 - Otros suministros y conservación",
            "AH1 - Cultos y Función Principal": "TH2 - Actividades de evangelización: catequesis y cultos",
            "BH1 - Caridad y Obra Social": "TH3 - Actividades asistenciales sociales (Bolsa de Caridad)",
            "EH1 - Donativos y Limosnas": "EH2 - Otros donativos sin finalidad específica",
            "IH2 - Ambigú / Convivencias": "IH2 - Otros ingresos de actividades económicas",
        })
    gastos_grupos = [
        ("LH", "COMPRAS (para vender)"), ("MH", "GASTOS DE PERSONAL"), ("NH", "SUBSIDIO SACERDOTE (Estipendio)"),
        ("OH", "GASTOS FINANCIEROS"), ("PH", "IMPUESTOS Y TASAS"), ("QH", "SUMINISTROS Y CONSERVACIÓN"),
        ("RH", "SALIDA DE LA COFRADÍA"), ("SH", "GASTOS DE FUNCIONAMIENTO"), ("TH", "ACTIVIDADES PASTORALES Y ASIST"),
        ("UH", "OTROS"), ("VH", "COMUNICACIÓN DE BIENES")
    ]
    ing_ord_grupos = [
        ("AH", "POR SERVICIOS"), ("BH", "RENTAS DEL PATRIMONIO INMOB."), ("CH", "RENTAS DEL PATRIMONIO MOB."),
        ("DH", "APORTACIÓN DE LOS FIELES"), ("EH", "DONATIVOS Y LIMOSNAS"), ("IH", "ACTIVIDADES ECONOMICAS")
    ]
    ing_no_ord_grupos = [
        ("FH", "SUBVENCIONES"), ("GH", "OBRAS ASISTENCIALES"), ("HH", "OTROS INGRESOS")
    ]
    todos_codigos_2 = {c: n for c, n in (gastos_grupos + ing_ord_grupos + ing_no_ord_grupos)}
    subgrupos_data = {c: {"p": 0.0, "r": 0.0, "hijos": list()} for c in todos_codigos_2}
    filas_detalle = list()
    for tipo_op in ["Gasto", "Ingreso"]:
        for p in obtener_partidas(tipo_op):
            p_str = str(p).strip()
            partes = p_str.split(" - ", 1)
            cod_part = partes[0].strip() if len(partes) > 1 else p_str[:3].strip()
            nom_sub = partes[1].strip() if len(partes) > 1 else p_str
            cod_2 = cod_part[:2].upper()
            pres_v = float(dict_pres.get(p, 0.0))
            real_v = float(_serie_liquidado(df_global)[(df_global['Tipo'] == tipo_op) & (df_global['Partida'] == p)].sum()) if not df_global.empty else 0.0
            filas_detalle.append({"Tipo": tipo_op.upper(), "Grupo": cod_2, "Cuenta": cod_part, "Nombre": nom_sub, "Presupuesto (€)": pres_v, "Real (€)": real_v})
            if cod_2 in subgrupos_data:
                subgrupos_data[cod_2]["p"] += pres_v
                subgrupos_data[cod_2]["r"] += real_v
                if len(cod_part) > 2:
                    subgrupos_data[cod_2]["hijos"].append((cod_part, nom_sub, real_v))

    filas_resumen = list()
    for sec_nom, lista_g in [("GASTOS", gastos_grupos), ("INGRESOS ORDINARIOS", ing_ord_grupos), ("INGRESOS NO ORDINARIOS", ing_no_ord_grupos)]:
        for c2, nom2 in lista_g:
            filas_resumen.append({"Bloque": sec_nom, "Código": c2, "Concepto Oficial": nom2, "Presupuesto (€)": subgrupos_data[c2]["p"], "Real (€)": subgrupos_data[c2]["r"]})
    df_res3 = pd.DataFrame(filas_resumen)
    df_det = pd.DataFrame(filas_detalle)
    buf_ex = io.BytesIO()
    with pd.ExcelWriter(buf_ex, engine='openpyxl') as writer:
        df_res3.to_excel(writer, index=False, sheet_name='Resumen_Palacio_2_Letras')
        df_det.to_excel(writer, index=False, sheet_name='Desglose_Subcuentas')
    buf_ex.seek(0)
    df_sal = leer_tabla_turso("SELECT caja_inicio, banco_inicio FROM saldos_iniciales WHERE id = 1")
    caja_ini = float(df_sal.iloc[0]['caja_inicio']) if not df_sal.empty else 0.0
    banco_ini = float(df_sal.iloc[0]['banco_inicio']) if not df_sal.empty else 0.0
    def construir_pdf_palacio(desarrollado=False):
        b_pdf = io.BytesIO()
        doc = SimpleDocTemplate(b_pdf, pagesize=letter, rightMargin=28, leftMargin=28, topMargin=25, bottomMargin=25)
        story = list(); styles = getSampleStyleSheet(); burdeos = colors.HexColor("#800020"); gris_cab = colors.Color(0.82, 0.84, 0.86, alpha=0.38); gris_suave = colors.Color(0.95, 0.96, 0.97, alpha=0.30)
        n_st = ParagraphStyle('N', parent=styles['Normal'], fontSize=7.6, leading=9.5)
        n_der = ParagraphStyle('ND', parent=styles['Normal'], fontSize=7.6, leading=9.5, alignment=2)
        n_cen = ParagraphStyle('NC', parent=styles['Normal'], fontSize=7.6, leading=9.5, alignment=1)
        df_leg = leer_tabla_turso("SELECT clave, valor FROM config_sistema WHERE clave LIKE 'leg_%'")
        d_leg = dict(zip(df_leg['clave'], df_leg['valor'])) if not df_leg.empty else {}
        v_cif = d_leg.get("leg_cif", "________________")
        v_loc = d_leg.get("leg_loc", "Sevilla")
        v_par = d_leg.get("leg_par", "__________________________")
        v_reg = d_leg.get("leg_reg", "____________")
        v_ley = d_leg.get("leg_ley", "NO")
        marca_si = "<b>[ X ]</b>" if v_ley == "SI" else "[   ]"
        marca_no = "<b>[ X ]</b>" if v_ley != "SI" else "[   ]"
        esc_cell = RLImage("escudo.png", width=52, height=52) if os.path.exists("escudo.png") else ""
        ficha_izq = Paragraph(
            f"<b>HERMANDAD:</b> NUESTRA SEÑORA DE LOS DESAMPARADOS<br/>"
            f"<b>CIF:</b> {v_cif} &nbsp;&nbsp;&nbsp; <b>Localidad:</b> {v_loc}<br/>"
            f"<b>Parroquia:</b> {v_par}<br/>"
            f"<b>Inscripción Registro Entidad Religiosa nº:</b> {v_reg}<br/>"
            f"Acogida a Ley 49/2002 entidades sin ánimo de lucro e incentivos fiscales al mecenazgo: &nbsp; SI {marca_si} &nbsp;&nbsp; NO {marca_no}",
            ParagraphStyle('Leg', parent=styles['Normal'], fontSize=8, leading=11.5)
        )
        cab_der = Paragraph("<b>Archidiócesis de Sevilla</b><br/><font size='7.5' color='#4B5563'>Administración General<br/>Protectorado Canónico</font>", ParagraphStyle('Arz', alignment=1, fontSize=9.5, textColor=burdeos, leading=11))
        t_cab = RLTable([[ficha_izq, esc_cell, cab_der]], colWidths=(365, 65, 120))
        t_cab.setStyle(TableStyle([('VALIGN', (0,0), (-1,-1), 'TOP'), ('ALIGN', (1,0), (2,0), 'CENTER')]))
        story.append(t_cab); story.append(Spacer(1, 10))
        tot_gas = sum(subgrupos_data[c]["r"] for c, _ in gastos_grupos)
        tot_ing_ord = sum(subgrupos_data[c]["r"] for c, _ in ing_ord_grupos)
        tot_ing_no = sum(subgrupos_data[c]["r"] for c, _ in ing_no_ord_grupos)
        tot_ing_gen = tot_ing_ord + tot_ing_no
        if not desarrollado:
            story.append(Paragraph(f"<b>RESUMEN DE CUENTAS EJERCICIO {date.today().year}</b>", ParagraphStyle('TitR', alignment=1, fontSize=11, textColor=burdeos)))
            story.append(Spacer(1, 8))
            t_g = [[Paragraph("<b>GASTOS</b>", n_cen), "", ""]]
            for c, n in gastos_grupos:
                t_g.append([Paragraph(f"<b>{c}</b>", n_cen), Paragraph(n, n_st), Paragraph(f"{fmt_eur(subgrupos_data[c]['r'])}", n_der)])
            t_g.append(["", Paragraph("<b>TOTAL GASTOS</b>", n_der), Paragraph(f"<b>{fmt_eur(tot_gas)}</b>", n_der)])
            tbl_g = RLTable(t_g, colWidths=(26, 178, 64))
            tbl_g.setStyle(TableStyle([('SPAN', (0,0), (-1,0)), ('BACKGROUND', (0,0), (-1,0), gris_cab), ('GRID', (0,0), (-1,-2), 0.5, colors.black), ('GRID', (2,-1), (2,-1), 0.8, colors.black), ('PADDING', (0,0), (-1,-1), 3.8), ('VALIGN', (0,0), (-1,-1), 'MIDDLE')]))
            t_io = [[Paragraph("<b>INGRESOS ORDINARIOS</b>", n_cen), "", ""]]
            for c, n in ing_ord_grupos:
                t_io.append([Paragraph(f"<b>{c}</b>", n_cen), Paragraph(n, n_st), Paragraph(f"{fmt_eur(subgrupos_data[c]['r'])}", n_der)])
            t_io.append(["", Paragraph("<b>TOTAL INGRESOS ORDINARIOS</b>", n_der), Paragraph(f"<b>{fmt_eur(tot_ing_ord)}</b>", n_der)])
            tbl_io = RLTable(t_io, colWidths=(26, 178, 64))
            tbl_io.setStyle(TableStyle([('SPAN', (0,0), (-1,0)), ('BACKGROUND', (0,0), (-1,0), gris_cab), ('GRID', (0,0), (-1,-2), 0.5, colors.black), ('GRID', (2,-1), (2,-1), 0.8, colors.black), ('PADDING', (0,0), (-1,-1), 3.8), ('VALIGN', (0,0), (-1,-1), 'MIDDLE')]))
            t_ino = [[Paragraph("<b>INGRESOS NO ORDINARIOS</b>", n_cen), "", ""]]
            for c, n in ing_no_ord_grupos:
                t_ino.append([Paragraph(f"<b>{c}</b>", n_cen), Paragraph(n, n_st), Paragraph(f"{fmt_eur(subgrupos_data[c]['r'])}", n_der)])
            t_ino.append(["", Paragraph("<b>TOTAL INGRESOS NO ORDINARIOS</b>", n_der), Paragraph(f"<b>{fmt_eur(tot_ing_no)}</b>", n_der)])
            tbl_ino = RLTable(t_ino, colWidths=(26, 178, 64))
            tbl_ino.setStyle(TableStyle([('SPAN', (0,0), (-1,0)), ('BACKGROUND', (0,0), (-1,0), gris_cab), ('GRID', (0,0), (-1,-2), 0.5, colors.black), ('GRID', (2,-1), (2,-1), 0.8, colors.black), ('PADDING', (0,0), (-1,-1), 3.8), ('VALIGN', (0,0), (-1,-1), 'MIDDLE')]))
            col_der_stack = RLTable([[tbl_io], [Spacer(1, 14)], [tbl_ino]], colWidths=(268,))
            col_der_stack.setStyle(TableStyle([('LEFTPADDING', (0,0), (-1,-1), 0), ('RIGHTPADDING', (0,0), (-1,-1), 0), ('TOPPADDING', (0,0), (-1,-1), 0), ('BOTTOMPADDING', (0,0), (-1,-1), 0)]))
            t_paralelo = RLTable([[tbl_g, "", col_der_stack]], colWidths=(268, 14, 268))
            t_paralelo.setStyle(TableStyle([('VALIGN', (0,0), (-1,-1), 'TOP'), ('LEFTPADDING', (0,0), (-1,-1), 0), ('RIGHTPADDING', (0,0), (-1,-1), 0)]))
            story.append(t_paralelo); story.append(Spacer(1, 16))
            t_cuadre = [
                [Paragraph("<b>Resultado del Ejercicio anterior</b>", n_st), Paragraph(f"<b>{fmt_eur((caja_ini + banco_ini))}</b>", n_der)],
                [Paragraph("<b>Total de ingresos</b> (ordinarios + no ordinarios)", n_st), Paragraph(f"<b>{fmt_eur(tot_ing_gen)}</b>", n_der)],
                [Paragraph("<b>Total de gastos</b>", n_st), Paragraph(f"<b>{fmt_eur(tot_gas)}</b>", n_der)],
                [Paragraph("<b>Resultado</b> (resultado ejercicio anterior + total ingresos - total gastos)", n_st), Paragraph(f"<b>{fmt_eur((caja_ini + banco_ini + tot_ing_gen - tot_gas))}</b>", n_der)]
            ]
            tc_tbl = RLTable(t_cuadre, colWidths=(460, 90))
            tc_tbl.setStyle(TableStyle([('BOX', (0,0), (-1,-1), 1.2, colors.black), ('GRID', (1,0), (1,-1), 0.6, colors.black), ('BACKGROUND', (0,3), (-1,3), gris_suave), ('PADDING', (0,0), (-1,-1), 5)]))
            story.append(tc_tbl)
        else:
            t_dg = [[Paragraph("<b>GASTOS</b>", n_cen), "", Paragraph("<b>Importe</b>", n_cen)]]
            est_dg = list(); r_i = 1
            for c2, nom2 in gastos_grupos:
                t_dg.append([Paragraph(f"<b>{c2} - {nom2}</b>", n_st), "", Paragraph(f"<b>{fmt_eur(subgrupos_data[c2]['r'])}</b>", n_der)])
                est_dg.append(('SPAN', (0, r_i), (1, r_i))); est_dg.append(('BACKGROUND', (0, r_i), (-1, r_i), gris_suave)); r_i += 1
                for hc, hn, hv in subgrupos_data[c2]["hijos"]:
                    t_dg.append([Paragraph(f"<b>{hc}</b>", n_cen), Paragraph(hn, n_st), Paragraph(f"{fmt_eur(hv)}", n_der)]); r_i += 1
            t_dg.append(["", Paragraph("<b>TOTAL GASTOS</b>", n_der), Paragraph(f"<b>{fmt_eur(tot_gas)}</b>", n_der)])
            est_dg.append(('BACKGROUND', (1, r_i), (-1, r_i), gris_cab))
            tdg_tbl = RLTable(t_dg, colWidths=(42, 428, 80))
            tdg_tbl.setStyle(TableStyle([('SPAN', (0,0), (1,0)), ('BACKGROUND', (0,0), (-1,0), gris_cab), ('GRID', (0,0), (-1,-1), 0.4, colors.black), ('PADDING', (0,0), (-1,-1), 2.6)] + est_dg))
            story.append(tdg_tbl)
            story.append(PageBreak())
            t_di = [[Paragraph("<b>INGRESOS</b>", n_cen), "", Paragraph("<b>Importe</b>", n_cen)]]
            est_di = list(); r_i = 1
            for titulo_sub, lista_sub, tot_sub in [("ORDINARIOS", ing_ord_grupos, tot_ing_ord), ("NO ORDINARIOS", ing_no_ord_grupos, tot_ing_no)]:
                for c2, nom2 in lista_sub:
                    t_di.append([Paragraph(f"<b>{c2} - {nom2}</b>", n_st), "", Paragraph(f"<b>{fmt_eur(subgrupos_data[c2]['r'])}</b>", n_der)])
                    est_di.append(('SPAN', (0, r_i), (1, r_i))); est_di.append(('BACKGROUND', (0, r_i), (-1, r_i), gris_suave)); r_i += 1
                    for hc, hn, hv in subgrupos_data[c2]["hijos"]:
                        t_di.append([Paragraph(f"<b>{hc}</b>", n_cen), Paragraph(hn, n_st), Paragraph(f"{fmt_eur(hv)}", n_der)]); r_i += 1
                t_di.append(["", Paragraph(f"<b>TOTAL INGRESOS {titulo_sub}</b>", n_der), Paragraph(f"<b>{fmt_eur(tot_sub)}</b>", n_der)])
                est_di.append(('BACKGROUND', (1, r_i), (-1, r_i), gris_cab)); r_i += 1
            t_di.append(["", Paragraph("<b>TOTAL INGRESOS (ORDINARIOS + NO ORDINARIOS)</b>", n_der), Paragraph(f"<b>{fmt_eur(tot_ing_gen)}</b>", n_der)])
            est_di.append(('BACKGROUND', (1, r_i), (-1, r_i), gris_cab))
            tdi_tbl = RLTable(t_di, colWidths=(42, 428, 80))
            tdi_tbl.setStyle(TableStyle([('SPAN', (0,0), (1,0)), ('BACKGROUND', (0,0), (-1,0), gris_cab), ('GRID', (0,0), (-1,-1), 0.4, colors.black), ('PADDING', (0,0), (-1,-1), 2.6)] + est_di))
            story.append(tdi_tbl); story.append(Spacer(1, 14))
            t_cuadre2 = [
                [Paragraph("<b>Resultado del Ejercicio anterior</b>", n_st), Paragraph(f"<b>{fmt_eur((caja_ini + banco_ini))}</b>", n_der)],
                [Paragraph("<b>Total de ingresos</b> (ordinarios + no ordinarios)", n_st), Paragraph(f"<b>{fmt_eur(tot_ing_gen)}</b>", n_der)],
                [Paragraph("<b>Total de gastos</b>", n_st), Paragraph(f"<b>{fmt_eur(tot_gas)}</b>", n_der)],
                [Paragraph("<b>Resultado</b> (resultado ejercicio anterior + total ingresos - total gastos)", n_st), Paragraph(f"<b>{fmt_eur((caja_ini + banco_ini + tot_ing_gen - tot_gas))}</b>", n_der)]
            ]
            tc_tbl2 = RLTable(t_cuadre2, colWidths=(460, 90))
            tc_tbl2.setStyle(TableStyle([('BOX', (0,0), (-1,-1), 1.2, colors.black), ('GRID', (1,0), (1,-1), 0.6, colors.black), ('BACKGROUND', (0,3), (-1,3), gris_suave), ('PADDING', (0,0), (-1,-1), 5)]))
            story.append(tc_tbl2)

        story.append(Spacer(1, 18))
        tf = RLTable([[Paragraph("<b>___________________________</b><br/>Vº Bº El Hermano Mayor", ParagraphStyle('F1', alignment=1, fontSize=8.5)), Paragraph("<b>___________________________</b><br/>El Mayordomo", ParagraphStyle('F2', alignment=1, fontSize=8.5)), Paragraph("<b>___________________________</b><br/>El Secretario", ParagraphStyle('F3', alignment=1, fontSize=8.5))]], colWidths=(183, 183, 183))
        tf.setStyle(TableStyle([('ALIGN', (0,0), (-1,-1), 'CENTER')]))
        story.append(tf)
        doc.build(story, onFirstPage=marca_agua_vertical, onLaterPages=marca_agua_vertical)
        b_pdf.seek(0)
        return b_pdf.getvalue()

    return df_res3, df_det, buf_ex.getvalue(), construir_pdf_palacio(False), construir_pdf_palacio(True)