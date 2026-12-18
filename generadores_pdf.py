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
    """Impreso oficial de rendición de cuentas de la Archidiócesis de Sevilla.

    Reproduce el impreso de Administración General (resumen, desglose de
    gastos, desglose de ingresos, estado financiero a 31 de diciembre y
    Anexo I), sin escudo ni marca de agua de la hermandad. Los documentos
    internos (cabildo, libro diario, recibos) no se tocan.
    Devuelve (resumen, desglose, excel, pdf_resumen, pdf_completo).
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
            story.append(Paragraph(
                "<b>Archidiócesis de Sevilla</b><br/><b>Administración General</b>",
                ParagraphStyle('PalAdmin', parent=n_st, alignment=2, fontSize=9, leading=12)))
            story.append(Spacer(1, 16))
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
        # Sin marca de agua ni escudo: es el impreso oficial de la Archidiócesis.
        doc.build(story)
        b_pdf.seek(0)
        return b_pdf.getvalue()

    return df_res3, df_det, buf_ex.getvalue(), construir_pdf_palacio(False), construir_pdf_palacio(True)
