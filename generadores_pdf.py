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
from reportlab.lib.pagesizes import letter, landscape, A4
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

# --- Acabado profesional comun de los PDF internos -----------------------
# Fondo blanco verdadero para imprimir en folio blanco normal, escudo
# monocolor burdeos solido, marco burdeos/dorado, cabecera y pie con
# pagina/total, titulos en serif con rombo dorado, tablas limpias sin
# rejilla pesada y totales en barra burdeos. Es el mismo acabado del
# informe anual y del presupuestario global de cabildo. El impreso
# oficial de Palacio NO usa esto: sigue el formato de la Archidiocesis.
_BURDEOS = colors.HexColor("#800020")
_BURDEOS_OSC = colors.HexColor("#5C0017")
_DORADO = colors.HexColor("#C9A227")
_GRIS_PDF = colors.HexColor("#6B5D54")
_VERDE_PDF = colors.HexColor("#1B6B3A")
_LINEA_PDF = colors.HexColor("#E3D5CC")
_FONDO_GRUPO = colors.HexColor("#F3E6E9")
_FONDO_ALT = colors.HexColor("#F7F3F0")

def _escudo_burdeos_reader():
    try:
        import base64 as _b64e
        from reportlab.lib.utils import ImageReader
        return ImageReader(io.BytesIO(_b64e.b64decode(_ESCUDO_BURDEOS_B64)))
    except Exception:
        return None

def _marco_profesional(canvas, doc):
    """Marco, cabecera y pie en cada pagina (vertical u horizontal)."""
    canvas.saveState()
    w, h = canvas._pagesize
    canvas.setFillColor(colors.white); canvas.rect(0, 0, w, h, stroke=0, fill=1)
    canvas.setStrokeColor(_BURDEOS); canvas.setLineWidth(1.6)
    canvas.rect(24, 24, w - 48, h - 48, stroke=1, fill=0)
    canvas.setStrokeColor(_DORADO); canvas.setLineWidth(0.7)
    canvas.rect(29, 29, w - 58, h - 58, stroke=1, fill=0)
    _esc = _escudo_burdeos_reader()
    if _esc is not None:
        canvas.drawImage(_esc, 48, h - 92, width=46, height=46,
                         preserveAspectRatio=True, mask='auto')
    canvas.setFillColor(_BURDEOS); canvas.setFont("Helvetica-Bold", 12.5)
    canvas.drawString(106, h - 62, "HERMANDAD DE NUESTRA SEÑORA")
    canvas.drawString(106, h - 78, "DE LOS DESAMPARADOS")
    canvas.setFillColor(_GRIS_PDF); canvas.setFont("Times-Roman", 11)
    canvas.drawRightString(w - 48, h - 70, "Parque Alcosa · Sevilla")
    canvas.setStrokeColor(_DORADO); canvas.setLineWidth(1)
    canvas.line(48, h - 100, w - 48, h - 100)
    canvas.setStrokeColor(_LINEA_PDF); canvas.setLineWidth(0.7)
    canvas.line(48, 52, w - 48, 52)
    canvas.setFont("Helvetica", 8); canvas.setFillColor(_GRIS_PDF)
    canvas.drawString(48, 40, "Hermandad de Nuestra Señora de los Desamparados · Área de Mayordomía")
    canvas.restoreState()

from reportlab.pdfgen import canvas as _pdfcanvas_prof
class _CanvasNumerado(_pdfcanvas_prof.Canvas):
    """Anade «pagina / total» en el pie, en vertical u horizontal."""
    def __init__(self, *a, **kw):
        super().__init__(*a, **kw); self._guardadas = []
    def showPage(self):
        self._guardadas.append(dict(self.__dict__)); self._startPage()
    def save(self):
        total = len(self._guardadas)
        for estado in self._guardadas:
            self.__dict__.update(estado)
            self.setFont("Helvetica", 8); self.setFillColor(_GRIS_PDF)
            self.drawRightString(self._pagesize[0] - 48, 40,
                                 f"{self._pageNumber} / {total}")
            super().showPage()
        super().save()

def _estilos_prof(prefijo):
    styles = getSampleStyleSheet()
    def est(nombre, **kw):
        base = kw.pop('parent', styles['Normal'])
        return ParagraphStyle(prefijo + nombre, parent=base, **kw)
    e = {}
    e['titulo'] = est('Tit', fontName='Times-Bold', fontSize=22, leading=26, textColor=_BURDEOS)
    e['seccion'] = est('Sec', fontName='Times-Bold', fontSize=17, leading=20, textColor=_BURDEOS)
    e['normal'] = est('N', fontName='Helvetica', fontSize=8.4, leading=10.5,
                      textColor=colors.HexColor("#2B2B2B"))
    e['peq'] = est('Peq', fontName='Helvetica', fontSize=9, leading=12, textColor=_GRIS_PDF)
    e['der'] = est('Der', parent=e['normal'], alignment=2)
    e['der_b'] = est('DerB', parent=e['der'], fontName='Helvetica-Bold')
    e['cab'] = est('Cab', fontName='Helvetica-Bold', fontSize=7.8, leading=10, textColor=_GRIS_PDF)
    e['cab_d'] = est('CabD', parent=e['cab'], alignment=2)
    e['est'] = est
    return e

def _rombo_dorado(ancho=324):
    from reportlab.graphics.shapes import Drawing, Polygon, Line
    mitad = ancho / 2
    d = Drawing(ancho, 16); d.hAlign = 'CENTER'
    d.add(Line(0, 8, mitad - 16, 8, strokeColor=_DORADO, strokeWidth=1))
    d.add(Line(mitad + 16, 8, ancho, 8, strokeColor=_DORADO, strokeWidth=1))
    d.add(Polygon([mitad, 15, mitad + 7, 8, mitad, 1, mitad - 7, 8],
                  fillColor=_DORADO, strokeColor=_DORADO))
    return d

def _cabecera_doc(story, e, titulo, subtitulo, ancho_rombo=324):
    story.append(Paragraph(titulo, e['titulo']))
    story.append(Spacer(1, 6))
    story.append(Paragraph(subtitulo, e['peq']))
    story.append(Spacer(1, 12))
    story.append(_rombo_dorado(ancho_rombo)); story.append(Spacer(1, 14))

def _tarjetas_resumen(e, tarjetas, ancho_total):
    """tarjetas: lista de (etiqueta, valor_txt, nota, color, destacada)."""
    est = e['est']; n = len(tarjetas); hueco = 10
    ancho = (ancho_total - hueco * (n - 1)) / n
    celdas, anchos = [], []
    for i, (etiqueta, valor, nota, color, destacada) in enumerate(tarjetas):
        if i:
            celdas.append(''); anchos.append(hueco)
        c_et = colors.HexColor("#F3D9A4") if destacada else _GRIS_PDF
        c_val = colors.white if destacada else color
        c_nota = colors.white if destacada else _GRIS_PDF
        celdas.append([
            Paragraph(f"<b>{etiqueta}</b>", est(f'TEt{i}', fontName='Helvetica-Bold',
                                               fontSize=8.5, textColor=c_et)),
            Paragraph(f"<b>{valor}</b>", est(f'TVal{i}', fontName='Times-Bold',
                                            fontSize=17, leading=20, textColor=c_val)),
            Paragraph(nota, est(f'TNota{i}', parent=e['peq'], fontSize=8, leading=10,
                                textColor=c_nota))])
        anchos.append(ancho)
    t = RLTable([celdas], colWidths=tuple(anchos))
    estilo = [('ROUNDEDCORNERS', [7, 7, 7, 7]),
              ('LEFTPADDING', (0,0), (-1,-1), 12), ('RIGHTPADDING', (0,0), (-1,-1), 10),
              ('TOPPADDING', (0,0), (-1,-1), 10), ('BOTTOMPADDING', (0,0), (-1,-1), 11),
              ('VALIGN', (0,0), (-1,-1), 'MIDDLE')]
    for i, (_et, _v, _no, _c, destacada) in enumerate(tarjetas):
        col = i * 2
        if destacada:
            estilo += [('BACKGROUND', (col,0), (col,0), _BURDEOS_OSC),
                       ('BOX', (col,0), (col,0), 1, _DORADO)]
        else:
            estilo.append(('BOX', (col,0), (col,0), 0.8, _LINEA_PDF))
    t.setStyle(TableStyle(estilo))
    return t

def _tabla_limpia(datos, col_widths, filas_total=(), filas_grupo=(),
                  repeat_header=True, spans=()):
    """Tabla sin rejilla: cabecera con linea dorada, filas alternas,
    grupos sobre fondo suave y totales en barra burdeos."""
    estilo = [('LEFTPADDING', (0,0), (-1,-1), 8), ('RIGHTPADDING', (0,0), (-1,-1), 8),
              ('TOPPADDING', (0,0), (-1,-1), 3.4), ('BOTTOMPADDING', (0,0), (-1,-1), 3.4),
              ('LINEBELOW', (0,0), (-1,0), 1, _DORADO),
              ('ROUNDEDCORNERS', [6, 6, 6, 6]),
              ('VALIGN', (0,0), (-1,-1), 'MIDDLE')]
    for i in range(1, len(datos)):
        if i in filas_total or i in filas_grupo:
            continue
        if i % 2 == 1:
            estilo.append(('BACKGROUND', (0,i), (-1,i), _FONDO_ALT))
    for i in filas_grupo:
        estilo.append(('BACKGROUND', (0,i), (-1,i), _FONDO_GRUPO))
    for i in filas_total:
        estilo.append(('BACKGROUND', (0,i), (-1,i), _BURDEOS_OSC))
    for _span in spans:
        estilo.append(('SPAN',) + tuple(_span))
    t = RLTable(datos, colWidths=col_widths, repeatRows=1 if repeat_header else 0)
    t.setStyle(TableStyle(estilo))
    return t

def _firmas_prof(e, cargos, ancho_total):
    est = e['est']; n = len(cargos); hueco = 22
    ancho = (ancho_total - hueco * (n - 1)) / n
    celdas, anchos, estilo = [], [], [
        ('LEFTPADDING', (0,0), (-1,-1), 0), ('RIGHTPADDING', (0,0), (-1,-1), 0),
        ('TOPPADDING', (0,0), (-1,-1), 8), ('VALIGN', (0,0), (-1,-1), 'TOP')]
    for i, cargo in enumerate(cargos):
        if i:
            celdas.append(''); anchos.append(hueco)
        celdas.append([Paragraph(cargo, est(f'Firma{i}', fontName='Helvetica-Bold',
                                            fontSize=10.5, leading=14, textColor=_BURDEOS)),
                       Paragraph("Firma y sello", e['peq'])])
        anchos.append(ancho)
        estilo.append(('LINEABOVE', (i * 2, 0), (i * 2, 0), 1, _BURDEOS))
    t = RLTable([celdas], colWidths=tuple(anchos))
    t.setStyle(TableStyle(estilo))
    return t

def _doc_prof(buf, pagesize, titulo):
    return SimpleDocTemplate(buf, pagesize=pagesize, rightMargin=48, leftMargin=48,
                             topMargin=110, bottomMargin=58, title=titulo,
                             author="Hermandad de Nuestra Señora de los Desamparados")

def marca_agua_vertical(canvas, doc):
    if os.path.exists("escudo.png"):
        canvas.saveState(); canvas.setFillAlpha(0.08); canvas.setStrokeAlpha(0.08)
        canvas.drawImage("escudo.png", 156, 246, width=300, height=300, mask='auto'); canvas.restoreState()

def marca_agua_horizontal(canvas, doc):
    if os.path.exists("escudo.png"):
        canvas.saveState(); canvas.setFillAlpha(0.08); canvas.setStrokeAlpha(0.08)
        canvas.drawImage("escudo.png", 266, 176, width=260, height=260, mask='auto'); canvas.restoreState()

def _marco_recibo_medio_folio(canvas, doc):
    """Un A4 blanco con dos ejemplares en medio folio y linea de corte.

    Cada mitad lleva su marco burdeos/dorado, cabecera con el escudo
    burdeos solido y pie «Area de Mayordomia», como el ejemplo aprobado
    por Pablo el 26/12/2026. Fondo blanco verdadero: al imprimir en
    folio blanco normal solo gasta tinta en escudo, marcos y letras.
    """
    canvas.saveState()
    w, h = A4
    canvas.setFillColor(colors.white); canvas.rect(0, 0, w, h, stroke=0, fill=1)
    mitad = h / 2
    # Linea de corte en el centro, con su rotulo.
    canvas.setStrokeColor(_GRIS_PDF); canvas.setLineWidth(0.7)
    canvas.setDash(7, 5)
    canvas.line(10, mitad, w - 10, mitad)
    canvas.setDash()
    _rotulo = "línea de corte"
    canvas.setFont("Helvetica", 8)
    _ancho_rot = canvas.stringWidth(_rotulo, "Helvetica", 8) + 34
    canvas.setFillColor(colors.white)
    canvas.rect((w - _ancho_rot) / 2, mitad - 6, _ancho_rot, 12, stroke=0, fill=1)
    canvas.setFillColor(_GRIS_PDF)
    # Tijeras dibujadas a mano (la fuente estandar no trae el simbolo).
    _cx = (w - _ancho_rot) / 2 + 12
    canvas.setStrokeColor(_GRIS_PDF); canvas.setLineWidth(0.8)
    canvas.circle(_cx - 3, mitad + 3, 2.4, stroke=1, fill=0)
    canvas.circle(_cx - 3, mitad - 3, 2.4, stroke=1, fill=0)
    canvas.line(_cx - 1, mitad + 2, _cx + 9, mitad - 4)
    canvas.line(_cx - 1, mitad - 2, _cx + 9, mitad + 4)
    canvas.drawString(_cx + 14, mitad - 2.8, _rotulo)
    _esc = _escudo_burdeos_reader()
    for _base in (mitad + 12, 12):
        _tope = _base + mitad - 24
        canvas.setStrokeColor(_BURDEOS); canvas.setLineWidth(1.6)
        canvas.rect(18, _base, w - 36, mitad - 24, stroke=1, fill=0)
        canvas.setStrokeColor(_DORADO); canvas.setLineWidth(0.7)
        canvas.rect(23, _base + 5, w - 46, mitad - 34, stroke=1, fill=0)
        if _esc is not None:
            canvas.drawImage(_esc, 42, _tope - 46, width=38, height=38,
                             preserveAspectRatio=True, mask='auto')
        canvas.setFillColor(_BURDEOS); canvas.setFont("Helvetica-Bold", 11.5)
        canvas.drawString(92, _tope - 22, "HERMANDAD DE NUESTRA SEÑORA")
        canvas.drawString(92, _tope - 37, "DE LOS DESAMPARADOS")
        canvas.setFillColor(_GRIS_PDF); canvas.setFont("Times-Roman", 10.5)
        canvas.drawRightString(w - 42, _tope - 30, "Parque Alcosa · Sevilla")
        canvas.setStrokeColor(_DORADO); canvas.setLineWidth(1)
        canvas.line(42, _tope - 54, w - 42, _tope - 54)
        canvas.setFont("Helvetica", 7.5); canvas.setFillColor(_GRIS_PDF)
        canvas.drawRightString(w - 42, _base + 10, "Área de Mayordomía")
    canvas.restoreState()

def generar_pdf_recibo(row, formato_profesional=True, medio_folio=True,
                       beneficiario_simplificado=True):
    """Recibo/justificante de un asiento en medio folio, aprobado por
    Pablo el 26/12/2026: un solo A4 blanco con los dos ejemplares
    (beneficiario/donante arriba, hermandad abajo) y linea de corte.
    El ejemplar de arriba es simplificado, sin datos internos (sin
    partida, cuenta, asiento, observaciones ni pendiente); el de
    abajo va completo para mayordomia, como aprobo Pablo el
    26/12/2026 tras ver la maqueta del recibo del beneficiario.
    Mismo formato moderno y serio: escudo burdeos, titulo serif con
    rombo dorado, importe en burdeos y cantidad en letras en negrita
    burdeos dentro de una franja de fondo blanco verdadero con borde
    dorado y barra burdeos, para no gastar tinta de fondo al imprimir.
    Ingreso: justificante de recaudacion, firma del Mayordomo. Gasto:
    orden de pago, Paguese/Recibi. Si falta parte, salen lo
    pagado/cobrado y lo pendiente."""
    from reportlab.platypus import (BaseDocTemplate, PageTemplate, Frame,
                                    FrameBreak)
    row = {k: (_esc(v) if isinstance(v, str) else v) for k, v in dict(row).items()}
    buf = io.BytesIO()
    doc = BaseDocTemplate(buf, pagesize=A4, rightMargin=42, leftMargin=42,
                          topMargin=12, bottomMargin=12,
                          title="Recibo - Hermandad de Nuestra Señora de los Desamparados",
                          author="Hermandad de Nuestra Señora de los Desamparados")
    _mitad = A4[1] / 2
    _ancho = A4[0] - 84
    # Marco de contenido de cada mitad: bajo la cabecera (54) y sobre
    # el pie de la mitad.
    _alto_marco = _mitad - 24 - 54 - 16
    doc.addPageTemplates([PageTemplate(id='medio_folio', frames=[
        Frame(42, _mitad + 12 + 16, _ancho, _alto_marco,
              leftPadding=0, rightPadding=0, topPadding=0, bottomPadding=0),
        Frame(42, 12 + 16, _ancho, _alto_marco,
              leftPadding=0, rightPadding=0, topPadding=0, bottomPadding=0),
    ], onPage=_marco_recibo_medio_folio)])
    e = _estilos_prof('Rec'); est = e['est']
    es_ingreso = row.get('Tipo') == 'Ingreso'
    titulo = "Justificante de recaudación" if es_ingreso else "Orden de pago"
    try:
        importe_positivo = abs(float(row.get('Importe (€)', 0.0) or 0.0))
    except Exception:
        importe_positivo = 0.0
    prov_txt = str(row.get('Proveedor', '') or '').strip() or "No especificado"
    fac_txt = str(row.get('Nº Factura', '') or '').strip() or "S/N"
    filas = [("Nº de asiento", f"#{row.get('id')}"),
             ("Fecha", _fecha_es(row.get('Fecha'))),
             ("Tipo de operación", row.get('Tipo')),
             ("Cuenta asignada", row.get('Cuenta')),
             ("Partida contable", row.get('Partida')),
             ("Forma de pago", row.get('Forma Pago')),
             ("Proveedor / interesado", prov_txt),
             ("Nº factura / ticket", fac_txt),
             ("Concepto / detalle", row.get('Concepto'))]
    if _falta_fila(row) > 0:
        verbo_rec = "Cobrado" if es_ingreso else "Pagado"
        filas.append((verbo_rec, fmt_eur(_liquidado_fila(row))))
        filas.append(("Pendiente", fmt_eur(_falta_fila(row))))
    _obs_txt = str(row.get('Observaciones', '') or '').strip()
    if _obs_txt:
        filas.append(("Observaciones", _obs_txt))
    # Si algun texto es largo, se compacta un punto para que cada
    # ejemplar siga cabiendo en su medio folio sin saltar de pagina.
    _largo = max(len(str(v or '')) for _et, v in filas)
    _compacto = _largo > 70 or len(filas) > 11
    _f_dato = 7.6 if _compacto else 8.2
    _lead = 9.2 if _compacto else 10.2
    _pad = 1.0 if _compacto else 1.1
    _letras = importe_en_letras(importe_positivo).capitalize()
    _liquidado = _liquidado_fila(row)
    _importe_simple = _liquidado if _liquidado > 0 else importe_positivo
    _letras_simple = importe_en_letras(_importe_simple).capitalize()
    _filas_simple = [
        ("Donante" if es_ingreso else "Beneficiario", prov_txt),
        ("Concepto", row.get('Concepto')),
        ("Forma de entrega" if es_ingreso else "Forma de pago",
         row.get('Forma Pago')),
        ("Fecha", _fecha_es(row.get('Fecha')))]

    def _ejemplar(ejemplar, simplificado=False):
        story = []
        _tit = ("Justificante de donativo" if es_ingreso else "Recibo") \
            if simplificado else titulo
        story.append(Paragraph(_tit, est(
            'RecTit', fontName='Times-Bold', fontSize=19, leading=22,
            textColor=_BURDEOS)))
        story.append(Spacer(1, 2))
        story.append(Paragraph(
            f"{ejemplar} · {_fecha_es(row.get('Fecha'))}" if simplificado else
            f"{ejemplar} · Asiento nº {row.get('id')} · "
            f"{_fecha_es(row.get('Fecha'))}",
            est('RecSub', fontName='Helvetica', fontSize=8, leading=10,
                textColor=_GRIS_PDF)))
        story.append(Spacer(1, 2))
        story.append(_rombo_dorado(300)); story.append(Spacer(1, 3))
        if simplificado:
            _intro = ("La Hermandad de Nuestra Señora de los Desamparados "
                      "ha recibido, en concepto de donativo, la cantidad de:"
                      if es_ingreso else
                      "He recibido de la Hermandad de Nuestra Señora de "
                      "los Desamparados la cantidad de:")
            story.append(Paragraph(_intro, est(
                'RecIntro', fontName='Times-Roman', fontSize=11.5,
                leading=14, textColor=colors.HexColor("#2B2B2B"))))
            story.append(Spacer(1, 4))
        _izq = RLTable([
            [Paragraph("<b>" + (("CANTIDAD ENTREGADA" if es_ingreso else
                                  "CANTIDAD RECIBIDA") if simplificado
                                 else "IMPORTE TOTAL") + "</b>", est(
                'RecImpEt', fontName='Helvetica-Bold', fontSize=8.5,
                leading=10, textColor=_GRIS_PDF))],
            [Paragraph(fmt_eur(_importe_simple if simplificado else importe_positivo), est(
                'RecImpVal', fontName='Times-Bold', fontSize=22,
                leading=26, textColor=_BURDEOS))],
        ], colWidths=(196,))
        _izq.setStyle(TableStyle([
            ('LEFTPADDING', (0,0), (-1,-1), 0), ('RIGHTPADDING', (0,0), (-1,-1), 0),
            ('TOPPADDING', (0,0), (-1,-1), 1), ('BOTTOMPADDING', (0,0), (-1,-1), 1)]))
        # Cantidad en letras: franja de fondo blanco verdadero, borde
        # dorado, barra burdeos a la izquierda y letras en negrita
        # burdeos bien grandes, como pidio Pablo para no gastar tinta.
        _franja = RLTable([
            [Paragraph("C A N T I D A D&nbsp;&nbsp;E N&nbsp;&nbsp;L E T R A S",
                       est('RecLetEt', fontName='Helvetica-Bold', fontSize=7.5,
                           leading=9, textColor=_DORADO))],
            [Paragraph(f"<b>{_esc(_letras_simple if simplificado else _letras)}</b>", est(
                'RecLetVal', fontName='Helvetica-Bold', fontSize=10.5,
                leading=13.5, textColor=_BURDEOS))],
        ], colWidths=(262,))
        _franja.setStyle(TableStyle([
            ('BACKGROUND', (0,0), (-1,-1), colors.white),
            ('BOX', (0,0), (-1,-1), 0.9, _DORADO),
            ('LINEBEFORE', (0,0), (0,-1), 5, _BURDEOS),
            ('ROUNDEDCORNERS', [7, 7, 7, 7]),
            ('LEFTPADDING', (0,0), (-1,-1), 12), ('RIGHTPADDING', (0,0), (-1,-1), 10),
            ('TOPPADDING', (0,0), (0,0), 6), ('BOTTOMPADDING', (0,0), (0,0), 2),
            ('TOPPADDING', (0,1), (0,1), 1), ('BOTTOMPADDING', (0,1), (0,1), 6)]))
        tarjeta = RLTable([[_izq, _franja]], colWidths=(212, _ancho - 212))
        tarjeta.setStyle(TableStyle([
            ('BACKGROUND', (0,0), (-1,-1), colors.white),
            ('BOX', (0,0), (-1,-1), 1, _DORADO),
            ('ROUNDEDCORNERS', [9, 9, 9, 9]),
            ('LEFTPADDING', (0,0), (-1,-1), 14), ('RIGHTPADDING', (0,0), (-1,-1), 12),
            ('TOPPADDING', (0,0), (-1,-1), 7), ('BOTTOMPADDING', (0,0), (-1,-1), 8),
            ('VALIGN', (0,0), (-1,-1), 'MIDDLE')]))
        story.append(tarjeta); story.append(Spacer(1, 6))
        dato = est('RecDato', fontName='Helvetica-Bold', fontSize=_f_dato,
                   leading=_lead, textColor=_BURDEOS)
        detalle = est('RecDetalle', fontName='Helvetica', fontSize=_f_dato,
                      leading=_lead, textColor=colors.HexColor("#2B2B2B"))
        datos = [[Paragraph("DATO", e['cab']), Paragraph("DETALLE", e['cab'])]]
        for etiqueta, valor in (_filas_simple if simplificado else filas):
            datos.append([Paragraph(etiqueta, dato),
                          Paragraph("" if valor is None else str(valor), detalle)])
        tabla = RLTable(datos, colWidths=(170, _ancho - 170))
        _estilo = [('LEFTPADDING', (0,0), (-1,-1), 8),
                   ('RIGHTPADDING', (0,0), (-1,-1), 8),
                   ('TOPPADDING', (0,0), (-1,-1), _pad),
                   ('BOTTOMPADDING', (0,0), (-1,-1), _pad),
                   ('LINEBELOW', (0,0), (-1,0), 1, _DORADO),
                   ('VALIGN', (0,0), (-1,-1), 'MIDDLE')]
        for _i in range(1, len(datos)):
            if _i % 2 == 1:
                _estilo.append(('BACKGROUND', (0, _i), (-1, _i), _FONDO_ALT))
        tabla.setStyle(TableStyle(_estilo))
        story.append(tabla)
        story.append(Spacer(1, 34 if simplificado else (22 if len(filas) <= 9 else 16)))
        if simplificado:
            cargos = (["El donante", "El Mayordomo"] if es_ingreso else
                      ["Recibí, el beneficiario", "El Mayordomo"])
        elif es_ingreso:
            cargos = ["El Mayordomo", "Recibí, la Hermandad"]
        else:
            cargos = ["Páguese, el Mayordomo", "Recibí, el beneficiario"]
        _hueco = 22; _n = len(cargos)
        _ancho_f = (_ancho - _hueco * (_n - 1)) / _n
        celdas, anchos, estilo_f = [], [], [
            ('LEFTPADDING', (0,0), (-1,-1), 0), ('RIGHTPADDING', (0,0), (-1,-1), 0),
            ('TOPPADDING', (0,0), (-1,-1), 4), ('VALIGN', (0,0), (-1,-1), 'TOP')]
        for _i, cargo in enumerate(cargos):
            if _i:
                celdas.append(''); anchos.append(_hueco)
            celdas.append([
                Paragraph(cargo, est(f'RecFirma{_i}', fontName='Helvetica-Bold',
                                     fontSize=9.5, leading=12, textColor=_BURDEOS)),
                Paragraph("Firma y sello", est(
                    f'RecFirmaPeq{_i}', fontName='Helvetica', fontSize=7.5,
                    leading=9, textColor=_GRIS_PDF))])
            anchos.append(_ancho_f)
            estilo_f.append(('LINEABOVE', (_i * 2, 0), (_i * 2, 0), 1, _BURDEOS))
        firmas = RLTable([celdas], colWidths=tuple(anchos))
        firmas.setStyle(TableStyle(estilo_f))
        story.append(firmas)
        return story

    story = _ejemplar("EJEMPLAR PARA EL DONANTE" if es_ingreso else
                      "EJEMPLAR PARA EL BENEFICIARIO", simplificado=True)
    story.append(FrameBreak())
    story += _ejemplar("EJEMPLAR PARA LA HERMANDAD")
    doc.build(story)
    buf.seek(0); return buf

def generar_pdf_resumen(df, titulo_reporte, agrupar=False, formato_profesional=True):
    """Libro Diario / extracto de cuentas en PDF horizontal, con el
    acabado profesional de los informes de cabildo y fondo blanco
    imprimible. Mismo contenido y cifras que antes."""
    from reportlab.lib.pagesizes import A4, landscape as _landscape
    titulo_reporte = _esc(titulo_reporte)
    df = _df_seguro(df)
    e = _estilos_prof('Res'); est = e['est']
    n_st, der, der_b = e['normal'], e['der'], e['der_b']
    buf = io.BytesIO()
    doc = _doc_prof(buf, _landscape(A4), "Extracto de cuentas")
    ancho = _landscape(A4)[0] - 96
    story = []
    _cabecera_doc(story, e, "Extracto de cuentas",
                  f"{titulo_reporte} · Documento emitido el "
                  f"{_ahora().strftime('%d/%m/%Y %H:%M')}", ancho_rombo=420)

    def fila_mov(f):
        v = _liquidado_fila(f)
        es_gasto = f.get('Tipo') == 'Gasto'
        v_str = f"-{fmt_eur(v)}" if es_gasto else f"{fmt_eur(v)}"
        prov_txt = str(f.get('Proveedor', '') or '').strip()
        det = f"<b>[{prov_txt}]</b> {f.get('Concepto')}" if prov_txt else str(f.get('Concepto'))
        color = _BURDEOS if es_gasto else _VERDE_PDF
        return [Paragraph(_fecha_es(f.get('Fecha')), n_st),
                Paragraph(str(f.get('Tipo')), n_st),
                Paragraph(str(f.get('Cuenta')), n_st),
                Paragraph(str(f.get('Partida'))[:34], n_st),
                Paragraph(det[:80] + _nota_falta(f), n_st),
                Paragraph(str(f.get('Forma Pago')), n_st),
                Paragraph(v_str, est('ResImp', parent=der, textColor=color))], v, es_gasto

    datos = [[Paragraph("FECHA", e['cab']), Paragraph("TIPO", e['cab']),
              Paragraph("CUENTA", e['cab']), Paragraph("PARTIDA", e['cab']),
              Paragraph("CONCEPTO / DETALLE", e['cab']),
              Paragraph("FORMA DE PAGO", e['cab']),
              Paragraph("IMPORTE", e['cab_d'])]]
    t_ing, t_gas = 0.0, 0.0
    filas_grupo = []
    if df is not None and not df.empty:
        if agrupar:
            df_proc = df.sort_values(by=['Partida', 'Fecha'], ascending=[True, True])
            for part_nom, grupo in df_proc.groupby('Partida', sort=False):
                sub_ing, sub_gas = 0.0, 0.0
                for _, f in grupo.iterrows():
                    fila, v, es_gasto = fila_mov(f)
                    datos.append(fila)
                    if es_gasto: t_gas += v; sub_gas += v
                    else: t_ing += v; sub_ing += v
                sub_neto = sub_ing - sub_gas
                sub_str = f"-{fmt_eur(abs(sub_neto))}" if sub_neto < 0 else f"{fmt_eur(sub_neto)}"
                filas_grupo.append(len(datos))
                g_st = est('ResGrp', parent=n_st, fontName='Helvetica-Bold', textColor=_BURDEOS)
                g_der = est('ResGrpD', parent=der_b, textColor=_BURDEOS)
                datos.append([Paragraph(f"<b>SUBTOTAL {str(part_nom).upper()}</b>", g_st),
                              "", "", "", "", "",
                              Paragraph(f"<b>{sub_str}</b>", g_der)])
        else:
            for _, f in df.iterrows():
                fila, v, es_gasto = fila_mov(f)
                datos.append(fila)
                if es_gasto: t_gas += v
                else: t_ing += v
    neto = t_ing - t_gas
    signo = "+ " if neto >= 0 else "− "
    story.append(_tarjetas_resumen(e, [
        ("TOTAL INGRESOS FILTRADOS", fmt_eur(t_ing), "Solo lo cobrado", _VERDE_PDF, False),
        ("TOTAL GASTOS FILTRADOS", fmt_eur(t_gas), "Solo lo pagado", _BURDEOS, False),
        ("RESULTADO NETO DEL EXTRACTO", f"{signo}{fmt_eur(abs(neto))}",
         "Ingresos − gastos", _BURDEOS, True)], ancho))
    story.append(Spacer(1, 18))
    tot_st = est('ResTot', parent=n_st, fontName='Helvetica-Bold', textColor=colors.white)
    tot_der = est('ResTotD', parent=der_b, textColor=colors.white)
    filas_total = []
    for etiqueta, valor in (("TOTAL INGRESOS FILTRADOS", fmt_eur(t_ing)),
                            ("TOTAL GASTOS FILTRADOS", f"-{fmt_eur(t_gas)}"),
                            ("RESULTADO NETO DEL EXTRACTO", fmt_eur(neto))):
        filas_total.append(len(datos))
        datos.append([Paragraph(f"<b>{etiqueta}</b>", tot_st), "", "", "", "", "",
                      Paragraph(f"<b>{valor}</b>", tot_der)])
    _spans = [((0, i), (5, i)) for i in filas_total + filas_grupo]
    story.append(_tabla_limpia(datos, (72, 52, 52, 150, 250, 90, 80),
                               filas_total=filas_total, filas_grupo=filas_grupo,
                               spans=_spans))
    try:
        df_t_pdf = leer_tabla_turso("SELECT id, fecha, origen, destino, importe, concepto FROM traspasos_internos ORDER BY id ASC")
        if not df_t_pdf.empty:
            story.append(Spacer(1, 22))
            story.append(Paragraph("Movimientos internos de tesorería", e['seccion']))
            story.append(Spacer(1, 4))
            story.append(Paragraph("Traspasos entre caja y banco; no son ingresos ni gastos.",
                                   e['peq']))
            story.append(Spacer(1, 10))
            t_trasp = [[Paragraph("Nº", e['cab']), Paragraph("FECHA", e['cab']),
                        Paragraph("ORIGEN", e['cab']), Paragraph("DESTINO", e['cab']),
                        Paragraph("MOTIVO / CONCEPTO", e['cab']),
                        Paragraph("IMPORTE", e['cab_d'])]]
            for _, ft in df_t_pdf.iterrows():
                t_trasp.append([Paragraph(f"#{ft.get('id')}", n_st),
                                Paragraph(_fecha_es(ft.get('fecha')), n_st),
                                Paragraph(_esc(ft.get('origen')), n_st),
                                Paragraph(_esc(ft.get('destino')), n_st),
                                Paragraph(_esc(ft.get('concepto'))[:75], n_st),
                                Paragraph(fmt_eur(float(ft.get('importe'))), der)])
            story.append(_tabla_limpia(t_trasp, (45, 85, 85, 85, 366, 80)))
    except Exception:
        pass
    doc.build(story, onFirstPage=_marco_profesional,
              onLaterPages=_marco_profesional, canvasmaker=_CanvasNumerado)
    buf.seek(0); return buf

def generar_pdf_cierre(df, anio, c_ini, b_ini, c_fin, b_fin, formato_profesional=True):
    """Acta de cierre de ejercicio en PDF horizontal, acabado
    profesional y fondo blanco imprimible. Mismo contenido y cifras."""
    from reportlab.lib.pagesizes import A4, landscape as _landscape
    anio = _esc(anio)
    df = _df_seguro(df)
    e = _estilos_prof('Cie'); est = e['est']
    n_st, der, der_b = e['normal'], e['der'], e['der_b']
    buf = io.BytesIO()
    doc = _doc_prof(buf, _landscape(A4), f"Acta de cierre {anio}")
    ancho = _landscape(A4)[0] - 96
    story = []
    _cabecera_doc(story, e, f"Acta de cierre de ejercicio {anio}",
                  f"Documento emitido el {_ahora().strftime('%d/%m/%Y %H:%M')} · "
                  f"Saldo final traspasado al nuevo curso", ancho_rombo=420)
    _liq = _serie_liquidado(df)
    if df is None or df.empty:
        t_ing = t_gas = ing_c = ing_b = gas_c = gas_b = 0.0
    else:
        t_ing = _liq[df['Tipo'] == 'Ingreso'].sum(); t_gas = _liq[df['Tipo'] == 'Gasto'].sum()
        ing_c = _liq[(df['Cuenta']=='Caja') & (df['Tipo']=='Ingreso')].sum()
        ing_b = _liq[(df['Cuenta']=='Banco') & (df['Tipo']=='Ingreso')].sum()
        gas_c = _liq[(df['Cuenta']=='Caja') & (df['Tipo']=='Gasto')].sum()
        gas_b = _liq[(df['Cuenta']=='Banco') & (df['Tipo']=='Gasto')].sum()
    story.append(_tarjetas_resumen(e, [
        ("INGRESOS DEL EJERCICIO", fmt_eur(t_ing), "Solo lo cobrado", _VERDE_PDF, False),
        ("GASTOS DEL EJERCICIO", fmt_eur(t_gas), "Solo lo pagado", _BURDEOS, False),
        ("SALDO FINAL AL CIERRE", fmt_eur(c_fin + b_fin),
         f"Caja {fmt_eur(c_fin)} · Banco {fmt_eur(b_fin)}", _BURDEOS, True)], ancho))
    story.append(Spacer(1, 18))
    story.append(Paragraph("Resumen de tesorería", e['seccion']))
    story.append(Spacer(1, 10))
    tot_st = est('CieTot', parent=n_st, fontName='Helvetica-Bold', textColor=colors.white)
    tot_der = est('CieTotD', parent=der_b, textColor=colors.white)
    res = [[Paragraph("CONCEPTO DE TESORERÍA", e['cab']),
            Paragraph("CAJA FÍSICA", e['cab_d']),
            Paragraph("CUENTA BANCARIA", e['cab_d']),
            Paragraph("TOTAL HERMANDAD", e['cab_d'])],
           [Paragraph("Saldo inicial de apertura", n_st),
            Paragraph(fmt_eur(c_ini), der), Paragraph(fmt_eur(b_ini), der),
            Paragraph(fmt_eur(c_ini + b_ini), der_b)],
           [Paragraph("Total ingresos del ejercicio", n_st),
            Paragraph(f"+{fmt_eur(ing_c)}", der), Paragraph(f"+{fmt_eur(ing_b)}", der),
            Paragraph(f"+{fmt_eur(t_ing)}", der_b)],
           [Paragraph("Total gastos del ejercicio", n_st),
            Paragraph(f"-{fmt_eur(gas_c)}", der), Paragraph(f"-{fmt_eur(gas_b)}", der),
            Paragraph(f"-{fmt_eur(t_gas)}", der_b)],
           [Paragraph("<b>SALDO FINAL AL CIERRE (TRASPASADO A NUEVO CURSO)</b>", tot_st),
            Paragraph(f"<b>{fmt_eur(c_fin)}</b>", tot_der),
            Paragraph(f"<b>{fmt_eur(b_fin)}</b>", tot_der),
            Paragraph(f"<b>{fmt_eur(c_fin + b_fin)}</b>", tot_der)]]
    story.append(_tabla_limpia(res, (366, 120, 130, 130), filas_total=(4,)))
    story.append(Spacer(1, 22))
    story.append(Paragraph("Detalle completo de movimientos del ejercicio cerrado",
                           e['seccion']))
    story.append(Spacer(1, 10))
    datos = [[Paragraph("FECHA", e['cab']), Paragraph("TIPO", e['cab']),
              Paragraph("CUENTA", e['cab']), Paragraph("PARTIDA", e['cab']),
              Paragraph("CONCEPTO / DETALLE", e['cab']),
              Paragraph("FORMA DE PAGO", e['cab']),
              Paragraph("IMPORTE", e['cab_d'])]]
    if df is not None and not df.empty:
        for _, f in df.sort_values(by="id", ascending=True).iterrows():
            v = _liquidado_fila(f); es_gasto = f.get('Tipo') == 'Gasto'
            v_str = f"-{fmt_eur(v)}" if es_gasto else f"{fmt_eur(v)}"
            color = _BURDEOS if es_gasto else _VERDE_PDF
            datos.append([Paragraph(_fecha_es(f.get('Fecha')), n_st),
                          Paragraph(str(f.get('Tipo')), n_st),
                          Paragraph(str(f.get('Cuenta')), n_st),
                          Paragraph(str(f.get('Partida'))[:34], n_st),
                          Paragraph(str(f.get('Concepto'))[:80] + _nota_falta(f), n_st),
                          Paragraph(str(f.get('Forma Pago')), n_st),
                          Paragraph(v_str, est('CieImp', parent=der, textColor=color))])
    story.append(_tabla_limpia(datos, (72, 52, 52, 150, 250, 90, 80)))
    story.append(Spacer(1, 40))
    story.append(_firmas_prof(e, ["Vº Bº El Hermano Mayor", "El Mayordomo",
                                  "El Secretario"], ancho))
    doc.build(story, onFirstPage=_marco_profesional,
              onLaterPages=_marco_profesional, canvasmaker=_CanvasNumerado)
    buf.seek(0); return buf

def generar_pdf_presupuesto(df, tipo_comp, formato_profesional=True):
    """Estado comparativo presupuestado vs ejecutado (ingresos o
    gastos), acabado profesional y fondo blanco imprimible."""
    from reportlab.lib.pagesizes import A4
    df = _df_seguro(df); tipo_comp = _esc(tipo_comp)
    e = _estilos_prof('Pto'); est = e['est']
    n_st, der, der_b = e['normal'], e['der'], e['der_b']
    buf = io.BytesIO()
    doc = _doc_prof(buf, A4, f"Presupuestos {tipo_comp}s")
    ancho = A4[0] - 96
    story = []
    _cabecera_doc(story, e, f"Estado comparativo de {str(tipo_comp).lower()}s",
                  f"Presupuestado frente a ejecutado · Documento emitido el "
                  f"{_ahora().strftime('%d/%m/%Y %H:%M')}")
    tot_p = tot_e = tot_d = 0.0
    if df is not None and not df.empty:
        ultima = df.iloc[-1]
        tot_p = float(ultima.get('Presupuestado (€)') or 0)
        tot_e = float(ultima.get('Ejecutado (€)') or 0)
        tot_d = float(ultima.get('Diferencia (€)') or 0)
    color = _VERDE_PDF if str(tipo_comp).lower().startswith('ingreso') else _BURDEOS
    story.append(_tarjetas_resumen(e, [
        ("PRESUPUESTADO", fmt_eur(tot_p), f"Total de {str(tipo_comp).lower()}s",
         _GRIS_PDF, False),
        ("EJECUTADO", fmt_eur(tot_e), "Solo lo liquidado", color, False),
        ("DIFERENCIA", fmt_eur(tot_d), "Según el criterio de la tabla",
         _BURDEOS, True)], ancho))
    story.append(Spacer(1, 18))
    datos = [[Paragraph("PARTIDA / CONCEPTO", e['cab']),
              Paragraph("PRESUPUESTADO", e['cab_d']),
              Paragraph("EJECUTADO", e['cab_d']),
              Paragraph("DIFERENCIA", e['cab_d'])]]
    filas_total, filas_grupo = [], []
    if df is not None and not df.empty:
        filas = list(df.iterrows())
        for pos, (_idx, f) in enumerate(filas):
            es_tot = (pos == len(filas) - 1)
            partida = str(f.get('Partida') or '')
            codigo = partida.split(' - ')[0].strip()
            es_grupo = (not es_tot) and len(codigo) == 2 and codigo.isalpha()
            if es_tot:
                filas_total.append(len(datos))
                p_st = est('PtoTot', parent=n_st, fontName='Helvetica-Bold',
                           textColor=colors.white)
                num_st = est('PtoTotD', parent=der_b, textColor=colors.white)
                texto = f"<b>{partida.upper()}</b>"
            elif es_grupo:
                filas_grupo.append(len(datos))
                p_st = est('PtoGrp', parent=n_st, fontName='Helvetica-Bold',
                           textColor=_BURDEOS)
                num_st = est('PtoGrpD', parent=der_b, textColor=_BURDEOS)
                texto = f"<b>{partida}</b>"
            else:
                p_st = est('PtoDet', parent=n_st, leftIndent=12)
                num_st = der
                texto = partida
            datos.append([Paragraph(texto, p_st),
                          Paragraph(fmt_eur(f.get('Presupuestado (€)')), num_st),
                          Paragraph(fmt_eur(f.get('Ejecutado (€)')), num_st),
                          Paragraph(fmt_eur(f.get('Diferencia (€)')), num_st)])
    story.append(_tabla_limpia(datos, (219, 94, 86, 80),
                               filas_total=filas_total, filas_grupo=filas_grupo))
    story.append(Spacer(1, 40))
    story.append(_firmas_prof(e, ["Vº Bº El Hermano Mayor", "El Mayordomo"], ancho))
    doc.build(story, onFirstPage=_marco_profesional,
              onLaterPages=_marco_profesional, canvasmaker=_CanvasNumerado)
    buf.seek(0); return buf


def generar_pdf_presupuesto_global(df_ing, df_gas, formato_profesional=True):
    """Estado comparativo presupuestario global para el Cabildo General.

    Mismo acabado profesional que el informe anual de cabildo: fondo
    blanco verdadero para imprimir en folio blanco normal, escudo
    monocolor burdeos solido, cabecera y pie en cada pagina, titulos
    en serif con linea dorada, tablas limpias sin rejilla pesada y
    totales en barra burdeos. Mantiene el contenido y las cifras que
    recibe; NO es el impreso oficial de Palacio, que no se toca.
    """
    from reportlab.lib.pagesizes import A4
    df_ing = _df_seguro(df_ing); df_gas = _df_seguro(df_gas)
    burdeos = colors.HexColor("#800020"); burdeos_osc = colors.HexColor("#5C0017")
    dorado = colors.HexColor("#C9A227"); gris = colors.HexColor("#6B5D54")
    verde = colors.HexColor("#1B6B3A"); linea = colors.HexColor("#E3D5CC")
    fondo_grupo = colors.HexColor("#F3E6E9"); fondo_alt = colors.HexColor("#F7F3F0")
    styles = getSampleStyleSheet()
    def est(nombre, **kw):
        base = kw.pop('parent', styles['Normal'])
        return ParagraphStyle(nombre, parent=base, **kw)
    t_pag = est('PreT', fontName='Times-Bold', fontSize=22, leading=26, textColor=burdeos)
    t_sec = est('PreSec', fontName='Times-Bold', fontSize=17, leading=20, textColor=burdeos)
    n_st = est('PreN', fontName='Helvetica', fontSize=8.4, leading=10.5,
               textColor=colors.HexColor("#2B2B2B"))
    peq = est('PrePeq', fontName='Helvetica', fontSize=9, leading=12, textColor=gris)
    der = est('PreDer', parent=n_st, alignment=2)
    der_b = est('PreDerB', parent=der, fontName='Helvetica-Bold')
    cab_col = est('PreCabCol', fontName='Helvetica-Bold', fontSize=7.8, leading=10,
                  textColor=gris)
    cab_col_d = est('PreCabColD', parent=cab_col, alignment=2)

    def _total(df_sec, col):
        try:
            if df_sec is None or df_sec.empty:
                return 0.0
            return float(df_sec.iloc[-1].get(col) or 0)
        except Exception:
            return 0.0
    ing_p = _total(df_ing, 'Presupuestado (€)'); ing_e = _total(df_ing, 'Ejecutado (€)')
    gas_p = _total(df_gas, 'Presupuestado (€)'); gas_e = _total(df_gas, 'Ejecutado (€)')
    res_p = ing_p - gas_p; res_e = ing_e - gas_e; res_d = res_e - res_p

    def _escudo_reader():
        try:
            import base64 as _b64e
            from reportlab.lib.utils import ImageReader
            return ImageReader(io.BytesIO(_b64e.b64decode(_ESCUDO_BURDEOS_B64)))
        except Exception:
            return None
    _escudo_img = _escudo_reader()

    def marco(canvas, doc):
        canvas.saveState()
        w, h = A4
        canvas.setFillColor(colors.white); canvas.rect(0, 0, w, h, stroke=0, fill=1)
        canvas.setStrokeColor(burdeos); canvas.setLineWidth(1.6)
        canvas.rect(24, 24, w - 48, h - 48, stroke=1, fill=0)
        canvas.setStrokeColor(dorado); canvas.setLineWidth(0.7)
        canvas.rect(29, 29, w - 58, h - 58, stroke=1, fill=0)
        # Cabecera en cada pagina: escudo burdeos solido y nombre.
        if _escudo_img is not None:
            canvas.drawImage(_escudo_img, 48, h - 92, width=46, height=46,
                             preserveAspectRatio=True, mask='auto')
        canvas.setFillColor(burdeos); canvas.setFont("Helvetica-Bold", 12.5)
        canvas.drawString(106, h - 62, "HERMANDAD DE NUESTRA SEÑORA")
        canvas.drawString(106, h - 78, "DE LOS DESAMPARADOS")
        canvas.setFillColor(gris); canvas.setFont("Times-Roman", 11)
        canvas.drawRightString(w - 48, h - 70, "Parque Alcosa · Sevilla")
        canvas.setStrokeColor(dorado); canvas.setLineWidth(1)
        canvas.line(48, h - 100, w - 48, h - 100)
        # Pie con linea fina; el numero de pagina lo pone _Numerado.
        canvas.setStrokeColor(linea); canvas.setLineWidth(0.7)
        canvas.line(48, 52, w - 48, 52)
        canvas.setFont("Helvetica", 8); canvas.setFillColor(gris)
        canvas.drawString(48, 40, "Hermandad de Nuestra Señora de los Desamparados · Área de Mayordomía")
        canvas.restoreState()

    from reportlab.pdfgen import canvas as _pdfcanvas
    class _Numerado(_pdfcanvas.Canvas):
        def __init__(self, *a, **kw):
            super().__init__(*a, **kw); self._guardadas = []
        def showPage(self):
            self._guardadas.append(dict(self.__dict__)); self._startPage()
        def save(self):
            total = len(self._guardadas)
            for estado in self._guardadas:
                self.__dict__.update(estado)
                self.setFont("Helvetica", 8); self.setFillColor(gris)
                self.drawRightString(A4[0] - 48, 40, f"{self._pageNumber} / {total}")
                super().showPage()
            super().save()

    buf = io.BytesIO()
    doc = SimpleDocTemplate(buf, pagesize=A4, rightMargin=48, leftMargin=48,
                            topMargin=110, bottomMargin=58,
                            title="Informe presupuestario global Cabildo General",
                            author="Hermandad de Nuestra Señora de los Desamparados")
    story = []
    story.append(Paragraph("Estado comparativo presupuestario global", t_pag))
    story.append(Spacer(1, 6))
    story.append(Paragraph(
        f"Cabildo General de Hermanos · Documento emitido el "
        f"{_ahora().strftime('%d/%m/%Y %H:%M')} · Presupuestado frente a ejecutado, "
        f"por partidas oficiales de Palacio.", peq))
    story.append(Spacer(1, 12))
    from reportlab.graphics.shapes import Drawing, Polygon, Line
    _rombo = Drawing(324, 16); _rombo.hAlign = 'CENTER'
    _rombo.add(Line(0, 8, 146, 8, strokeColor=dorado, strokeWidth=1))
    _rombo.add(Line(178, 8, 324, 8, strokeColor=dorado, strokeWidth=1))
    _rombo.add(Polygon([162, 15, 169, 8, 162, 1, 155, 8], fillColor=dorado, strokeColor=dorado))
    story.append(_rombo); story.append(Spacer(1, 14))

    # Tarjetas resumen con las mismas cifras de los totales.
    def tarjeta(etiqueta, valor, nota, color):
        return [Paragraph(f"<b>{etiqueta}</b>",
                          est('PreEt', fontName='Helvetica-Bold', fontSize=8.5, textColor=gris)),
                Paragraph(f"<b>{fmt_eur(valor)}</b>",
                          est('PreVal', fontName='Times-Bold', fontSize=17, leading=20, textColor=color)),
                Paragraph(nota, est('PreNota', parent=peq, fontSize=8, leading=10))]
    signo_res = "+ " if res_e >= 0 else "− "
    tarjetas = RLTable([[tarjeta("INGRESOS EJECUTADOS", ing_e,
                                  f"Presupuestado {fmt_eur(ing_p)}", verde), '',
                         tarjeta("GASTOS EJECUTADOS", gas_e,
                                 f"Presupuestado {fmt_eur(gas_p)}", burdeos), '',
                         [Paragraph("<b>RESULTADO EJECUTADO</b>",
                                    est('PreEtR', fontName='Helvetica-Bold', fontSize=8.5,
                                        textColor=colors.HexColor("#F3D9A4"))),
                          Paragraph(f"<b>{signo_res}{fmt_eur(abs(res_e))}</b>",
                                    est('PreValR', fontName='Times-Bold', fontSize=17, leading=20,
                                        textColor=colors.white)),
                          Paragraph(f"Presupuestado {fmt_eur(res_p)}",
                                    est('PreNotaR', parent=peq, fontSize=8, leading=10,
                                        textColor=colors.white))]]],
                       colWidths=(148, 10, 148, 10, 148))
    tarjetas.setStyle(TableStyle([
        ('BOX', (0,0), (0,0), 0.8, linea), ('BOX', (2,0), (2,0), 0.8, linea),
        ('BACKGROUND', (4,0), (4,0), burdeos_osc), ('BOX', (4,0), (4,0), 1, dorado),
        ('ROUNDEDCORNERS', [7, 7, 7, 7]),
        ('LEFTPADDING', (0,0), (-1,-1), 12), ('RIGHTPADDING', (0,0), (-1,-1), 10),
        ('TOPPADDING', (0,0), (-1,-1), 10), ('BOTTOMPADDING', (0,0), (-1,-1), 11),
        ('VALIGN', (0,0), (-1,-1), 'MIDDLE')]))
    story.append(tarjetas); story.append(Spacer(1, 20))

    def tabla_seccion(df_sec):
        datos = [[Paragraph("PARTIDA / CONCEPTO", cab_col),
                  Paragraph("PRESUPUESTADO", cab_col_d),
                  Paragraph("EJECUTADO", cab_col_d),
                  Paragraph("DIFERENCIA", cab_col_d)]]
        filas_grupo = []
        if df_sec is not None and not df_sec.empty:
            filas = list(df_sec.iterrows())
            for pos, (_idx, f) in enumerate(filas):
                es_tot = (pos == len(filas) - 1)
                partida = str(f.get('Partida') or '')
                codigo = partida.split(' - ')[0].strip()
                es_grupo = (not es_tot) and len(codigo) == 2 and codigo.isalpha()
                if es_grupo:
                    filas_grupo.append(len(datos))
                if es_tot:
                    est_p = est('PreTotP', parent=n_st, fontName='Helvetica-Bold',
                                textColor=colors.white)
                    est_n = est('PreTotN', parent=der_b, textColor=colors.white)
                    texto = f"<b>{partida.upper()}</b>"
                elif es_grupo:
                    est_p = est('PreGrpP', parent=n_st, fontName='Helvetica-Bold',
                                textColor=burdeos)
                    est_n = est('PreGrpN', parent=der_b, textColor=burdeos)
                    texto = f"<b>{partida}</b>"
                else:
                    est_p = est('PreDetP', parent=n_st, leftIndent=12)
                    est_n = der
                    texto = partida
                datos.append([Paragraph(texto, est_p),
                              Paragraph(fmt_eur(f.get('Presupuestado (€)')), est_n),
                              Paragraph(fmt_eur(f.get('Ejecutado (€)')), est_n),
                              Paragraph(fmt_eur(f.get('Diferencia (€)')), est_n)])
        estilo = [('LEFTPADDING', (0,0), (-1,-1), 10), ('RIGHTPADDING', (0,0), (-1,-1), 10),
                  ('TOPPADDING', (0,0), (-1,-1), 3.4), ('BOTTOMPADDING', (0,0), (-1,-1), 3.4),
                  ('LINEBELOW', (0,0), (-1,0), 1, dorado),
                  ('BACKGROUND', (0,-1), (-1,-1), burdeos_osc),
                  ('ROUNDEDCORNERS', [6, 6, 6, 6]),
                  ('VALIGN', (0,0), (-1,-1), 'MIDDLE')]
        for i in range(1, len(datos) - 1, 2):
            if i not in filas_grupo:
                estilo.append(('BACKGROUND', (0,i), (-1,i), fondo_alt))
        for i in filas_grupo:
            estilo.append(('BACKGROUND', (0,i), (-1,i), fondo_grupo))
        t = RLTable(datos, colWidths=(204, 94, 86, 80), repeatRows=1)
        t.setStyle(TableStyle(estilo))
        return t

    for titulo_sec, df_sec, color_sec in (("1. Estado de ingresos", df_ing, verde),
                                          ("2. Estado de gastos", df_gas, burdeos)):
        story.append(Paragraph(titulo_sec,
                               est('PreSecT', parent=t_sec, textColor=color_sec)))
        story.append(Spacer(1, 8))
        story.append(tabla_seccion(df_sec))
        story.append(Spacer(1, 20))

    story.append(Paragraph("3. Resultado presupuestario global",
                           est('PreSecR', parent=t_sec)))
    story.append(Spacer(1, 6))
    story.append(Paragraph("Ingresos − gastos, presupuestado frente a ejecutado.", peq))
    story.append(Spacer(1, 12))
    res_t = RLTable([
        [Paragraph("<b>CONCEPTO</b>", est('PreResCab', parent=cab_col,
                                           textColor=colors.HexColor("#F3D9A4"))),
         Paragraph("<b>PRESUPUESTADO</b>", est('PreResCabD', parent=cab_col_d,
                                               textColor=colors.HexColor("#F3D9A4"))),
         Paragraph("<b>EJECUTADO</b>", est('PreResCabD2', parent=cab_col_d,
                                            textColor=colors.HexColor("#F3D9A4"))),
         Paragraph("<b>DESVIACIÓN</b>", est('PreResCabD3', parent=cab_col_d,
                                             textColor=colors.HexColor("#F3D9A4")))],
        [Paragraph("<b>SUPERÁVIT / DÉFICIT DEL EJERCICIO</b>",
                   est('PreResP', parent=n_st, fontName='Helvetica-Bold',
                       textColor=colors.white)),
         Paragraph(f"<b>{fmt_eur(res_p)}</b>", est('PreResN', parent=der_b,
                                                   textColor=colors.white)),
         Paragraph(f"<b>{fmt_eur(res_e)}</b>", est('PreResN2', parent=der_b,
                                                   textColor=colors.white)),
         Paragraph(f"<b>{fmt_eur(res_d)}</b>", est('PreResN3', parent=der_b,
                                                   textColor=colors.white))]],
        colWidths=(196, 100, 88, 80))
    res_t.setStyle(TableStyle([
        ('BACKGROUND', (0,0), (-1,-1), burdeos_osc),
        ('BOX', (0,0), (-1,-1), 1, dorado), ('ROUNDEDCORNERS', [8, 8, 8, 8]),
        ('LINEBELOW', (0,0), (-1,0), 0.7, dorado),
        ('LEFTPADDING', (0,0), (-1,-1), 12), ('RIGHTPADDING', (0,0), (-1,-1), 12),
        ('TOPPADDING', (0,0), (-1,0), 10), ('BOTTOMPADDING', (0,0), (-1,0), 6),
        ('TOPPADDING', (0,1), (-1,1), 8), ('BOTTOMPADDING', (0,1), (-1,1), 12),
        ('VALIGN', (0,0), (-1,-1), 'MIDDLE')]))
    story.append(res_t); story.append(Spacer(1, 16))
    story.append(Paragraph(
        "Diferencia en ingresos = ejecutado − presupuestado; en gastos = "
        "presupuestado − ejecutado. Este informe interno es para el Cabildo "
        "General de Hermanos; el impreso oficial de Palacio se presenta "
        "aparte, con su formato propio.", peq))
    story.append(Spacer(1, 36))
    def firma(cargo):
        return [Paragraph(cargo, est('PreFirma', fontName='Helvetica-Bold', fontSize=10.5,
                                      leading=14, textColor=burdeos)),
                Paragraph("Firma y sello", peq)]
    firmas = RLTable([[firma("Vº Bº El Hermano Mayor"), '', firma("El Mayordomo"), '',
                       firma("El Secretario")]],
                     colWidths=(140, 22, 140, 22, 140))
    firmas.setStyle(TableStyle([
        ('LINEABOVE', (0,0), (0,0), 1, burdeos),
        ('LINEABOVE', (2,0), (2,0), 1, burdeos),
        ('LINEABOVE', (4,0), (4,0), 1, burdeos),
        ('LEFTPADDING', (0,0), (-1,-1), 0), ('RIGHTPADDING', (0,0), (-1,-1), 0),
        ('TOPPADDING', (0,0), (-1,-1), 8), ('VALIGN', (0,0), (-1,-1), 'TOP')]))
    story.append(firmas)
    doc.build(story, onFirstPage=marco, onLaterPages=marco, canvasmaker=_Numerado)
    buf.seek(0)
    return buf
# Escudo monocolor burdeos sobre blanco para el informe interno de
# cabildo (fondo blanco imprimible), reducido para no hinchar el codigo.
_ESCUDO_BURDEOS_B64 = (
    "/9j/4AAQSkZJRgABAQAAAQABAAD/2wBDAAUEBAQEAwUEBAQGBQUGCA0ICAcHCBALDAkNExAUExIQEhIUFx0ZFBYcFhISGiMaHB4f"
    "ISEhFBkkJyQgJh0gISD/2wBDAQUGBggHCA8ICA8gFRIVICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAg"
    "ICAgICAgICD/wAARCAG4AbgDASIAAhEBAxEB/8QAHwAAAQUBAQEBAQEAAAAAAAAAAAECAwQFBgcICQoL/8QAtRAAAgEDAwIEAwUF"
    "BAQAAAF9AQIDAAQRBRIhMUEGE1FhByJxFDKBkaEII0KxwRVS0fAkM2JyggkKFhcYGRolJicoKSo0NTY3ODk6Q0RFRkdISUpTVFVW"
    "V1hZWmNkZWZnaGlqc3R1dnd4eXqDhIWGh4iJipKTlJWWl5iZmqKjpKWmp6ipqrKztLW2t7i5usLDxMXGx8jJytLT1NXW19jZ2uHi"
    "4+Tl5ufo6erx8vP09fb3+Pn6/8QAHwEAAwEBAQEBAQEBAQAAAAAAAAECAwQFBgcICQoL/8QAtREAAgECBAQDBAcFBAQAAQJ3AAEC"
    "AxEEBSExBhJBUQdhcRMiMoEIFEKRobHBCSMzUvAVYnLRChYkNOEl8RcYGRomJygpKjU2Nzg5OkNERUZHSElKU1RVVldYWVpjZGVm"
    "Z2hpanN0dXZ3eHl6goOEhYaHiImKkpOUlZaXmJmaoqOkpaanqKmqsrO0tba3uLm6wsPExcbHyMnK0tPU1dbX2Nna4uPk5ebn6Onq"
    "8vP09fb3+Pn6/9oADAMBAAIRAxEAPwD7LooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAo4z"
    "ikJArG8Q+JtC8LaPJrGv6jFp9nGcGSU43HsFHVj6AUDjFyfLHc2CfejNfLfif9rG2huHg8IeGmuUB/4+tQfywT6iNecfUiuL/wCG"
    "rPiP5m7+ztB2f3fs8v8APzKnmR7NPJcZOPNy29dD7ZB+tLmvlrwx+1lbTTpD4v8ADRtU4zdafJ5gHuY25x9Ca+i/D3ibQvFGjRax"
    "oGoxahZyHAkiOdp7hh1U+oNNNPY4cTgq+G/ixsjaopAc0tM4wooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooo"
    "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"
    "AooooAKKKKACiiigAooooAKKKKACiiigD//Z"
)
_ESCUDO_PALIDO_B64 = (
    "/9j/4AAQSkZJRgABAQAAAQABAAD/2wBDAAcFBQYFBAcGBgYIBwcICxILCwoKCxYPEA0SGhYbGhkWGRgcICgiHB4mHhgZIzAkJior"
    "LS4tGyIyNTEsNSgsLSz/2wBDAQcICAsJCxULCxUsHRkdLCwsLCwsLCwsLCwsLCwsLCwsLCwsLCwsLCwsLCwsLCwsLCwsLCwsLCws"
    "LCwsLCwsLCz/wAARCAEEAQQDASIAAhEBAxEB/8QAHwAAAQUBAQEBAQEAAAAAAAAAAAECAwQFBgcICQoL/8QAtRAAAgEDAwIEAwUF"
    "BAQAAAF9AQIDAAQRBRIhMUEGE1FhByJxFDKBkaEII0KxwRVS0fAkM2JyggkKFhcYGRolJicoKSo0NTY3ODk6Q0RFRkdISUpTVFVW"
    "V1hZWmNkZWZnaGlqc3R1dnd4eXqDhIWGh4iJipKTlJWWl5iZmqKjpKWmp6ipqrKztLW2t7i5usLDxMXGx8jJytLT1NXW19jZ2uHi"
    "4+Tl5ufo6erx8vP09fb3+Pn6/8QAHwEAAwEBAQEBAQEBAQAAAAAAAAECAwQFBgcICQoL/8QAtREAAgECBAQDBAcFBAQAAQJ3AAEC"
    "AxEEBSExBhJBUQdhcRMiMoEIFEKRobHBCSMzUvAVYnLRChYkNOEl8RcYGRomJygpKjU2Nzg5OkNERUZHSElKU1RVVldYWVpjZGVm"
    "Z2hpanN0dXZ3eHl6goOEhYaHiImKkpOUlZaXmJmaoqOkpaanqKmqsrO0tba3uLm6wsPExcbHyMnK0tPU1dbX2Nna4uPk5ebn6Onq"
    "8vP09fb3+Pn6/9oADAMBAAIRAxEAPwD6RooooAKKKKACiiigAooooAKKKKACiiigAooooAKZJNHEMyOq/U1BfXX2WDI5duFH9axP"
    "3lxL/FI5/E0FxjfU3lvbd2wJkz9anzmudls54U3PGQvr1qaxvmgkEbnMZOOf4aQ3DS6NyiiimZhRRRQAUUUUAFFFFABRRRQAUUUU"
    "AFFFFABRRRQAUUUUAFFFFABRRRQAUUUUAFFFFABRRURuIQ20yoD6bhQBLTJZUhTc7BV96cXAQuSNoGc1zt1ctdTF2+7/AAj0FBUY"
    "8xJqFytzMpTO1RjkYq3oyrtlb+LIH4VQt7WW5YiNeB1J6Cra2V3ZHzYmVz3A7/hSNJWtymuQGBBGQetcw4AdgvTJxWgLu7vgYo1V"
    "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"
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
            canvas.setStrokeColor(linea); canvas.setLineWidth(0.7)
            canvas.line(48, 52, w - 48, 52)
            canvas.setFont("Helvetica", 8); canvas.setFillColor(gris)
            canvas.drawString(48, 40, "Hermandad de Nuestra Señora de los Desamparados · Área de Mayordomía")
        canvas.restoreState()

    from reportlab.pdfgen import canvas as _pdfcanvas
    class _Numerado(_pdfcanvas.Canvas):
        def __init__(self, *a, **kw):
            super().__init__(*a, **kw); self._guardadas = []
        def showPage(self):
            self._guardadas.append(dict(self.__dict__)); self._startPage()
        def save(self):
            total = len(self._guardadas)
            for estado in self._guardadas:
                self.__dict__.update(estado)
                if self._pageNumber > 1:
                    self.setFont("Helvetica", 8); self.setFillColor(gris)
                    self.drawRightString(A4[0] - 48, 40, f"{self._pageNumber} / {total}")
                super().showPage()
            super().save()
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
    from reportlab.graphics.shapes import Drawing, Polygon, Line
    _rombo = Drawing(324, 16); _rombo.hAlign = 'CENTER'
    _rombo.add(Line(0, 8, 146, 8, strokeColor=dorado, strokeWidth=1))
    _rombo.add(Line(178, 8, 324, 8, strokeColor=dorado, strokeWidth=1))
    _rombo.add(Polygon([162, 15, 169, 8, 162, 1, 155, 8], fillColor=dorado, strokeColor=dorado))
    linea_t = _rombo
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
    tarjetas = RLTable([[tarjeta("INGRESOS DEL AÑO", fmt_eur(t_ing), verde), '',
                         tarjeta("GASTOS DEL AÑO", fmt_eur(t_gas), burdeos)]],
                       colWidths=(227, 10, 227), spaceBefore=2, spaceAfter=2)
    tarjetas.setStyle(TableStyle([('BOX', (0,0), (0,0), 0.8, linea), ('BOX', (2,0), (2,0), 0.8, linea),
                                  ('ROUNDEDCORNERS', [7, 7, 7, 7]),
                                  ('LINEBEFORE', (0,0), (0,0), 5, verde), ('LINEBEFORE', (2,0), (2,0), 5, burdeos),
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
                               ('BOX', (0,0), (-1,-1), 1, dorado), ('ROUNDEDCORNERS', [8, 8, 8, 8]),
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
    comp.setStyle(TableStyle([('BOX', (0,0), (-1,-1), 0.8, linea), ('ROUNDEDCORNERS', [7, 7, 7, 7]),
                              ('LEFTPADDING', (0,0), (-1,-1), 16), ('TOPPADDING', (0,0), (-1,0), 12),
                              ('BOTTOMPADDING', (0,-1), (-1,-1), 14)]))
    story.append(comp)
    story.append(PageBreak())

    # --- Desglose por partidas ---
    story.append(cabecera_pagina()); story.append(Spacer(1, 18))
    story.append(Paragraph("Desglose por partidas", t_pag)); story.append(Spacer(1, 6))
    story.append(Paragraph("Agrupadas según las partidas oficiales de Palacio. Solo lo cobrado y pagado.", peq))
    story.append(Spacer(1, 14))
    for tipo, titulo in (("Ingreso", "Ingresos"), ("Gasto", "Gastos")):
        color_t = verde if tipo == "Ingreso" else burdeos
        story.append(Paragraph(titulo, est('CabDesT', parent=t_sec, fontSize=19, leading=22, textColor=color_t)))
        story.append(Spacer(1, 8))
        lin_d = RLTable([['']], colWidths=(464,))
        lin_d.setStyle(TableStyle([('LINEABOVE', (0,0), (-1,-1), 1, dorado)]))
        story.append(lin_d); story.append(Spacer(1, 8))
        filas = []
        if not df.empty and 'Partida' in df.columns:
            sub = df[df['Tipo'] == tipo]
            if not sub.empty:
                agrupado = liq.loc[sub.index].groupby(sub['Partida'].astype(str)).sum()
                filas = [(str(p), float(v)) for p, v in agrupado.items() if abs(float(v)) > 0.004]
                filas.sort(key=lambda x: x[0])
        datos = [[Paragraph(_esc(partida), n_st), Paragraph(fmt_eur(valor), der)]
                 for partida, valor in filas]
        if not filas:
            datos.append([Paragraph("Sin movimientos en el ejercicio.", peq), Paragraph(fmt_eur(0), der)])
        tot = t_ing if tipo == "Ingreso" else t_gas
        datos.append([Paragraph(f"<b>TOTAL {titulo.upper()}</b>",
                                est('CabTot', parent=n_st, fontName='Helvetica-Bold', textColor=colors.white)),
                      Paragraph(f"<b>{fmt_eur(tot)}</b>",
                                est('CabTotD', parent=der_b, textColor=colors.white))])
        t_des = RLTable(datos, colWidths=(340, 124))
        estilo_d = [('LEFTPADDING', (0,0), (-1,-1), 12), ('RIGHTPADDING', (0,0), (-1,-1), 12),
                    ('TOPPADDING', (0,0), (-1,-1), 5.5), ('BOTTOMPADDING', (0,0), (-1,-1), 5.5),
                    ('BACKGROUND', (0,-1), (-1,-1), burdeos_osc),
                    ('ROUNDEDCORNERS', [6, 6, 6, 6]),
                    ('VALIGN', (0,0), (-1,-1), 'MIDDLE')]
        for i in range(0, len(datos) - 1, 2):
            estilo_d.append(('BACKGROUND', (0,i), (-1,i), colors.HexColor("#F7F3F0")))
        t_des.setStyle(TableStyle(estilo_d))
        story.append(t_des); story.append(Spacer(1, 18))
    story.append(PageBreak())

    # --- Pendientes y firmas ---
    story.append(cabecera_pagina()); story.append(Spacer(1, 18))
    story.append(Paragraph("Pendientes y cierre", t_pag)); story.append(Spacer(1, 6))
    story.append(Paragraph(f"Situación al cierre del ejercicio {anio} · Lo que falta por cobrar y por pagar.", peq))
    story.append(Spacer(1, 20))
    def tarjeta_pend(etiqueta, valor, nota):
        return [Paragraph(f"<b>{etiqueta}</b>", est('CabPenEt', fontName='Helvetica-Bold', fontSize=10, textColor=gris)),
                Paragraph(f"<b>{fmt_eur(valor)}</b>", est('CabPenVal', fontName='Times-Bold', fontSize=24, leading=28, textColor=ambar)),
                Paragraph(nota, peq)]
    t_pend = RLTable([[tarjeta_pend("PENDIENTE DE COBRAR", pend_cobro, "Cuotas, donativos y parciales"), '',
                       tarjeta_pend("PENDIENTE DE PAGAR", pend_pago, "Facturas y pagos parciales")]],
                     colWidths=(227, 10, 227))
    t_pend.setStyle(TableStyle([('BOX', (0,0), (0,0), 0.8, linea), ('BOX', (2,0), (2,0), 0.8, linea),
                                ('ROUNDEDCORNERS', [7, 7, 7, 7]),
                                ('LINEBEFORE', (0,0), (0,0), 5, dorado), ('LINEBEFORE', (2,0), (2,0), 5, dorado),
                                ('LEFTPADDING', (0,0), (-1,-1), 16), ('TOPPADDING', (0,0), (-1,-1), 12),
                                ('BOTTOMPADDING', (0,0), (-1,-1), 14), ('VALIGN', (0,0), (-1,-1), 'MIDDLE')]))
    story.append(t_pend); story.append(Spacer(1, 26))
    story.append(Paragraph("Notas para el Cabildo", t_sec)); story.append(Spacer(1, 8))
    lin_n = RLTable([['']], colWidths=(464,))
    lin_n.setStyle(TableStyle([('LINEABOVE', (0,0), (-1,-1), 1, dorado)]))
    story.append(lin_n); story.append(Spacer(1, 14))
    _pos = "positivo" if resultado >= 0 else "negativo"
    for nota in (f"El resultado del ejercicio es {_pos} en {fmt_eur(abs(resultado))}.",
                 f"La tesorería final asciende a {fmt_eur(fin_tot)} entre caja y banco.",
                 f"Quedan {fmt_eur(pend_cobro)} por cobrar y {fmt_eur(pend_pago)} por pagar, "
                 "ya identificados en el Libro Diario; ingresos y gastos cuentan solo por lo "
                 "cobrado y pagado, y los traspasos internos entre caja y banco no cuentan "
                 "como ingreso ni como gasto.",
                 "Este informe interno resume el año para los hermanos; el impreso oficial de "
                 "Palacio se presenta aparte, con su formato propio."):
        story.append(Paragraph("•&nbsp;&nbsp;" + nota,
                               est('CabNota', parent=n_st, leftIndent=16, firstLineIndent=-12, spaceAfter=4)))
        story.append(Spacer(1, 6))
    story.append(Spacer(1, 18))
    story.append(Paragraph(fecha_txt.replace("Sevilla,", "En Sevilla, a", 1) + ".",
                           est('CabFecha', fontName='Times-Roman', fontSize=12.5, textColor=colors.HexColor("#2B2B2B"))))
    story.append(Spacer(1, 58))
    def firma(cargo):
        return [Paragraph(cargo, est('CabFirma', fontName='Helvetica-Bold', fontSize=12, leading=16, textColor=burdeos)),
                Paragraph("Firma y sello", peq)]
    firmas = RLTable([[firma("El Mayordomo"), '', firma("El Hermano Mayor")]],
                     colWidths=(205, 54, 205))
    firmas.setStyle(TableStyle([('LINEABOVE', (0,0), (0,0), 1, burdeos),
                                ('LINEABOVE', (2,0), (2,0), 1, burdeos),
                                ('LEFTPADDING', (0,0), (-1,-1), 0),
                                ('TOPPADDING', (0,0), (-1,-1), 8),
                                ('VALIGN', (0,0), (-1,-1), 'TOP')]))
    story.append(firmas); story.append(Spacer(1, 30))
    try:
        import base64 as _b64p
        _pal = RLImage(io.BytesIO(_b64p.b64decode(_ESCUDO_PALIDO_B64)), width=88, height=88)
        _pal.hAlign = 'CENTER'
        story.append(_pal)
    except Exception:
        pass
    doc.build(story, onFirstPage=marco, onLaterPages=marco, canvasmaker=_Numerado)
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


def generar_manual_mayordomia():
    """Manual breve de mayordomia (4 paginas), linea de documentos oficiales.

    Fondo blanco verdadero para imprimir en folio normal, escudo burdeos
    solido, titulos serif con linea y rombo dorado, marco burdeos/dorado,
    cabecera y pie con pagina/total. Solo se fabrica cuando se prepara
    desde Configuracion; no lee la base de datos ni hace consultas.
    """
    e = _estilos_prof('Man')
    est = e['est']
    cuerpo = est('Cuerpo', fontName='Helvetica', fontSize=10.5, leading=15,
                 textColor=colors.HexColor("#2B2B2B"))
    vineta = est('Vineta', parent=cuerpo, leftIndent=16, firstLineIndent=0,
                 bulletIndent=4, spaceBefore=3)
    nota = est('Nota', fontName='Helvetica-Oblique', fontSize=9.5, leading=13,
               textColor=_GRIS_PDF)
    bloque = est('Bloque', fontName='Helvetica-Bold', fontSize=10.5, leading=14,
                 textColor=_BURDEOS)

    def seccion(story, titulo, parrafos):
        story.append(Paragraph(titulo, e['seccion']))
        story.append(Spacer(1, 4))
        story.append(_rombo_dorado(220))
        story.append(Spacer(1, 8))
        for p in parrafos:
            if p.startswith("- "):
                story.append(Paragraph(p[2:], vineta, bulletText="•"))
            elif p.startswith("! "):
                story.append(Spacer(1, 6))
                story.append(Paragraph(p[2:], nota))
            else:
                story.append(Paragraph(p, cuerpo))
                story.append(Spacer(1, 4))
        story.append(Spacer(1, 10))

    story = []
    # --- Portada ---
    try:
        import base64 as _b64m
        _esc = RLImage(io.BytesIO(_b64m.b64decode(_ESCUDO_BURDEOS_B64)),
                       width=150, height=150)
        _esc.hAlign = 'CENTER'
        story.append(Spacer(1, 36))
        story.append(_esc)
        story.append(Spacer(1, 22))
    except Exception:
        story.append(Spacer(1, 60))
    _centrado = {'alignment': 1}
    story.append(Paragraph("Manual de mayordomía",
                           est('Portada', fontName='Times-Bold', fontSize=30,
                               leading=34, textColor=_BURDEOS, **_centrado)))
    story.append(Spacer(1, 8))
    story.append(Paragraph("Guía breve de la aplicación",
                           est('PortadaSub', fontName='Times-Roman', fontSize=16,
                               leading=20, textColor=_GRIS_PDF, **_centrado)))
    story.append(Spacer(1, 14))
    story.append(_rombo_dorado(324))
    story.append(Spacer(1, 22))
    for _b in ("1. Entrar y registrar", "2. Roles: quién puede qué",
               "3. Móvil, apunte rápido y cierre de La Taskilla",
               "4. Informes y recibos", "5. Copia de seguridad y qué no tocar"):
        story.append(Paragraph(_b, est('BloqueC', parent=bloque, **_centrado)))
        story.append(Spacer(1, 8))
    story.append(Spacer(1, 18))
    story.append(Paragraph(
        "Para que la contabilidad de la hermandad no dependa de una sola "
        "persona: en lenguaje llano, lo que hace cada apartado y los "
        "cuidados que hay que tener.",
        est('PortadaNota', parent=nota, **_centrado)))
    story.append(PageBreak())

    # --- Entrar, roles y registrar ---
    _cabecera_doc(story, e, "Entrar y registrar",
                  "Lo del día a día, en orden y sin complicarse.")
    seccion(story, "Entrar en la aplicación", [
        "- Elige tu cargo y escribe la contraseña de tu grupo. No la compartas: cada cargo entra con la suya.",
        "- Al entrar se ve Inicio, con los cuatro apartados: Registrar Movimiento, Libro Diario y Filtros, Presupuestos y Cierre Anual, y Configuración y Respaldos.",
        "- Los saldos salen con asteriscos hasta que se toca «Mostrar saldos», para que nadie los vea por encima del hombro.",
        "- El botón «Refrescar» actualiza los datos sin salir y sin volver a meter la contraseña.",
    ])
    seccion(story, "Roles: quién puede qué", [
        "- <b>Mayordomo 1.º y 2.º:</b> control completo: registrar, editar, informes y copias.",
        "- <b>Hermano Mayor, Teniente, Fiscal y Secretaría:</b> solo consulta. Pueden ver saldos, filtrar el Libro Diario y descargar informes y este manual, pero no grabar ni editar nada.",
    ])
    seccion(story, "Registrar un movimiento", [
        "- Fecha en formato español, día/mes/año, cuenta de caja o banco, concepto e importe.",
        "- La partida siempre va vinculada a una partida oficial de Palacio: no hay fila de «no catalogadas».",
        "- Se puede añadir proveedor, forma de pago, observaciones y la foto del ticket.",
        "- Si se paga o cobra a plazos, el pago fraccionado vive en el mismo asiento, con la fecha de cada pago, y solo mueve saldo lo ya pagado o cobrado.",
        "- La aplicación recuerda la última cuenta, forma de pago y partida usadas, para teclear menos.",
        "! Antes de guardar, mira el aviso de confirmación: dice el número de asiento, el importe y la partida.",
    ])
    story.append(PageBreak())

    # --- Movil, Taskilla y recibos ---
    _cabecera_doc(story, e, "Móvil, Taskilla y recibos",
                  "Lo que se hace con el teléfono, en la secretaría y en la barra.")
    seccion(story, "Apunte rápido en el móvil", [
        "- Activa la vista móvil y se mantiene aunque cambies de apartado; solo se apaga si la apagas tú.",
        "- Registrar es el apunte rápido, con botones directos a Inicio, Libro Diario, Presupuestos y Configuración, y botón «Apunte rápido» para volver de un toque.",
        "- Editar un asiento se hace en su propia tarjeta, ahí mismo, sin buscar paneles ni teclear números.",
    ])
    seccion(story, "Cierre de La Taskilla Sixtina", [
        "- Al terminar la noche se meten cuatro cantidades: fondo de cambio al abrir, efectivo contado (incluido el fondo), tarjeta o Bizum y gastos pagados de caja.",
        "- La aplicación calcula sola la venta real: contado menos fondo más gastos, y la venta total con la tarjeta. Antes de guardar dice si cuadra o cuánto falta.",
        "- El fondo ni entra ni sale de la hermandad y no genera asiento: ya estaba en caja y se queda para el jueves siguiente.",
        "- Al guardar solo se asientan la venta en efectivo, la tarjeta y los gastos, ya clasificados en su partida.",
    ])
    seccion(story, "Recibos", [
        "- Cada recibo sale en medio folio, dos ejemplares en un folio blanco con línea de corte, para no gastar tinta en fondos.",
        "- El ejemplar de quien paga o cobra va simplificado, sin datos internos; el de la hermandad va completo.",
        "- La cantidad sale en números y en letras, en negrita burdeos sobre blanco.",
    ])
    story.append(PageBreak())

    # --- Informes, copia y que no tocar ---
    _cabecera_doc(story, e, "Informes, copia y cuidados",
                  "Para el cabildo, para Palacio y para dormir tranquilo.")
    seccion(story, "Informes", [
        "- <b>Cabildo General:</b> informe anual en fondo blanco, con resumen, desglose por partidas, pendientes y firmas.",
        "- <b>Presupuestario global:</b> presupuestado frente a ejecutado, con diferencia y semáforos.",
        "- <b>Libro Diario:</b> buscador por concepto, partida o importe, filtros y extracto en PDF.",
        "- <b>Excel editable:</b> los importes se pueden tocar y los totales recalculan solos.",
        "- <b>Impreso oficial de Palacio:</b> en el formato de la Archidiócesis, tal cual, sin escudo de la hermandad. Ese documento no se toca.",
        "! Los archivos solo se fabrican al tocar «Preparar»; después se descargan con fecha y hora en el nombre, para no abrir uno viejo.",
    ])
    seccion(story, "Copia de seguridad", [
        "- En Configuración y Respaldos, «Preparar BACKUP INTEGRAL» crea la copia completa con los tickets. Descárgala y guárdala fuera de la aplicación.",
        "- La tarjeta de última copia dice si estás cubierto o si toca hacer copia.",
    ])
    seccion(story, "Qué no tocar sin confirmación", [
        "- Restaurar una copia, la puesta a cero, el cierre anual, los saldos iniciales y el borrado definitivo.",
        "- Las contraseñas y los datos reales: antes de meterlos hay que cambiar las contraseñas y vaciar los datos de prueba, paso a paso y con confirmación.",
        "! Si algo no cuadra o sale un error, no se guarda nada a la fuerza: se apunta lo que dice la pantalla y se avisa a Mayordomía.",
    ])

    buf = io.BytesIO()
    doc = _doc_prof(buf, A4, "Manual de mayordomía · Desamparados")
    doc.build(story, onFirstPage=_marco_profesional,
              onLaterPages=_marco_profesional, canvasmaker=_CanvasNumerado)
    buf.seek(0)
    return buf
