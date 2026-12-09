"""
IMPUESTOS PDF → EXCEL
Procesa PDFs del formulario 331 (ReteICA), formulario 302 (ICA)
y formulario 350 (Retefuente DIAN) y llena el consolidado Excel.
"""
import re, os, threading
import tkinter as tk
from tkinter import filedialog, messagebox, ttk
import pdfplumber
import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils import get_column_letter

# ── COLORES CLARIQ ─────────────────────────────────────────────────────────────
PRIMARIO = "#0C3B70"
ACENTO   = "#17B8A6"
BG       = "#FEFEFE"
GRAFITO  = "#2C2C2A"
GRIS     = "#F0F2F5"
ROJO     = "#E53935"
VERDE    = "#2E7D32"

BIMESTRE_COL    = {1: "C", 2: "D", 3: "E", 4: "F", 5: "G", 6: "H"}
BIMESTRE_NOMBRE = {1: "I", 2: "II", 3: "III", 4: "IV", 5: "V", 6: "VI"}
FMT_PESOS = r'_-"$"\ * #,##0_-;\-"$"\ * #,##0_-;_-"$"\ * "-"_-;_-@_-'

# ── CONSTANTES IVA (Formulario 300 DIAN) ──────────────────────────────────────
CUATRIMESTRE_NOMBRE = {1: "I", 2: "II", 3: "III"}

# ── CONSTANTES RETEFUENTE (Formulario 350 DIAN) ────────────────────────────────
# Columna de inicio (índice 1-based) de cada mes en el consolidado
RETEFUENTE_MES_COL = {
    1: 3,  2: 11, 3: 19, 4: 27, 5: 35, 6: 43,
    7: 51, 8: 59, 9: 67, 10: 75, 11: 83, 12: 91,
}
RETEFUENTE_MES_NOMBRE = {
    1: "Enero", 2: "Febrero", 3: "Marzo", 4: "Abril",
    5: "Mayo", 6: "Junio", 7: "Julio", 8: "Agosto",
    9: "Septiembre", 10: "Octubre", 11: "Noviembre", 12: "Diciembre",
}
_MESES_ES = {
    "SEPTIEMBRE": 9, "FEBRERO": 2, "AGOSTO": 8, "OCTUBRE": 10,
    "NOVIEMBRE": 11, "DICIEMBRE": 12, "ENERO": 1, "MARZO": 3,
    "ABRIL": 4, "MAYO": 5, "JUNIO": 6, "JULIO": 7,
    "SEP": 9, "FEB": 2, "AGO": 8, "OCT": 10,
    "NOV": 11, "DIC": 12, "ENE": 1, "MAR": 3,
    "ABR": 4, "JUN": 6, "JUL": 7,
}
# Filas con hasta 4 códigos por mes (offsets 0,2,4,6)
_RETEFU_FILAS_DATOS  = list(range(8, 35))
# Filas de totales manuales: solo offset 6 (nat_ret_code) → offset 7 (nat_ret_val)
_RETEFU_FILAS_TOTAL  = [35, 37, 38, 39, 41, 43]
# Filas de fórmulas automáticas — no tocar
_RETEFU_FILAS_FORMULA = [36, 40, 42, 44]

# ── CONFIGURACIÓN POR TIPO ──────────────────────────────────────────────────────
TIPOS = {
    "RETEICA": {
        "titulo_excel": "CONSOLIDADO DE RETENCION EN LA FUENTE A TITULO DE ICA",
        "fila_cabecera": 8,
        "campos": [
            # (fila_excel, codigo_pdf, descripcion, es_formula, negrita)
            (9,  "BR", "BASE DE LA RETENCIÓN",                                          False, False),
            (10, "RP", "TOTAL DE RETENCIONES PRACTICADAS EN EL PERÍODO",                False, False),
            (11, "DR", "DESCUENTO POR DEVOLUCIÓN DE RETENCIONES",                       False, False),
            (12, "BH", "TOTAL DE RETENCIONES A DECLARAR (renglón 7 - renglón 8)",       True,  True),
            (13, "VS", "SANCIONES",                                                     False, False),
            (14, "HA", "TOTAL SALDO A CARGO",                                           True,  True),
            (15, "VP", "VALOR A PAGAR",                                                 True,  True),
        ],
        "formulas": {
            12: lambda c: f"=+{c}10-{c}11",
            14: lambda c: f"=+{c}12+{c}13",
            15: lambda c: f"=+{c}14",
        },
    },
    "ICA": {
        "titulo_excel": "CONSOLIDADO DE  ICA",
        "fila_cabecera": 9,
        "campos": [
            (10, "BA", "9. TOTAL INGRESOS ORDINARIOS Y EXTRAORDINARIOS DEL PERIODO",              False, False),
            (11, "BC", "10. TOTAL INGRESOS OBTENIDOS FUERA DEL DISTRITO CAPITAL",                 False, False),
            (12, "BT", "11. TOTAL INGRESOS BRUTOS OBTENIDOS EN EL DISTRITO CAPITAL (renglón 9 - 10)", True, True),
            (13, "BB", "12. MENOS INGRESOS POR DEVOLUCIONES, REBAJAS Y DESCUENTOS",               False, False),
            (14, "IE", "13. MENOS INGRESOS POR EXPORTACIONES",                                    False, False),
            (15, "AF", "14. MENOS INGRESOS POR VENTA DE ACTIVOS FIJOS",                           False, False),
            (16, "BD", "15. MENOS DEDUCCIONES, EXENCIONES Y ACTIVIDADES NO SUJETAS",              False, False),
            (17, "BE", "16. TOTAL INGRESOS NETOS GRAVABLES (renglón 11 menos 12, 13, 14 y 15)",   True,  True),
            (18, "IC", "17. IMPUESTO DE INDUSTRIA Y COMERCIO",                                    False, False),
            (19, "BF", "18. IMPUESTO DE AVISOS Y TABLEROS (15% de Renglón 17)",                   False, False),
            (20, "BG", "19. VALOR TOTAL DE UNIDADES COMERCIALES ADICIONALES",                     False, False),
            (21, "FU", "20. TOTAL IMPUESTO A CARGO (renglón 17 + renglón 18 + renglón 19)",       True,  True),
            (22, "BI", "21. VALOR RETENIDO A TITULO DE IMPUESTO DE INDUSTRIA Y COMERCIO",         False, False),
            (23, "VS", "22. SANCIONES",                                                           False, False),
            (24, "DT", "23. DESCUENTO TRIBUTARIO (Acuerdo 780 de 2020)",                          False, False),
            (25, "HA", "24. TOTAL SALDO A CARGO (renglón 20 - renglón 21 + renglón 22 - renglón 23", True, True),
        ],
        "formulas": {
            12: lambda c: f"=+{c}10-{c}11",
            17: lambda c: f"=+{c}12-{c}13-{c}14-{c}15-{c}16",
            21: lambda c: f"=+{c}18+{c}19+{c}20",
            25: lambda c: f"=+{c}21-{c}22+{c}23-{c}24",
        },
    },
}


# ── LÓGICA PDF ─────────────────────────────────────────────────────────────────
def extraer_periodo(texto: str) -> int | None:
    for linea in texto.split("\n"):
        if "PERIODO" in linea:
            m = re.search(r"(\d)\s+X", linea)
            if m:
                return int(m.group(1))
    return None


def extraer_valor(texto: str, codigo: str) -> int:
    m = re.search(rf'\b{codigo}\b\s+([\d,]+)', texto)
    return int(m.group(1).replace(",", "")) if m else 0


def extraer_encabezado_pdf(ruta_pdf: str) -> dict:
    """Extrae razón social, NIT y año del encabezado de un formulario DIAN."""
    try:
        with pdfplumber.open(ruta_pdf) as pdf:
            texto = pdf.pages[0].extract_text() or ""
    except Exception:
        return {}
    info = {}
    # Razón social: línea después de "Razón social" o "11."
    m = re.search(r'[Rr]az[oó]n\s+[Ss]ocial\s*[\n\r]+([^\n\r]{3,80})', texto)
    if not m:
        m = re.search(r'11\.\s*[^\n\r]*[\n\r]+([^\n\r]{3,80})', texto)
    if m:
        info["razon_social"] = m.group(1).strip()
    # NIT: 9 dígitos consecutivos en el área del encabezado
    for pat in [r'NIT[^0-9]*(\d{9,10})', r'\b(\d{9})\b']:
        m = re.search(pat, texto[:600])
        if m:
            info["nit"] = m.group(1)
            break
    # Año fiscal (4 dígitos 20xx)
    m = re.search(r'\b(20\d{2})\b', texto[:600])
    if m:
        info["anio"] = int(m.group(1))
    return info


def extraer_datos_pdf(ruta_pdf: str, tipo: str) -> dict:
    with pdfplumber.open(ruta_pdf) as pdf:
        texto = "\n".join(p.extract_text() or "" for p in pdf.pages)

    cfg    = TIPOS[tipo]
    datos  = {"bimestre": extraer_periodo(texto)}
    for fila, codigo, _, es_formula, _ in cfg["campos"]:
        datos[codigo] = extraer_valor(texto, codigo)
    return datos


# ── LÓGICA PDF IVA (Formulario 300 DIAN) ──────────────────────────────────────
def extraer_bimestre_iva_words(words: list) -> int | None:
    """Extrae el período (campo 3) del encabezado del Formulario 300 por coordenadas."""
    # Localiza la palabra "Período" en el encabezado (top < 100)
    periodo_word = None
    for w in words:
        if float(w["top"]) < 100 and re.search(r'per[ií]odo', w["text"], re.IGNORECASE):
            periodo_word = w
            break
    if periodo_word is None:
        return None
    pt  = float(periodo_word["top"])
    px1 = float(periodo_word["x1"])
    # Primer dígito 1-6 a la derecha de "Período" en la misma línea
    candidatos = sorted(
        [w for w in words
         if abs(float(w["top"]) - pt) < 15 and float(w["x0"]) > px1],
        key=lambda w: float(w["x0"]),
    )
    for w in candidatos:
        t = w["text"].strip()
        if re.match(r'^[1-6]$', t):
            return int(t)
    return None


def extraer_periodicidad_iva_words(words: list) -> str | None:
    """Detecta BIMESTRAL o CUATRIMESTRAL del campo 24 del Formulario 300."""
    for w in words:
        t = w["text"].lower()
        if "cuatrimestral" in t:
            return "CUATRIMESTRAL"
        if "bimestral" in t:
            return "BIMESTRAL"
    return None


def extraer_datos_iva(ruta_pdf: str) -> dict:
    """Extrae todos los campos de datos del Formulario 300 (IVA) por coordenadas."""
    with pdfplumber.open(ruta_pdf) as pdf:
        page      = pdf.pages[0]
        words_raw = page.extract_words(x_tolerance=3, y_tolerance=3)

    datos = {
        "periodo":      extraer_bimestre_iva_words(words_raw),
        "periodicidad": extraer_periodicidad_iva_words(words_raw),
    }

    # Todos los campos de dato del Formulario 300 (excluye los calculados por fórmula)
    CAMPOS = {
        27, 28, 29, 30, 31, 32, 33, 34, 35, 36, 37, 38, 39, 40,
        42,
        44, 45, 46, 47, 48, 49,
        50, 51, 52, 53, 54,
        56,
        58, 59, 60, 61, 62, 63, 64, 65, 66,
        68, 69, 70, 71, 72, 73, 74, 75, 76,
        78, 79, 80,
        83, 84, 85, 87, 89, 90, 91, 92,
    }
    wlist = [(float(w["x0"]), float(w["top"]), w["text"], float(w["x1"]))
             for w in words_raw]

    for x0, top, text, x1 in wlist:
        clean = text.replace(",", "").replace(".", "")
        if not (clean.isdigit() and 1 <= len(clean) <= 2):
            continue
        num = int(clean)
        if num not in CAMPOS or num in datos:
            continue

        # Estrategia 1: valor a la DERECHA en la misma línea
        derechas = sorted(
            [(wx0, wtext) for (wx0, wt, wtext, _) in wlist
             if abs(wt - top) < 8 and wx0 > x1],
            key=lambda w: w[0],
        )
        for _, vtext in derechas:
            vclean = vtext.replace(",", "")
            if vclean.isdigit():
                vval = int(vclean)
                if not (1 <= vval <= 200):
                    datos[num] = vval
                    break

        if num in datos:
            continue

        # Estrategia 2: valor en la línea SUPERIOR (etiqueta partida en 2 líneas)
        arriba = sorted(
            [(top - wt, wx0, wtext) for (wx0, wt, wtext, _) in wlist
             if 4 < (top - wt) < 20 and abs(wx0 - x0) < 300],
        )
        for _, _, vtext in arriba:
            vclean = vtext.replace(",", "")
            if vclean.isdigit():
                vval = int(vclean)
                if not (1 <= vval <= 200):
                    datos[num] = vval
                    break

    return datos


# ── LÓGICA PDF RETEFUENTE (Formulario 350) ─────────────────────────────────────
def extraer_mes_retefuente(texto: str, nombre_archivo: str = "",
                           tables: list | None = None) -> int | None:
    texto_up = texto.upper()

    # 1. Tablas: busca la fila con "Período" en TODAS las tablas.
    #    Para Oct/Nov/Dic el período va partido: '3. Período 1' + '0'/'1'/'2'
    #    → hay que extraer el dígito final de la celda "per" y concatenarlo con
    #    el contenido de la siguiente celda numérica.
    if tables:
        for table in tables:
            for row in table:
                cells_idx = [(j, c) for j, c in enumerate(row) if c and c.strip()]
                for j, cell in cells_idx:
                    if "per" not in cell.lower():
                        continue
                    # Dígito(s) al final de la celda "per" (p.ej. "1" en "3. Período 1")
                    trailing_m = re.search(r'(\d+)\s*$', cell.strip())
                    trailing = trailing_m.group(1) if trailing_m else ""

                    after = [v.strip() for k, v in cells_idx if k > j]

                    # a) Combinar trailing + primera celda siguiente
                    if trailing:
                        for raw in after:
                            try:
                                combined = int(trailing + raw)
                                if 1 <= combined <= 12:
                                    return combined
                            except (ValueError, AttributeError):
                                pass

                    # b) Cada celda siguiente por sí sola
                    for raw in after:
                        try:
                            n = int(raw)
                            if 1 <= n <= 12:
                                return n
                        except (ValueError, AttributeError):
                            pass
                    break

    # 2. "MES 01" o "MES: 1" en texto plano
    m = re.search(r'\bMES\s*[:\-]?\s*0?(\d{1,2})\b', texto_up)
    if m:
        n = int(m.group(1))
        if 1 <= n <= 12:
            return n

    # 3. Nombre del mes completo en texto (con límites de palabra)
    for nombre, num in sorted(_MESES_ES.items(), key=lambda x: -len(x[0])):
        if re.search(rf'\b{nombre}\b', texto_up):
            return num

    # 4. Nombre del mes en el nombre del archivo (muy fiable para estos archivos)
    nombre_up = nombre_archivo.upper()
    for nombre, num in sorted(_MESES_ES.items(), key=lambda x: -len(x[0])):
        if re.search(rf'\b{nombre}\b', nombre_up):
            return num

    return None


def extraer_datos_retefuente(ruta_pdf: str) -> dict:
    """
    Lee el PDF Formulario 350 usando coordenadas espaciales.
    El F350 separa los códigos de campo y sus valores en columnas distintas,
    por lo que el regex sobre texto plano no funciona.
    Se usa extract_words() para encontrar el valor a la DERECHA de cada código.
    """
    with pdfplumber.open(ruta_pdf) as pdf:
        page = pdf.pages[0]
        words_raw = page.extract_words(x_tolerance=3, y_tolerance=3)
        texto     = page.extract_text() or ""
        tables    = page.extract_tables() or []

    nombre = os.path.basename(ruta_pdf)

    # ── Detección del mes ──
    mes = extraer_mes_retefuente(texto, nombre, tables or None)
    datos = {"mes": mes}

    # ── Extracción de valores por posición espacial ──
    # Para cada código de campo válido, busca el primer número a su derecha
    # en el mismo renglón (tolerancia vertical 8 pt) que NO sea también un código.
    wlist = [(float(w["x0"]), float(w["top"]), w["text"], float(w["x1"]))
             for w in words_raw]

    codigos_en_pdf = []   # para diagnóstico
    for x0, top, text, x1 in wlist:
        clean = text.replace(",", "").replace(".", "")
        if not (clean.isdigit() and 2 <= len(clean) <= 3):
            continue
        num = int(clean)
        if not (29 <= num <= 138):
            continue
        codigos_en_pdf.append(num)

        # Palabras a la derecha en el mismo renglón, tolerancia 8 pt
        derechas = sorted(
            [(wx0, wtext)
             for (wx0, wt, wtext, _) in wlist
             if abs(wt - top) < 8 and wx0 > x1],
            key=lambda w: w[0],
        )
        for _, vtext in derechas:
            vclean = vtext.replace(",", "").replace(".", "")
            if vclean.isdigit():
                vnum = int(vclean)
                if not (29 <= vnum <= 138):   # es un valor, no otro código
                    datos[num] = vnum
                    break

    # Guardar diagnóstico: cuántos códigos se detectaron en el PDF
    datos["_codigos_encontrados"] = len(codigos_en_pdf)
    return datos


def _crear_excel_retefuente(ruta: str, razon_social: str = "",
                            nit: str = "", anio: int = 2025):
    """Crea el consolidado RETEFUENTE vacío con toda la estructura del Formulario 350."""
    azul  = "0C3B70"
    verde = "17B8A6"
    gris  = "D9E1F2"
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "RETEFUENTE"
    brd = _borde()

    for ref, val in [("B1", razon_social),
                     ("B2", nit),
                     ("B3", f"CONSOLIDADO RETENCIÓN EN LA FUENTE {anio}")]:
        ws[ref].value = val
        ws[ref].font  = Font(bold=True, size=11)

    # ── Cabeceras filas 5-7 ─────────────────────────────────────────────────────
    # Col B: "CONCEPTO" mergeado en las 3 filas de cabecera
    ws.merge_cells("B5:B7")
    cb = ws["B5"]
    cb.value = "CONCEPTO"
    cb.font = Font(bold=True, color="FFFFFF", size=9)
    cb.fill = PatternFill("solid", fgColor=azul)
    cb.alignment = Alignment(horizontal="center", vertical="center")
    cb.border = brd
    ws.row_dimensions[5].height = 18
    ws.row_dimensions[6].height = 18
    ws.row_dimensions[7].height = 44

    for mes_num, ci in list(RETEFUENTE_MES_COL.items()) + [(None, 99)]:
        es_consol = mes_num is None
        fgr5 = verde if es_consol else azul
        nombre_sec = "CONSOLIDADO" if es_consol else RETEFUENTE_MES_NOMBRE[mes_num].upper()

        # Fila 5: nombre del mes o CONSOLIDADO, mergeado sobre las 8 columnas
        ws.merge_cells(start_row=5, start_column=ci, end_row=5, end_column=ci + 7)
        c = ws.cell(row=5, column=ci, value=nombre_sec)
        c.font = Font(bold=True, color="FFFFFF", size=9)
        c.fill = PatternFill("solid", fgColor=fgr5)
        c.alignment = Alignment(horizontal="center", vertical="center")

        # Fila 6: agrupaciones "A personas jurídicas" y "A personas naturales"
        for off_ini, off_fin, txt_gr in [(0, 3, "A personas jurídicas"),
                                          (4, 7, "A personas naturales")]:
            ws.merge_cells(start_row=6, start_column=ci + off_ini,
                           end_row=6, end_column=ci + off_fin)
            c = ws.cell(row=6, column=ci + off_ini, value=txt_gr)
            c.font = Font(bold=True, size=8, color="FFFFFF")
            c.fill = PatternFill("solid", fgColor="2C2C2A")
            c.alignment = Alignment(horizontal="center", vertical="center")

        # Fila 7: fondo oscuro en todas + descripción en columnas de valor
        for off in range(8):
            c7 = ws.cell(row=7, column=ci + off)
            c7.fill = PatternFill("solid", fgColor="2C2C2A")
            c7.border = brd
        for off, txt in [
            (1, "Base sujeta a retención\npara pagos o abonos en cuenta"),
            (3, "Retenciones a título de renta"),
            (5, "Base sujeta a retención\npara pagos o abonos en cuenta"),
            (7, "Retenciones a título de renta"),
        ]:
            c = ws.cell(row=7, column=ci + off, value=txt)
            c.font = Font(bold=True, size=7, color="FFFFFF")
            c.alignment = Alignment(horizontal="center", vertical="center",
                                    wrap_text=True)

    # Conceptos filas 8-34
    conceptos = [
        (8,  "Rentas de trabajo",                   None, None,  77,   93),
        (9,  "Pensiones",                            None, None,  78,   94),
        (10, "Honorarios",                            29,   42,   79,   95),
        (11, "Comisiones",                            30,   43,   80,   96),
        (12, "Servicios",                             31,   44,   81,   97),
        (13, "Rendimientos financieros",              32,   45,   82,   98),
        (14, "Arrendamientos",                        33,   46,   83,   99),
        (15, "Regalías",                              34,   47,   84,  100),
        (16, "Dividendos y participaciones",          35,   48,   85,  101),
        (17, "Compras generales",                     36,   49,   86,  102),
        (18, "Transacciones con tarjetas",            37,   50,   87,  103),
        (19, "Contratos de construcción",             38,   51,   88,  104),
        (20, "Enajenación de activos fijos",         None, None,  89,  105),
        (21, "Loterías, rifas y similares",           39,   52,   90,  106),
        (22, "Hidrocarburos y demás productos min.",  40,   53,   91,  107),
        (23, "Otros pagos",                           41,   54,   92,  108),
        (24, "Pagos al exterior sin convenio",        55,   57,  109,  111),
        (25, "Pagos al exterior con convenio",        56,   58,  110,  112),
        (26, "Autorret. - Exonerados de aportes",     59,   68, None, None),
        (27, "Autorret. - Ventas",                    60,   69,  113,  121),
        (28, "Autorret. - Honorarios",                61,   70,  114,  122),
        (29, "Autorret. - Comisiones",                62,   71,  115,  123),
        (30, "Autorret. - Servicios",                 63,   72,  116,  124),
        (31, "Autorret. - Rendimientos financieros",  64,   73,  117,  125),
        (32, "Autorret. - Hidrocarburos voluntarios", 65,   74,  118,  126),
        (33, "Autorret. - Rendimientos (otros)",      66,   75,  119,  127),
        (34, "Autorret. - Otros conceptos",           67,   76,  120,  128),
    ]
    for fila, label, c_jb, c_jr, c_nb, c_nr in conceptos:
        ws.cell(row=fila, column=2, value=label).border = brd
        codigos = [(0, c_jb), (2, c_jr), (4, c_nb), (6, c_nr)]
        for ci in RETEFUENTE_MES_COL.values():
            for off, cod in codigos:
                if cod is not None:
                    cc = ws.cell(row=fila, column=ci + off, value=cod)
                    cc.fill = PatternFill("solid", fgColor=gris)
                    cc.font = Font(size=7)
                    cc.border = brd
                vc = ws.cell(row=fila, column=ci + off + 1, value=0 if cod is not None else None)
                vc.number_format = FMT_PESOS
                vc.border = brd
        # CONSOLIDADO
        for off, cod in codigos:
            if cod is not None:
                ws.cell(row=fila, column=99 + off, value=cod).fill = PatternFill("solid", fgColor=gris)
                val_cols = [get_column_letter(mc + off + 1) for mc in RETEFUENTE_MES_COL.values()]
                vc = ws.cell(row=fila, column=99 + off + 1,
                             value="=+" + "+".join(f"{c}{fila}" for c in val_cols))
                vc.number_format = FMT_PESOS
                vc.border = brd

    # Sección de totales filas 35-44
    totales = [
        (35, 129, "Menos: Retenciones en exceso o indebidas (renta)",   False, None),
        (36, 130, "Total retenciones renta y complementarios",           True,
            lambda ci: (f"=SUM({get_column_letter(ci+3)}8:{get_column_letter(ci+3)}34)"
                        f"+SUM({get_column_letter(ci+7)}8:{get_column_letter(ci+7)}34)")),
        (37, 131, "IVA - A responsables del impuesto sobre las ventas",  False, None),
        (38, 132, "IVA - Servicios a no residentes",                     False, None),
        (39, 133, "Menos: Retenciones IVA en exceso o indebidas",        False, None),
        (40, 134, "Total retenciones IVA",                               True,
            lambda ci: (f"=+{get_column_letter(ci+7)}37"
                        f"+{get_column_letter(ci+7)}38"
                        f"-{get_column_letter(ci+7)}39")),
        (41, 135, "Retenciones impuesto timbre nacional",                False, None),
        (42, 136, "Total retenciones",                                   True,
            lambda ci: (f"=+{get_column_letter(ci+7)}36"
                        f"+{get_column_letter(ci+7)}40")),
        (43, 137, "Más: Sanciones",                                      False, None),
        (44, 138, "Total retenciones más sanciones",                     True,
            lambda ci: (f"=+{get_column_letter(ci+7)}42"
                        f"+{get_column_letter(ci+7)}43")),
    ]
    for fila, campo, label, es_formula, fn in totales:
        lc = ws.cell(row=fila, column=2, value=label)
        lc.font = Font(bold=es_formula)
        lc.border = brd
        for ci in RETEFUENTE_MES_COL.values():
            cc = ws.cell(row=fila, column=ci + 6, value=campo)
            cc.fill = PatternFill("solid", fgColor=gris)
            cc.font = Font(size=7)
            cc.border = brd
            vc = ws.cell(row=fila, column=ci + 7)
            vc.value = fn(ci) if es_formula else 0
            vc.number_format = FMT_PESOS
            vc.font = Font(bold=es_formula)
            vc.border = brd
        # CONSOLIDADO totales
        ws.cell(row=fila, column=99 + 6, value=campo).fill = PatternFill("solid", fgColor=gris)
        val_cols = [get_column_letter(mc + 7) for mc in RETEFUENTE_MES_COL.values()]
        vc = ws.cell(row=fila, column=99 + 7,
                     value="=+" + "+".join(f"{c}{fila}" for c in val_cols))
        vc.number_format = FMT_PESOS
        vc.font = Font(bold=es_formula)

    # Anchos de columna
    ws.column_dimensions["B"].width = 44
    for ci in list(RETEFUENTE_MES_COL.values()) + [99]:
        for off in range(8):
            ws.column_dimensions[get_column_letter(ci + off)].width = 5 if off % 2 == 0 else 13

    # Marco exterior grueso por cada mes y por el consolidado (filas 5-44)
    for ci in list(RETEFUENTE_MES_COL.values()) + [99]:
        _marco_mes(ws, ci, ci + 7, 5, 44)

    wb.save(ruta)


def escribir_excel_retefuente(ruta_excel: str, datos: dict) -> str:
    """Escribe los valores del mes en el Excel consolidado del usuario."""
    mes = datos.get("mes")
    if mes not in RETEFUENTE_MES_COL:
        return f"Mes inválido o no detectado: {mes}"

    if not os.path.exists(ruta_excel):
        _crear_excel_retefuente(ruta_excel)

    col_inicio = RETEFUENTE_MES_COL[mes]
    wb = openpyxl.load_workbook(ruta_excel)
    ws = wb.active
    escritos = 0

    for fila in _RETEFU_FILAS_DATOS:
        for off_code in (0, 2, 4, 6):
            code_cell = ws.cell(row=fila, column=col_inicio + off_code)
            if isinstance(code_cell.value, (int, float)) and code_cell.value:
                campo = int(code_cell.value)
                val_cell = ws.cell(row=fila, column=col_inicio + off_code + 1)
                val_cell.value = datos.get(campo, 0)
                val_cell.number_format = FMT_PESOS
                escritos += 1

    for fila in _RETEFU_FILAS_TOTAL:
        code_cell = ws.cell(row=fila, column=col_inicio + 6)
        if isinstance(code_cell.value, (int, float)) and code_cell.value:
            campo = int(code_cell.value)
            val_cell = ws.cell(row=fila, column=col_inicio + 7)
            val_cell.value = datos.get(campo, 0)
            val_cell.number_format = FMT_PESOS
            escritos += 1

    wb.save(ruta_excel)
    return f"Mes {RETEFUENTE_MES_NOMBRE[mes]} actualizado ({escritos} celdas escritas)"


# ── LÓGICA EXCEL ───────────────────────────────────────────────────────────────
def _borde():
    s = Side(style="thin")
    return Border(left=s, right=s, top=s, bottom=s)


def _marco_mes(ws, col_ini: int, col_fin: int, fila_ini: int, fila_fin: int):
    """Marco exterior grueso alrededor del bloque de un mes, conservando bordes internos."""
    grueso = Side(style="medium")
    delgado = Side(style="thin")
    for fila in range(fila_ini, fila_fin + 1):
        for col in range(col_ini, col_fin + 1):
            c = ws.cell(row=fila, column=col)
            b = c.border
            izq = grueso if col == col_ini  else (b.left   or delgado)
            der = grueso if col == col_fin  else (b.right  or delgado)
            arr = grueso if fila == fila_ini else (b.top   or delgado)
            aba = grueso if fila == fila_fin else (b.bottom or delgado)
            c.border = Border(left=izq, right=der, top=arr, bottom=aba)


_IVA_FILAS = [
    # (fila, col_txt, concepto, campo, patron_formula o None)
    # col_txt: 4=col D, 6=col F.  patron_formula usa {c} para la letra de columna.
    (6,  4, "Por operaciones gravadas al 5%",                                   27, None),
    (7,  4, "Por operaciones gravadas a la tarifa general",                     28, None),
    (8,  4, "A.I.U por operaciones gravadas (Base gravable especial)",          29, None),
    (9,  4, "Por exportacion de bienes",                                        30, None),
    (10, 4, "Por exportacion de servicios",                                     31, None),
    (11, 4, "Por ventas a sociedades de comercializacion internacional",        32, None),
    (12, 4, "Por ventas a zonas francas",                                       33, None),
    (13, 4, "Por juegos de suerte y azar",                                      34, None),
    (14, 4, "Por operaciones exentas (Arts. 477, 478, 481 E.T.)",               35, None),
    (15, 4, "Por venta de cerveza de produccion nacional o similar",            36, None),
    (16, 4, "Por venta de gaseosas y similares",                                37, None),
    (17, 4, "Por venta de licores, aperitivos, vinos y similares",              38, None),
    (18, 4, "Por operaciones excluidas",                                        39, None),
    (19, 4, "Por operaciones no gravadas",                                      40, None),
    (20, 4, "Total Ingresos brutos (sume 27 a 40)",                            41, "=SUM({c}6:{c}19)"),
    (21, 4, "Devoluciones en ventas anuladas, rescindidas o resueltas",        42, None),
    (22, 4, "Total Ingresos netos recibidos durante el periodo",               43, "={c}20-{c}21"),
    (23, 6, "De bienes gravados a la tarifa del 5%",                           44, None),
    (24, 6, "De bienes gravados a la tarifa general",                          45, None),
    (25, 6, "De bienes y servicios gravados provenientes de zonas francas",    46, None),
    (26, 6, "De bienes no gravados",                                           47, None),
    (27, 6, "De bienes excluidos, exentos y no gravados",                      48, None),
    (28, 6, "De servicios",                                                    49, None),
    (29, 6, "De bienes gravados a la tarifa del 5%",                           50, None),
    (30, 6, "De bienes gravados a la tarifa general",                          51, None),
    (31, 6, "De servicios gravados a la tarifa del 5%",                        52, None),
    (32, 6, "De servicios gravados a la tarifa general",                       53, None),
    (33, 6, "De bienes y servicios excluidos, exentos y no gravados",          54, None),
    (34, 4, "Total Compras e importaciones brutas",                            55, "=SUM({c}29:{c}33)+{c}28"),
    (35, 4, "Devoluciones en compras anuladas, rescindidas o resueltas",       56, None),
    (36, 4, "Total compras netas realizadas durante el periodo",               57, "={c}34-{c}35"),
    (37, 6, "A la tarifa del 5%",                                              58, None),
    (38, 6, "A la tarifa general",                                             59, None),
    (39, 6, "Sobre AIU en operaciones gravadas (base gravable especial)",      60, None),
    (40, 6, "En juegos de suerte y azar",                                      61, None),
    (41, 6, "En venta de cerveza de produccion nacional o similar",            62, None),
    (42, 6, "En venta de gaseosas y similares",                                63, None),
    (43, 6, "En venta de licores, aperitivos, vinos y similares",              64, None),
    (44, 6, "En retiro de inventario para activos fijos y consumo",            65, None),
    (45, 6, "IVA recuperado en devoluciones en compras anuladas",              66, None),
    (46, 6, "Total impuesto generado por operaciones",                         67, "=SUM({c}37:{c}45)"),
    (47, 6, "Por importaciones gravadas a la tarifa del 5%",                   68, None),
    (48, 6, "Por importaciones gravadas a la tarifa general",                  69, None),
    (49, 6, "De bienes y servicios gravados provenientes de zonas francas",    70, None),
    (50, 6, "Por compras de bienes gravados a la tarifa del 5%",               71, None),
    (51, 6, "Por compras de bienes gravados a la tarifa general",              72, None),
    (52, 6, "Por licores, aperitivos, vinos y similares",                      73, None),
    (53, 6, "Por servicios gravados a la tarifa del 5%",                       74, None),
    (54, 6, "Por servicios gravados a la tarifa general",                      75, None),
    (55, 6, "Descuento IVA exploracion hidrocarburos Art. 485-2 E.T.",        76, None),
    (56, 6, "Total impuesto pagado o facturado (sume 68 a 76)",               77, "=SUM({c}47:{c}55)"),
    (57, 6, "IVA retenido por servicios prestados por domiciliarios",         78, None),
    (58, 6, "IVA resultante por devoluciones en ventas anuladas",             79, None),
    (59, 6, "Ajuste impuestos descontables (perdidas, hurto, castigo)",       80, None),
    (60, 6, "Total impuestos descontables",                                    81, "=SUM({c}56:{c}59)"),
    (61, 4, "Saldo a pagar por el periodo fiscal",                             82, "={c}46-{c}60"),
    (62, 4, "Saldo a favor del periodo fiscal",                                83, None),
    (63, 4, "Saldo a favor del periodo fiscal anterior",                       84, None),
    (64, 4, "Retenciones por IVA que le practicaron",                         85, None),
    (65, 4, "Saldo a pagar por impuesto",                                      86, "={c}61-{c}64"),
    (66, 4, "Sanciones",                                                       87, None),
    (67, 4, "Total saldo a pagar por este periodo",                            88, "={c}65+{c}66"),
    (68, 4, "Total saldo a favor por este periodo",                            89, None),
    (69, 4, "Saldo susceptible a devolucion y/o compensacion",                90, None),
    (70, 4, "Saldo a favor susceptible de ser devuelto y/o compensado",       91, None),
    (71, 4, "Saldo a favor sin derecho a devolucion",                          92, None),
]

_IVA_CATEGORIAS = [
    # (fila_inicio, fila_fin, col, etiqueta)
    (6,  22, 2, "Ingresos"),
    (23, 36, 2, "Compras"),
    (23, 28, 4, "Importaciones"),
    (29, 33, 4, "Nacionales"),
    (37, 68, 2, "Liquidación privada"),
    (37, 46, 4, "Impuesto generado"),
    (47, 60, 4, "Impuesto descontable"),
    (69, 71, 2, "Control de saldos"),
]


def _crear_excel_iva(ruta: str, periodicidad: str = "BIMESTRAL"):
    """Crea el consolidado IVA vacío (bimestral 6 cols o cuatrimestral 3 cols)."""
    if periodicidad == "BIMESTRAL":
        n_per   = 6
        nom_per = {i: f"BIMESTRE {BIMESTRE_NOMBRE[i]}" for i in range(1, 7)}
    else:
        n_per   = 3
        nom_per = {i: f"CUATRIMESTRE {CUATRIMESTRE_NOMBRE[i]}" for i in range(1, 4)}

    # Columnas de datos: P=16 … (15+n_per); total = 16+n_per
    col_total      = 16 + n_per
    last_data_col  = get_column_letter(15 + n_per)
    total_col_ltr  = get_column_letter(col_total)

    azul     = "0C3B70"
    verde    = "17B8A6"
    blanco   = "FFFFFF"
    gris_tot = "D9D9D9"   # gris para totales
    brd = _borde()

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "CONSOLIDADO IVA"

    # ── Título ─────────────────────────────────────────────────────────────────
    ws.merge_cells(f"B1:{total_col_ltr}1")
    c = ws["B1"]
    c.value     = f"ANEXO DECLARACIONES DE IVA  —  {periodicidad}"
    c.font      = Font(bold=True, color=blanco, size=12)
    c.fill      = PatternFill("solid", fgColor="1F4E79")
    c.alignment = Alignment(horizontal="center", vertical="center")
    c.border    = brd
    ws.row_dimensions[1].height = 22

    ws.merge_cells(f"B2:{total_col_ltr}2")
    c = ws["B2"]
    c.value     = 2025
    c.font      = Font(bold=True, color=blanco, size=11)
    c.fill      = PatternFill("solid", fgColor="2E75B6")
    c.alignment = Alignment(horizontal="center", vertical="center")
    c.border    = brd
    ws.row_dimensions[2].height = 16

    # ── Encabezados de columna (fila 4) ────────────────────────────────────────
    ws.row_dimensions[4].height = 32
    ws.merge_cells("B4:O4")
    c = ws["B4"]
    c.value     = "CONCEPTO"
    c.font      = Font(bold=True, color=blanco)
    c.fill      = PatternFill("solid", fgColor=azul)
    c.alignment = Alignment(horizontal="center", vertical="center")
    c.border    = brd

    for i in range(1, n_per + 1):
        c = ws.cell(row=4, column=15 + i, value=nom_per[i])
        c.font      = Font(bold=True, color=blanco)
        c.fill      = PatternFill("solid", fgColor=azul)
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border    = brd
        ws.column_dimensions[get_column_letter(15 + i)].width = 18

    c = ws.cell(row=4, column=col_total, value="TOTAL DECLARACIONES")
    c.font      = Font(bold=True, color=blanco)
    c.fill      = PatternFill("solid", fgColor=verde)
    c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    c.border    = brd
    ws.column_dimensions[total_col_ltr].width = 20

    # ── Datos (filas 6-71) ─────────────────────────────────────────────────────
    ws.column_dimensions["B"].width  = 18
    ws.column_dimensions["C"].width  = 4
    ws.column_dimensions["D"].width  = 20
    ws.column_dimensions["E"].width  = 4
    ws.column_dimensions["F"].width  = 50
    ws.column_dimensions["O"].width  = 6
    for ltr in "GHIJKLMN":
        ws.column_dimensions[ltr].width = 3

    for fila, col_txt, concepto, campo, patron in _IVA_FILAS:
        es_formula = patron is not None
        ws.row_dimensions[fila].height = 18

        # Concepto (col D o F), merge hasta col N
        c = ws.cell(row=fila, column=col_txt, value=concepto)
        c.font      = Font(bold=es_formula, size=9)
        c.fill      = PatternFill("solid", fgColor=gris_tot if es_formula else "FFFFFF")
        c.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
        c.border    = brd
        fin_merge = 14  # col N
        if col_txt < fin_merge:
            ws.merge_cells(start_row=fila, start_column=col_txt,
                           end_row=fila, end_column=fin_merge)

        # Número de campo (col O = 15)
        co = ws.cell(row=fila, column=15, value=campo)
        co.font      = Font(size=8)
        co.alignment = Alignment(horizontal="center", vertical="center")
        co.border    = brd

        # Datos por período
        for i in range(1, n_per + 1):
            col_i = 15 + i
            letra = get_column_letter(col_i)
            if patron:
                val = patron.replace("{c}", letra)
            else:
                val = 0
            cx = ws.cell(row=fila, column=col_i, value=val)
            cx.font         = Font(bold=es_formula, size=9)
            cx.fill         = PatternFill("solid", fgColor=gris_tot if es_formula else "FFFFFF")
            cx.alignment    = Alignment(horizontal="right", vertical="center")
            cx.border       = brd
            cx.number_format = FMT_PESOS

        # Total
        ct = ws.cell(row=fila, column=col_total,
                     value=f"=SUM(P{fila}:{last_data_col}{fila})")
        ct.font         = Font(bold=True, size=9)
        ct.fill         = PatternFill("solid", fgColor="E2EFDA")
        ct.alignment    = Alignment(horizontal="right", vertical="center")
        ct.border       = brd
        ct.number_format = FMT_PESOS

    # ── Etiquetas de categoría (col B y D) ────────────────────────────────────
    for fi, ff, col, etiqueta in _IVA_CATEGORIAS:
        c = ws.cell(row=fi, column=col, value=etiqueta)
        c.font      = Font(bold=True, color=blanco, size=9)
        c.fill      = PatternFill("solid", fgColor=azul if col == 2 else "2E75B6")
        c.alignment = Alignment(horizontal="center", vertical="center",
                                text_rotation=90, wrap_text=True)
        c.border    = brd
        if fi < ff:
            ws.merge_cells(start_row=fi, start_column=col,
                           end_row=ff, end_column=col + 1)

    wb.save(ruta)



def escribir_excel_iva(ruta: str, datos: dict, periodicidad: str) -> str:
    periodo = datos.get("periodo")
    n_max   = 6 if periodicidad == "BIMESTRAL" else 3
    if not periodo or not (1 <= periodo <= n_max):
        return f"Período inválido o no detectado: {periodo}"

    # Columna de datos: P=16 para período 1, Q=17 para 2, … U=21 para 6
    col_dato = 16 + (periodo - 1)

    if not os.path.exists(ruta):
        _crear_excel_iva(ruta, periodicidad)

    wb = openpyxl.load_workbook(ruta)
    ws = wb.active

    # Mapear número de campo (col O = 15) → fila
    campo_a_fila: dict[int, int] = {}
    for row_idx in range(1, ws.max_row + 1):
        val = ws.cell(row=row_idx, column=15).value
        if isinstance(val, (int, float)) and 1 <= int(val) <= 200:
            campo_a_fila[int(val)] = row_idx

    escritas = 0
    for campo, valor in datos.items():
        if campo == "periodo" or not isinstance(campo, int):
            continue
        fila = campo_a_fila.get(campo)
        if fila is None:
            continue
        cel = ws.cell(row=fila, column=col_dato)
        # No sobreescribir celdas con fórmula
        if isinstance(cel.value, str) and cel.value.startswith("="):
            continue
        cel.value         = valor
        cel.number_format = FMT_PESOS
        escritas += 1

    wb.save(ruta)
    noms     = BIMESTRE_NOMBRE if periodicidad == "BIMESTRAL" else CUATRIMESTRE_NOMBRE
    tipo_per = "Bimestre"      if periodicidad == "BIMESTRAL" else "Cuatrimestre"
    return f"{tipo_per} {noms[periodo]} actualizado ({escritas} celdas escritas)"


def _crear_excel(ruta: str, tipo: str, razon_social: str = "",
                 nit: str = "", anio: int = 2025):
    cfg  = TIPOS[tipo]
    azul = "0C3B70"
    wb   = openpyxl.Workbook()
    ws   = wb.active
    ws.title = tipo
    brd  = _borde()

    # Encabezado
    for ref, val in [("B2", razon_social),
                     ("B3", nit),
                     ("B4", cfg["titulo_excel"]),
                     ("B5", anio)]:
        c = ws[ref]
        c.value     = val
        c.font      = Font(bold=True, size=11)
        c.alignment = Alignment(horizontal="left")

    # Cabeceras tabla
    fila_cab = cfg["fila_cabecera"]
    for i, cab in enumerate(["CONCEPTO","BIMESTRE I","BIMESTRE II","BIMESTRE III",
                              "BIMESTRE IV","BIMESTRE V","BIMESTRE VI","CONSOLIDADO"], start=2):
        c = ws.cell(row=fila_cab, column=i, value=cab)
        c.font      = Font(bold=True, color="FFFFFF")
        c.fill      = PatternFill("solid", fgColor=azul)
        c.alignment = Alignment(horizontal="center", wrap_text=True)
        c.border    = brd

    # Filas de datos
    formulas = cfg["formulas"]
    for fila, codigo, concepto, es_formula, negrita in cfg["campos"]:
        c = ws.cell(row=fila, column=2, value=concepto)
        c.font   = Font(bold=negrita)
        c.border = brd
        for col_idx in range(3, 9):
            col_l = get_column_letter(col_idx)
            valor = formulas[fila](col_l) if es_formula else 0
            cx = ws.cell(row=fila, column=col_idx, value=valor)
            cx.border        = brd
            cx.number_format = FMT_PESOS
            if negrita:
                cx.font = Font(bold=True)
        # Consolidado
        ci = ws.cell(row=fila, column=9,
                     value=f"=+SUM(C{fila}:H{fila})")
        ci.border        = brd
        ci.number_format = FMT_PESOS
        if negrita:
            ci.font = Font(bold=True)

    ws.column_dimensions["B"].width = 56
    for col in ["C","D","E","F","G","H","I"]:
        ws.column_dimensions[col].width = 16
    wb.save(ruta)


def escribir_excel(ruta: str, datos: dict, tipo: str) -> str:
    bim = datos["bimestre"]
    if bim not in BIMESTRE_COL:
        return f"Bimestre inválido: {bim}"

    if not os.path.exists(ruta):
        _crear_excel(ruta, tipo)

    col = BIMESTRE_COL[bim]
    cfg = TIPOS[tipo]
    wb  = openpyxl.load_workbook(ruta)
    ws  = wb.active

    for fila, codigo, _, es_formula, _ in cfg["campos"]:
        if not es_formula:
            c = ws[f"{col}{fila}"]
            c.value         = datos[codigo]
            c.number_format = FMT_PESOS

    wb.save(ruta)
    return f"Bimestre {BIMESTRE_NOMBRE[bim]} actualizado en columna {col}"


# ── INTERFAZ ───────────────────────────────────────────────────────────────────
class App(tk.Tk):
    def __init__(self, on_volver=None):
        super().__init__()
        self._on_volver = on_volver
        self.title("IMPUESTOS PDF → EXCEL")
        self.resizable(False, False)
        self.configure(bg=BG)

        self._pdfs           = []
        self._guardar        = tk.StringVar()
        self._tipo           = tk.StringVar(value="RETEICA")

        self._build()
        self._center()
        self.protocol("WM_DELETE_WINDOW", self._volver_al_menu)

    def _volver_al_menu(self):
        self.destroy()
        if self._on_volver:
            self._on_volver()

    def _build(self):
        # ── Encabezado ──
        hdr = tk.Frame(self, bg=PRIMARIO, height=56)
        hdr.pack(fill="x")
        tk.Label(hdr, text="IMPUESTOS PDF → EXCEL",
                 font=("Segoe UI", 14, "bold"), bg=PRIMARIO, fg="white",
                 pady=14).pack(side="left", padx=20)

        body = tk.Frame(self, bg=BG, padx=24, pady=16)
        body.pack(fill="both", expand=True)

        # ── 0. Tipo de declaración ──
        self._seccion(body, "TIPO DE DECLARACIÓN")
        fr_tipo = tk.Frame(body, bg=BG)
        fr_tipo.pack(fill="x", pady=(4, 14))

        self._btn_reteica = tk.Button(
            fr_tipo, text="RETEICA", width=14,
            font=("Segoe UI", 10, "bold"), relief="flat", cursor="hand2", pady=8,
            command=lambda: self._set_tipo("RETEICA"))
        self._btn_reteica.pack(side="left")

        self._btn_ica = tk.Button(
            fr_tipo, text="ICA", width=14,
            font=("Segoe UI", 10, "bold"), relief="flat", cursor="hand2", pady=8,
            command=lambda: self._set_tipo("ICA"))
        self._btn_ica.pack(side="left", padx=(8, 0))

        self._btn_retefuente = tk.Button(
            fr_tipo, text="RETEFUENTE", width=14,
            font=("Segoe UI", 10, "bold"), relief="flat", cursor="hand2", pady=8,
            command=lambda: self._set_tipo("RETEFUENTE"))
        self._btn_retefuente.pack(side="left", padx=(8, 0))

        self._btn_iva = tk.Button(
            fr_tipo, text="IVA", width=14,
            font=("Segoe UI", 10, "bold"), relief="flat", cursor="hand2", pady=8,
            command=lambda: self._set_tipo("IVA"))
        self._btn_iva.pack(side="left", padx=(8, 0))


        # colores iniciales sin llamar _set_tipo (lbl_pdf aún no existe)
        self._btn_reteica.config(bg=PRIMARIO, fg="white")
        self._btn_ica.config(bg=GRIS, fg=GRAFITO)
        self._btn_retefuente.config(bg=GRIS, fg=GRAFITO)
        self._btn_iva.config(bg=GRIS, fg=GRAFITO)

        # ── 1. PDFs ──
        self._seccion(body, "1. ARCHIVOS PDF")
        fr_pdf = tk.Frame(body, bg=BG)
        fr_pdf.pack(fill="x", pady=(4, 4))
        self._boton(fr_pdf, "Seleccionar PDF(s)", self._sel_pdf, ACENTO).pack(side="left")
        self._boton(fr_pdf, "Seleccionar carpeta", self._sel_carpeta, PRIMARIO,
                    width=16).pack(side="left", padx=(8, 0))
        fr_pdf2 = tk.Frame(body, bg=BG)
        fr_pdf2.pack(fill="x", pady=(0, 10))
        self._lbl_pdf = tk.Label(fr_pdf2, text="Sin seleccionar", bg=BG,
                                 fg=GRAFITO, font=("Segoe UI", 9),
                                 wraplength=460, justify="left")
        self._lbl_pdf.pack(anchor="w")

        # ── 2. Guardar en ──
        self._lbl_sec_guardar = self._seccion(body, "2. GUARDAR EXCEL EN")
        fr_xls = tk.Frame(body, bg=BG)
        fr_xls.pack(fill="x", pady=(4, 10))
        self._btn_guardar = self._boton(fr_xls, "Elegir ubicación", self._sel_guardar,
                                        PRIMARIO, width=16)
        self._btn_guardar.pack(side="left")
        tk.Entry(fr_xls, textvariable=self._guardar, width=40,
                 font=("Segoe UI", 9), bd=1, relief="solid",
                 fg=GRAFITO, bg=GRIS).pack(side="left", padx=(10, 0), ipady=4)

        # Progreso
        self._prog = ttk.Progressbar(body, mode="indeterminate", length=460)
        self._prog.pack(fill="x", pady=(4, 0))

        # Log
        self._seccion(body, "RESULTADO")
        self._log = tk.Text(body, height=9, width=60,
                            font=("Consolas", 9), bg=GRIS, fg=GRAFITO,
                            bd=1, relief="solid", state="disabled", wrap="word")
        self._log.pack(fill="x", pady=(4, 10))
        self._log.tag_config("ok",    foreground=VERDE)
        self._log.tag_config("error", foreground=ROJO)
        self._log.tag_config("info",  foreground=PRIMARIO)

        # Botón procesar
        self._btn_proc = self._boton(body, "PROCESAR", self._procesar, PRIMARIO,
                                     width=20, font=("Segoe UI", 11, "bold"))
        self._btn_proc.pack(pady=(0, 4))

    def _set_tipo(self, tipo: str):
        self._tipo.set(tipo)
        self._btn_reteica.config(
            bg=PRIMARIO if tipo == "RETEICA"    else GRIS,
            fg="white"  if tipo == "RETEICA"    else GRAFITO)
        self._btn_ica.config(
            bg=ACENTO   if tipo == "ICA"        else GRIS,
            fg="white"  if tipo == "ICA"        else GRAFITO)
        self._btn_retefuente.config(
            bg=VERDE    if tipo == "RETEFUENTE" else GRIS,
            fg="white"  if tipo == "RETEFUENTE" else GRAFITO)
        self._btn_iva.config(
            bg="#7B3FA0" if tipo == "IVA"       else GRIS,
            fg="white"   if tipo == "IVA"       else GRAFITO)
        self._lbl_sec_guardar.config(text="2. GUARDAR EXCEL EN")
        self._btn_guardar.config(text="Elegir ubicación")
        self._pdfs = []
        self._lbl_pdf.config(text="Sin seleccionar")

    def _seccion(self, parent, texto):
        lbl = tk.Label(parent, text=texto, bg=BG, fg=PRIMARIO,
                       font=("Segoe UI", 9, "bold"))
        lbl.pack(anchor="w", pady=(6, 0))
        return lbl

    def _boton(self, parent, texto, cmd, color, width=18, font=("Segoe UI", 9, "bold")):
        return tk.Button(parent, text=texto, command=cmd, bg=color, fg="white",
                         font=font, relief="flat", cursor="hand2",
                         activebackground=GRAFITO, activeforeground="white",
                         width=width, pady=6)

    def _center(self):
        self.update_idletasks()
        w, h = self.winfo_width(), self.winfo_height()
        self.geometry(f"+{(self.winfo_screenwidth()-w)//2}+{(self.winfo_screenheight()-h)//2}")

    def _sel_pdf(self):
        rutas = filedialog.askopenfilenames(
            title=f"Seleccionar PDF(s) de {self._tipo.get()} — Ctrl+clic para varios",
            filetypes=[("PDF", "*.pdf"), ("Todos", "*.*")])
        if rutas:
            self._pdfs = list(rutas)
            self._actualizar_lbl_pdf()

    def _sel_carpeta(self):
        carpeta = filedialog.askdirectory(title=f"Carpeta con PDFs de {self._tipo.get()}")
        if carpeta:
            self._pdfs = [os.path.join(carpeta, f)
                          for f in os.listdir(carpeta) if f.lower().endswith(".pdf")]
            self._actualizar_lbl_pdf()

    def _actualizar_lbl_pdf(self):
        n = len(self._pdfs)
        if n == 0:
            self._lbl_pdf.config(text="Sin PDFs en esa carpeta")
        else:
            nombres = "\n".join(f"  • {os.path.basename(r)}" for r in self._pdfs)
            self._lbl_pdf.config(text=f"{n} archivo(s):\n{nombres}")

    def _sel_guardar(self):
        tipo = self._tipo.get()
        ruta = filedialog.asksaveasfilename(
            title=f"Guardar consolidado {tipo} en...",
            defaultextension=".xlsx",
            filetypes=[("Excel", "*.xlsx")],
            initialfile=f"CONSOLIDADO {tipo} 2025.xlsx")
        if ruta:
            self._guardar.set(ruta)

    def _log_write(self, msg, tag=""):
        self._log.config(state="normal")
        self._log.insert("end", msg + "\n", tag)
        self._log.see("end")
        self._log.config(state="disabled")

    def _log_clear(self):
        self._log.config(state="normal")
        self._log.delete("1.0", "end")
        self._log.config(state="disabled")

    def _procesar(self):
        if not self._pdfs:
            messagebox.showwarning("Faltan PDFs", "Selecciona al menos un archivo PDF.")
            return
        if not self._guardar.get():
            messagebox.showwarning("Falta Excel", "Selecciona el archivo Excel.")
            return
        self._btn_proc.config(state="disabled")
        self._prog.start(12)
        self._log_clear()
        threading.Thread(target=self._worker, daemon=True).start()

    def _worker(self):
        ruta_excel = self._guardar.get()
        tipo       = self._tipo.get()
        errores    = 0

        def ui(fn, *args):
            try:
                if self.winfo_exists():
                    self.after(0, fn, *args)
            except Exception:
                pass

        try:
            # Extraer razón social / NIT / año del primer PDF del lote
            enc  = extraer_encabezado_pdf(self._pdfs[0]) if self._pdfs else {}
            rs   = enc.get("razon_social", "")
            nit  = enc.get("nit", "")
            anio = enc.get("anio", 2025)

            # Crear el Excel desde cero al inicio del lote (evita heredar formatos viejos)
            if tipo == "RETEFUENTE":
                _crear_excel_retefuente(ruta_excel, rs, nit, anio)
            elif tipo in ("RETEICA", "ICA"):
                _crear_excel(ruta_excel, tipo, rs, nit, anio)
            elif tipo == "IVA":
                periodicidad = None
                for ruta_pdf in self._pdfs:
                    try:
                        with pdfplumber.open(ruta_pdf) as _pdf:
                            _words = _pdf.pages[0].extract_words(x_tolerance=3, y_tolerance=3)
                        periodicidad = extraer_periodicidad_iva_words(_words)
                        if periodicidad:
                            break
                    except Exception:
                        pass
                if not periodicidad:
                    ui(self._log_write,
                       "⚠ No se detectó la periodicidad — se asume BIMESTRAL", "warn")
                    periodicidad = "BIMESTRAL"
                else:
                    ui(self._log_write,
                       f"Periodicidad detectada del PDF: {periodicidad}", "info")
                _crear_excel_iva(ruta_excel, periodicidad)

            for ruta_pdf in self._pdfs:
                nombre = os.path.basename(ruta_pdf)
                ui(self._log_write, f"► {nombre}", "info")
                try:
                    if tipo == "RETEFUENTE":
                        datos = extraer_datos_retefuente(ruta_pdf)
                        mes = datos.get("mes")
                        if mes is None:
                            raise ValueError("No se detectó el mes en el PDF")
                        n_cod = datos.pop("_codigos_encontrados", 0)
                        lineas = [f"  Mes: {RETEFUENTE_MES_NOMBRE.get(mes, mes)}  "
                                  f"(códigos detectados en PDF: {n_cod})"]
                        campos_con_valor = sorted(
                            [(c, v) for c, v in datos.items() if isinstance(c, int) and v > 0])
                        if not campos_con_valor:
                            lineas.append("  ⚠ No se encontraron valores — verifica que el PDF"
                                          " no sea una imagen escaneada")
                        for campo, valor in campos_con_valor[:12]:
                            lineas.append(f"  Campo {campo:<4}: ${valor:>15,}")
                        if len(campos_con_valor) > 12:
                            lineas.append(f"  ... y {len(campos_con_valor)-12} campos más con valor")
                        ui(self._log_write, "\n".join(lineas))
                        msg = escribir_excel_retefuente(ruta_excel, datos)
                    elif tipo == "IVA":
                        datos = extraer_datos_iva(ruta_pdf)
                        periodo = datos.get("periodo")
                        n_max = 6 if periodicidad == "BIMESTRAL" else 3
                        if periodo is None:
                            raise ValueError("No se detectó el período en el PDF")
                        if not (1 <= periodo <= n_max):
                            raise ValueError(
                                f"Período {periodo} fuera de rango para {periodicidad} "
                                f"(esperado 1–{n_max})")
                        per_nombre = (BIMESTRE_NOMBRE if periodicidad == "BIMESTRAL"
                                      else CUATRIMESTRE_NOMBRE).get(periodo, str(periodo))
                        campos_val = {c: v for c, v in datos.items()
                                      if isinstance(c, int) and v and v > 0}
                        lineas = [f"  Período: {per_nombre}  ({periodicidad})",
                                  f"  Campos con valor: {len(campos_val)}"]
                        for campo, valor in sorted(campos_val.items())[:10]:
                            lineas.append(f"  Campo {campo:<3}: ${valor:>15,}")
                        if len(campos_val) > 10:
                            lineas.append(f"  ... y {len(campos_val)-10} campos más")
                        if not campos_val:
                            lineas.append("  ⚠ No se encontraron valores — verifica que el PDF"
                                          " no sea una imagen escaneada")
                        ui(self._log_write, "\n".join(lineas))
                        msg = escribir_excel_iva(ruta_excel, datos, periodicidad)
                    else:
                        datos = extraer_datos_pdf(ruta_pdf, tipo)
                        bim   = datos["bimestre"]
                        if bim is None:
                            raise ValueError("No se encontró el bimestre en el PDF")
                        cfg    = TIPOS[tipo]
                        lineas = [f"  Bimestre {BIMESTRE_NOMBRE[bim]}"]
                        for fila, codigo, concepto, es_formula, _ in cfg["campos"]:
                            if not es_formula:
                                etiqueta = concepto[:45].strip()
                                lineas.append(f"  {etiqueta:<47}: ${datos[codigo]:>15,}")
                        ui(self._log_write, "\n".join(lineas))
                        msg = escribir_excel(ruta_excel, datos, tipo)

                    ui(self._log_write, f"  ✔ {msg}", "ok")

                except Exception as e:
                    errores += 1
                    ui(self._log_write, f"  ✘ Error: {e}", "error")

            resumen = f"\nProcesados {len(self._pdfs)} PDF(s). Errores: {errores}."
            ui(self._log_write, resumen, "error" if errores else "ok")
            if errores == 0:
                ui(messagebox.showinfo, "Listo", f"Excel actualizado:\n{ruta_excel}")

        except Exception as e:
            ui(self._log_write, f"✘ Error inesperado: {e}", "error")

        finally:
            ui(self._prog.stop)
            ui(lambda: self._btn_proc.config(state="normal"))


def main(on_volver=None):
    App(on_volver=on_volver).mainloop()

if __name__ == "__main__":
    main()
