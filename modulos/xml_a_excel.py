"""
XML A EXCEL - Extracción de facturas electrónicas DIAN (UBL) a Excel
Con interfaz gráfica estilo HEICONTA.

Lee todos los XML de una carpeta (facturas de venta InvoiceLine, notas
crédito CreditNoteLine o notas débito DebitNoteLine, formato UBL 2.1 DIAN)
y vuelca su información en un Excel con la misma estructura de columnas
que "ESTRUCTURA BASE XML.xlsx": una fila por cada línea/ítem de cada
documento, repitiendo en cada fila los datos de cabecera (emisor, receptor,
fechas, impuestos totales, etc.).
"""

import os
import sys
import re
import glob
import openpyxl
import tkinter as tk
from tkinter import ttk, filedialog, messagebox
import threading
import xml.etree.ElementTree as ET
from datetime import datetime

try:
    from PIL import Image, ImageTk
    PIL_OK = True
except ImportError:
    PIL_OK = False

LOGO_FILENAME = "LOGO HEICONTA.png"
LOGO_SIZE     = (300, 90)

def get_logo_path():
    candidatos = []
    if getattr(sys, "frozen", False):
        if hasattr(sys, "_MEIPASS"):
            candidatos.append(os.path.join(sys._MEIPASS, LOGO_FILENAME))
        exe_dir = os.path.dirname(sys.executable)
        candidatos += [os.path.join(exe_dir, "_internal", LOGO_FILENAME), os.path.join(exe_dir, LOGO_FILENAME)]
    else:
        candidatos.append(os.path.join(os.path.dirname(os.path.abspath(__file__)), LOGO_FILENAME))
    candidatos.append(os.path.join(os.getcwd(), LOGO_FILENAME))
    for ruta in candidatos:
        if os.path.exists(ruta):
            return ruta
    return ""

# Paleta HEICONTA
PRIMARIO = "#0A7674"
ACENTO   = "#007878"
GRAFITO  = "#2C2C2A"
BLANCO   = "#FEFEFE"
DORADO   = "#DCB450"

BG          = BLANCO
BG2         = "#EEF5F5"
BG3         = "#E0F0F0"
CARD        = "#C8E8E8"
ACCENT      = ACENTO
ACCENT2     = PRIMARIO
TEXT        = GRAFITO
TEXT_DIM    = "#6B6B69"
BORDER      = "#B0D5D5"
BTN_GEN     = DORADO
BTN_GEN_HOV = "#B08030"


# ══════════════════════════════════════════════════════════
#  LECTURA DE XML (UBL 2.1 / DIAN) — helpers de namespace
# ══════════════════════════════════════════════════════════
# Cada proveedor de facturación electrónica declara los mismos elementos
# (cbc:..., cac:...) pero a veces con prefijos distintos. Para no depender
# de un prefijo fijo, se buscan las etiquetas con comodín de namespace
# "{*}Tag" (soportado por ElementTree desde Python 3.8).

def _tag(elem, nombre):
    """Primer hijo DIRECTO con ese nombre local, en cualquier namespace."""
    if elem is None:
        return None
    return elem.find(f"{{*}}{nombre}")


def _tags(elem, nombre):
    """Todos los hijos DIRECTOS con ese nombre local, en cualquier namespace."""
    if elem is None:
        return []
    return elem.findall(f"{{*}}{nombre}")


def _find_any(elem, nombre):
    """Primer descendiente (a cualquier profundidad) con ese nombre local."""
    if elem is None:
        return None
    return elem.find(f".//{{*}}{nombre}")


def _text(elem, default=""):
    if elem is None or elem.text is None:
        return default
    return elem.text.strip()


def _num(elem, default=0.0):
    txt = _text(elem, "")
    if not txt:
        return default
    try:
        return float(txt)
    except ValueError:
        return default


# Códigos de responsabilidad fiscal DIAN reconocidos (cbc:TaxLevelCode).
# Un emisor puede tener varias responsabilidades a la vez.
COD_GRAN_CONTRIBUYENTE = "O-13"
COD_AUTORETENEDOR      = "O-15"
COD_AGENTE_RETE_IVA    = "O-23"
COD_REGIMEN_SIMPLE     = "O-47"
CODIGOS_RESP_CONOCIDOS = {COD_GRAN_CONTRIBUYENTE, COD_AUTORETENEDOR,
                          COD_AGENTE_RETE_IVA, COD_REGIMEN_SIMPLE}

# Tablas aproximadas de códigos DIAN — si algún código no aparece aquí,
# se deja el código crudo tal cual viene en el XML (no se pierde información).
TABLA_MEDIOS_PAGO = {
    "1": "Instrumento no definido", "10": "Efectivo", "20": "Cheque",
    "42": "Consignación bancaria", "47": "Transferencia débito bancaria",
    "48": "Tarjeta crédito", "49": "Tarjeta débito",
}
TABLA_FORMA_PAGO = {"1": "Contado", "2": "Crédito"}


def _extraer_party(party_wrapper):
    """Extrae NIT/nombre/ciudad/responsabilidades/actividades de un
    AccountingSupplierParty o AccountingCustomerParty."""
    datos = {"nit": "", "nombre": "", "ciudad": "",
             "resp_codes": [], "act_principal": "", "act_secundaria": ""}
    party = _tag(party_wrapper, "Party")
    if party is None:
        return datos

    tax_scheme = _tag(party, "PartyTaxScheme")
    legal = _tag(party, "PartyLegalEntity")

    nit_elem = None
    if tax_scheme is not None:
        nit_elem = _tag(tax_scheme, "CompanyID")
        datos["nombre"] = _text(_tag(tax_scheme, "RegistrationName"))
    if not datos["nombre"] and legal is not None:
        datos["nombre"] = _text(_tag(legal, "RegistrationName"))
    if nit_elem is None and legal is not None:
        nit_elem = _tag(legal, "CompanyID")
    datos["nit"] = _text(nit_elem)

    ciudad_elem = None
    if tax_scheme is not None:
        reg_addr = _tag(tax_scheme, "RegistrationAddress")
        if reg_addr is not None:
            ciudad_elem = _tag(reg_addr, "CityName")
    if ciudad_elem is None:
        ubicacion = _tag(party, "PhysicalLocation")
        if ubicacion is not None:
            direccion = _tag(ubicacion, "Address")
            if direccion is not None:
                ciudad_elem = _tag(direccion, "CityName")
    datos["ciudad"] = _text(ciudad_elem)

    if tax_scheme is not None:
        datos["resp_codes"] = [_text(t) for t in _tags(tax_scheme, "TaxLevelCode") if _text(t)]

    actividades = [_text(a) for a in party.findall(".//{*}IndustryClassificationCode")]
    if actividades:
        texto = ";".join(actividades)
        primera, _, resto = texto.partition(";")
        datos["act_principal"] = primera
        datos["act_secundaria"] = resto

    return datos


def _sumar_impuestos_cabecera(root):
    """TaxTotal de CABECERA (hijos directos del documento), agrupados por
    tipo: IVA (TaxScheme ID=01), INC (ID=02), Bolsas (nombre contiene
    'bolsa') y Otros (cualquier otro impuesto)."""
    totales = {"iva": 0.0, "inc": 0.0, "bolsas": 0.0, "otros": 0.0}
    for tax_total in _tags(root, "TaxTotal"):
        for sub in _tags(tax_total, "TaxSubtotal"):
            monto = _num(_tag(sub, "TaxAmount"))
            categoria = _tag(sub, "TaxCategory")
            scheme_id, scheme_name = "", ""
            if categoria is not None:
                scheme = _tag(categoria, "TaxScheme")
                if scheme is not None:
                    scheme_id = _text(_tag(scheme, "ID"))
                    scheme_name = _text(_tag(scheme, "Name")).lower()
            if scheme_id == "01":
                totales["iva"] += monto
            elif scheme_id == "02":
                totales["inc"] += monto
            elif "bolsa" in scheme_name:
                totales["bolsas"] += monto
            else:
                totales["otros"] += monto
    return totales


def _sumar_retenciones_cabecera(root):
    """WithholdingTaxTotal de cabecera: ReteFuente/Renta (06), ReteIVA (05),
    ReteICA (07)."""
    retenciones = {"renta": 0.0, "iva": 0.0, "ica": 0.0}
    for wtax in _tags(root, "WithholdingTaxTotal"):
        for sub in _tags(wtax, "TaxSubtotal"):
            monto = _num(_tag(sub, "TaxAmount"))
            categoria = _tag(sub, "TaxCategory")
            scheme_id = ""
            if categoria is not None:
                scheme = _tag(categoria, "TaxScheme")
                if scheme is not None:
                    scheme_id = _text(_tag(scheme, "ID"))
            if scheme_id == "06":
                retenciones["renta"] += monto
            elif scheme_id == "05":
                retenciones["iva"] += monto
            elif scheme_id == "07":
                retenciones["ica"] += monto
    return retenciones


def _iva_por_linea(linea):
    """IVA de una línea, agrupado en 3 franjas (0% / 5% / 19%) según el
    porcentaje más cercano de cada TaxSubtotal con TaxScheme IVA (ID=01)."""
    r = {"base0": 0.0, "base5": 0.0, "valor5": 0.0, "base19": 0.0, "valor19": 0.0}
    for tax_total in _tags(linea, "TaxTotal"):
        for sub in _tags(tax_total, "TaxSubtotal"):
            categoria = _tag(sub, "TaxCategory")
            if categoria is None:
                continue
            scheme = _tag(categoria, "TaxScheme")
            scheme_id = _text(_tag(scheme, "ID")) if scheme is not None else ""
            if scheme_id != "01":
                continue
            porcentaje = _num(_tag(categoria, "Percent"))
            base = _num(_tag(sub, "TaxableAmount"))
            valor = _num(_tag(sub, "TaxAmount"))
            if porcentaje <= 2.5:
                r["base0"] += base
            elif porcentaje <= 12:
                r["base5"] += base
                r["valor5"] += valor
            else:
                r["base19"] += base
                r["valor19"] += valor
    return r


def _medio_pago(root):
    pm = _tag(root, "PaymentMeans")
    codigo = _text(_tag(pm, "PaymentMeansCode")) if pm is not None else ""
    if not codigo:
        return ""
    return f"{codigo} - {TABLA_MEDIOS_PAGO[codigo]}" if codigo in TABLA_MEDIOS_PAGO else codigo


def _forma_pago(root):
    pt = _tag(root, "PaymentTerms")
    codigo = _text(_tag(pt, "ReferenceEventCode")) if pt is not None else ""
    if not codigo:
        return ""
    return f"{codigo} - {TABLA_FORMA_PAGO[codigo]}" if codigo in TABLA_FORMA_PAGO else codigo


def _dividir_serie_folio(doc_id):
    """'EBMR369463' -> ('EBMR', '369463'). Si no calza el patrón letras+número,
    se deja todo en 'serie' y el folio vacío."""
    m = re.match(r'^(\D*)(\d+)$', doc_id)
    if m:
        return m.group(1), m.group(2)
    return doc_id, ""


HEADERS = [
    "CUFE", "Tipo de documento", "Serie", "Folio", "Fecha de emisión", "Fecha de vencimiento", "DOCUMENTO",
    "NIT emisor", "Nombre emisor", "Responsabilidad fiscal", "Régimen otros", "Régimen simple",
    "Gran contribuyente", "Autoretenedor", "Agente Rte IVA", "Ciudad emisor", "Actividad principal",
    "Actividad secundaria", "Medio de pago", "Forma de pago", "NIT receptor", "Nombre receptor", "Ciudad receptor",
    "#", "Código", "Descripción", "Cantidad", "Precio unitario",
    "Base IVA 0", "Base IVA 5", "Valor IVA 5", "Base IVA 19", "Valor IVA 19",
    "Total Base", "Total IVA", "Total INC", "Total Bolsas", "Total Otros",
    "Total RETE RENTA", "Total RETE IVA", "Total RETE ICA", "Total Descuentos", "Total Recargos",
    "Total línea", "Control DIAN", "Notas", "Nombre del archivo",
]
# Columnas con valores numéricos (1-indexadas) — Cantidad ... Total línea
COLUMNAS_NUMERICAS = list(range(27, 45))


def procesar_xml(ruta_archivo, log=None):
    """Parsea un XML de factura/nota crédito/nota débito DIAN y devuelve una
    lista de filas (una por cada línea del documento), en el orden de HEADERS."""
    try:
        tree = ET.parse(ruta_archivo)
    except ET.ParseError as ex:
        if log:
            log(f"    ✗ XML inválido, se omite: {ex}")
        return []
    root = tree.getroot()

    cufe = _text(_find_any(root, "UUID"))
    tipo_doc = _text(_tag(root, "ProfileID")) or root.tag.split("}")[-1]
    tipo_doc = re.sub(r'^DIAN\s*\d+[.,]\d+\s*:\s*', '', tipo_doc).strip()
    doc_id = _text(_tag(root, "ID"))
    serie, folio = _dividir_serie_folio(doc_id)
    fecha_emision = _text(_tag(root, "IssueDate"))

    pm = _tag(root, "PaymentMeans")
    fecha_vencimiento = _text(_tag(pm, "PaymentDueDate")) if pm is not None else ""

    emisor = _extraer_party(_tag(root, "AccountingSupplierParty"))
    receptor = _extraer_party(_tag(root, "AccountingCustomerParty"))

    resp_codes = emisor["resp_codes"]
    responsabilidad_fiscal = "; ".join(resp_codes)
    regimen_simple      = "X" if COD_REGIMEN_SIMPLE in resp_codes else ""
    gran_contribuyente   = "X" if COD_GRAN_CONTRIBUYENTE in resp_codes else ""
    autoretenedor        = "X" if COD_AUTORETENEDOR in resp_codes else ""
    agente_rete_iva      = "X" if COD_AGENTE_RETE_IVA in resp_codes else ""
    regimen_otros        = "SI" if any(c not in CODIGOS_RESP_CONOCIDOS for c in resp_codes) else "NO"

    monetario = _tag(root, "LegalMonetaryTotal")
    total_base       = _num(_tag(monetario, "TaxExclusiveAmount")) if monetario is not None else 0.0
    total_descuentos = _num(_tag(monetario, "AllowanceTotalAmount")) if monetario is not None else 0.0
    total_recargos   = _num(_tag(monetario, "ChargeTotalAmount")) if monetario is not None else 0.0

    impuestos = _sumar_impuestos_cabecera(root)
    retenciones = _sumar_retenciones_cabecera(root)

    control_dian = _text(_find_any(root, "InvoiceAuthorization"))
    notas = " | ".join(_text(n) for n in _tags(root, "Note") if _text(n))
    nombre_archivo = os.path.splitext(os.path.basename(ruta_archivo))[0].upper()

    cabecera = [
        cufe, tipo_doc, serie, folio, fecha_emision, fecha_vencimiento, doc_id,
        emisor["nit"], emisor["nombre"], responsabilidad_fiscal, regimen_otros,
        regimen_simple, gran_contribuyente, autoretenedor, agente_rete_iva,
        emisor["ciudad"], emisor["act_principal"], emisor["act_secundaria"],
        _medio_pago(root), _forma_pago(root),
        receptor["nit"], receptor["nombre"], receptor["ciudad"],
    ]
    cola_totales = [
        total_base, impuestos["iva"], impuestos["inc"], impuestos["bolsas"], impuestos["otros"],
        retenciones["renta"], retenciones["iva"], retenciones["ica"],
        total_descuentos, total_recargos,
    ]

    lineas = []
    for tag_linea in ("InvoiceLine", "CreditNoteLine", "DebitNoteLine"):
        lineas = _tags(root, tag_linea)
        if lineas:
            break

    if not lineas:
        return [cabecera + ["", "", "", "", ""] + [0, 0, 0, 0, 0] +
                cola_totales + [0, control_dian, notas, nombre_archivo]]

    filas = []
    for linea in lineas:
        num_linea = _text(_tag(linea, "ID"))
        item = _tag(linea, "Item")
        codigo, descripcion = "", ""
        if item is not None:
            descripcion = _text(_tag(item, "Description"))
            id_std = _find_any(item, "StandardItemIdentification")
            codigo_elem = _tag(id_std, "ID") if id_std is not None else None
            if codigo_elem is None:
                id_vend = _find_any(item, "SellersItemIdentification")
                codigo_elem = _tag(id_vend, "ID") if id_vend is not None else None
            codigo = _text(codigo_elem)

        cantidad_elem = _tag(linea, "InvoicedQuantity")
        if cantidad_elem is None:
            cantidad_elem = _tag(linea, "CreditedQuantity")
        if cantidad_elem is None:
            cantidad_elem = _tag(linea, "DebitedQuantity")
        cantidad = _num(cantidad_elem)

        precio = _tag(linea, "Price")
        precio_unitario = _num(_tag(precio, "PriceAmount")) if precio is not None else 0.0

        iva_linea = _iva_por_linea(linea)
        total_linea = _num(_tag(linea, "LineExtensionAmount"))

        filas.append(cabecera + [
            num_linea, codigo, descripcion, cantidad, precio_unitario,
            iva_linea["base0"], iva_linea["base5"], iva_linea["valor5"],
            iva_linea["base19"], iva_linea["valor19"],
        ] + cola_totales + [total_linea, control_dian, notas, nombre_archivo])

    return filas


def procesar_carpeta(carpeta, log):
    log("═" * 48)
    log("Leyendo archivos XML")
    log("═" * 48)
    if not os.path.isdir(carpeta):
        log(f"✗ La carpeta no existe: {carpeta}")
        return []
    archivos = sorted(glob.glob(os.path.join(carpeta, "*.xml")))
    log(f"📄 Archivos XML encontrados: {len(archivos)}")
    if not archivos:
        log("⚠  No se encontraron archivos .xml en la carpeta.")
        return []
    filas = []
    errores = 0
    for i, ruta in enumerate(archivos, start=1):
        log(f"  [{i}/{len(archivos)}] {os.path.basename(ruta)}")
        try:
            filas.extend(procesar_xml(ruta, log))
        except Exception as ex:
            errores += 1
            log(f"    ✗ ERROR procesando el archivo: {ex}")
    log(f"✓ Documentos procesados: {len(archivos) - errores}   ✗ Con error: {errores}")
    log(f"✓ Filas generadas (una por línea de factura): {len(filas)}\n")
    return filas


def escribir_excel(filas, ruta_salida, log=None):
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    from openpyxl.utils import get_column_letter

    THIN = Border(left=Side(style="thin"), right=Side(style="thin"),
                  top=Side(style="thin"), bottom=Side(style="thin"))
    FONT_HDR = Font(bold=True, color="FFFFFF", size=10)
    COLOR_HDR = "0097B2"

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Facturas XML"

    for col, encabezado in enumerate(HEADERS, start=1):
        cell = ws.cell(row=1, column=col, value=encabezado)
        cell.font = FONT_HDR
        cell.fill = PatternFill("solid", fgColor=COLOR_HDR)
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = THIN
    ws.row_dimensions[1].height = 30
    ws.freeze_panes = "A2"

    for r, fila in enumerate(filas, start=2):
        for c, valor in enumerate(fila, start=1):
            if isinstance(valor, str):
                valor = valor.upper()
            cell = ws.cell(row=r, column=c, value=valor)
            cell.border = THIN
            if c in COLUMNAS_NUMERICAS:
                cell.number_format = "#,##0.00"

    for col_cells in ws.columns:
        letra = get_column_letter(col_cells[0].column)
        max_len = max((len(str(c.value)) if c.value is not None else 0) for c in col_cells)
        ws.column_dimensions[letra].width = min(max(max_len + 2, 10), 45)

    if log:
        log(f"✓ Filas escritas: {len(filas)}")
    wb.save(ruta_salida)
    if log:
        log(f"✓ Excel guardado en: {ruta_salida}")


# ══════════════════════════════════════════════════════════
#  INTERFAZ GRÁFICA
# ══════════════════════════════════════════════════════════

class AppXmlExcel(tk.Tk):
    def __init__(self, on_volver=None):
        super().__init__()
        self.title("HEICONTA — XML a Excel")
        self.configure(bg=BG)
        self._ajustar_geometria(860, 600, min_w=720, min_h=480)
        self._font = "Segoe UI"
        self._logo_img = None
        self._on_volver = on_volver
        self.protocol("WM_DELETE_WINDOW", self._volver_al_menu)

        self.v_carpeta_xml = tk.StringVar()
        self.v_excel_salida = tk.StringVar()

        self._build_header()
        self._build_rutas()
        self._build_footer()

    def _ajustar_geometria(self, ancho_pref, alto_pref, min_w, min_h):
        self.update_idletasks()
        pw = self.winfo_screenwidth()
        ph = self.winfo_screenheight()
        ancho = max(min(ancho_pref, pw - 20), min(min_w, pw - 20))
        alto  = max(min(alto_pref, ph - 80),  min(min_h, ph - 80))
        x = max(0, (pw - ancho) // 2)
        y = max(0, (ph - alto)  // 2 - 10)
        self.geometry(f"{ancho}x{alto}+{x}+{y}")
        self.minsize(min(min_w, ancho), min(min_h, alto))

    def _build_header(self):
        top_bar = tk.Frame(self, bg=BG, height=110)
        top_bar.pack(fill="x")
        top_bar.pack_propagate(False)

        logo_frame = tk.Frame(top_bar, bg=BG)
        logo_frame.pack(side="left", padx=24, pady=10)

        logo_cargado = False
        if PIL_OK:
            logo_path = get_logo_path()
            if logo_path:
                try:
                    img = Image.open(logo_path)
                    if img.mode in ("RGBA", "LA"):
                        fondo = Image.new("RGBA", img.size, (255, 255, 255, 255))
                        fondo.paste(img, mask=img.split()[3])
                        img = fondo.convert("RGB")
                    else:
                        img = img.convert("RGB")
                    img.thumbnail(LOGO_SIZE, Image.LANCZOS)
                    self._logo_img = ImageTk.PhotoImage(img)
                    tk.Label(logo_frame, image=self._logo_img, bg=BG).pack(side="left")
                    logo_cargado = True
                except Exception as ex:
                    print(f"[LOGO] {ex}")

        if not logo_cargado:
            # Ícono ClarIQ de respaldo: destello dorado de 4 puntas con nodos teal
            c = tk.Canvas(logo_frame, width=44, height=44, bg=BG, highlightthickness=0)
            c.pack(side="left")
            c.create_line(22, 20, 10, 34, fill=ACCENT, width=2)
            c.create_line(22, 20, 34, 34, fill=ACCENT, width=2)
            c.create_line(10, 34, 34, 34, fill=ACCENT, width=2)
            c.create_oval(6, 30, 14, 38, fill=ACCENT, outline="")
            c.create_oval(30, 30, 38, 38, fill=ACCENT, outline="")
            c.create_polygon(22, 8, 25, 16, 33, 20, 25, 24, 22, 32, 19, 24, 11, 20, 19, 16,
                              fill=DORADO, outline="")

        tk.Frame(top_bar, bg=ACCENT, width=2).pack(side="left", fill="y", padx=(16, 0), pady=10)
        title_frame = tk.Frame(top_bar, bg=BG)
        title_frame.pack(side="left", padx=20, pady=14)
        tk.Label(title_frame, text="XML A EXCEL",
                 font=(self._font, 13, "bold"), bg=BG, fg=TEXT).pack(anchor="w")
        tk.Label(title_frame, text="Extracción de facturas electrónicas DIAN",
                 font=(self._font, 9), bg=BG, fg=TEXT_DIM).pack(anchor="w")

        tk.Frame(self, bg=ACCENT, height=3).pack(fill="x")
        banner = tk.Frame(self, bg=ACCENT, pady=12)
        banner.pack(fill="x")
        tk.Label(banner, text="Lee todos los XML de una carpeta  ·  Extrae emisor, receptor, ítems e impuestos  ·  Genera un Excel",
                 font=(self._font, 9), bg=ACCENT, fg=BG).pack()
        tk.Frame(self, bg=BORDER, height=1).pack(fill="x")

    def _build_rutas(self):
        outer = tk.Frame(self, bg=BG2)
        outer.pack(fill="both", expand=True, pady=(0, 14))

        def _fila_simple(parent_card, label, var, tipo):
            body = tk.Frame(parent_card, bg=BG, padx=16, pady=10)
            body.pack(fill="x")
            tk.Label(body, text=label, font=(self._font, 9, "bold"),
                     bg=BG, fg=TEXT_DIM, width=22, anchor="w",
                     wraplength=160, justify="left").pack(side="left")
            entry = tk.Entry(body, textvariable=var, bg=BG2, fg=TEXT,
                             insertbackground=ACCENT, relief="flat",
                             font=(self._font, 9), bd=1,
                             highlightbackground=BORDER, highlightthickness=1)
            entry.pack(side="left", fill="x", expand=True, ipady=10, padx=(6, 0))

            def navegar(t=tipo, v=var, lbl=label):
                if t == "carpeta":
                    ruta = filedialog.askdirectory(title=lbl)
                elif t == "guardar":
                    ruta = filedialog.asksaveasfilename(title=lbl, defaultextension=".xlsx",
                           filetypes=[("Excel", "*.xlsx")])
                else:
                    ruta = ""
                if ruta:
                    v.set(ruta)

            btn = tk.Button(body, text="···", command=navegar, bg=BG3, fg=TEXT,
                            relief="flat", bd=0, font=(self._font, 9, "bold"),
                            padx=10, pady=6, cursor="hand2")
            btn.pack(side="left", padx=(4, 0))
            btn.bind("<Enter>", lambda e, b=btn: b.config(bg=CARD))
            btn.bind("<Leave>", lambda e, b=btn: b.config(bg=BG3))

        def _card(titulo):
            c = tk.Frame(outer, bg=BG, bd=0, relief="flat",
                         highlightbackground=BORDER, highlightthickness=1)
            c.pack(fill="x", padx=24, pady=(14, 0))
            hdr = tk.Frame(c, bg=ACCENT)
            hdr.pack(fill="x")
            tk.Label(hdr, text=f"  {titulo}", font=(self._font, 9, "bold"),
                     bg=ACCENT, fg=BG, pady=6).pack(side="left")
            return c

        c1 = _card("Carpeta con los XML a leer")
        _fila_simple(c1, "🗂  Carpeta de facturas XML", self.v_carpeta_xml, "carpeta")

        c2 = _card("Excel de salida")
        _fila_simple(c2, "💾  Guardar Excel como", self.v_excel_salida, "guardar")

        log_card = tk.Frame(outer, bg=BG, bd=0, relief="flat",
                            highlightbackground=BORDER, highlightthickness=1)
        log_card.pack(fill="both", expand=True, padx=24, pady=(14, 0))
        hdr = tk.Frame(log_card, bg=ACCENT)
        hdr.pack(fill="x")
        tk.Label(hdr, text="  REGISTRO DEL PROCESO", font=(self._font, 9, "bold"),
                 bg=ACCENT, fg=BG, pady=6).pack(side="left")
        log_body = tk.Frame(log_card, bg=BG)
        log_body.pack(fill="both", expand=True, padx=10, pady=8)
        scrollbar = ttk.Scrollbar(log_body)
        scrollbar.pack(side="right", fill="y")
        self.txt_log = tk.Text(log_body, bg=BG2, fg=TEXT, font=("Consolas", 8),
                               height=10, relief="flat", bd=0, wrap="word",
                               yscrollcommand=scrollbar.set)
        self.txt_log.pack(side="left", fill="both", expand=True)
        scrollbar.config(command=self.txt_log.yview)

    def _build_footer(self):
        tk.Frame(self, bg=ACCENT, height=2).pack(fill="x")
        footer = tk.Frame(self, bg=BG, pady=14)
        footer.pack(fill="x", side="bottom")
        tk.Label(footer, text="HEICONTA  ·  XML a Excel 2026",
                 font=(self._font, 8), bg=BG, fg=TEXT_DIM).pack(side="left", padx=24)

        if self._on_volver is not None:
            self.btn_volver = tk.Button(footer, text="←  Menú principal",
                                        command=self._volver_al_menu,
                                        bg=BG3, fg=ACCENT2, relief="flat", bd=1,
                                        font=(self._font, 9, "bold"), padx=14, pady=8,
                                        cursor="hand2", highlightbackground=BORDER)
            self.btn_volver.pack(side="left", padx=(4, 0))
            self.btn_volver.bind("<Enter>", lambda e: self.btn_volver.config(bg=CARD))
            self.btn_volver.bind("<Leave>", lambda e: self.btn_volver.config(bg=BG3))

        self.progress = ttk.Progressbar(footer, mode="indeterminate", length=180)
        self.btn_gen = tk.Button(footer, text="⚡   EXTRAER A EXCEL",
                                 command=self._ejecutar,
                                 bg=BTN_GEN, fg=BG,
                                 font=(self._font, 11, "bold"),
                                 relief="flat", bd=0, cursor="hand2",
                                 padx=28, pady=10,
                                 activebackground=BTN_GEN_HOV, activeforeground=BG)
        self.btn_gen.pack(side="right", padx=24)
        self.btn_gen.bind("<Enter>", lambda e: self.btn_gen.config(bg=BTN_GEN_HOV))
        self.btn_gen.bind("<Leave>", lambda e: self.btn_gen.config(bg=BTN_GEN))

    def _volver_al_menu(self):
        self.destroy()
        if self._on_volver:
            self._on_volver()

    def _log(self, msg):
        def _do():
            self.txt_log.insert("end", str(msg) + "\n")
            self.txt_log.see("end")
        self.after(0, _do)

    def _done(self, ok, msg):
        def _do():
            self.progress.stop()
            self.progress.pack_forget()
            self.btn_gen.config(state="normal", text="⚡   EXTRAER A EXCEL", bg=BTN_GEN)
            if ok:
                messagebox.showinfo("¡Listo!", f"Excel generado exitosamente en:\n{msg}")
            else:
                messagebox.showerror("Error", msg)
        self.after(0, _do)

    def _ejecutar(self):
        carpeta = self.v_carpeta_xml.get().strip()
        salida = self.v_excel_salida.get().strip()
        if not carpeta:
            messagebox.showwarning("Campo requerido", "Por favor selecciona la carpeta con los XML.")
            return
        if not salida:
            messagebox.showwarning("Campo requerido", "Por favor indica dónde guardar el Excel.")
            return
        self.btn_gen.config(state="disabled", text="  Procesando...", bg=TEXT_DIM)
        self.progress.pack(side="right", padx=(0, 12))
        self.progress.start(12)
        threading.Thread(target=self._proceso, args=(carpeta, salida), daemon=True).start()

    def _proceso(self, carpeta, salida):
        try:
            filas = procesar_carpeta(carpeta, self._log)
            if not filas:
                self.after(0, lambda: self._done(False, "No se generó ninguna fila. Revisa el registro del proceso."))
                return
            escribir_excel(filas, salida, self._log)
            self.after(0, lambda: self._done(True, salida))
        except Exception as e:
            import traceback
            err_msg = str(e)
            self._log(f"\n✗ ERROR: {err_msg}")
            self._log(traceback.format_exc())
            self.after(0, lambda: self._done(False, err_msg))


def main(on_volver=None):
    import ctypes
    try:
        ctypes.windll.user32.ShowWindow(ctypes.windll.kernel32.GetConsoleWindow(), 0)
    except Exception:
        pass
    app = AppXmlExcel(on_volver=on_volver)
    style = ttk.Style(app)
    style.theme_use("clam")
    style.configure("Vertical.TScrollbar",
                    background=BG3, troughcolor=BG2,
                    bordercolor=BG2, arrowcolor=TEXT_DIM, relief="flat")
    app.mainloop()


# ══════════════════════════════════════════════════════════
if __name__ == "__main__":
    main()
