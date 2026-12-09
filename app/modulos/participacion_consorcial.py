"""
PARTICIPACIÓN CONSORCIAL
========================
No recalcula nada por su cuenta: la PLANTILLA (una copia del papel de
verificación ya armado, ej. "PT_CS AHG-Verificación") ya trae las fórmulas
de cruce en su hoja "PARTIC..." (SUMIFS que jalan de las hojas "BP..." y
"MOV CONTABLE" por nombre de cuenta) — este programa solo:
  1. Lee el Balance de Prueba (BP) y el Movimiento Contable (MovCont) del
     período nuevo (archivos "crudos" tal como los exporta el sistema
     contable).
  2. Los pega en las hojas correspondientes de una COPIA de la plantilla,
     emparejando columnas por NOMBRE (no por posición fija), para que
     sirva aunque el orden de columnas cambie de una exportación a otra.
  3. Actualiza el % de participación.
  4. Guarda como un archivo nuevo (la plantilla original no se toca), con
     recálculo forzado para que Excel recalcule las fórmulas al abrirlo.

Interfaz gráfica estilo HEICONTA, igual que los demás programas de la suite.
"""

import os
import re
import sys
import threading
import unicodedata
from datetime import datetime

import openpyxl
from openpyxl.utils import get_column_letter
import tkinter as tk
from tkinter import ttk, filedialog, messagebox

try:
    from PIL import Image, ImageTk
    PIL_OK = True
except ImportError:
    PIL_OK = False

LOGO_FILENAME = "LOGO HEICONTA.png"
LOGO_SIZE = (300, 90)
# Plantilla base incluida con el programa — el usuario nunca tiene que
# seleccionarla, solo da el BP y el MovCont del mes; el % y las dos hojas
# de datos se reemplazan cada vez, las fórmulas de la plantilla quedan
# igual (ver generar_participacion).
PLANTILLA_FILENAME = "PLANTILLA_PARTICIPACION_CONSORCIAL.xlsx"


def _buscar_recurso(nombre_archivo):
    """Busca un archivo que viaja junto al programa (logo, plantilla...),
    tanto si corre como script (python participacion_consorcial.py) como
    si corre ya compilado a .exe con PyInstaller."""
    candidatos = []
    if getattr(sys, "frozen", False):
        if hasattr(sys, "_MEIPASS"):
            candidatos.append(os.path.join(sys._MEIPASS, nombre_archivo))
        exe_dir = os.path.dirname(sys.executable)
        candidatos += [os.path.join(exe_dir, "_internal", nombre_archivo), os.path.join(exe_dir, nombre_archivo)]
    else:
        candidatos.append(os.path.join(os.path.dirname(os.path.abspath(__file__)), nombre_archivo))
    candidatos.append(os.path.join(os.getcwd(), nombre_archivo))
    for ruta in candidatos:
        if os.path.exists(ruta):
            return ruta
    return ""


def get_logo_path():
    return _buscar_recurso(LOGO_FILENAME)


def get_plantilla_path():
    return _buscar_recurso(PLANTILLA_FILENAME)


# Paleta HEICONTA
PRIMARIO = "#0A7674"
ACENTO = "#007878"
GRAFITO = "#2C2C2A"
BLANCO = "#FEFEFE"
DORADO = "#DCB450"

BG = BLANCO
BG2 = "#EEF5F5"
BG3 = "#E0F0F0"
CARD = "#C8E8E8"
ACCENT = ACENTO
ACCENT2 = PRIMARIO
TEXT = GRAFITO
TEXT_DIM = "#6B6B69"
BORDER = "#B0D5D5"
BTN_GEN = DORADO
BTN_GEN_HOV = "#B08030"


def activar_dpi_aware():
    if os.name != "nt":
        return
    try:
        import ctypes
        ctypes.windll.shcore.SetProcessDpiAwareness(1)
    except Exception:
        try:
            import ctypes
            ctypes.windll.user32.SetProcessDPIAware()
        except Exception:
            pass


# ══════════════════════════════════════════════════════════
#  LÓGICA — lectura de archivos crudos y emparejamiento de columnas
# ══════════════════════════════════════════════════════════

def _normalizar(texto):
    """Mayúsculas, sin tildes, sin espacios de más — para comparar nombres
    de columna sin que un acento o un espacio extra los haga fallar."""
    if texto is None:
        return ""
    texto = str(texto).strip().upper()
    texto = "".join(c for c in unicodedata.normalize("NFKD", texto) if not unicodedata.combining(c))
    return re.sub(r"\s+", " ", texto)


# Nombres distintos que en la práctica significan la misma columna del BP
# (el archivo crudo que exporta el sistema contable no usa los mismos
# nombres que trae la plantilla ya armada en Excel)
ALIAS_BP = {
    "CODIGO": "CUENTA", "CUENTA": "CUENTA",
    "NOMBRE CUENTA": "NOMBRE", "NOMBRE": "NOMBRE",
    "SALDO INICIAL": "SALDO_INICIAL",
    "DEBITOS": "DEBITO", "DEBITO": "DEBITO",
    "CREDITOS": "CREDITO", "CREDITO": "CREDITO",
    "SALDO FINAL": "SALDO_FINAL",
}

# Columnas del MovCont que la plantilla NO usa y hay que quitar si vienen
# (rompen la alineación de las demás columnas si se dejan) — se buscan por
# nombre porque no siempre vienen en la exportación.
COLUMNAS_MOV_EXCLUIR = {"NUMERO MOVIL", "NUMERO_MOVIL", "NUMEROMOVIL"}


def _clave_columna(nombre, alias):
    n = _normalizar(nombre)
    return alias.get(n, n)


def _encontrar_fila_encabezado(ws, claves, max_filas=20):
    """
    Los archivos crudos suelen traer 3-5 filas de título/logo antes del
    encabezado real (ej. 'Balance de Prueba entre el 01/08/2026...') — en
    vez de asumir que el encabezado está en una fila fija, se busca la fila
    (dentro de las primeras `max_filas`) que más coincide con las columnas
    esperadas.
    """
    claves_norm = [_normalizar(k) for k in claves]
    minimo = max(2, len(claves_norm) // 2)
    mejor_fila, mejor_conteo = None, 0
    for r in range(1, min(max_filas, ws.max_row) + 1):
        valores = {_normalizar(c.value) for c in ws[r] if c.value is not None}
        conteo = sum(1 for k in claves_norm if k in valores)
        if conteo > mejor_conteo:
            mejor_fila, mejor_conteo = r, conteo
    return mejor_fila if mejor_conteo >= minimo else None


def leer_bp(ruta_bp, log):
    """Lee el Balance de Prueba crudo y lo deja como lista de dicts con
    llaves estándar (CUENTA, NOMBRE, SALDO_INICIAL, DEBITO, CREDITO,
    SALDO_FINAL), sin importar el orden/nombre exacto de sus columnas."""
    wb = openpyxl.load_workbook(ruta_bp, data_only=True)
    ws = wb.active
    fila_hdr = _encontrar_fila_encabezado(
        ws, ["CODIGO", "NOMBRE CUENTA", "SALDO INICIAL", "DEBITOS", "CREDITOS", "SALDO FINAL"])
    if fila_hdr is None:
        raise ValueError(
            f"No encontré el encabezado del Balance de Prueba en '{os.path.basename(ruta_bp)}' "
            f"(busco columnas como CODIGO, NOMBRE CUENTA, SALDO INICIAL...).")
    headers = [c.value for c in ws[fila_hdr]]
    indices = {}
    for i, h in enumerate(headers):
        if h is None:
            continue
        clave = _clave_columna(h, ALIAS_BP)
        if clave not in indices:
            indices[clave] = i

    requeridas = ("CUENTA", "NOMBRE", "SALDO_INICIAL", "DEBITO", "CREDITO", "SALDO_FINAL")
    faltantes = [k for k in requeridas if k not in indices]
    if faltantes:
        raise ValueError(
            f"Al Balance de Prueba '{os.path.basename(ruta_bp)}' le faltan columnas "
            f"que la plantilla necesita: {', '.join(faltantes)}")

    filas = []
    for fila in ws.iter_rows(min_row=fila_hdr + 1, values_only=True):
        cuenta = fila[indices["CUENTA"]] if indices["CUENTA"] < len(fila) else None
        if cuenta in (None, ""):
            continue
        # la plantilla guarda el código de cuenta como NÚMERO (no texto) —
        # los SUMIFS de PARTIC comparan contra números, y Excel no siempre
        # cruza un texto "1120" contra el número 1120
        try:
            cuenta = int(str(cuenta).strip())
        except ValueError:
            cuenta = str(cuenta).strip()

        def val(clave):
            idx = indices[clave]
            return fila[idx] if idx < len(fila) else None

        # el BP se pega en pesos enteros (sin centavos) — así es como se
        # arma siempre a mano en la plantilla, aunque el archivo crudo
        # traiga decimales
        def val_redondeado(clave):
            v = val(clave) or 0
            try:
                return round(v)
            except TypeError:
                return v

        filas.append({
            "CUENTA": cuenta,
            "NOMBRE": val("NOMBRE"),
            "SALDO_INICIAL": val_redondeado("SALDO_INICIAL"),
            "DEBITO": val_redondeado("DEBITO"),
            "CREDITO": val_redondeado("CREDITO"),
            "SALDO_FINAL": val_redondeado("SALDO_FINAL"),
        })
    log(f"  Balance de Prueba leído: {len(filas)} cuentas")
    return filas


def leer_movcont(ruta_mov, log):
    """Lee el Movimiento Contable crudo. Devuelve (encabezados, filas), ya
    sin la columna 'NUMERO MOVIL' si venía (se busca por nombre, no por
    posición, porque no siempre la trae)."""
    wb = openpyxl.load_workbook(ruta_mov, data_only=True)
    ws = wb.active
    fila_hdr = _encontrar_fila_encabezado(
        ws, ["FECHA", "TIPODOC", "NUMDOC", "CUENTANIIF", "DEBITOS", "CREDITOS"])
    if fila_hdr is None:
        raise ValueError(
            f"No encontré el encabezado del Movimiento Contable en '{os.path.basename(ruta_mov)}' "
            f"(busco columnas como FECHA, TIPODOC, NUMDOC, CUENTANIIF...).")
    headers_crudos = [c.value for c in ws[fila_hdr]]
    indices_excluir = {i for i, h in enumerate(headers_crudos)
                        if h is not None and _normalizar(h) in COLUMNAS_MOV_EXCLUIR}
    if indices_excluir:
        quitada = headers_crudos[next(iter(indices_excluir))]
        log(f"  ↳ se quita la columna '{quitada}' del MovCont (la plantilla no la usa)")

    headers = [h for i, h in enumerate(headers_crudos) if i not in indices_excluir]
    filas = []
    for fila in ws.iter_rows(min_row=fila_hdr + 1, values_only=True):
        if all(v is None for v in fila):
            continue
        filas.append([v for i, v in enumerate(fila) if i not in indices_excluir])
    log(f"  Movimiento Contable leído: {len(filas)} movimientos")
    return headers, filas


def _buscar_celda_con_texto(ws, texto, max_filas=30, max_col=30):
    """Ubica la primera celda (dentro del rango dado) cuyo texto contiene
    `texto` — para encontrar la celda del % de participación sin depender
    de que siempre esté en la misma fila/columna exacta."""
    texto_norm = _normalizar(texto)
    for r in range(1, min(max_filas, ws.max_row) + 1):
        for c in range(1, min(max_col, ws.max_column) + 1):
            v = ws.cell(row=r, column=c).value
            if isinstance(v, str) and texto_norm in _normalizar(v):
                return r, c
    return None, None


def generar_participacion(ruta_plantilla, ruta_bp, ruta_mov, porcentaje, ruta_salida, log):
    """
    Orquesta todo el proceso: lee BP y MovCont, los pega en una COPIA de la
    plantilla (emparejando columnas por nombre), actualiza el % de
    participación, y guarda como `ruta_salida` — la plantilla original
    nunca se modifica, cada corrida genera un archivo nuevo.
    """
    log("═" * 48)
    log("Leyendo archivos de entrada...")
    log("═" * 48)
    filas_bp = leer_bp(ruta_bp, log)
    headers_mov, filas_mov = leer_movcont(ruta_mov, log)

    log("")
    log("═" * 48)
    log("Armando el papel de verificación...")
    log("═" * 48)
    wb = openpyxl.load_workbook(ruta_plantilla, data_only=False)

    # Las hojas se ubican por un pedazo de su nombre (no el nombre exacto)
    # para que la misma plantilla sirva de un período a otro aunque el año
    # o el nombre del consorcio cambien en el título de la hoja.
    hoja_bp = next((s for s in wb.sheetnames if _normalizar(s).startswith("BP")), None)
    hoja_mov = next((s for s in wb.sheetnames if "MOV CONTABLE" in _normalizar(s) or "MOVCONTABLE" in _normalizar(s)), None)
    hoja_partic = next((s for s in wb.sheetnames if "PARTIC" in _normalizar(s)), None)
    faltantes_hoja = [nombre for nombre, hoja in
                       (("BP...", hoja_bp), ("MOV CONTABLE", hoja_mov), ("PARTIC...", hoja_partic)) if not hoja]
    if faltantes_hoja:
        raise ValueError(
            f"La plantilla '{os.path.basename(ruta_plantilla)}' no tiene una hoja reconocible de: "
            f"{', '.join(faltantes_hoja)} — revisa que sea el papel de verificación correcto.")

    # ── Hoja BP: se limpian las filas de datos viejas y se pegan las nuevas,
    #    emparejando cada columna de la plantilla con la del BP crudo por
    #    nombre (CODIGO->CUENTA, NOMBRE CUENTA->NOMBRE, etc.) ──
    ws_bp = wb[hoja_bp]
    fila_hdr_bp = _encontrar_fila_encabezado(
        ws_bp, ["CUENTA", "NOMBRE", "SALDO INICIAL", "DEBITO", "CREDITO", "SALDO FINAL"])
    if fila_hdr_bp is None:
        raise ValueError(f"No encontré el encabezado de la hoja '{hoja_bp}' en la plantilla.")
    headers_tmpl_bp = [ws_bp.cell(row=fila_hdr_bp, column=c).value for c in range(1, ws_bp.max_column + 1)]
    if ws_bp.max_row > fila_hdr_bp:
        ws_bp.delete_rows(fila_hdr_bp + 1, ws_bp.max_row - fila_hdr_bp)

    # columnas de la plantilla que sí tienen dato de dónde salir (CUENTA,
    # NOMBRE, SALDO_INICIAL, DEBITO, CREDITO, SALDO_FINAL); NIVEL/NATURALEZA
    # no las trae el archivo crudo y quedan en blanco
    col_por_clave = {}
    for col, h_tmpl in enumerate(headers_tmpl_bp, start=1):
        if h_tmpl is None:
            continue
        clave = _clave_columna(h_tmpl, ALIAS_BP)
        if clave in ("CUENTA", "NOMBRE", "SALDO_INICIAL", "DEBITO", "CREDITO", "SALDO_FINAL"):
            col_por_clave.setdefault(clave, col)

    # columna extra al final (ej. "AÑO 2026 ENE-AGO") que la plantilla usa
    # como DEBITO-CREDITO del período — no la trae el archivo crudo, se
    # regenera como fórmula para cada fila nueva
    col_saldo_final = col_por_clave.get("SALDO_FINAL")
    col_formula_periodo = None
    if col_saldo_final and len(headers_tmpl_bp) > col_saldo_final and headers_tmpl_bp[col_saldo_final] is not None:
        col_formula_periodo = col_saldo_final + 1
    col_debito = col_por_clave.get("DEBITO")
    col_credito = col_por_clave.get("CREDITO")

    for fila_out, datos in enumerate(filas_bp, start=fila_hdr_bp + 1):
        for clave, col in col_por_clave.items():
            ws_bp.cell(row=fila_out, column=col, value=datos[clave])
        if col_formula_periodo and col_debito and col_credito:
            letra_debito = get_column_letter(col_debito)
            letra_credito = get_column_letter(col_credito)
            ws_bp.cell(row=fila_out, column=col_formula_periodo,
                       value=f"=+{letra_debito}{fila_out}-{letra_credito}{fila_out}")
    log(f"  Hoja '{hoja_bp}': {len(filas_bp)} cuentas pegadas")

    # ── Hoja MOV CONTABLE: mismo criterio, por nombre de columna ──
    ws_mov = wb[hoja_mov]
    fila_hdr_mov = _encontrar_fila_encabezado(ws_mov, ["FECHA", "TIPODOC", "NUMDOC", "CUENTANIIF"])
    if fila_hdr_mov is None:
        raise ValueError(f"No encontré el encabezado de la hoja '{hoja_mov}' en la plantilla.")
    headers_tmpl_mov = [ws_mov.cell(row=fila_hdr_mov, column=c).value for c in range(1, ws_mov.max_column + 1)]
    indice_por_nombre_mov = {_normalizar(h): i for i, h in enumerate(headers_mov) if h is not None}
    if ws_mov.max_row > fila_hdr_mov:
        ws_mov.delete_rows(fila_hdr_mov + 1, ws_mov.max_row - fila_hdr_mov)
    sin_match_mov = set()
    for fila_out, datos in enumerate(filas_mov, start=fila_hdr_mov + 1):
        for col, h_tmpl in enumerate(headers_tmpl_mov, start=1):
            if h_tmpl is None:
                continue
            idx = indice_por_nombre_mov.get(_normalizar(h_tmpl))
            if idx is None:
                sin_match_mov.add(h_tmpl)
                continue
            if idx < len(datos):
                ws_mov.cell(row=fila_out, column=col, value=datos[idx])
    if sin_match_mov:
        log(f"  ⚠ el MovCont no traía estas columnas que la plantilla espera (quedaron vacías): "
            f"{', '.join(sorted(sin_match_mov))}")
    log(f"  Hoja '{hoja_mov}': {len(filas_mov)} movimientos pegados")

    # ── % de participación, y la columna de diferencia por cuenta ──
    ws_partic = wb[hoja_partic]
    r_pct, c_pct = _buscar_celda_con_texto(ws_partic, "% PARTICIPACION")
    if r_pct:
        celda_valor = ws_partic.cell(row=r_pct + 1, column=c_pct)
        celda_valor.value = porcentaje
        log(f"  % de participación actualizado a {porcentaje:.2%} en '{hoja_partic}'!{celda_valor.coordinate}")

        # La plantilla trae, a la derecha de la celda del %, siempre el
        # mismo bloque de 8 columnas por cuenta: D=saldo del consorcio,
        # E=% (esta celda), F/G=cuenta SGI, H/I=ya contabilizado en SGI
        # (débito/crédito), J/K=valor por contabilizar, L=diferencia entre
        # lo esperado (E) y lo ya contabilizado (H-I). Esa columna L venía
        # con fórmulas distintas e inconsistentes fila por fila (algunas
        # con errores de copiar/pegar acumulados de meses anteriores) — se
        # regenera con una sola fórmula consistente para CADA cuenta
        # individual (se detectan por tener SUMIFS en D; las filas de
        # TOTAL/subtotal usan SUM en vez de SUMIFS y no se tocan, porque
        # esas ya tienen su propia verificación por suma).
        col_d, col_h, col_i, col_l = c_pct - 1, c_pct + 3, c_pct + 4, c_pct + 7
        letra_e, letra_h, letra_i = get_column_letter(c_pct), get_column_letter(col_h), get_column_letter(col_i)
        filas_recalculadas = 0
        for r in range(r_pct + 2, ws_partic.max_row + 1):
            formula_d = ws_partic.cell(row=r, column=col_d).value
            if not (isinstance(formula_d, str) and formula_d.upper().startswith("=SUMIFS")):
                continue
            ws_partic.cell(row=r, column=col_l, value=f"=+{letra_e}{r}-{letra_h}{r}+{letra_i}{r}")
            filas_recalculadas += 1
        log(f"  Columna de diferencia (col. {get_column_letter(col_l)}) recalculada en "
            f"{filas_recalculadas} cuentas de '{hoja_partic}'")
    else:
        log("  ⚠ no encontré la celda de '% PARTICIPACION' en la plantilla — revísala a mano antes de usar el archivo")

    # openpyxl no recalcula fórmulas: se marca el libro para que Excel
    # recalcule todo automáticamente al abrirlo (si no, mostraría los
    # valores viejos de la plantilla hasta que el usuario fuerce F9)
    wb.calculation.fullCalcOnLoad = True

    wb.save(ruta_salida)
    log("")
    log(f"✓ Guardado: {ruta_salida}")
    log("✓ Proceso completo.\n")


# ══════════════════════════════════════════════════════════
#  INTERFAZ GRÁFICA
# ══════════════════════════════════════════════════════════

class AppParticipacionConsorcial(tk.Tk):
    def __init__(self, on_volver=None):
        super().__init__()
        self.title("HEICONTA — Participación Consorcial")
        self.configure(bg=BG)
        self._ajustar_geometria(820, 560, min_w=720, min_h=480)
        self._font = "Segoe UI"
        self._logo_img = None
        self._on_volver = on_volver
        self.protocol("WM_DELETE_WINDOW", self._volver_al_menu)

        self.v_bp = tk.StringVar()
        self.v_mov = tk.StringVar()
        self.v_porcentaje = tk.StringVar(value="50")
        self.v_salida = tk.StringVar()

        self._build_header()
        self._build_footer()
        self._build_log_panel()
        self._build_rutas()

    def _ajustar_geometria(self, ancho_pref, alto_pref, min_w, min_h):
        self.update_idletasks()
        pantalla_w = self.winfo_screenwidth()
        pantalla_h = self.winfo_screenheight()
        margen_h = 80
        ancho = max(min(ancho_pref, pantalla_w - 20), min(min_w, pantalla_w - 20))
        alto = max(min(alto_pref, pantalla_h - margen_h), min(min_h, pantalla_h - margen_h))
        x = max(0, (pantalla_w - ancho) // 2)
        y = max(0, (pantalla_h - alto) // 2 - 10)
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
            tk.Label(logo_frame, text="HEICONTA", font=(self._font, 15, "bold"), bg=BG, fg=TEXT).pack(side="left")

        tk.Frame(top_bar, bg=ACCENT, width=2).pack(side="left", fill="y", padx=(16, 0), pady=10)
        title_frame = tk.Frame(top_bar, bg=BG)
        title_frame.pack(side="left", padx=20, pady=14)
        tk.Label(title_frame, text="PARTICIPACIÓN CONSORCIAL",
                 font=(self._font, 13, "bold"), bg=BG, fg=TEXT).pack(anchor="w")
        tk.Label(title_frame, text="Pega el BP y el Movimiento Contable en la plantilla con fórmulas",
                 font=(self._font, 9), bg=BG, fg=TEXT_DIM).pack(anchor="w")

        tk.Frame(self, bg=ACCENT, height=3).pack(fill="x")
        banner = tk.Frame(self, bg=ACCENT, pady=10)
        banner.pack(fill="x")
        tk.Label(banner, text="Balance de Prueba  ·  Movimiento Contable  ·  % de Participación",
                 font=(self._font, 9), bg=ACCENT, fg=BG).pack()
        tk.Frame(self, bg=BORDER, height=1).pack(fill="x")

    def _build_log_panel(self):
        outer = tk.Frame(self, bg=BG2, height=110)
        outer.pack(fill="x", side="top")
        outer.pack_propagate(False)
        log_card = tk.Frame(outer, bg=BG, bd=0, relief="flat",
                             highlightbackground=BORDER, highlightthickness=1)
        log_card.pack(fill="both", expand=True, padx=24, pady=(8, 6))
        hdr = tk.Frame(log_card, bg=ACCENT)
        hdr.pack(fill="x")
        tk.Label(hdr, text="  REGISTRO DEL PROCESO", font=(self._font, 8, "bold"),
                 bg=ACCENT, fg=BG, pady=3).pack(side="left")
        log_body = tk.Frame(log_card, bg=BG)
        log_body.pack(fill="both", expand=True, padx=8, pady=4)
        scrollbar = ttk.Scrollbar(log_body)
        scrollbar.pack(side="right", fill="y")
        self.txt_log = tk.Text(log_body, bg=BG2, fg=TEXT, font=("Consolas", 8),
                                height=3, relief="flat", bd=0, wrap="word",
                                yscrollcommand=scrollbar.set)
        self.txt_log.pack(side="left", fill="both", expand=True)
        scrollbar.config(command=self.txt_log.yview)

    def _build_rutas(self):
        outer = tk.Frame(self, bg=BG2)
        outer.pack(fill="both", expand=True)

        def _fila_simple(parent_card, label, var, tipo):
            body = tk.Frame(parent_card, bg=BG, padx=16, pady=10)
            body.pack(fill="x")
            tk.Label(body, text=label, font=(self._font, 9, "bold"),
                     bg=BG, fg=TEXT_DIM, width=24, anchor="w",
                     wraplength=180, justify="left").pack(side="left")
            entry = tk.Entry(body, textvariable=var, bg=BG2, fg=TEXT,
                              insertbackground=ACCENT, relief="flat",
                              font=(self._font, 9), bd=1,
                              highlightbackground=BORDER, highlightthickness=1)
            entry.pack(side="left", fill="x", expand=True, ipady=10, padx=(6, 0))

            def navegar(t=tipo, v=var, lbl=label):
                if t == "archivo":
                    ruta = filedialog.askopenfilename(title=lbl, filetypes=[("Excel", "*.xlsx *.xls")])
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
            return body

        card = tk.Frame(outer, bg=BG, bd=0, relief="flat",
                         highlightbackground=BORDER, highlightthickness=1)
        card.pack(fill="x", padx=24, pady=(14, 0))
        hdr = tk.Frame(card, bg=ACCENT)
        hdr.pack(fill="x")
        tk.Label(hdr, text="  ARCHIVOS DE ENTRADA", font=(self._font, 9, "bold"),
                 bg=ACCENT, fg=BG, pady=6).pack(side="left")

        _fila_simple(card, "📊  Balance de Prueba (BP)\ndel consorcio", self.v_bp, "archivo")
        _fila_simple(card, "📑  Movimiento Contable\n(MovCont)", self.v_mov, "archivo")

        body_pct = tk.Frame(card, bg=BG, padx=16, pady=10)
        body_pct.pack(fill="x")
        tk.Label(body_pct, text="🔢  % de participación\n(ej. 50 = 50%)", font=(self._font, 9, "bold"),
                 bg=BG, fg=TEXT_DIM, width=24, anchor="w",
                 wraplength=180, justify="left").pack(side="left")
        tk.Entry(body_pct, textvariable=self.v_porcentaje, bg=BG2, fg=TEXT,
                 insertbackground=ACCENT, relief="flat", font=(self._font, 9), bd=1,
                 highlightbackground=BORDER, highlightthickness=1, width=10
                 ).pack(side="left", ipady=10, padx=(6, 0))

        _fila_simple(card, "💾  Guardar como", self.v_salida, "guardar")

    def _build_footer(self):
        contenedor = tk.Frame(self, bg=BG)
        contenedor.pack(fill="x", side="bottom")
        tk.Frame(contenedor, bg=ACCENT, height=2).pack(fill="x", side="top")
        footer = tk.Frame(contenedor, bg=BG, pady=14)
        footer.pack(fill="x", side="top")
        tk.Label(footer, text="HEICONTA  ·  Participación Consorcial 2026",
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
        self.btn_gen = tk.Button(footer, text="⚡   EJECUTAR PROCESO",
                                  command=self._ejecutar,
                                  bg=BTN_GEN, fg=BG,
                                  font=(self._font, 11, "bold"),
                                  relief="flat", bd=0, cursor="hand2",
                                  padx=28, pady=10,
                                  activebackground=BTN_GEN_HOV, activeforeground=BG)
        self.btn_gen.pack(side="right", padx=(0, 24))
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

    def _guardar_log_archivo(self, ruta_salida):
        try:
            contenido = self.txt_log.get("1.0", "end")
            carpeta = os.path.dirname(ruta_salida) or os.getcwd()
            timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
            ruta_log = os.path.join(carpeta, f"log_participacion_{timestamp}.txt")
            with open(ruta_log, "w", encoding="utf-8") as f:
                f.write(contenido)
            return ruta_log
        except Exception:
            return None

    def _done(self, ok, msg, ruta_salida=""):
        def _do():
            self.progress.stop()
            self.progress.pack_forget()
            self.btn_gen.config(state="normal", text="⚡   EJECUTAR PROCESO", bg=BTN_GEN)
            ruta_log = self._guardar_log_archivo(ruta_salida) if ruta_salida else None
            extra = f"\n\nLog guardado en:\n{ruta_log}" if ruta_log else ""
            if ok:
                messagebox.showinfo("¡Listo!", f"{msg}{extra}")
            else:
                messagebox.showerror("Error", f"{msg}{extra}")
        self.after(0, _do)

    def _ejecutar(self):
        ruta_plantilla = get_plantilla_path()
        if not ruta_plantilla:
            messagebox.showerror(
                "Falta la plantilla",
                f"No encontré la plantilla incluida ('{PLANTILLA_FILENAME}') junto al programa.\n"
                f"Debe estar en la misma carpeta.")
            return
        campos = [
            (self.v_bp.get(), "Balance de Prueba (BP)"),
            (self.v_mov.get(), "Movimiento Contable"),
            (self.v_porcentaje.get(), "% de participación"),
            (self.v_salida.get(), "Guardar como"),
        ]
        for valor, nombre in campos:
            if not valor.strip():
                messagebox.showwarning("Campo requerido", f"Por favor completa:\n{nombre}")
                return
        try:
            porcentaje_texto = self.v_porcentaje.get().strip().replace("%", "").replace(",", ".")
            porcentaje = float(porcentaje_texto)
            if porcentaje > 1:
                porcentaje = porcentaje / 100
        except ValueError:
            messagebox.showwarning("Campo inválido", "El % de participación debe ser un número (ej. 50 o 0.5).")
            return

        self.btn_gen.config(state="disabled", text="  Procesando...", bg=TEXT_DIM)
        self.progress.pack(side="right", padx=(0, 12))
        self.progress.start(12)
        threading.Thread(target=self._proceso, args=(ruta_plantilla, porcentaje), daemon=True).start()

    def _proceso(self, ruta_plantilla, porcentaje):
        ruta_salida = self.v_salida.get()
        try:
            generar_participacion(
                ruta_plantilla, self.v_bp.get(), self.v_mov.get(),
                porcentaje, ruta_salida, self._log)
            self.after(0, lambda: self._done(True, f"Proceso completado.\nArchivo generado en:\n{ruta_salida}", ruta_salida))
        except Exception as e:
            import traceback
            err_msg = str(e)
            err_trace = traceback.format_exc()
            self._log(f"\n✗ ERROR: {err_msg}")
            self._log(err_trace)
            self.after(0, lambda: self._done(False, err_msg, ruta_salida))


def main(on_volver=None):
    activar_dpi_aware()
    try:
        import ctypes
        ctypes.windll.user32.ShowWindow(ctypes.windll.kernel32.GetConsoleWindow(), 0)
    except Exception:
        pass
    app = AppParticipacionConsorcial(on_volver=on_volver)
    style = ttk.Style(app)
    style.theme_use("clam")
    style.configure("Vertical.TScrollbar",
                     background=BG3, troughcolor=BG2,
                     bordercolor=BG2, arrowcolor=TEXT_DIM, relief="flat")
    app.mainloop()


if __name__ == "__main__":
    main()
