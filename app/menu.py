"""
MENÚ PRINCIPAL — HEICONTA Suite
Un único ejecutable: muestra el menú, abre el módulo elegido,
y al cerrarlo regresa al menú (bucle sin recursión).
"""

import json
import math
import os
import subprocess
import sys
import threading
import time
import tkinter as tk
from tkinter import ttk

try:
    from PIL import Image, ImageTk
    PIL_OK = True
except ImportError:
    PIL_OK = False

LOGO_FILENAME = "LOGO HEICONTA.png"
LOGO_SIZE     = (300, 90)


def get_logo_path():
    candidatos = []
    # Cuando corre desde el launcher (auto-update)
    app_dir = os.environ.get("HEICONTA_APP_DIR")
    if app_dir:
        candidatos.append(os.path.join(app_dir, LOGO_FILENAME))
    if getattr(sys, "frozen", False):
        if hasattr(sys, "_MEIPASS"):
            candidatos.append(os.path.join(sys._MEIPASS, LOGO_FILENAME))
        exe_dir = os.path.dirname(sys.executable)
        candidatos += [
            os.path.join(exe_dir, "_internal", LOGO_FILENAME),
            os.path.join(exe_dir, LOGO_FILENAME),
        ]
    else:
        candidatos.append(os.path.join(os.path.dirname(os.path.abspath(__file__)), LOGO_FILENAME))
    candidatos.append(os.path.join(os.getcwd(), LOGO_FILENAME))
    for ruta in candidatos:
        if os.path.exists(ruta):
            return ruta
    return ""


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


def ocultar_consola():
    if os.name != "nt":
        return
    try:
        import ctypes
        ctypes.windll.user32.ShowWindow(ctypes.windll.kernel32.GetConsoleWindow(), 0)
    except Exception:
        pass


# ── Paleta HEICONTA ────────────────────────────────────────────────
PRIMARIO = "#0A7674"
ACENTO   = "#007878"
GRAFITO  = "#2C2C2A"
BLANCO   = "#FEFEFE"
DORADO   = "#DCB450"

BG             = BLANCO
BG2            = "#EEF5F5"
BG3            = "#E0F0F0"
TEXT           = GRAFITO
TEXT_DIM       = "#6B6B69"
BORDER         = "#B0D5D5"
TEXT_LIGHT     = "#FEFEFE"
TEXT_DIM_LIGHT = "#80C4C4"
SIDEBAR_BG     = "#043E3E"
SIDEBAR_HOV    = "#055050"
SIDEBAR_SEL    = "#065858"

def _dibujar_icono_modulo(ic, color, accion):
    """Ilustración única en Canvas 110×110 para cada módulo."""
    ic.delete("all")
    sz = 110
    cx, cy = 55, 55

    # Fondo circular
    ic.create_oval(5, 5, 105, 105, fill=BG3, outline=color, width=2)

    if accion == "auditoria":
        # Carpeta grande
        ic.create_polygon(14,50, 14,88, 96,88, 96,46, 50,46, 44,38, 14,38,
                          fill=color, outline="")
        ic.create_rectangle(14, 38, 44, 50, fill=color, outline="")
        # Documentos que sobresalen
        for ox, oy in [(30, 20), (48, 14), (66, 18)]:
            ic.create_rectangle(ox, oy, ox+16, oy+32, fill=BG2, outline=color, width=1)
            ic.create_line(ox+3, oy+8,  ox+13, oy+8,  fill=color, width=1)
            ic.create_line(ox+3, oy+13, ox+13, oy+13, fill=color, width=1)
            ic.create_line(ox+3, oy+18, ox+10, oy+18, fill=color, width=1)
        # Lupa
        ic.create_oval(68, 60, 92, 84, fill=BG2, outline=color, width=2)
        ic.create_line(89, 81, 100, 92, fill=color, width=3)
        # Check dentro de lupa
        ic.create_line(74, 72, 78, 77, fill=color, width=2)
        ic.create_line(78, 77, 86, 66, fill=color, width=2)

    elif accion == "archivo_digital":
        # Gabinete archivador
        ic.create_rectangle(22, 20, 88, 90, fill=color, outline="")
        # Cajones
        for y in [22, 44, 66]:
            ic.create_rectangle(24, y, 86, y+18, fill=BG2, outline=color, width=1)
            # Manija
            ic.create_rectangle(49, y+7, 61, y+11, fill=color, outline="")
            # Líneas de archivos
            for lx in [30, 36, 42, 48, 54, 60, 66, 72, 78]:
                ic.create_line(lx, y+3, lx, y+15, fill=color, width=1)
        # Flecha digital
        ic.create_oval(70, 70, 100, 100, fill=DORADO, outline="")
        ic.create_line(80, 85, 90, 85, fill=BG2, width=2)
        ic.create_line(86, 79, 92, 85, fill=BG2, width=2)
        ic.create_line(86, 91, 92, 85, fill=BG2, width=2)

    elif accion == "xml_excel":
        # Etiqueta XML izquierda
        ic.create_rectangle(10, 28, 46, 82, fill=BG2, outline=color, width=2)
        ic.create_rectangle(10, 28, 46, 38, fill=color, outline="")
        ic.create_text(28, 33, text="XML", font=("Courier", 7, "bold"), fill=BG2)
        ic.create_text(28, 50, text="</>",  font=("Courier", 10, "bold"), fill=color)
        ic.create_line(28, 58, 28, 70, fill=color, width=1)
        ic.create_line(16, 62, 40, 62, fill=color, width=1)
        # Flecha de conversión
        ic.create_line(46, 55, 64, 55, fill=color, width=2)
        ic.create_line(58, 48, 64, 55, fill=color, width=2)
        ic.create_line(58, 62, 64, 55, fill=color, width=2)
        # Excel derecha
        ic.create_rectangle(64, 28, 100, 82, fill=BG2, outline=color, width=2)
        ic.create_rectangle(64, 28, 100, 38, fill="#1A6B3C", outline="")
        ic.create_text(82, 33, text="XLS", font=("Courier", 7, "bold"), fill=BG2)
        # Cuadrícula
        for gx in [64, 76, 88, 100]:
            ic.create_line(gx, 38, gx, 82, fill=color, width=1)
        for gy in [38, 50, 62, 74, 82]:
            ic.create_line(64, gy, 100, gy, fill=color, width=1)

    elif accion == "conciliacion":
        # Balanza / tesorería
        # Base
        ic.create_rectangle(50, 80, 60, 90, fill=color, outline="")
        ic.create_rectangle(30, 88, 80, 93, fill=color, outline="")
        # Palo vertical
        ic.create_line(55, 20, 55, 80, fill=color, width=2)
        # Barra horizontal
        ic.create_line(20, 32, 90, 32, fill=color, width=2)
        # Cadenas
        ic.create_line(20, 32, 20, 54, fill=color, width=1)
        ic.create_line(90, 32, 90, 54, fill=color, width=1)
        # Platos
        ic.create_oval(10, 54, 30, 60, fill=color, outline="")
        ic.create_oval(80, 54, 100, 60, fill=color, outline="")
        # Moneda izquierda
        ic.create_oval(14, 38, 26, 50, fill=DORADO, outline="")
        ic.create_text(20, 44, text="$", font=("Segoe UI", 7, "bold"), fill=BG2)
        # Número derecha
        ic.create_rectangle(82, 36, 98, 50, fill=BG2, outline=color, width=1)
        ic.create_line(84, 40, 96, 40, fill=color, width=1)
        ic.create_line(84, 44, 96, 44, fill=color, width=1)
        ic.create_line(84, 48, 92, 48, fill=color, width=1)
        # Triángulo central
        ic.create_polygon(50, 24, 46, 32, 64, 32, fill=color, outline="")

    elif accion == "consolidado_impuestos":
        # Pila de formularios 350
        for i, offset in enumerate([(8, 6), (4, 3), (0, 0)]):
            ox, oy = offset
            ic.create_rectangle(18+ox, 20+oy, 92+ox, 88+oy, fill=BG2, outline=color, width=1)
        # Encabezado del formulario
        ic.create_rectangle(18, 20, 92, 36, fill=color, outline="")
        ic.create_text(55, 24, text="DIAN", font=("Segoe UI", 7, "bold"), fill=BG2)
        ic.create_text(55, 31, text="Formulario 350", font=("Segoe UI", 6), fill=BG2)
        # Líneas de datos
        for gy in [42, 50, 58, 66, 74]:
            ic.create_line(26, gy, 70, gy, fill=color, width=1)
            ic.create_rectangle(72, gy-5, 86, gy+3, fill=BG3, outline=color, width=1)
        # Sello oficial
        ic.create_oval(68, 60, 94, 86, fill=color, outline="")
        ic.create_oval(70, 62, 92, 84, fill="", outline=BG2, width=1)
        ic.create_text(81, 73, text="✓", font=("Segoe UI", 10, "bold"), fill=BG2)

    elif accion == "participacion_consorcial":
        # Gráfico de torta
        ic.create_arc(18, 14, 78, 74, start=0,   extent=130, fill=color,       outline="")
        ic.create_arc(18, 14, 78, 74, start=130, extent=120, fill=DORADO,      outline="")
        ic.create_arc(18, 14, 78, 74, start=250, extent=110, fill="#A0D8D0",   outline="")
        ic.create_oval(18, 14, 78, 74, fill="", outline=BG2, width=2)
        # Nodos conectados (empresas)
        for nx, ny, nc in [(25, 90), (55, 95), (85, 88)]:
            ic.create_oval(nx-9, ny-9, nx+9, ny+9, fill=nc if nc != 25 else color, outline=BG2, width=1)
        ic.create_oval(16, 81, 34, 99, fill=color, outline=BG2, width=1)
        ic.create_oval(46, 86, 64, 104, fill=DORADO, outline=BG2, width=1)
        ic.create_oval(76, 79, 94, 97, fill="#A0D8D0", outline=BG2, width=1)
        ic.create_line(25, 81, 25, 72, fill=BG3, width=1)
        ic.create_line(55, 86, 48, 74, fill=BG3, width=1)
        ic.create_line(85, 79, 72, 71, fill=BG3, width=1)
        # Leyenda %
        ic.create_text(55, 36, text="36%", font=("Segoe UI", 7, "bold"), fill=BG2)
        ic.create_text(32, 56, text="33%", font=("Segoe UI", 7, "bold"), fill=BG2)

    elif accion == "consulta_dian":
        # Documento gobierno
        ic.create_rectangle(16, 18, 76, 90, fill=BG2, outline=color, width=1)
        ic.create_rectangle(16, 18, 76, 30, fill=color, outline="")
        ic.create_text(46, 24, text="DIAN", font=("Segoe UI", 8, "bold"), fill=BG2)
        # Líneas de documento
        for ly in [38, 46, 54, 62, 70, 78]:
            ic.create_line(24, ly, 68, ly, fill=color, width=1)
        # Puntos de estado
        for dy, dc in [(38, "#1A6B3C"), (46, "#1A6B3C"), (54, DORADO), (62, color)]:
            ic.create_oval(60, dy-4, 68, dy+4, fill=dc, outline="")
        # Lupa grande
        ic.create_oval(60, 56, 98, 94, fill=BG2, outline=color, width=3)
        ic.create_oval(63, 59, 95, 91, fill="", outline=color, width=1)
        ic.create_line(94, 91, 104, 101, fill=color, width=4)
        # Búsqueda dentro de lupa
        ic.create_line(68, 75, 90, 75, fill=color, width=2)
        ic.create_line(68, 81, 84, 81, fill=color, width=2)

    elif accion == "conciliacion_dian":
        # Dos columnas de números vs declaración
        # Columna izquierda: contabilidad
        ic.create_rectangle(12, 24, 48, 90, fill=BG2, outline=color, width=1)
        ic.create_rectangle(12, 24, 48, 34, fill=color, outline="")
        ic.create_text(30, 29, text="CONT", font=("Segoe UI", 6, "bold"), fill=BG2)
        for ry in [38, 48, 58, 68, 78]:
            ic.create_rectangle(16, ry, 44, ry+7, fill=BG3, outline="")
            ic.create_text(30, ry+3, text="###.###", font=("Courier", 5), fill=color)
        # Columna derecha: DIAN
        ic.create_rectangle(62, 24, 98, 90, fill=BG2, outline=color, width=1)
        ic.create_rectangle(62, 24, 98, 34, fill="#B03A2E", outline="")
        ic.create_text(80, 29, text="DIAN", font=("Segoe UI", 6, "bold"), fill=BG2)
        for ry in [38, 48, 58, 68, 78]:
            ic.create_rectangle(66, ry, 94, ry+7, fill=BG3, outline="")
            ic.create_text(80, ry+3, text="###.###", font=("Courier", 5), fill="#B03A2E")
        # Signo igual / diferencia en el medio
        ic.create_text(55, 50, text="=", font=("Segoe UI", 14, "bold"), fill="#1A6B3C")
        ic.create_text(55, 68, text="Δ", font=("Segoe UI", 10, "bold"), fill=DORADO)

    elif accion == "validacion_general":
        # Escudo SGI
        ic.create_polygon(55, 10,
                          90, 25, 90, 60,
                          55, 90,
                          20, 60, 20, 25,
                          fill=color, outline="")
        ic.create_polygon(55, 17,
                          84, 30, 84, 58,
                          55, 84,
                          26, 58, 26, 30,
                          fill=BG3, outline="")
        # Check grande
        ic.create_line(36, 55, 48, 68, fill=color, width=5)
        ic.create_line(48, 68, 74, 38, fill=color, width=5)
        # Texto SGI abajo
        ic.create_rectangle(34, 86, 76, 98, fill=color, outline="")
        ic.create_text(55, 92, text="SGI", font=("Segoe UI", 7, "bold"), fill=BG2)

    elif accion == "helisa_vs_nube":
        # Nube con flecha vs documento Helisa
        # Nube
        ic.create_oval(22, 38, 50, 62, fill=color, outline="")
        ic.create_oval(32, 30, 58, 56, fill=color, outline="")
        ic.create_oval(46, 36, 68, 58, fill=color, outline="")
        ic.create_rectangle(22, 48, 68, 60, fill=color, outline="")
        # Flecha VS centro
        ic.create_text(55, 72, text="vs", font=("Segoe UI", 10, "bold"), fill=color)
        # Documento Helisa abajo-derecha
        ic.create_rectangle(58, 54, 90, 90, fill=BG2, outline=color, width=2)
        ic.create_polygon(78, 54, 90, 66, 90, 54, fill=color, outline="")
        for ly in [70, 77, 84]:
            ic.create_line(63, ly, 85, ly, fill=color, width=2)

    elif accion == "admin":
        # Engranaje
        cx2, cy2, r1, r2, teeth = 55, 48, 18, 10, 8
        pts = []
        for i in range(teeth * 2):
            angle = math.pi * i / teeth
            r = r1 if i % 2 == 0 else r1 - 6
            pts += [cx2 + r*math.cos(angle), cy2 + r*math.sin(angle)]
        ic.create_polygon(pts, fill=color, outline="")
        ic.create_oval(cx2-r2, cy2-r2, cx2+r2, cy2+r2, fill=BG3, outline=BG3)
        # Personas
        for px, py in [(30, 82), (55, 78), (80, 82)]:
            ic.create_oval(px-7, py-18, px+7, py-4, fill=color, outline="")
            ic.create_arc(px-12, py-8, px+12, py+10, start=0, extent=180, fill=color, outline="")
        # Línea divisoria
        ic.create_line(16, 68, 94, 68, fill=color, width=1)

    else:
        # Genérico: documento con líneas
        ic.create_rectangle(28, 18, 76, 88, fill=BG2, outline=color, width=2)
        ic.create_polygon(60, 18, 76, 34, 76, 18, fill=color, outline="")
        for ly in [42, 52, 62, 70]:
            ic.create_line(36, ly, 68, ly, fill=color, width=2)


COLOR_AUD       = ACENTO;    COLOR_AUD_HOV  = "#005A5A"
COLOR_DIG       = PRIMARIO;  COLOR_DIG_HOV  = "#043E3E"
COLOR_XML       = "#106B8C"; COLOR_XML_HOV  = "#0C5470"
COLOR_CONCI     = DORADO;    COLOR_CONCI_HOV= "#B08030"
COLOR_IMP       = "#1A6B3C"; COLOR_IMP_HOV  = "#134F2D"
COLOR_CONS      = "#7B3FA0"; COLOR_CONS_HOV = "#5C2E78"
COLOR_DIAN      = "#B03A2E"; COLOR_DIAN_HOV = "#8B2D23"
COLOR_COND      = "#0E6655"; COLOR_COND_HOV = "#0A4F41"
COLOR_SGI       = "#7E5109"; COLOR_SGI_HOV  = "#6E4509"
COLOR_HVN       = "#1A5276"; COLOR_HVN_HOV  = "#154360"

_PROGRAMAS = [
    dict(titulo="AUDITORÍA DE ARCHIVOS",    categoria="Revisión documental",
         desc="Revisa las carpetas de soportes de cada empresa y marca cuáles quedaron incompletas (con un solo archivo). Compara contra el reporte contable (MovCont) para detectar documentos sin soporte. Genera el reporte en Excel, general o filtrado por empresa.",
         color=COLOR_AUD,  color_hov=COLOR_AUD_HOV,  accion="auditoria"),
    dict(titulo="ARCHIVO DIGITAL",          categoria="Organización documental",
         desc="Organiza los documentos escaneados sueltos en una carpeta por documento, los ubica en el árbol de carpetas correcto según un Excel de referencia y audita al final que cada carpeta haya quedado completa.",
         color=COLOR_DIG,  color_hov=COLOR_DIG_HOV,  accion="archivo_digital"),
    dict(titulo="XML A EXCEL",              categoria="Facturación electrónica",
         desc="Lee las facturas electrónicas XML (DIAN) de una carpeta y extrae emisor, receptor, ítems, impuestos y totales de cada una a un Excel, listo para revisar o cargar a contabilidad.",
         color=COLOR_XML,  color_hov=COLOR_XML_HOV,  accion="xml_excel"),
    dict(titulo="CONCILIACIÓN BANCARIA 2.1",categoria="Tesorería",
         desc="Cruza el extracto de movimientos de banco contra el papel de trabajo de contabilidad usando llave Fecha + Valor. Suma automáticamente los conceptos agrupados (4×1000, GMF, etc.) y genera el Formato de Conciliación completo en Excel.",
         color=COLOR_CONCI,color_hov=COLOR_CONCI_HOV,accion="conciliacion"),
    dict(titulo="CONSOLIDADO DE IMPUESTOS", categoria="Impuestos DIAN",
         desc="Procesa los PDFs del Formulario 350 (Retefuente DIAN) de cada mes y consolida los valores por concepto en un Excel organizado por mes, listo para revisión y declaración ante la DIAN.",
         color=COLOR_IMP,  color_hov=COLOR_IMP_HOV,  accion="consolidado_impuestos"),
    dict(titulo="PARTICIPACIÓN CONSORCIAL", categoria="Consorcios",
         desc="Calcula y distribuye la participación de cada integrante del consorcio sobre los movimientos contables, genera el PT de participación y exporta los resultados a Excel para revisión.",
         color=COLOR_CONS, color_hov=COLOR_CONS_HOV, accion="participacion_consorcial"),
    dict(titulo="CONSULTA ESTADO DIAN",     categoria="Validación DIAN",
         desc="Consulta masivamente el estado de documentos ante la DIAN, verifica la validez de facturas electrónicas y exporta el resultado de cada consulta a Excel con estado, fecha y observaciones.",
         color=COLOR_DIAN, color_hov=COLOR_DIAN_HOV, accion="consulta_dian"),
    dict(titulo="CONCILIACIÓN DIAN",        categoria="Impuestos DIAN",
         desc="Cruza los movimientos contables con las declaraciones de impuestos presentadas ante la DIAN. Detecta diferencias entre lo contabilizado y lo declarado y genera el reporte de conciliación en Excel.",
         color=COLOR_COND, color_hov=COLOR_COND_HOV, accion="conciliacion_dian"),
    dict(titulo="VALIDACIÓN GENERAL SGI",   categoria="Control SGI",
         desc="Valida documentos y datos del Sistema de Gestión de Información (SGI). Verifica integridad de registros, cruza información entre fuentes y reporta inconsistencias para corrección.",
         color=COLOR_SGI,  color_hov=COLOR_SGI_HOV,  accion="validacion_general"),
    dict(titulo="HELISA VS NUBE",           categoria="Revisión documental",
         desc="Compara los documentos causados en Helisa contra las carpetas físicas en la nube (Nextcloud). Detecta qué documentos están en Helisa pero faltan en la nube y genera un reporte Excel con los faltantes.",
         color=COLOR_HVN,  color_hov=COLOR_HVN_HOV,  accion="helisa_vs_nube"),
]


_ultima_interaccion = time.time()


def _global_excepthook(exc_type, exc_value, exc_tb):
    import traceback as _tb
    tb_str = "".join(_tb.format_exception(exc_type, exc_value, exc_tb))
    try:
        from modulos import db as _db
        _db.registrar_error("GLOBAL", exc_type.__name__, str(exc_value), tb_str)
    except Exception:
        pass
    try:
        from tkinter import messagebox
        messagebox.showerror(
            "Error inesperado — HEICONTA",
            f"Ocurrió un error no controlado.\n\n"
            f"{exc_type.__name__}: {exc_value}\n\n"
            "El error fue registrado. Puedes continuar usando HEICONTA.",
        )
    except Exception:
        pass


sys.excepthook = _global_excepthook


# ══════════════════════════════════════════════════════════════════
class MenuApp(tk.Tk):
    """Muestra el menú. Al seleccionar un módulo guarda la acción y se destruye."""

    def __init__(self, programas=None):
        super().__init__()
        self.title("HEICONTA — Suite de Automatización")
        self.configure(bg=BG)
        self._logo_img = None
        self._sel = 0
        self._sidebar_btns = []
        self._accion = None   # acción elegida; None = usuario cerró sin seleccionar
        self._programas = programas if programas is not None else _PROGRAMAS

        self._ajustar_geometria(1060, 580, min_w=860, min_h=480)
        self._build_header()
        self._build_main()
        self._build_footer()
        self.after(50, lambda: self._seleccionar(0))

        # Atajos de teclado Ctrl+1…9
        for i in range(min(9, len(self._programas))):
            self.bind(f"<Control-Key-{i+1}>",
                      lambda _, idx=i: (self._seleccionar(idx), self._abrir(self._programas[idx]["accion"])))
        self.bind("<Control-Return>", lambda _: self._abrir(self._programas[self._sel]["accion"]))
        self.bind("<Escape>", lambda _: None)

        # Rastrear inactividad
        self.bind_all("<Motion>", self._reset_inactividad)
        self.bind_all("<Key>",    self._reset_inactividad)
        self.bind_all("<Button>", self._reset_inactividad)
        self._check_inactividad()

    def _chequear_actualizacion(self):
        try:
            from modulos import db as _db
            version = _db.verificar_nueva_version()
            if version:
                self.after(0, lambda: self._badge_update.configure(
                    text=f"● Nueva versión {version} disponible — abre HEICONTA de nuevo para actualizar"))
        except Exception:
            pass

    def _reset_inactividad(self, _=None):
        global _ultima_interaccion
        _ultima_interaccion = time.time()

    def _check_inactividad(self):
        if time.time() - _ultima_interaccion > 3600:  # 60 minutos
            self._accion = "__logout__"
            self.destroy()
            return
        self.after(60_000, self._check_inactividad)

    def _ajustar_geometria(self, ancho_pref, alto_pref, min_w, min_h):
        self.update_idletasks()
        pw = self.winfo_screenwidth()
        ph = self.winfo_screenheight()
        ancho = max(min(ancho_pref, pw - 20), min(min_w, pw - 20))
        alto  = max(min(alto_pref, ph - 80),  min(min_h, ph - 80))
        x = max(0, (pw - ancho) // 2)
        y = max(0, (ph - alto) // 2 - 10)
        self.geometry(f"{ancho}x{alto}+{x}+{y}")
        self.minsize(min(min_w, ancho), min(min_h, alto))

    def _build_header(self):
        top = tk.Frame(self, bg=BG, padx=0, pady=6)
        top.pack(fill="x")

        logo_frame = tk.Frame(top, bg=BG)
        logo_frame.pack(side="left", padx=22, pady=10)

        logo_ok = False
        if PIL_OK:
            lp = get_logo_path()
            if lp:
                try:
                    img = Image.open(lp)
                    if img.mode in ("RGBA", "LA"):
                        fi = Image.new("RGBA", img.size, (255, 255, 255, 255))
                        fi.paste(img, mask=img.split()[3])
                        img = fi.convert("RGB")
                    else:
                        img = img.convert("RGB")
                    img.thumbnail(LOGO_SIZE, Image.LANCZOS)
                    self._logo_img = ImageTk.PhotoImage(img)
                    tk.Label(logo_frame, image=self._logo_img, bg=BG).pack(side="left")
                    logo_ok = True
                except Exception:
                    pass

        if not logo_ok:
            nf = tk.Frame(logo_frame, bg=BG)
            nf.pack(side="left")
            tk.Label(nf, text="HEICONTA", font=("Segoe UI", 16, "bold"),
                     bg=BG, fg=PRIMARIO).pack(anchor="w")
            tk.Label(nf, text="SUITE DE AUTOMATIZACIÓN",
                     font=("Segoe UI", 8, "bold"), bg=BG, fg=ACENTO).pack(anchor="w")

        tk.Label(top, text="Selecciona el proceso que quieres ejecutar",
                 font=("Segoe UI", 10), bg=BG, fg=TEXT_DIM).pack(side="right", padx=24)

        # Badge de actualización (se muestra si hay nueva versión en GitHub)
        self._badge_update = tk.Label(top, text="", font=("Segoe UI", 8, "bold"),
                                      bg=BG, fg="#C0392B", cursor="hand2")
        self._badge_update.pack(side="right", padx=4)
        threading.Thread(target=self._chequear_actualizacion, daemon=True).start()

        tk.Frame(self, bg=ACENTO, height=3).pack(fill="x")

    def _build_main(self):
        main = tk.Frame(self, bg=BG)
        main.pack(fill="both", expand=True)

        sidebar = tk.Frame(main, bg=SIDEBAR_BG, width=292)
        sidebar.pack_propagate(False)
        sidebar.pack(side="left", fill="y")

        # Buscador
        busq_frame = tk.Frame(sidebar, bg=SIDEBAR_BG, padx=12, pady=8)
        busq_frame.pack(fill="x")
        self._buscar_var = tk.StringVar()
        self._buscar_var.trace("w", lambda *_: self._filtrar_sidebar())
        busq_entry = tk.Entry(busq_frame, textvariable=self._buscar_var,
                              font=("Segoe UI", 9), bg="#0A5050", fg=BG2,
                              relief="flat", insertbackground=BG2,
                              highlightthickness=1, highlightbackground="#1A6B6B",
                              highlightcolor=ACENTO)
        busq_entry.pack(fill="x", ipady=5)
        busq_entry.insert(0, "🔍 Buscar...")
        busq_entry.bind("<FocusIn>",  lambda _: busq_entry.delete(0, tk.END) if busq_entry.get().startswith("🔍") else None)
        busq_entry.bind("<FocusOut>", lambda _: busq_entry.insert(0, "🔍 Buscar...") if not busq_entry.get() else None)
        self._buscar_entry = busq_entry

        # Sección recientes
        self._frame_recientes = tk.Frame(sidebar, bg=SIDEBAR_BG)
        self._frame_recientes.pack(fill="x")

        tk.Label(sidebar, text="MÓDULOS", font=("Segoe UI", 7, "bold"),
                 bg=SIDEBAR_BG, fg=TEXT_DIM_LIGHT).pack(anchor="w", padx=20, pady=(10, 6))
        tk.Frame(sidebar, bg="#1A3A60", height=1).pack(fill="x")

        self._sidebar_frame = tk.Frame(sidebar, bg=SIDEBAR_BG)
        self._sidebar_frame.pack(fill="x")

        for i, prog in enumerate(self._programas):
            btn = self._crear_item_sidebar(self._sidebar_frame, i, prog)
            self._sidebar_btns.append(btn)
            btn.pack(fill="x")

        detalle = tk.Frame(main, bg=BG2)
        detalle.pack(side="left", fill="both", expand=True)
        self._panel_detalle = detalle
        self._construir_detalle(detalle)

    def _poblar_recientes(self, recientes: list[str]):
        for w in self._frame_recientes.winfo_children():
            w.destroy()
        if not recientes:
            return
        tk.Label(self._frame_recientes, text="RECIENTES", font=("Segoe UI", 7, "bold"),
                 bg=SIDEBAR_BG, fg=TEXT_DIM_LIGHT).pack(anchor="w", padx=20, pady=(12, 4))
        for accion in recientes:
            prog = next((p for p in self._programas if p["accion"] == accion), None)
            if not prog:
                continue
            f = tk.Frame(self._frame_recientes, bg=SIDEBAR_BG, cursor="hand2")
            barra = tk.Frame(f, width=3, bg=prog["color"])
            barra.pack(side="left", fill="y")
            lbl = tk.Label(f, text=f"  {prog['titulo']}", font=("Segoe UI", 8),
                           bg=SIDEBAR_BG, fg=TEXT_DIM_LIGHT, anchor="w", padx=8, pady=5)
            lbl.pack(fill="x")
            idx = self._programas.index(prog)
            for w in (f, barra, lbl):
                w.bind("<Button-1>", lambda _, i=idx, a=accion: (self._seleccionar(i), self._abrir(a)))
                w.bind("<Enter>",    lambda _, ws=(f, barra, lbl): [x.configure(bg=SIDEBAR_HOV) for x in ws])
                w.bind("<Leave>",    lambda _, ws=(f, barra, lbl), c=prog["color"]: [x.configure(bg=SIDEBAR_BG) for x in (ws[0], ws[2])])
            f.pack(fill="x")
        tk.Frame(self._frame_recientes, bg="#1A3A60", height=1).pack(fill="x")

    def _filtrar_sidebar(self):
        query = self._buscar_var.get().strip().lower()
        if query.startswith("🔍"):
            query = ""
        for i, btn in enumerate(self._sidebar_btns):
            prog = self._programas[i]
            visible = (not query or
                       query in prog["titulo"].lower() or
                       query in prog["categoria"].lower())
            if visible:
                btn.pack(fill="x")
            else:
                btn.pack_forget()

    def _crear_item_sidebar(self, parent, idx, prog):
        outer = tk.Frame(parent, bg=SIDEBAR_BG, cursor="hand2")
        barra = tk.Frame(outer, width=4, bg=SIDEBAR_BG)
        barra.pack(side="left", fill="y")
        outer._barra = barra
        inner = tk.Frame(outer, bg=SIDEBAR_BG)
        inner.pack(side="left", fill="both", expand=True, padx=(10, 14), pady=9)
        lbl = tk.Label(inner, text=prog["titulo"], font=("Segoe UI", 9, "bold"),
                       bg=SIDEBAR_BG, fg=TEXT_DIM_LIGHT, anchor="w")
        lbl.pack(fill="x")
        lbl_cat = tk.Label(inner, text=prog["categoria"], font=("Segoe UI", 7),
                           bg=SIDEBAR_BG, fg="#4A6A8A", anchor="w")
        lbl_cat.pack(fill="x")
        outer._inner = inner; outer._lbl = lbl; outer._lbl_cat = lbl_cat

        todos = [outer, barra, inner, lbl, lbl_cat]

        def _enter(_, i=idx, ws=todos):
            if i != self._sel:
                for w in ws:
                    try: w.configure(bg=SIDEBAR_HOV)
                    except tk.TclError: pass

        def _leave(_, i=idx, ws=todos):
            if i != self._sel:
                for w in ws:
                    try: w.configure(bg=SIDEBAR_BG)
                    except tk.TclError: pass
                outer._barra.configure(bg=SIDEBAR_BG)

        def _click(_, i=idx): self._seleccionar(i)

        for w in todos:
            w.bind("<Enter>", _enter)
            w.bind("<Leave>", _leave)
            w.bind("<Button-1>", _click)
        return outer

    def _construir_detalle(self, parent):
        canvas = tk.Canvas(parent, bg=BG2, highlightthickness=0)
        canvas.pack(fill="both", expand=True)
        parent._canvas = canvas
        holder = tk.Frame(canvas, bg=BG2)
        parent._holder = holder
        parent._holder_id = canvas.create_window(0, 0, anchor="n", window=holder)

        ic = tk.Canvas(holder, width=110, height=110, bg=BG2, highlightthickness=0)
        ic.pack()
        parent._ic = ic
        lbl_cat = tk.Label(holder, text="", font=("Segoe UI", 8, "bold"), bg=BG2, fg=ACENTO)
        lbl_cat.pack(pady=(10, 0))
        parent._lbl_cat = lbl_cat
        lbl_titulo = tk.Label(holder, text="", font=("Segoe UI", 18, "bold"),
                              bg=BG2, fg=TEXT, wraplength=400, justify="center")
        lbl_titulo.pack()
        parent._lbl_titulo = lbl_titulo
        sep_wrap = tk.Frame(holder, bg=BG2)
        sep_wrap.pack(pady=12)
        sep = tk.Frame(sep_wrap, height=3, width=70)
        sep.pack()
        parent._sep = sep
        lbl_desc = tk.Label(holder, text="", font=("Segoe UI", 10),
                            bg=BG2, fg=TEXT_DIM, wraplength=400, justify="center", pady=2)
        lbl_desc.pack()
        parent._lbl_desc = lbl_desc
        btn = tk.Label(holder, text="▶   Abrir programa",
                       font=("Segoe UI", 11, "bold"), fg=BG,
                       padx=30, pady=11, cursor="hand2")
        btn.pack(pady=(22, 0))
        parent._btn = btn
        canvas.bind("<Configure>", lambda _: self._recentrar_detalle())

    def _recentrar_detalle(self):
        p = self._panel_detalle
        c, h = p._canvas, p._holder
        c.update_idletasks()
        cw, ch = c.winfo_width(), c.winfo_height()
        if cw < 10 or ch < 10:
            return
        wl = max(180, min(620, cw - 100))
        p._lbl_titulo.configure(wraplength=wl)
        p._lbl_desc.configure(wraplength=wl)
        h.update_idletasks()
        hh = h.winfo_reqheight()
        c.coords(p._holder_id, cw // 2, max(20, (ch - hh) // 2))

    def _seleccionar(self, idx):
        self._sel = idx
        prog = self._programas[idx]
        color, color_hov = prog["color"], prog["color_hov"]

        for i, btn in enumerate(self._sidebar_btns):
            sel = (i == idx)
            bg_i = SIDEBAR_SEL if sel else SIDEBAR_BG
            for w in [btn, btn._inner, btn._lbl, btn._lbl_cat]:
                try: w.configure(bg=bg_i)
                except tk.TclError: pass
            btn._barra.configure(bg=self._programas[i]["color"] if sel else SIDEBAR_BG)
            btn._lbl.configure(fg=TEXT_LIGHT if sel else TEXT_DIM_LIGHT,
                               font=("Segoe UI", 9, "bold"))
            btn._lbl_cat.configure(fg=self._programas[i]["color"] if sel else "#4A6A8A")

        p = self._panel_detalle
        p._ic.configure(bg=BG2)
        _dibujar_icono_modulo(p._ic, color, prog["accion"])

        p._lbl_cat.configure(text=prog["categoria"].upper(), fg=color)
        p._lbl_titulo.configure(text=prog["titulo"])
        p._sep.configure(bg=color)
        p._lbl_desc.configure(text=prog["desc"])
        p._btn.configure(bg=color)
        p._btn.bind("<Button-1>", lambda _: self._abrir(prog["accion"]))
        p._btn.bind("<Enter>",    lambda _: p._btn.configure(bg=color_hov))
        p._btn.bind("<Leave>",    lambda _: p._btn.configure(bg=color))
        self.after(10, self._recentrar_detalle)

    def _build_footer(self):
        tk.Frame(self, bg=BORDER, height=1).pack(fill="x")
        footer = tk.Frame(self, bg=BG, height=34)
        footer.pack_propagate(False)
        footer.pack(fill="x")
        tk.Label(footer, text="HEICONTA  ·  Suite de Automatización 2026",
                 font=("Segoe UI", 8), bg=BG, fg=TEXT_DIM).pack(side="left", padx=22, pady=8)

        # Botón Mi Perfil
        perfil_btn = tk.Label(footer, text="👤 Mi perfil",
                              font=("Segoe UI", 8), bg=BG, fg=PRIMARIO, cursor="hand2")
        perfil_btn.pack(side="left", padx=10, pady=8)
        perfil_btn.bind("<Button-1>", lambda _: self._mostrar_perfil())
        perfil_btn.bind("<Enter>",    lambda _: perfil_btn.configure(fg=ACENTO))
        perfil_btn.bind("<Leave>",    lambda _: perfil_btn.configure(fg=PRIMARIO))
        try:
            from modulos import db as _db
            u = _db.get_usuario()
            if u:
                nombre = u.get("nombre") or u.get("email", "")
                tk.Label(footer, text=f"Usuario: {nombre}",
                         font=("Segoe UI", 8), bg=BG, fg=TEXT_DIM).pack(side="right", padx=22, pady=8)
            # Indicador de conexión
            conectado = _db.verificar_conexion()
            dot   = "●"
            color = "#1A6B3C" if conectado else "#C0392B"
            texto = "En línea" if conectado else "Sin conexión"
            tk.Label(footer, text=f"{dot} {texto}",
                     font=("Segoe UI", 8), bg=BG, fg=color).pack(side="right", padx=8, pady=8)
        except Exception:
            pass

    def _mostrar_perfil(self):
        try:
            from modulos import db as _db
        except ImportError:
            import db as _db
        u = _db.get_usuario()
        recientes = _db.obtener_modulos_recientes(5)
        win = tk.Toplevel(self)
        win.title("Mi perfil")
        win.configure(bg=BG)
        win.resizable(False, False)
        win.geometry("360x320")
        win.grab_set()
        tk.Frame(win, bg=SIDEBAR_BG, height=5).pack(fill="x")
        tk.Label(win, text="👤  Mi perfil", font=("Segoe UI", 12, "bold"),
                 bg=BG, fg=GRAFITO).pack(pady=(16, 4))
        tk.Frame(win, bg=ACENTO, height=2).pack(fill="x", padx=24)
        info = tk.Frame(win, bg=BG, padx=28, pady=12)
        info.pack(fill="x")
        for lbl, val in [
            ("Correo:",   (u or {}).get("email", "—")),
            ("Nombre:",   (u or {}).get("nombre", "—")),
            ("Equipo:",   __import__("socket").gethostname()),
        ]:
            row = tk.Frame(info, bg=BG)
            row.pack(fill="x", pady=2)
            tk.Label(row, text=lbl, font=("Segoe UI", 9, "bold"),
                     bg=BG, fg=TEXT_DIM, width=10, anchor="w").pack(side="left")
            tk.Label(row, text=val, font=("Segoe UI", 9),
                     bg=BG, fg=GRAFITO, anchor="w").pack(side="left")
        tk.Frame(win, bg=BORDER, height=1).pack(fill="x", padx=24)
        tk.Label(win, text="Últimos módulos usados:", font=("Segoe UI", 9, "bold"),
                 bg=BG, fg=TEXT_DIM).pack(anchor="w", padx=28, pady=(10, 4))
        for accion in recientes:
            prog = next((p for p in self._programas if p["accion"] == accion), None)
            if prog:
                tk.Label(win, text=f"  ▸ {prog['titulo']}",
                         font=("Segoe UI", 9), bg=BG, fg=GRAFITO).pack(anchor="w", padx=28)
        if not recientes:
            tk.Label(win, text="  (sin actividad registrada)", font=("Segoe UI", 9),
                     bg=BG, fg=TEXT_DIM).pack(anchor="w", padx=28)
        tk.Label(win, text="Cerrar", font=("Segoe UI", 9, "bold"),
                 bg=PRIMARIO, fg=BLANCO, padx=20, pady=6, cursor="hand2").pack(pady=14)
        win.winfo_children()[-1].bind("<Button-1>", lambda _: win.destroy())

    def _abrir(self, accion):
        self._accion = accion
        self.destroy()


# ══════════════════════════════════════════════════════════════════
def _ejecutar(accion):
    if accion == "auditoria":
        from modulos import auditoria_archivos
        auditoria_archivos.main()
    elif accion == "archivo_digital":
        from modulos import archivo_digital
        archivo_digital.main()
    elif accion == "xml_excel":
        from modulos import xml_a_excel
        xml_a_excel.main()
    elif accion == "conciliacion":
        from modulos import conciliacion_bancaria_2
        conciliacion_bancaria_2.main()
    elif accion == "consolidado_impuestos":
        from modulos import consolidado_impuestos
        consolidado_impuestos.main()
    elif accion == "participacion_consorcial":
        from modulos import participacion_consorcial
        participacion_consorcial.main()
    elif accion == "consulta_dian":
        from modulos import consulta_dian
        consulta_dian.main()
    elif accion == "conciliacion_dian":
        from modulos import conciliacion_dian
        conciliacion_dian.main()
    elif accion == "validacion_general":
        from modulos import validacion_general
        validacion_general.main()
    elif accion == "helisa_vs_nube":
        from modulos import helisa_vs_nube
        helisa_vs_nube.main()
    elif accion == "admin":
        from modulos import admin_panel
        admin_panel.main()


def _mostrar_splash():
    """Muestra la pantalla de presentación animada usando pywebview.
    Si pywebview no está instalado, simplemente omite el splash."""
    try:
        import webview
        import threading

        # Buscar splash.html tanto en modo script como en .exe (--onedir)
        if getattr(sys, "frozen", False):
            candidatos = []
            if hasattr(sys, "_MEIPASS"):
                candidatos.append(os.path.join(sys._MEIPASS, "splash.html"))
            exe_dir = os.path.dirname(sys.executable)
            candidatos += [
                os.path.join(exe_dir, "_internal", "splash.html"),
                os.path.join(exe_dir, "splash.html"),
            ]
            splash_path = next((p for p in candidatos if os.path.exists(p)), "")
        else:
            splash_path = os.path.join(os.path.dirname(os.path.abspath(__file__)), "splash.html")

        if not splash_path or not os.path.exists(splash_path):
            return

        win = webview.create_window(
            "HEICONTA",
            splash_path,
            width=1060,
            height=660,
            frameless=True,
            easy_drag=True,
            on_top=True,
            background_color="#030E0D",
        )

        def _auto_cerrar():
            import time
            time.sleep(5)
            try:
                win.destroy()
            except Exception:
                pass

        threading.Thread(target=_auto_cerrar, daemon=True).start()
        webview.start()

    except Exception:
        pass  # pywebview no instalado o error al iniciar → omitir splash


def suite():
    activar_dpi_aware()
    ocultar_consola()
    _mostrar_splash()

    # ── LOGIN ──────────────────────────────────────────────────────────────────
    # Asegurar que 'modulos/' esté en el path (necesario al correr como .exe)
    _menu_dir = os.path.dirname(os.path.abspath(__file__))
    if _menu_dir not in sys.path:
        sys.path.insert(0, _menu_dir)

    from modulos.login_window import mostrar_login
    _login_result = mostrar_login()
    if _login_result is None:
        return  # usuario cerró la ventana sin entrar

    # ── Cargar permisos y filtrar módulos visibles ──────────────────────────
    from modulos import db as _db

    _db.registrar_sesion()   # registrar sesión activa
    _permisos = _db.cargar_permisos()
    _programas_visibles = [p for p in _PROGRAMAS if _permisos.get(p["accion"], True)]

    # Si es admin, agregar el Panel de Administración al final del menú
    if _db.es_admin():
        _programas_visibles.append(dict(
            titulo="PANEL DE ADMINISTRACIÓN",
            categoria="Administración",
            desc="Gestiona los usuarios y asigna qué módulos puede usar cada uno. "
                 "Solo visible para administradores del sistema.",
            color="#2C3E50", color_hov="#1A252F",
            accion="admin",
        ))

    while True:
        app = MenuApp(programas=_programas_visibles)
        style = ttk.Style(app)
        style.theme_use("clam")

        # Poblar recientes en background
        def _cargar_recientes(a=app):
            try:
                rec = _db.obtener_modulos_recientes(3)
                a.after(0, lambda: a._poblar_recientes(rec))
            except Exception:
                pass
        threading.Thread(target=_cargar_recientes, daemon=True).start()

        app.mainloop()

        accion = app._accion
        if not accion:
            break  # usuario cerró el menú → salir

        if accion == "__logout__":
            # Sesión caducó por inactividad → volver al login
            _db.cerrar_sesion_db()
            from modulos.login_window import mostrar_login
            _login_result = mostrar_login()
            if _login_result is None:
                break
            _db.registrar_sesion()
            _permisos = _db.cargar_permisos()
            _programas_visibles = [p for p in _PROGRAMAS if _permisos.get(p["accion"], True)]
            if _db.es_admin():
                _programas_visibles.append(dict(
                    titulo="PANEL DE ADMINISTRACIÓN", categoria="Administración",
                    desc="Gestiona usuarios y permisos.", color="#2C3E50",
                    color_hov="#1A252F", accion="admin",
                ))
            continue

        try:
            _db.registrar_actividad(accion)
            _db.actualizar_sesion()
            global _ultima_interaccion
            _ultima_interaccion = time.time()  # el usuario estuvo activo en el módulo

            # En .exe → subproceso aislado; en desarrollo → mismo proceso
            if getattr(sys, "frozen", False):
                tokens = _db.get_session_tokens()
                resultado = subprocess.run(
                    [sys.executable, "--worker", accion, json.dumps(tokens)],
                    timeout=7200,
                )
                if resultado.returncode != 0:
                    raise RuntimeError(f"El módulo terminó con error (código {resultado.returncode})")
            else:
                _ejecutar(accion)
            _ultima_interaccion = time.time()  # resetear al volver del módulo

        except subprocess.TimeoutExpired:
            _db.registrar_error(accion, "Timeout", "El módulo tardó más de 2 horas")
        except Exception as _exc:
            import traceback as _tb
            _tb_str = _tb.format_exc()
            _db.registrar_error(accion, type(_exc).__name__, str(_exc), _tb_str)
            try:
                if tk._default_root:
                    tk._default_root.destroy()
                    tk._default_root = None
            except Exception:
                pass
            _err_root = tk.Tk()
            _err_root.withdraw()
            from tkinter import messagebox as _mb
            _mb.showerror(
                "Error al abrir módulo",
                f"El módulo '{accion}' cerró con un error inesperado.\n\n"
                f"{type(_exc).__name__}: {_exc}\n\n"
                "El error fue registrado. El menú principal se reabrirá.",
                parent=_err_root,
            )
            _err_root.destroy()
            tk._default_root = None
            _tb.print_exc()


if __name__ == "__main__":
    try:
        suite()
    finally:
        # Limpiar sesión antes de salir para no dejar registro "activo" en Supabase
        try:
            from modulos import db as _db_exit
            _db_exit.cerrar_sesion_db()
        except Exception:
            pass
        os._exit(0)  # mata hilos de fondo de supabase/httpx que quedan vivos
