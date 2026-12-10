"""
MENÚ PRINCIPAL — HEICONTA Suite
Un único ejecutable: muestra el menú, abre el módulo elegido,
y al cerrarlo regresa al menú (bucle sin recursión).
"""

import os
import sys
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

COLOR_AUD       = ACENTO;    COLOR_AUD_HOV  = "#005A5A"
COLOR_DIG       = PRIMARIO;  COLOR_DIG_HOV  = "#043E3E"
COLOR_XML       = "#106B8C"; COLOR_XML_HOV  = "#0C5470"
COLOR_CONCI     = DORADO;    COLOR_CONCI_HOV= "#B08030"
COLOR_IMP       = "#1A6B3C"; COLOR_IMP_HOV  = "#134F2D"
COLOR_CONS      = "#7B3FA0"; COLOR_CONS_HOV = "#5C2E78"
COLOR_DIAN      = "#B03A2E"; COLOR_DIAN_HOV = "#8B2D23"
COLOR_COND      = "#0E6655"; COLOR_COND_HOV = "#0A4F41"
COLOR_SGI       = "#7E5109"; COLOR_SGI_HOV  = "#6E4509"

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
]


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
        top = tk.Frame(self, bg=BG, height=68)
        top.pack_propagate(False)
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
        tk.Frame(self, bg=ACENTO, height=3).pack(fill="x")

    def _build_main(self):
        main = tk.Frame(self, bg=BG)
        main.pack(fill="both", expand=True)

        sidebar = tk.Frame(main, bg=SIDEBAR_BG, width=292)
        sidebar.pack_propagate(False)
        sidebar.pack(side="left", fill="y")

        tk.Label(sidebar, text="MÓDULOS", font=("Segoe UI", 7, "bold"),
                 bg=SIDEBAR_BG, fg=TEXT_DIM_LIGHT).pack(anchor="w", padx=20, pady=(16, 6))
        tk.Frame(sidebar, bg="#1A3A60", height=1).pack(fill="x")

        for i, prog in enumerate(self._programas):
            btn = self._crear_item_sidebar(sidebar, i, prog)
            self._sidebar_btns.append(btn)
            btn.pack(fill="x")

        detalle = tk.Frame(main, bg=BG2)
        detalle.pack(side="left", fill="both", expand=True)
        self._panel_detalle = detalle
        self._construir_detalle(detalle)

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

        ic = tk.Canvas(holder, width=76, height=76, bg=BG2, highlightthickness=0)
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
        p._ic.delete("all")
        p._ic.configure(bg=BG2)
        p._ic.create_oval(4,4,72,72, fill=BG3, outline=color, width=2)
        p._ic.create_rectangle(22,14,54,62, fill=color, outline="")
        p._ic.create_rectangle(24,16,52,60, fill=BG2,   outline="")
        p._ic.create_line(30,24,46,24, fill=color, width=2)
        p._ic.create_line(30,30,46,30, fill=color, width=2)
        p._ic.create_line(30,36,42,36, fill=color, width=2)
        p._ic.create_line(30,42,44,42, fill=color, width=2)
        p._ic.create_polygon(44,14,54,24,54,14, fill=color, outline="")
        p._ic.create_line(44,14,44,24, fill=BG2, width=1)
        p._ic.create_line(44,24,54,24, fill=BG2, width=1)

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
    elif accion == "admin":
        from modulos import admin_panel
        admin_panel.main()


def _mostrar_splash():
    """Muestra la pantalla de presentación animada usando pywebview.
    Si pywebview no está instalado, simplemente omite el splash."""
    try:
        import webview
        import threading

        splash_path = os.path.join(os.path.dirname(os.path.abspath(__file__)), "splash.html")
        if not os.path.exists(splash_path):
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
            time.sleep(8)            # tiempo suficiente para ver todas las animaciones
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
        app.mainloop()

        accion = app._accion
        if not accion:
            break  # usuario cerró el menú → salir

        try:
            _db.registrar_actividad(accion)   # log de actividad
            _db.actualizar_sesion()           # mantener sesión viva
            _ejecutar(accion)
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
                f"El error fue registrado. El menú principal se reabrirá.",
                parent=_err_root,
            )
            _err_root.destroy()
            tk._default_root = None
            _tb.print_exc()


if __name__ == "__main__":
    suite()
