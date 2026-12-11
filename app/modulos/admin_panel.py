"""
admin_panel.py — Panel de administración de HEICONTA.
Pestañas: Permisos | Actividad | Errores | Ajustes
"""
from __future__ import annotations

import threading
import tkinter as tk
from tkinter import messagebox
from typing import Optional

# ── Paleta HEICONTA ────────────────────────────────────────────────────────────
PRIMARIO    = "#0A7674"
ACENTO      = "#007878"
GRAFITO     = "#2C2C2A"
BLANCO      = "#FEFEFE"
SIDEBAR_BG  = "#043E3E"
SIDEBAR_SEL = "#065858"
BG          = "#F2F9F9"
BG2         = "#EEF5F5"
BORDER      = "#B0D5D5"
TEXT_DIM    = "#6B6B69"
TEXT_LIGHT  = "#FEFEFE"
TEXT_SUBTLE = "#8AABAB"
SUCCESS_FG  = "#1A6B3C"
ERROR_FG    = "#C0392B"

_MODULOS = [
    ("auditoria",                "Auditoría de Archivos"),
    ("archivo_digital",          "Archivo Digital"),
    ("xml_excel",                "XML a Excel"),
    ("conciliacion",             "Conciliación Bancaria 2.1"),
    ("consolidado_impuestos",    "Consolidado de Impuestos"),
    ("participacion_consorcial", "Participación Consorcial"),
    ("consulta_dian",            "Consulta Estado DIAN"),
    ("conciliacion_dian",        "Conciliación DIAN"),
    ("validacion_general",       "Validación General SGI"),
    ("helisa_vs_nube",           "HELISA vs NUBE"),
]

_TABS = ["Permisos", "Actividad", "Errores", "Máquinas", "Ajustes"]


class AdminPanel(tk.Tk):

    def __init__(self):
        super().__init__()
        self.title("Panel de Administración — HEICONTA")
        self.configure(bg=BG)
        self.protocol("WM_DELETE_WINDOW", self.destroy)

        self._usuarios: list[dict] = []
        self._permisos: dict[str, dict] = {}
        self._sel_uid: Optional[str] = None
        self._checks: dict[str, tk.BooleanVar] = {}
        self._guardando = False
        self._tab_actual = tk.StringVar(value="Permisos")
        self._cargando = True

        self._ajustar_geometria(900, 580)
        self._build()
        # Carga datos en hilo de fondo para no bloquear la apertura
        threading.Thread(target=self._cargar_datos_bg, daemon=True).start()

    def _ajustar_geometria(self, ancho: int, alto: int):
        self.update_idletasks()
        pw, ph = self.winfo_screenwidth(), self.winfo_screenheight()
        x = max(0, (pw - ancho) // 2)
        y = max(0, (ph - alto) // 2 - 24)
        self.geometry(f"{ancho}x{alto}+{x}+{y}")
        self.minsize(720, 480)

    def _cargar_datos_bg(self):
        """Carga perfiles + todos los permisos en 2 queries (hilo de fondo)."""
        try:
            from modulos import db
            usuarios = db.listar_perfiles()
            todos_permisos = db.cargar_todos_los_permisos()
            self._usuarios = usuarios
            # Rellena con defaults los usuarios sin permisos guardados
            for u in usuarios:
                uid = u["user_id"]
                if uid not in todos_permisos:
                    todos_permisos[uid] = {m: True for m, _ in _MODULOS}
            self._permisos = todos_permisos
            self._cargando = False
            self.after(0, self._datos_listos)
        except Exception as exc:
            self._cargando = False
            self.after(0, lambda: messagebox.showerror(
                "Error", f"No se pudieron cargar los usuarios:\n{exc}", parent=self))

    def _datos_listos(self):
        """Llamado desde hilo principal cuando los datos ya cargaron."""
        if self._tab_actual.get() == "Permisos":
            self._cambiar_tab("Permisos")

    # ── Construcción principal ────────────────────────────────────────────────

    def _build(self):
        # Header
        tk.Frame(self, bg=SIDEBAR_BG, height=5).pack(fill="x")
        header = tk.Frame(self, bg=SIDEBAR_BG, padx=20, pady=10)
        header.pack(fill="x")
        tk.Label(header, text="Panel de Administración",
                 font=("Segoe UI", 13, "bold"), bg=SIDEBAR_BG, fg=TEXT_LIGHT).pack(side="left")
        tk.Label(header, text="HEICONTA Suite",
                 font=("Segoe UI", 9), bg=SIDEBAR_BG, fg=TEXT_SUBTLE).pack(side="left", padx=16)

        # Barra de pestañas
        tab_bar = tk.Frame(self, bg=SIDEBAR_BG, padx=20)
        tab_bar.pack(fill="x")
        self._tab_btns: dict[str, tk.Label] = {}
        for tab in _TABS:
            btn = tk.Label(tab_bar, text=tab, font=("Segoe UI", 9, "bold"),
                           bg=SIDEBAR_BG, fg=TEXT_SUBTLE, padx=16, pady=8, cursor="hand2")
            btn.pack(side="left")
            btn.bind("<Button-1>", lambda _, t=tab: self._cambiar_tab(t))
            self._tab_btns[tab] = btn

        tk.Frame(self, bg=BORDER, height=1).pack(fill="x")

        # Área de contenido (frame intercambiable)
        self._content = tk.Frame(self, bg=BG)
        self._content.pack(fill="both", expand=True)

        # Barra inferior
        tk.Frame(self, bg=BORDER, height=1).pack(fill="x")
        self._bottom = tk.Frame(self, bg=BG, padx=24, pady=10)
        self._bottom.pack(fill="x")
        self._lbl_estado = tk.Label(self._bottom, text="", font=("Segoe UI", 9),
                                    bg=BG, fg=SUCCESS_FG)
        self._lbl_estado.pack(side="left")

        self._cambiar_tab("Permisos")

    def _cambiar_tab(self, tab: str):
        # Resaltar pestaña activa
        for nombre, btn in self._tab_btns.items():
            if nombre == tab:
                btn.configure(fg=BLANCO, bg=ACENTO)
            else:
                btn.configure(fg=TEXT_SUBTLE, bg=SIDEBAR_BG)

        # Limpiar contenido y barra inferior
        for w in self._content.winfo_children():
            w.destroy()
        for w in self._bottom.winfo_children():
            if w != self._lbl_estado:
                w.destroy()
        self._lbl_estado.configure(text="")

        self._tab_actual.set(tab)
        if tab == "Permisos":
            self._build_permisos()
        elif tab == "Actividad":
            self._build_actividad()
        elif tab == "Errores":
            self._build_errores()
        elif tab == "Máquinas":
            self._build_maquinas()
        elif tab == "Ajustes":
            self._build_ajustes()

    # ══════════════════════════════════════════════════════════════════════════
    # PESTAÑA: PERMISOS
    # ══════════════════════════════════════════════════════════════════════════

    def _build_permisos(self):
        main = tk.Frame(self._content, bg=BG)
        main.pack(fill="both", expand=True)

        # Panel izquierdo: lista de usuarios
        left = tk.Frame(main, bg=SIDEBAR_BG, width=240)
        left.pack_propagate(False)
        left.pack(side="left", fill="y")

        tk.Label(left, text="USUARIOS", font=("Segoe UI", 7, "bold"),
                 bg=SIDEBAR_BG, fg=TEXT_SUBTLE).pack(anchor="w", padx=16, pady=(14, 4))
        tk.Frame(left, bg="#1A5A5A", height=1).pack(fill="x")

        list_frame = tk.Frame(left, bg=SIDEBAR_BG)
        list_frame.pack(fill="both", expand=True)
        sb = tk.Scrollbar(list_frame, bg=SIDEBAR_BG, troughcolor=SIDEBAR_BG)
        sb.pack(side="right", fill="y")
        self._listbox = tk.Listbox(
            list_frame, yscrollcommand=sb.set,
            bg=SIDEBAR_BG, fg=TEXT_LIGHT, selectbackground=SIDEBAR_SEL,
            selectforeground=BLANCO, font=("Segoe UI", 9),
            relief="flat", highlightthickness=0, borderwidth=0, activestyle="none"
        )
        self._listbox.pack(fill="both", expand=True)
        sb.config(command=self._listbox.yview)

        if self._cargando:
            self._listbox.insert(tk.END, "  Cargando...")
        else:
            for u in self._usuarios:
                self._listbox.insert(tk.END, f"  {u.get('nombre') or u['email']}")
        self._listbox.bind("<<ListboxSelect>>", self._on_usuario_select)

        # Panel derecho: checkboxes
        right = tk.Frame(main, bg=BG)
        right.pack(side="left", fill="both", expand=True)

        self._lbl_usuario = tk.Label(right, text="← Selecciona un usuario",
                                     font=("Segoe UI", 11, "bold"), bg=BG, fg=TEXT_DIM,
                                     anchor="w", padx=24, pady=14)
        self._lbl_usuario.pack(fill="x")
        tk.Frame(right, bg=BORDER, height=1).pack(fill="x")

        checks_outer = tk.Frame(right, bg=BG)
        checks_outer.pack(fill="both", expand=True, padx=24, pady=16)
        tk.Label(checks_outer, text="Módulos disponibles para este usuario:",
                 font=("Segoe UI", 9, "bold"), bg=BG, fg=GRAFITO).pack(anchor="w", pady=(0, 10))

        for accion, nombre in _MODULOS:
            var = tk.BooleanVar(value=True)
            self._checks[accion] = var
            cb = tk.Checkbutton(checks_outer, text=nombre, variable=var,
                                font=("Segoe UI", 10), bg=BG, fg=GRAFITO,
                                activebackground=BG, selectcolor=BG, state="disabled")
            cb.pack(anchor="w", pady=2)
            var._cb = cb

        # Botones en barra inferior
        btn_reload = tk.Label(self._bottom, text="↺ Recargar",
                              font=("Segoe UI", 9), bg=BG2, fg=ACENTO,
                              padx=12, pady=7, cursor="hand2")
        btn_reload.pack(side="right", padx=8)
        btn_reload.bind("<Button-1>", lambda _: self._recargar_permisos())

        self._btn_guardar = tk.Label(self._bottom, text="Guardar cambios",
                                     font=("Segoe UI", 10, "bold"), bg=PRIMARIO, fg=BLANCO,
                                     padx=18, pady=7, cursor="hand2", state="disabled")
        self._btn_guardar.pack(side="right")
        self._btn_guardar.bind("<Button-1>", lambda _: self._guardar_permisos())

    def _on_usuario_select(self, _event=None):
        sel = self._listbox.curselection()
        if not sel or sel[0] >= len(self._usuarios):
            return
        u = self._usuarios[sel[0]]
        self._sel_uid = u["user_id"]
        self._lbl_usuario.configure(text=f"Permisos de:  {u.get('nombre') or u['email']}")
        permisos = self._permisos.get(self._sel_uid, {m: True for m, _ in _MODULOS})
        for accion, _ in _MODULOS:
            self._checks[accion].set(permisos.get(accion, True))
            self._checks[accion]._cb.configure(state="normal")
        self._btn_guardar.configure(state="normal")
        self._lbl_estado.configure(text="")

    def _guardar_permisos(self):
        if not self._sel_uid or self._guardando:
            return
        self._guardando = True
        self._btn_guardar.configure(text="Guardando...", bg="#6B9B9B")
        nuevos = {accion: self._checks[accion].get() for accion, _ in _MODULOS}
        try:
            from modulos import db
            db.guardar_permisos(self._sel_uid, nuevos)
            self._permisos[self._sel_uid] = nuevos
            self._lbl_estado.configure(text="✓  Guardado correctamente", fg=SUCCESS_FG)
        except Exception as exc:
            self._lbl_estado.configure(text=f"✗  Error: {exc}", fg=ERROR_FG)
        finally:
            self._guardando = False
            self._btn_guardar.configure(text="Guardar cambios", bg=PRIMARIO)

    def _recargar_permisos(self):
        self._sel_uid = None
        self._usuarios = []
        self._permisos = {}
        self._listbox.delete(0, tk.END)
        for accion, _ in _MODULOS:
            self._checks[accion].set(True)
            self._checks[accion]._cb.configure(state="disabled")
        self._lbl_usuario.configure(text="← Selecciona un usuario")
        self._btn_guardar.configure(state="disabled")
        self._cargar_datos()
        for u in self._usuarios:
            self._listbox.insert(tk.END, f"  {u.get('nombre') or u['email']}")
        self._lbl_estado.configure(text="Lista actualizada", fg=SUCCESS_FG)

    # ══════════════════════════════════════════════════════════════════════════
    # PESTAÑA: ACTIVIDAD
    # ══════════════════════════════════════════════════════════════════════════

    def _build_actividad(self):
        self._build_tabla_log("actividad")

    # ══════════════════════════════════════════════════════════════════════════
    # PESTAÑA: ERRORES
    # ══════════════════════════════════════════════════════════════════════════

    def _build_errores(self):
        self._build_tabla_log("errores")

    def _build_tabla_log(self, tipo: str):
        from modulos import db

        frame = tk.Frame(self._content, bg=BG)
        frame.pack(fill="both", expand=True)

        # Cabecera
        hdr = tk.Frame(frame, bg=BG, padx=24, pady=12)
        hdr.pack(fill="x")
        titulo = "Registro de Actividad" if tipo == "actividad" else "Registro de Errores"
        tk.Label(hdr, text=titulo, font=("Segoe UI", 11, "bold"),
                 bg=BG, fg=GRAFITO).pack(side="left")

        btn_reload = tk.Label(hdr, text="↺ Actualizar", font=("Segoe UI", 9),
                              bg=BG2, fg=ACENTO, padx=10, pady=4, cursor="hand2")
        btn_reload.pack(side="right")
        btn_reload.bind("<Button-1>", lambda _: self._cambiar_tab(
            "Actividad" if tipo == "actividad" else "Errores"))

        tk.Frame(frame, bg=BORDER, height=1).pack(fill="x")

        # Tabla con scrollbar
        tabla_frame = tk.Frame(frame, bg=BG)
        tabla_frame.pack(fill="both", expand=True, padx=16, pady=12)

        sb_y = tk.Scrollbar(tabla_frame)
        sb_y.pack(side="right", fill="y")
        sb_x = tk.Scrollbar(tabla_frame, orient="horizontal")
        sb_x.pack(side="bottom", fill="x")

        if tipo == "actividad":
            cols = ("Fecha", "Usuario", "Módulo", "Acción")
            datos_raw = db.listar_actividad(100)
            filas = []
            for r in datos_raw:
                perfil = (r.get("perfiles") or {})
                email  = perfil.get("email", r.get("user_id", ""))[:30]
                fecha  = (r.get("created_at") or "")[:19].replace("T", " ")
                filas.append((fecha, email, r.get("modulo", ""), r.get("accion", "")))
        else:
            cols = ("Fecha", "Usuario", "Módulo", "Tipo error", "Versión", "Mensaje")
            datos_raw = db.listar_errores(50)
            filas = []
            for r in datos_raw:
                perfil = (r.get("perfiles") or {})
                email  = perfil.get("email", "")[:25]
                fecha  = (r.get("created_at") or "")[:19].replace("T", " ")
                filas.append((fecha, email,
                               r.get("modulo", ""),
                               r.get("error_tipo", ""),
                               r.get("version_app", ""),
                               (r.get("error_msg") or "")[:60]))

        import tkinter.ttk as ttk
        style = ttk.Style(self)
        style.theme_use("clam")
        style.configure("Log.Treeview", background=BLANCO, fieldbackground=BLANCO,
                        foreground=GRAFITO, font=("Segoe UI", 9), rowheight=24)
        style.configure("Log.Treeview.Heading", background=BG2, foreground=GRAFITO,
                        font=("Segoe UI", 9, "bold"))

        tree = ttk.Treeview(tabla_frame, columns=cols, show="headings",
                            yscrollcommand=sb_y.set, xscrollcommand=sb_x.set,
                            style="Log.Treeview")
        for col in cols:
            tree.heading(col, text=col)
            tree.column(col, width=140, minwidth=80)

        for fila in filas:
            tree.insert("", tk.END, values=fila)

        tree.pack(fill="both", expand=True)
        sb_y.config(command=tree.yview)
        sb_x.config(command=tree.xview)

        if not filas:
            tk.Label(frame, text="Sin registros aún.", font=("Segoe UI", 10),
                     bg=BG, fg=TEXT_DIM).pack(pady=20)

    # ══════════════════════════════════════════════════════════════════════════
    # PESTAÑA: MÁQUINAS
    # ══════════════════════════════════════════════════════════════════════════

    def _build_maquinas(self):
        try:
            from modulos import db
        except ImportError:
            import db

        frame = tk.Frame(self._content, bg=BG, padx=24, pady=16)
        frame.pack(fill="both", expand=True)

        tk.Label(frame, text="Whitelist de equipos autorizados",
                 font=("Segoe UI", 11, "bold"), bg=BG, fg=GRAFITO).pack(anchor="w")
        tk.Label(frame,
                 text="Si la lista está vacía, todos los equipos pueden entrar.\n"
                      "Al agregar al menos uno, solo esos equipos podrán iniciar sesión.",
                 font=("Segoe UI", 9), bg=BG, fg=TEXT_DIM, justify="left").pack(anchor="w", pady=(2, 12))

        # ── Formulario agregar ───────────────────────────────────────────────
        form = tk.Frame(frame, bg=BG2, padx=16, pady=12)
        form.pack(fill="x")

        tk.Label(form, text="Nombre del equipo (hostname):", font=("Segoe UI", 9),
                 bg=BG2, fg=GRAFITO).grid(row=0, column=0, sticky="w")
        import socket as _socket
        hostname_actual = _socket.gethostname()
        tk.Label(form, text=f"(Este equipo: {hostname_actual})",
                 font=("Segoe UI", 8), bg=BG2, fg=TEXT_DIM).grid(row=0, column=1, sticky="w", padx=8)

        entry_host = tk.Entry(form, font=("Segoe UI", 10), width=28,
                              relief="flat", highlightthickness=1,
                              highlightbackground=BORDER, highlightcolor=PRIMARIO)
        entry_host.grid(row=1, column=0, pady=(4, 0), sticky="w")

        tk.Label(form, text="Descripción (opcional):", font=("Segoe UI", 9),
                 bg=BG2, fg=GRAFITO).grid(row=0, column=2, sticky="w", padx=(20, 0))
        entry_desc = tk.Entry(form, font=("Segoe UI", 10), width=28,
                              relief="flat", highlightthickness=1,
                              highlightbackground=BORDER, highlightcolor=PRIMARIO)
        entry_desc.grid(row=1, column=2, pady=(4, 0), sticky="w", padx=(20, 0))

        def _agregar_este():
            entry_host.delete(0, tk.END)
            entry_host.insert(0, hostname_actual)

        btn_este = tk.Label(form, text="Usar este equipo", font=("Segoe UI", 8),
                            bg=BG2, fg=PRIMARIO, cursor="hand2")
        btn_este.grid(row=2, column=0, sticky="w", pady=(4, 0))
        btn_este.bind("<Button-1>", lambda _: _agregar_este())

        def _agregar():
            h = entry_host.get().strip()
            if not h:
                return
            resultado = db.agregar_maquina(h, entry_desc.get())
            if resultado["ok"]:
                entry_host.delete(0, tk.END)
                entry_desc.delete(0, tk.END)
                self._lbl_estado.configure(text=f"✓ Equipo '{h.upper()}' agregado.", fg=SUCCESS_FG)
                self._refrescar_lista_maquinas(lista_frame, db)
            else:
                self._lbl_estado.configure(text=f"✗ {resultado.get('error','Error')}", fg=ERROR_FG)

        btn_add = tk.Label(form, text="  + Agregar  ", font=("Segoe UI", 10, "bold"),
                           bg=PRIMARIO, fg=BLANCO, padx=12, pady=6, cursor="hand2")
        btn_add.grid(row=1, column=3, padx=(16, 0))
        btn_add.bind("<Button-1>", lambda _: _agregar())

        # ── Lista de máquinas ────────────────────────────────────────────────
        tk.Frame(frame, bg=BORDER, height=1).pack(fill="x", pady=12)

        lista_frame = tk.Frame(frame, bg=BG)
        lista_frame.pack(fill="both", expand=True)
        self._refrescar_lista_maquinas(lista_frame, db)

        # Barra inferior
        tk.Label(self._bottom,
                 text="Los cambios se aplican en el próximo inicio de sesión de cada usuario.",
                 font=("Segoe UI", 8), bg=BG, fg=TEXT_DIM).pack(side="right", padx=8)

    def _refrescar_lista_maquinas(self, lista_frame, db):
        for w in lista_frame.winfo_children():
            w.destroy()

        maquinas = db.listar_maquinas_permitidas()

        if not maquinas:
            tk.Label(lista_frame, text="Sin equipos registrados — todos pueden entrar.",
                     font=("Segoe UI", 10), bg=BG, fg=TEXT_DIM).pack(pady=8)
            return

        # Encabezado
        hdr = tk.Frame(lista_frame, bg=BG2, padx=8, pady=6)
        hdr.pack(fill="x")
        for txt, w in [("Hostname", 20), ("Descripción", 30), ("Estado", 10), ("", 14)]:
            tk.Label(hdr, text=txt, font=("Segoe UI", 8, "bold"),
                     bg=BG2, fg=TEXT_DIM, width=w, anchor="w").pack(side="left")

        for m in maquinas:
            row = tk.Frame(lista_frame, bg=BLANCO, padx=8, pady=5)
            row.pack(fill="x")
            tk.Frame(lista_frame, bg=BORDER, height=1).pack(fill="x")

            tk.Label(row, text=m["hostname"], font=("Segoe UI", 9, "bold"),
                     bg=BLANCO, fg=GRAFITO, width=20, anchor="w").pack(side="left")
            tk.Label(row, text=m.get("descripcion") or "—", font=("Segoe UI", 9),
                     bg=BLANCO, fg=TEXT_DIM, width=30, anchor="w").pack(side="left")

            activa = m.get("activa", True)
            estado_lbl = tk.Label(row,
                                  text="● Activa" if activa else "○ Inactiva",
                                  font=("Segoe UI", 9),
                                  bg=BLANCO,
                                  fg=SUCCESS_FG if activa else TEXT_DIM,
                                  width=10, anchor="w")
            estado_lbl.pack(side="left")

            def _toggle(mid=m["id"], act=activa, lf=lista_frame, d=db):
                db.toggle_maquina(mid, not act)
                self._lbl_estado.configure(text="✓ Estado actualizado.", fg=SUCCESS_FG)
                self._refrescar_lista_maquinas(lf, d)

            def _eliminar(mid=m["id"], h=m["hostname"], lf=lista_frame, d=db):
                from tkinter import messagebox
                if messagebox.askyesno("Confirmar", f"¿Eliminar el equipo '{h}'?", parent=self):
                    db.eliminar_maquina(mid)
                    self._lbl_estado.configure(text=f"✓ Equipo '{h}' eliminado.", fg=SUCCESS_FG)
                    self._refrescar_lista_maquinas(lf, d)

            btn_toggle = tk.Label(row, text="Activar" if not activa else "Pausar",
                                  font=("Segoe UI", 8), bg=BLANCO, fg=PRIMARIO, cursor="hand2")
            btn_toggle.pack(side="left", padx=4)
            btn_toggle.bind("<Button-1>", lambda _, t=_toggle: t())

            btn_del = tk.Label(row, text="Eliminar", font=("Segoe UI", 8),
                               bg=BLANCO, fg=ERROR_FG, cursor="hand2")
            btn_del.pack(side="left", padx=4)
            btn_del.bind("<Button-1>", lambda _, e=_eliminar: e())

    # ══════════════════════════════════════════════════════════════════════════
    # PESTAÑA: AJUSTES
    # ══════════════════════════════════════════════════════════════════════════

    def _build_ajustes(self):
        import threading as _t
        from modulos import db
        frame = tk.Frame(self._content, bg=BG)
        frame.pack(fill="both", expand=True, padx=32, pady=20)

        # ── Modo mantenimiento ────────────────────────────────────────────────
        tk.Label(frame, text="Modo mantenimiento",
                 font=("Segoe UI", 11, "bold"), bg=BG, fg=GRAFITO).pack(anchor="w")
        tk.Label(frame,
                 text="Mientras esté activo, solo los administradores pueden entrar.\n"
                      "Los demás usuarios verán el mensaje que escribas aquí.",
                 font=("Segoe UI", 9), bg=BG, fg=TEXT_DIM, justify="left").pack(anchor="w", pady=(2, 10))

        mant_frame = tk.Frame(frame, bg=BG2, padx=16, pady=12)
        mant_frame.pack(fill="x")

        # Fila 1: estado actual + botón toggle
        fila1 = tk.Frame(mant_frame, bg=BG2)
        fila1.pack(fill="x")

        lbl_estado_mant = tk.Label(fila1, text="Cargando...",
                                   font=("Segoe UI", 10, "bold"), bg=BG2, fg=TEXT_DIM)
        lbl_estado_mant.pack(side="left")

        btn_toggle_mant = tk.Label(fila1, text="",
                                   font=("Segoe UI", 10, "bold"), bg=PRIMARIO, fg=BLANCO,
                                   padx=16, pady=6, cursor="hand2")
        btn_toggle_mant.pack(side="right")

        # Fila 2: mensaje personalizado
        tk.Label(mant_frame, text="Mensaje para los usuarios:",
                 font=("Segoe UI", 9), bg=BG2, fg=GRAFITO).pack(anchor="w", pady=(10, 2))
        entry_mant_msg = tk.Entry(mant_frame, font=("Segoe UI", 10), bg="#FAFEFE",
                                  relief="flat", highlightthickness=1,
                                  highlightbackground=BORDER, highlightcolor=PRIMARIO, width=55)
        entry_mant_msg.pack(fill="x", ipady=6)

        lbl_mant_ok = tk.Label(mant_frame, text="", font=("Segoe UI", 9), bg=BG2)
        lbl_mant_ok.pack(anchor="w", pady=(6, 0))

        _mant_estado = {"activo": False}

        def _aplicar_toggle():
            nuevo = not _mant_estado["activo"]
            msg = entry_mant_msg.get().strip() or \
                  "La aplicación está en mantenimiento.\nIntenta más tarde."
            try:
                db.guardar_config_app("mantenimiento_activo", "true" if nuevo else "false")
                db.guardar_config_app("mantenimiento_mensaje", msg)
                _mant_estado["activo"] = nuevo
                _actualizar_ui_mant()
                estado_txt = "activado" if nuevo else "desactivado"
                lbl_mant_ok.configure(text=f"✓  Modo mantenimiento {estado_txt}.", fg=SUCCESS_FG)
            except Exception as exc:
                lbl_mant_ok.configure(text=f"✗  {exc}", fg=ERROR_FG)

        def _actualizar_ui_mant():
            activo = _mant_estado["activo"]
            if activo:
                lbl_estado_mant.configure(text="● EN MANTENIMIENTO", fg="#C0392B")
                btn_toggle_mant.configure(text="Desactivar mantenimiento", bg="#C0392B")
            else:
                lbl_estado_mant.configure(text="○ Normal — app disponible", fg=SUCCESS_FG)
                btn_toggle_mant.configure(text="Activar mantenimiento", bg=PRIMARIO)

        btn_toggle_mant.bind("<Button-1>", lambda _: _aplicar_toggle())

        def _cargar_mant():
            estado = db.obtener_modo_mantenimiento()
            _mant_estado["activo"] = estado["activo"]
            entry_mant_msg.delete(0, tk.END)
            entry_mant_msg.insert(0, estado["mensaje"])
            self.after(0, _actualizar_ui_mant)

        _t.Thread(target=_cargar_mant, daemon=True).start()

        tk.Frame(frame, bg=BORDER, height=1).pack(fill="x", pady=16)

        # ── Restablecer contraseña ────────────────────────────────────────────
        tk.Label(frame, text="Restablecer contraseña de usuario",
                 font=("Segoe UI", 11, "bold"), bg=BG, fg=GRAFITO).pack(anchor="w")
        tk.Label(frame, text="Escribe el correo del usuario y le llegará un email para restablecer su contraseña.",
                 font=("Segoe UI", 9), bg=BG, fg=TEXT_DIM, wraplength=500, justify="left").pack(anchor="w", pady=(4, 10))

        reset_frame = tk.Frame(frame, bg=BG)
        reset_frame.pack(anchor="w", fill="x")
        entry_reset = tk.Entry(reset_frame, font=("Segoe UI", 10), bg="#FAFEFE",
                               relief="flat", highlightthickness=1,
                               highlightbackground=BORDER, highlightcolor=PRIMARIO, width=35)
        entry_reset.pack(side="left", ipady=6, padx=(0, 10))

        lbl_reset_ok = tk.Label(reset_frame, text="", font=("Segoe UI", 9), bg=BG)
        lbl_reset_ok.pack(side="left")

        def _enviar_reset():
            email = entry_reset.get().strip()
            if not email:
                lbl_reset_ok.configure(text="Escribe el correo.", fg=ERROR_FG)
                return
            resultado = db.enviar_reset_password(email)
            if resultado["ok"]:
                lbl_reset_ok.configure(text=f"✓  Email enviado a {email}", fg=SUCCESS_FG)
            else:
                lbl_reset_ok.configure(text=f"✗  {resultado.get('error','')}", fg=ERROR_FG)

        btn_reset = tk.Label(reset_frame, text="Enviar email",
                             font=("Segoe UI", 9, "bold"), bg=PRIMARIO, fg=BLANCO,
                             padx=14, pady=6, cursor="hand2")
        btn_reset.pack(side="left")
        btn_reset.bind("<Button-1>", lambda _: _enviar_reset())

        tk.Frame(frame, bg=BORDER, height=1).pack(fill="x", pady=20)

        # ── Versión de la app ──────────────────────────────────────────────────
        tk.Label(frame, text="Versión de la aplicación",
                 font=("Segoe UI", 11, "bold"), bg=BG, fg=GRAFITO).pack(anchor="w")
        tk.Label(frame, text="Actualiza la versión en Supabase. Los usuarios verán este número en el menú.",
                 font=("Segoe UI", 9), bg=BG, fg=TEXT_DIM, wraplength=500, justify="left").pack(anchor="w", pady=(4, 10))

        ver_frame = tk.Frame(frame, bg=BG)
        ver_frame.pack(anchor="w", fill="x")
        tk.Label(ver_frame, text="Versión:", font=("Segoe UI", 9), bg=BG, fg=GRAFITO).pack(side="left")
        entry_ver = tk.Entry(ver_frame, font=("Segoe UI", 10), bg="#FAFEFE",
                             relief="flat", highlightthickness=1,
                             highlightbackground=BORDER, highlightcolor=PRIMARIO, width=12)
        entry_ver.insert(0, "…")
        entry_ver.pack(side="left", ipady=6, padx=8)

        tk.Label(ver_frame, text="Notas:", font=("Segoe UI", 9), bg=BG, fg=GRAFITO).pack(side="left")
        entry_notas = tk.Entry(ver_frame, font=("Segoe UI", 10), bg="#FAFEFE",
                               relief="flat", highlightthickness=1,
                               highlightbackground=BORDER, highlightcolor=PRIMARIO, width=28)
        entry_notas.pack(side="left", ipady=6, padx=8)

        def _poblar_version():
            config = db.obtener_config_app()
            entry_ver.delete(0, tk.END)
            entry_ver.insert(0, config.get("version_actual", "1.0.0"))
            entry_notas.delete(0, tk.END)
            entry_notas.insert(0, config.get("version_notas", ""))

        _t.Thread(target=_poblar_version, daemon=True).start()

        lbl_ver_ok = tk.Label(frame, text="", font=("Segoe UI", 9), bg=BG)
        lbl_ver_ok.pack(anchor="w", pady=(6, 0))

        def _guardar_version():
            ver   = entry_ver.get().strip()
            notas = entry_notas.get().strip()
            if not ver:
                lbl_ver_ok.configure(text="Escribe la versión.", fg=ERROR_FG)
                return
            try:
                db.guardar_config_app("version_actual", ver)
                db.guardar_config_app("version_notas", notas)
                lbl_ver_ok.configure(text=f"✓  Versión {ver} publicada.", fg=SUCCESS_FG)
            except Exception as exc:
                lbl_ver_ok.configure(text=f"✗  {exc}", fg=ERROR_FG)

        btn_ver = tk.Label(ver_frame, text="Publicar",
                           font=("Segoe UI", 9, "bold"), bg=ACENTO, fg=BLANCO,
                           padx=14, pady=6, cursor="hand2")
        btn_ver.pack(side="left", padx=8)
        btn_ver.bind("<Button-1>", lambda _: _guardar_version())


def main():
    app = AdminPanel()
    app.mainloop()
