"""
admin_panel.py — Panel de administración de HEICONTA.
Permite al administrador asignar qué módulos puede usar cada usuario.
"""
from __future__ import annotations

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
SIDEBAR_HOV = "#055050"
BG          = "#F2F9F9"
BG2         = "#EEF5F5"
BORDER      = "#B0D5D5"
TEXT_DIM    = "#6B6B69"
TEXT_LIGHT  = "#FEFEFE"
TEXT_SUBTLE = "#8AABAB"
SUCCESS_FG  = "#1A6B3C"
ERROR_FG    = "#C0392B"

# ── Módulos y sus nombres para mostrar ────────────────────────────────────────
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
]


class AdminPanel(tk.Tk):

    def __init__(self):
        super().__init__()
        self.title("Panel de Administración — HEICONTA")
        self.configure(bg=BG)
        self.protocol("WM_DELETE_WINDOW", self.destroy)

        self._usuarios: list[dict] = []          # [{user_id, email, nombre}]
        self._permisos: dict[str, dict] = {}     # {user_id: {modulo: bool}}
        self._sel_uid: Optional[str] = None
        self._checks: dict[str, tk.BooleanVar] = {}
        self._guardando = False

        self._ajustar_geometria(780, 540)
        self._cargar_datos()
        self._build()

    # ── Geometría ─────────────────────────────────────────────────────────────

    def _ajustar_geometria(self, ancho: int, alto: int):
        self.update_idletasks()
        pw, ph = self.winfo_screenwidth(), self.winfo_screenheight()
        x = max(0, (pw - ancho) // 2)
        y = max(0, (ph - alto) // 2 - 24)
        self.geometry(f"{ancho}x{alto}+{x}+{y}")
        self.minsize(640, 440)

    # ── Carga de datos ────────────────────────────────────────────────────────

    def _cargar_datos(self):
        try:
            from modulos import db
            self._usuarios = db.listar_perfiles()
            for u in self._usuarios:
                self._permisos[u["user_id"]] = db.cargar_permisos(u["user_id"])
        except Exception as exc:
            messagebox.showerror("Error", f"No se pudieron cargar los usuarios:\n{exc}", parent=self)

    # ── Construcción de la UI ─────────────────────────────────────────────────

    def _build(self):
        # Banda de título
        tk.Frame(self, bg=SIDEBAR_BG, height=5).pack(fill="x")
        header = tk.Frame(self, bg=SIDEBAR_BG, padx=20, pady=10)
        header.pack(fill="x")
        tk.Label(header, text="Panel de Administración",
                 font=("Segoe UI", 13, "bold"), bg=SIDEBAR_BG, fg=TEXT_LIGHT).pack(side="left")
        tk.Label(header, text="Asigna los módulos disponibles para cada usuario",
                 font=("Segoe UI", 9), bg=SIDEBAR_BG, fg=TEXT_SUBTLE).pack(side="left", padx=16)

        # Área principal: lista usuarios | permisos
        main = tk.Frame(self, bg=BG)
        main.pack(fill="both", expand=True)

        # ── Panel izquierdo: lista de usuarios ────────────────────────────────
        left = tk.Frame(main, bg=SIDEBAR_BG, width=240)
        left.pack_propagate(False)
        left.pack(side="left", fill="y")

        tk.Label(left, text="USUARIOS", font=("Segoe UI", 7, "bold"),
                 bg=SIDEBAR_BG, fg=TEXT_SUBTLE).pack(anchor="w", padx=16, pady=(14, 4))
        tk.Frame(left, bg="#1A5A5A", height=1).pack(fill="x")

        # Listbox con scrollbar
        list_frame = tk.Frame(left, bg=SIDEBAR_BG)
        list_frame.pack(fill="both", expand=True, padx=0)

        scrollbar = tk.Scrollbar(list_frame, bg=SIDEBAR_BG, troughcolor=SIDEBAR_BG)
        scrollbar.pack(side="right", fill="y")

        self._listbox = tk.Listbox(
            list_frame, yscrollcommand=scrollbar.set,
            bg=SIDEBAR_BG, fg=TEXT_LIGHT, selectbackground=SIDEBAR_SEL,
            selectforeground=BLANCO, font=("Segoe UI", 9),
            relief="flat", highlightthickness=0, borderwidth=0,
            activestyle="none"
        )
        self._listbox.pack(fill="both", expand=True)
        scrollbar.config(command=self._listbox.yview)

        for u in self._usuarios:
            etiqueta = u.get("nombre") or u["email"]
            self._listbox.insert(tk.END, f"  {etiqueta}")

        self._listbox.bind("<<ListboxSelect>>", self._on_usuario_select)

        # ── Panel derecho: permisos ───────────────────────────────────────────
        right = tk.Frame(main, bg=BG)
        right.pack(side="left", fill="both", expand=True)

        # Sub-header del panel derecho
        self._lbl_usuario = tk.Label(
            right, text="← Selecciona un usuario",
            font=("Segoe UI", 11, "bold"), bg=BG, fg=TEXT_DIM, anchor="w", padx=24, pady=14
        )
        self._lbl_usuario.pack(fill="x")
        tk.Frame(right, bg=BORDER, height=1).pack(fill="x")

        # Contenedor de checkboxes
        checks_outer = tk.Frame(right, bg=BG)
        checks_outer.pack(fill="both", expand=True, padx=24, pady=16)

        tk.Label(checks_outer, text="Módulos disponibles para este usuario:",
                 font=("Segoe UI", 9, "bold"), bg=BG, fg=GRAFITO).pack(anchor="w", pady=(0, 10))

        for accion, nombre in _MODULOS:
            var = tk.BooleanVar(value=True)
            self._checks[accion] = var
            cb = tk.Checkbutton(
                checks_outer, text=nombre, variable=var,
                font=("Segoe UI", 10), bg=BG, fg=GRAFITO,
                activebackground=BG, selectcolor=BG,
                state="disabled"
            )
            cb.pack(anchor="w", pady=2)
            var._cb = cb  # guardar referencia al checkbox para habilitar/deshabilitar

        # ── Barra inferior: botón guardar + estado ────────────────────────────
        tk.Frame(self, bg=BORDER, height=1).pack(fill="x")
        bottom = tk.Frame(self, bg=BG, padx=24, pady=10)
        bottom.pack(fill="x")

        self._lbl_estado = tk.Label(
            bottom, text="", font=("Segoe UI", 9), bg=BG, fg=SUCCESS_FG
        )
        self._lbl_estado.pack(side="left")

        self._btn_guardar = tk.Label(
            bottom, text="Guardar cambios",
            font=("Segoe UI", 10, "bold"), bg=PRIMARIO, fg=BLANCO,
            padx=18, pady=7, cursor="hand2", state="disabled"
        )
        self._btn_guardar.pack(side="right")
        self._btn_guardar.bind("<Button-1>", lambda _: self._guardar())
        self._btn_guardar.bind("<Enter>", lambda _: (
            self._btn_guardar.configure(bg=ACENTO) if not self._guardando else None
        ))
        self._btn_guardar.bind("<Leave>", lambda _: (
            self._btn_guardar.configure(bg=PRIMARIO) if not self._guardando else None
        ))

        # Botón recargar usuarios
        btn_reload = tk.Label(
            bottom, text="↺ Recargar",
            font=("Segoe UI", 9), bg=BG2, fg=ACENTO,
            padx=12, pady=7, cursor="hand2"
        )
        btn_reload.pack(side="right", padx=8)
        btn_reload.bind("<Button-1>", lambda _: self._recargar())

    # ── Eventos ───────────────────────────────────────────────────────────────

    def _on_usuario_select(self, _event=None):
        sel = self._listbox.curselection()
        if not sel:
            return
        idx = sel[0]
        if idx >= len(self._usuarios):
            return
        u = self._usuarios[idx]
        self._sel_uid = u["user_id"]

        nombre = u.get("nombre") or u["email"]
        self._lbl_usuario.configure(text=f"Permisos de:  {nombre}")

        permisos = self._permisos.get(self._sel_uid, {m: True for m, _ in _MODULOS})
        for accion, _ in _MODULOS:
            var = self._checks[accion]
            var.set(permisos.get(accion, True))
            var._cb.configure(state="normal")

        self._btn_guardar.configure(state="normal", cursor="hand2")
        self._lbl_estado.configure(text="")

    def _guardar(self):
        if not self._sel_uid or self._guardando:
            return
        self._guardando = True
        self._btn_guardar.configure(text="Guardando...", bg="#6B9B9B", cursor="")
        self._lbl_estado.configure(text="")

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
            self._btn_guardar.configure(text="Guardar cambios", bg=PRIMARIO, cursor="hand2")

    def _recargar(self):
        self._sel_uid = None
        self._usuarios = []
        self._permisos = {}
        self._listbox.delete(0, tk.END)
        for accion, _ in _MODULOS:
            self._checks[accion].set(True)
            self._checks[accion]._cb.configure(state="disabled")
        self._lbl_usuario.configure(text="← Selecciona un usuario")
        self._btn_guardar.configure(state="disabled")
        self._lbl_estado.configure(text="")
        self._cargar_datos()
        for u in self._usuarios:
            etiqueta = u.get("nombre") or u["email"]
            self._listbox.insert(tk.END, f"  {etiqueta}")
        self._lbl_estado.configure(text="Lista actualizada", fg=SUCCESS_FG)


def main():
    app = AdminPanel()
    app.mainloop()
