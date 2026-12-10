"""
login_window.py — Pantalla de inicio de sesión de HEICONTA.
Se muestra antes del menú principal. Verifica credenciales contra Supabase.
"""
from __future__ import annotations

import os
import sys
import threading
import tkinter as tk
from typing import Optional

# ── Paleta HEICONTA ────────────────────────────────────────────────────────────
PRIMARIO    = "#0A7674"
ACENTO      = "#007878"
GRAFITO     = "#2C2C2A"
BLANCO      = "#FEFEFE"
ERROR_FG    = "#C0392B"
BG          = "#F2F9F9"
BG_ENTRY    = "#FAFEFE"
TEXT_DIM    = "#4A6A6A"
TEXT_SUBTLE = "#8AABAB"
SIDEBAR_BG  = "#043E3E"


def _get_logo_path() -> str:
    candidatos = []
    if getattr(sys, "frozen", False):
        if hasattr(sys, "_MEIPASS"):
            candidatos.append(os.path.join(sys._MEIPASS, "LOGO HEICONTA.png"))
        exe_dir = os.path.dirname(sys.executable)
        candidatos += [
            os.path.join(exe_dir, "_internal", "LOGO HEICONTA.png"),
            os.path.join(exe_dir, "LOGO HEICONTA.png"),
        ]
    else:
        candidatos.append(
            os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))),
                         "LOGO HEICONTA.png")
        )
    for ruta in candidatos:
        if os.path.exists(ruta):
            return ruta
    return ""


class LoginWindow(tk.Tk):
    """
    Ventana de login HEICONTA.
    Tras .mainloop() consultar .resultado:
      {"ok": True, "user": {"id", "email", "nombre"}}  → éxito
      None                                              → cerró sin entrar
    """

    def __init__(self):
        super().__init__()
        self.title("HEICONTA — Inicio de sesión")
        self.configure(bg=BG)
        self.resizable(False, False)
        self.resultado: Optional[dict] = None
        self._bloqueado = False

        self._ajustar_geometria(400, 500)
        self.protocol("WM_DELETE_WINDOW", self._cerrar)
        self._build()

    # ── Geometría ─────────────────────────────────────────────────────────────

    def _ajustar_geometria(self, ancho: int, alto: int):
        self.update_idletasks()
        pw, ph = self.winfo_screenwidth(), self.winfo_screenheight()
        x = max(0, (pw - ancho) // 2)
        y = max(0, (ph - alto) // 2 - 24)
        self.geometry(f"{ancho}x{alto}+{x}+{y}")

    # ── Construcción de la UI ─────────────────────────────────────────────────

    def _build(self):
        # Banda superior
        tk.Frame(self, bg=SIDEBAR_BG, height=5).pack(fill="x")

        # Área de contenido
        cont = tk.Frame(self, bg=BG, padx=44, pady=28)
        cont.pack(fill="both", expand=True)

        # Intentar mostrar logo
        logo_ok = False
        try:
            from PIL import Image, ImageTk
            lp = _get_logo_path()
            if lp:
                img = Image.open(lp)
                if img.mode in ("RGBA", "LA"):
                    fondo = Image.new("RGBA", img.size, (242, 249, 249, 255))
                    fondo.paste(img, mask=img.split()[3])
                    img = fondo.convert("RGB")
                else:
                    img = img.convert("RGB")
                img.thumbnail((240, 72), Image.LANCZOS)
                self._logo_img = ImageTk.PhotoImage(img)
                tk.Label(cont, image=self._logo_img, bg=BG).pack(pady=(0, 4))
                logo_ok = True
        except Exception:
            pass

        if not logo_ok:
            tk.Label(cont, text="HEICONTA", font=("Segoe UI", 20, "bold"),
                     bg=BG, fg=PRIMARIO).pack()
            tk.Label(cont, text="Suite de Automatización",
                     font=("Segoe UI", 9), bg=BG, fg=TEXT_DIM).pack(pady=(2, 4))

        # Separador
        tk.Frame(cont, bg=ACENTO, height=2).pack(fill="x", pady=(10, 20))

        # Título de sección
        tk.Label(cont, text="Iniciar sesión",
                 font=("Segoe UI", 13, "bold"), bg=BG, fg=GRAFITO).pack(anchor="w")

        # ── Campo correo ───────────────────────────────────────────────────────
        tk.Label(cont, text="Correo electrónico",
                 font=("Segoe UI", 9), bg=BG, fg=TEXT_DIM).pack(anchor="w", pady=(14, 2))
        self._entry_email = tk.Entry(
            cont, font=("Segoe UI", 10), bg=BG_ENTRY,
            relief="flat", highlightthickness=1,
            highlightbackground="#B0D5D5", highlightcolor=PRIMARIO
        )
        self._entry_email.pack(fill="x", ipady=7)
        self._entry_email.bind("<Return>", lambda _: self._entry_pass.focus_set())

        # ── Campo contraseña ───────────────────────────────────────────────────
        tk.Label(cont, text="Contraseña",
                 font=("Segoe UI", 9), bg=BG, fg=TEXT_DIM).pack(anchor="w", pady=(12, 2))
        self._entry_pass = tk.Entry(
            cont, show="●", font=("Segoe UI", 10), bg=BG_ENTRY,
            relief="flat", highlightthickness=1,
            highlightbackground="#B0D5D5", highlightcolor=PRIMARIO
        )
        self._entry_pass.pack(fill="x", ipady=7)
        self._entry_pass.bind("<Return>", lambda _: self._intentar_login())

        # ── Mensaje de error ───────────────────────────────────────────────────
        self._lbl_error = tk.Label(
            cont, text="", font=("Segoe UI", 8),
            bg=BG, fg=ERROR_FG, wraplength=300, justify="left"
        )
        self._lbl_error.pack(anchor="w", pady=(6, 0))

        # ── Botón Entrar ───────────────────────────────────────────────────────
        self._btn = tk.Label(
            cont, text="Entrar",
            font=("Segoe UI", 11, "bold"), bg=PRIMARIO, fg=BLANCO,
            padx=20, pady=10, cursor="hand2"
        )
        self._btn.pack(fill="x", pady=(14, 0))
        self._btn.bind("<Button-1>", lambda _: self._intentar_login())
        self._btn.bind("<Enter>",    lambda _: self._btn.configure(bg=ACENTO))
        self._btn.bind("<Leave>",    lambda _: self._btn.configure(bg=PRIMARIO))

        # ── Footer ─────────────────────────────────────────────────────────────
        tk.Frame(self, bg="#B0D5D5", height=1).pack(fill="x")
        tk.Label(self, text="HEICONTA  ·  Acceso restringido a usuarios autorizados",
                 font=("Segoe UI", 7), bg=BG, fg=TEXT_SUBTLE).pack(pady=6)

        # Focus inicial
        self.after(120, self._entry_email.focus_set)

    # ── Lógica de login ───────────────────────────────────────────────────────

    def _intentar_login(self):
        if self._bloqueado:
            return
        email  = self._entry_email.get().strip()
        passwd = self._entry_pass.get()
        if not email or not passwd:
            self._mostrar_error("Completa todos los campos.")
            return
        self._bloquear("Verificando...")
        threading.Thread(target=self._login_hilo, args=(email, passwd), daemon=True).start()

    def _login_hilo(self, email: str, passwd: str):
        try:
            from modulos import db
        except ImportError:
            import db
        # Verificar bloqueo por intentos fallidos
        bloqueado, secs = db.verificar_intentos_login(email)
        if bloqueado:
            mins = secs // 60
            msg = f"Cuenta bloqueada temporalmente.\nIntenta de nuevo en {mins} minuto(s)."
            self.after(0, lambda: self._login_resultado({"ok": False, "error": msg}))
            return
        resultado = db.login(email, passwd)
        if resultado["ok"]:
            db.resetear_intentos(email)
            # Verificar modo mantenimiento (admins pasan igual)
            if not db.es_admin():
                mant = db.obtener_modo_mantenimiento()
                if mant["activo"]:
                    self.after(0, lambda: self._login_resultado({
                        "ok": False,
                        "error": f"🔧  {mant['mensaje']}"
                    }))
                    return
            # Verificar whitelist de máquinas
            if not db.verificar_maquina_permitida():
                import socket
                hostname = socket.gethostname()
                self.after(0, lambda: self._login_resultado({
                    "ok": False,
                    "error": f"Este equipo ({hostname}) no está autorizado para usar HEICONTA.\n"
                             "Contacta al administrador para agregar este equipo."
                }))
                return
            # Verificar sesión activa en otra máquina
            otra = db.verificar_sesion_activa()
            if otra:
                maq = otra.get("maquina", "otro equipo")
                resultado["sesion_activa"] = maq
        else:
            db.registrar_intento_fallido(email)
        self.after(0, lambda: self._login_resultado(resultado))

    def _login_resultado(self, resultado: dict):
        self._desbloquear()
        if resultado["ok"]:
            # Avisar si ya hay sesión activa en otra máquina
            if resultado.get("sesion_activa"):
                maq = resultado["sesion_activa"]
                from tkinter import messagebox
                cont = messagebox.askyesno(
                    "Sesión activa",
                    f"Esta cuenta ya está abierta en '{maq}'.\n\n"
                    "¿Deseas continuar de todas formas?",
                    parent=self,
                )
                if not cont:
                    self._entry_pass.delete(0, tk.END)
                    self._entry_pass.focus_set()
                    return
            self.resultado = resultado
            self.destroy()
        else:
            self._mostrar_error(resultado["error"])
            self._entry_pass.delete(0, tk.END)
            self._entry_pass.focus_set()

    # ── Helpers de UI ─────────────────────────────────────────────────────────

    def _bloquear(self, texto: str):
        self._bloqueado = True
        self._btn.configure(text=texto, bg="#6B9B9B", cursor="")
        self._lbl_error.configure(text="")
        self._entry_email.configure(state="disabled")
        self._entry_pass.configure(state="disabled")

    def _desbloquear(self):
        self._bloqueado = False
        self._btn.configure(text="Entrar", bg=PRIMARIO, cursor="hand2")
        self._entry_email.configure(state="normal")
        self._entry_pass.configure(state="normal")

    def _mostrar_error(self, msg: str):
        self._lbl_error.configure(text=f"⚠  {msg}")

    def _cerrar(self):
        self.resultado = None
        self.destroy()


# ── Función de conveniencia ───────────────────────────────────────────────────

def mostrar_login() -> Optional[dict]:
    """
    Muestra la ventana de login y espera a que el usuario entre o cierre.
    Retorna {"ok": True, "user": {...}} si entró, o None si cerró sin entrar.
    """
    win = LoginWindow()
    win.mainloop()
    return win.resultado
