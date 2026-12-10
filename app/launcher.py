"""
HEICONTA Launcher
Verifica si hay archivos nuevos en GitHub, los descarga y ejecuta la app.
Solo este archivo se compila a .exe — el resto se actualiza automáticamente.
"""
from __future__ import annotations

import hashlib
import json
import os
import runpy
import sys
import urllib.request
from pathlib import Path

# Necesario para multiprocessing en ejecutables PyInstaller
import multiprocessing
multiprocessing.freeze_support()

# ── Modo worker: ejecuta un módulo en subproceso aislado ──────────────────────
# Lanzado por menu.py cuando abre un módulo en .exe (evita que un crash del
# módulo afecte al menú principal).
if len(sys.argv) >= 3 and sys.argv[1] == "--worker":
    _accion  = sys.argv[2]
    _session = json.loads(sys.argv[3]) if len(sys.argv) > 3 else {}

    _app_dir = str(Path.home() / "AppData" / "Local" / "HEICONTA" / "app")
    os.environ["HEICONTA_APP_DIR"] = _app_dir
    if _app_dir not in sys.path:
        sys.path.insert(0, _app_dir)
    os.chdir(_app_dir)

    try:
        from modulos import db as _db
        _db.restaurar_sesion(_session)
    except ImportError:
        import db as _db
        _db.restaurar_sesion(_session)

    _mapa = {
        "auditoria":               ("modulos.auditoria_archivos",        "auditoria_archivos"),
        "archivo_digital":         ("modulos.archivo_digital",           "archivo_digital"),
        "xml_excel":               ("modulos.xml_a_excel",               "xml_a_excel"),
        "conciliacion":            ("modulos.conciliacion_bancaria_2",   "conciliacion_bancaria_2"),
        "consolidado_impuestos":   ("modulos.consolidado_impuestos",     "consolidado_impuestos"),
        "participacion_consorcial":("modulos.participacion_consorcial",  "participacion_consorcial"),
        "consulta_dian":           ("modulos.consulta_dian",             "consulta_dian"),
        "conciliacion_dian":       ("modulos.conciliacion_dian",         "conciliacion_dian"),
        "validacion_general":      ("modulos.validacion_general",        "validacion_general"),
        "admin":                   ("modulos.admin_panel",               "admin_panel"),
    }
    if _accion in _mapa:
        import importlib
        _pkg, _mod = _mapa[_accion]
        try:
            _m = importlib.import_module(_pkg)
        except ModuleNotFoundError:
            _m = importlib.import_module(_mod)
        _m.main()
    sys.exit(0)

# ═══════════════════════════════════════════════════════════════════════════════
# CONFIGURACIÓN — Actualiza con tu usuario y repositorio de GitHub
# ═══════════════════════════════════════════════════════════════════════════════
GITHUB_USER   = "ByAraujo40"
GITHUB_REPO   = "heiconta-app"
GITHUB_BRANCH = "main"

APP_DIR      = Path.home() / "AppData" / "Local" / "HEICONTA" / "app"
MANIFEST_URL = (
    f"https://raw.githubusercontent.com/{GITHUB_USER}/{GITHUB_REPO}/"
    f"{GITHUB_BRANCH}/app/manifest.json"
)
BASE_RAW = (
    f"https://raw.githubusercontent.com/{GITHUB_USER}/{GITHUB_REPO}/"
    f"{GITHUB_BRANCH}/app/"
)


# ── Sincronización ─────────────────────────────────────────────────────────────

def _sha256(path: Path) -> str:
    return hashlib.sha256(path.read_bytes()).hexdigest()


def sincronizar():
    """Descarga los archivos que cambiaron respecto al manifest en GitHub."""
    try:
        req = urllib.request.Request(MANIFEST_URL, headers={"Cache-Control": "no-cache"})
        with urllib.request.urlopen(req, timeout=8) as resp:
            manifest: dict = json.loads(resp.read().decode())
    except Exception:
        return  # sin internet → usa archivos locales existentes

    for ruta_rel, sha_remoto in manifest.get("files", {}).items():
        destino = APP_DIR / ruta_rel
        if destino.exists() and _sha256(destino) == sha_remoto:
            continue  # ya está actualizado
        try:
            url = BASE_RAW + ruta_rel
            req2 = urllib.request.Request(url, headers={"Cache-Control": "no-cache"})
            destino.parent.mkdir(parents=True, exist_ok=True)
            with urllib.request.urlopen(req2, timeout=30) as resp2:
                destino.write_bytes(resp2.read())
        except Exception:
            pass  # si falla una descarga, continúa con el resto


# ── Inicio ─────────────────────────────────────────────────────────────────────

def main():
    import threading as _threading
    APP_DIR.mkdir(parents=True, exist_ok=True)

    menu_py = APP_DIR / "menu.py"

    if menu_py.exists():
        # App ya instalada: sincronizar en segundo plano mientras el usuario
        # ve el splash y el login — ahorra 3-8 segundos de espera inicial
        _sync_hilo = _threading.Thread(target=sincronizar, daemon=True)
        _sync_hilo.start()
        # Guardar referencia para que menu.py pueda esperar si es necesario
        os.environ["HEICONTA_SYNC_BG"] = "1"
    else:
        # Primera ejecución: sin menu.py local → forzar descarga antes de continuar
        sincronizar()

    if not menu_py.exists():
        import tkinter as tk
        from tkinter import messagebox
        root = tk.Tk()
        root.withdraw()
        messagebox.showerror(
            "HEICONTA — Error de inicio",
            "No se pudo descargar la aplicación.\n\n"
            "Verifica tu conexión a internet e intenta de nuevo.\n"
            "Si el problema persiste, contacta al administrador.",
        )
        root.destroy()
        return

    # Indicarle a menu.py dónde están sus archivos
    # (necesario porque sys.frozen=True oculta el __file__ real)
    os.environ["HEICONTA_APP_DIR"] = str(APP_DIR)
    sys.path.insert(0, str(APP_DIR))
    os.chdir(str(APP_DIR))

    # Ejecutar menu.py
    runpy.run_path(str(menu_py), run_name="__main__")


if __name__ == "__main__":
    main()
