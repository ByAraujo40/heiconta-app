"""
HELISA vs NUBE — Auditoría de documentos faltantes
HEICONTA · Asesora Consultores SAS

Carga un archivo Helisa (movimientos, consecutivos) por empresa
y compara contra lo que hay físicamente en la nube (Nextcloud).
Reporta únicamente lo que está en Helisa pero FALTA en la nube.
"""

import tkinter as tk
from tkinter import filedialog, ttk, messagebox
import os, re, json, threading, difflib
from datetime import datetime
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

# ─── PALETA HEICONTA ──────────────────────────────────────────────────────────
C_BG       = "#0D1B1A"
C_PANEL    = "#112221"
C_BORDE    = "#1A3330"
C_PRIM     = "#0A7674"
C_ACENTO   = "#0D9A98"
C_TEXTO    = "#E8F4F4"
C_SUB      = "#7AABA8"
C_DORADO   = "#DCB450"
C_ROJO     = "#E74C3C"
C_VERDE    = "#27AE60"
C_INPUT    = "#0C1E1D"

CONFIG_FILE = os.path.join(
    os.environ.get("APPDATA", ""), "AsesoraConsultores", "config.json"
)

def _cfg_load():
    try:
        with open(CONFIG_FILE, encoding="utf-8") as f:
            return json.load(f)
    except Exception:
        return {}

def _cfg_save(cfg):
    try:
        os.makedirs(os.path.dirname(CONFIG_FILE), exist_ok=True)
        with open(CONFIG_FILE, "w", encoding="utf-8") as f:
            json.dump(cfg, f, ensure_ascii=False, indent=2)
    except Exception:
        pass


class App:
    def __init__(self):
        self.root = tk.Tk()
        self.root.title("HELISA vs NUBE — Faltantes en la nube")
        self.root.configure(bg=C_BG)
        self.root.geometry("1040x730")
        self.root.minsize(820, 580)
        try:
            self.root.state("zoomed")
        except Exception:
            pass

        self.cfg = _cfg_load()

        self.v_helisa = tk.StringVar()  # no se recuerda entre sesiones
        self.v_nube   = tk.StringVar(value=self.cfg.get("hvn_nube", ""))
        self.v_tipo   = tk.StringVar()   # col TIPODOC
        self.v_num    = tk.StringVar()   # col NUMDOC / Documento
        self.v_fecha  = tk.StringVar()   # col FECHA
        self.v_ter    = tk.StringVar()   # col Tercero
        self.v_fuente = tk.StringVar()   # col DOC_FUENTE
        self.v_filtro = tk.StringVar(value=self.cfg.get("hvn_filtro", ""))
        self.v_año    = tk.StringVar(value=str(datetime.now().year)[2:])  # "26"
        self.columnas = []

        # Regex para extraer IDs tipo LG26XXXX de DOC_FUENTE
        self._re_fuente = re.compile(
            r"\b([A-Z]{1,4}\d{2,4})-?(\d{1,6})\b", re.IGNORECASE
        )

        self._ui()

    # ─── UI principal ─────────────────────────────────────────────────────────
    def _ui(self):
        # Header
        hdr = tk.Frame(self.root, bg=C_PRIM, height=52)
        hdr.pack(fill="x")
        hdr.pack_propagate(False)
        tk.Label(hdr, text="HELISA  vs  NUBE",
                 bg=C_PRIM, fg="white", font=("Segoe UI", 15, "bold")
                 ).pack(side="left", padx=20, pady=10)
        tk.Label(hdr, text="Detecta documentos causados en Helisa que faltan en la nube",
                 bg=C_PRIM, fg="#B8E0DF", font=("Segoe UI", 9)
                 ).pack(side="left", pady=16)

        body = tk.Frame(self.root, bg=C_BG)
        body.pack(fill="both", expand=True, padx=14, pady=10)

        # izquierda: config
        lft = tk.Frame(body, bg=C_BG, width=430)
        lft.pack(side="left", fill="y", padx=(0, 10))
        lft.pack_propagate(False)

        # derecha: log
        rgt = tk.Frame(body, bg=C_BG)
        rgt.pack(side="left", fill="both", expand=True)

        # ── Bloque 1: Archivo Helisa ───────────────────────────────────────────
        self._titulo(lft, "1. Archivo Helisa")

        pnl1 = tk.Frame(lft, bg=C_PANEL)
        pnl1.pack(fill="x", pady=(0, 8))

        self._etiqueta(pnl1, "Archivo Excel exportado de Helisa:")
        row1 = tk.Frame(pnl1, bg=C_PANEL)
        row1.pack(fill="x", padx=12, pady=(2, 6))
        tk.Label(row1, textvariable=self.v_helisa,
                 bg=C_INPUT, fg=C_TEXTO, font=("Segoe UI", 9),
                 anchor="w", relief="flat", padx=8, pady=5
                 ).pack(side="left", fill="x", expand=True)
        tk.Button(row1, text="📂 Abrir", bg=C_ACENTO, fg="white",
                  font=("Segoe UI", 9), relief="flat", padx=10, pady=3,
                  cursor="hand2", command=self._abrir_helisa
                  ).pack(side="right", padx=(5, 0))

        # Contenedor de columnas (se llena al cargar archivo)
        self.pnl_cols = tk.Frame(pnl1, bg=C_PANEL)
        self.pnl_cols.pack(fill="x", padx=12, pady=(0, 8))

        # ── Bloque 2: Carpeta nube ─────────────────────────────────────────────
        self._titulo(lft, "2. Carpeta en la nube")

        pnl2 = tk.Frame(lft, bg=C_PANEL)
        pnl2.pack(fill="x", pady=(0, 8))

        self._etiqueta(pnl2, "Carpeta raíz de la empresa en Nextcloud:")
        row2 = tk.Frame(pnl2, bg=C_PANEL)
        row2.pack(fill="x", padx=12, pady=(2, 6))
        tk.Entry(row2, textvariable=self.v_nube,
                 bg=C_INPUT, fg=C_TEXTO, font=("Segoe UI", 9),
                 relief="flat", insertbackground=C_ACENTO
                 ).pack(side="left", fill="x", expand=True, ipady=5)
        tk.Button(row2, text="✕", bg=C_PANEL, fg=C_ROJO,
                  font=("Segoe UI", 9, "bold"), relief="flat", padx=6, pady=3,
                  cursor="hand2", command=lambda: self.v_nube.set("")
                  ).pack(side="right")
        tk.Button(row2, text="📂 Abrir", bg=C_ACENTO, fg="white",
                  font=("Segoe UI", 9), relief="flat", padx=10, pady=3,
                  cursor="hand2", command=self._abrir_nube
                  ).pack(side="right", padx=(5, 0))

        # Filtro tipo doc (opcional)
        self._etiqueta(pnl2, "Filtrar por tipo doc (ej: P1, N5, LG — vacío = todos):")
        row3 = tk.Frame(pnl2, bg=C_PANEL)
        row3.pack(fill="x", padx=12, pady=(2, 8))
        tk.Entry(row3, textvariable=self.v_filtro,
                 bg=C_INPUT, fg=C_TEXTO, font=("Segoe UI", 10),
                 relief="flat", insertbackground=C_ACENTO, width=12
                 ).pack(side="left")
        tk.Label(row3, text="   (opcional — deje vacío para revisar todos)",
                 bg=C_PANEL, fg=C_SUB, font=("Segoe UI", 8)).pack(side="left", padx=(6, 0))

        # ── Botón comparar ─────────────────────────────────────────────────────
        self.btn = tk.Button(
            lft, text="⚡  COMPARAR  HELISA  vs  NUBE",
            bg=C_DORADO, fg="#150800",
            font=("Segoe UI", 11, "bold"),
            relief="flat", padx=12, pady=10,
            cursor="hand2", command=self._comparar
        )
        self.btn.pack(fill="x", pady=8)

        # ── Log ────────────────────────────────────────────────────────────────
        self._titulo(rgt, "Resultados")

        self.log = tk.Text(
            rgt, bg=C_PANEL, fg=C_TEXTO,
            font=("Consolas", 9), relief="flat",
            padx=10, pady=8, wrap="word", state="disabled"
        )
        sb = ttk.Scrollbar(rgt, command=self.log.yview)
        self.log.configure(yscrollcommand=sb.set)
        sb.pack(side="right", fill="y")
        self.log.pack(fill="both", expand=True)

        self.log.tag_configure("ok",   foreground="#2ECC71")
        self.log.tag_configure("err",  foreground="#E74C3C")
        self.log.tag_configure("info", foreground=C_ACENTO)
        self.log.tag_configure("warn", foreground=C_DORADO)
        self.log.tag_configure("hdr",  foreground="white",
                               font=("Consolas", 9, "bold"))

    def _titulo(self, parent, txt):
        f = tk.Frame(parent, bg=C_BG)
        f.pack(fill="x", pady=(8, 3))
        tk.Label(f, text=txt, bg=C_BG, fg=C_DORADO,
                 font=("Segoe UI", 10, "bold")).pack(side="left")
        tk.Frame(f, bg=C_BORDE, height=1).pack(
            side="left", fill="x", expand=True, padx=8, pady=8)

    def _etiqueta(self, parent, txt):
        tk.Label(parent, text=txt, bg=C_PANEL, fg=C_SUB,
                 font=("Segoe UI", 9)).pack(anchor="w", padx=12, pady=(8, 0))

    # ─── Acciones de archivo/carpeta ──────────────────────────────────────────
    def _abrir_helisa(self):
        ini = self.cfg.get("hvn_helisa_dir",
                           os.path.expanduser("~\\Downloads"))
        path = filedialog.askopenfilename(
            title="Seleccionar archivo Helisa",
            filetypes=[("Excel", "*.xlsx *.xls"), ("Todos", "*.*")],
            initialdir=ini
        )
        if not path:
            return
        self.v_helisa.set(path)
        self.cfg["hvn_helisa_dir"] = os.path.dirname(path)
        _cfg_save(self.cfg)
        self._detectar_columnas(path)

    def _abrir_nube(self):
        ini = self.v_nube.get() or self.cfg.get("hvn_nube",
              r"C:\Users\Shirley\Nextcloud")
        path = filedialog.askdirectory(
            title="Seleccionar carpeta raíz en la nube", initialdir=ini)
        if not path:
            return
        self.v_nube.set(path)
        self.cfg["hvn_nube"] = path
        _cfg_save(self.cfg)

    # ─── Detección de columnas ────────────────────────────────────────────────
    def _detectar_columnas(self, path):
        try:
            wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
            ws = wb.active

            headers = None
            for row in ws.iter_rows(values_only=True, max_row=8):
                vals = [str(v).strip() for v in row if v is not None]
                if len(vals) >= 2:
                    headers = vals
                    break
            wb.close()

            if not headers:
                self._emit("⚠ No se pudieron detectar columnas.", "warn")
                return

            self.columnas = headers
            up = [h.upper() for h in headers]

            def _find(*candidates):
                for c in candidates:
                    for i, h in enumerate(up):
                        if c in h:
                            return headers[i]
                return ""

            self.v_tipo.set(_find("TIPODOC", "TIPO DOC", "TIPO_DOC", "TIPO DOCUMENTO"))
            self.v_num.set(_find("NUMDOC", "NUM DOC", "DOCUMENTO", "DOC/FACTURA",
                                 "CONSECUTIVO", "NUMERO", "NÚMERO"))
            self.v_fecha.set(_find("FECHA"))
            self.v_ter.set(_find("NOMBRETERCERO", "NOMBRE TERCERO", "NOMBRE CLIENTE",
                                  "NOMBRE PROVEEDOR", "TERCERO"))
            self.v_fuente.set(_find("DOC_FUENTE", "FUENTE", "DOCFUENTE", "DOCUMENTO FUENTE"))

            self._emit(f"✓ Archivo cargado  ({len(headers)} columnas detectadas)", "ok")
            self._emit(f"  Columnas: {', '.join(headers[:8])}"
                       + ("…" if len(headers) > 8 else ""), "info")

            # Reconstruir UI de columnas
            for w in self.pnl_cols.winfo_children():
                w.destroy()

            self._col_entry(self.pnl_cols, "Col. DOC_FUENTE:", self.v_fuente)
            self._col_entry(self.pnl_cols, "Col. Tipo documento:", self.v_tipo)
            self._col_entry(self.pnl_cols, "Col. Número documento:", self.v_num)
            self._col_entry(self.pnl_cols, "Col. Fecha:", self.v_fecha)
            self._col_entry(self.pnl_cols, "Col. Tercero/Nombre:", self.v_ter)

            if self.v_num.get():
                self._emit(f"  Columnas asignadas automáticamente. Ajuste si es necesario.", "info")
            else:
                self._emit("⚠ No se detectó columna de número. Ingrese el nombre manualmente.", "warn")

        except Exception as e:
            self._emit(f"✗ Error leyendo archivo: {e}", "err")

    def _col_entry(self, parent, label, var):
        f = tk.Frame(parent, bg=C_PANEL)
        f.pack(fill="x", pady=1)
        tk.Label(f, text=label, bg=C_PANEL, fg=C_SUB,
                 font=("Segoe UI", 8), width=22, anchor="w").pack(side="left")
        tk.Entry(f, textvariable=var,
                 bg=C_INPUT, fg=C_TEXTO, font=("Segoe UI", 9),
                 relief="flat", insertbackground=C_ACENTO, width=18
                 ).pack(side="left", fill="x", expand=True, padx=(4, 0))

    # ─── Lógica de comparación ────────────────────────────────────────────────
    def _comparar(self):
        hp  = self.v_helisa.get().strip()
        np_ = self.v_nube.get().strip()
        if not hp or not os.path.exists(hp):
            messagebox.showwarning("Falta archivo", "Seleccione un archivo Helisa.",
                                   parent=self.root)
            return
        if not np_ or not os.path.isdir(np_):
            messagebox.showwarning("Falta carpeta",
                                   "Seleccione la carpeta de la nube.\n\n"
                                   f"Ruta actual: '{np_}'",
                                   parent=self.root)
            return
        if not self.v_num.get().strip():
            messagebox.showwarning("Falta columna",
                                   "Especifique la columna de número de documento.",
                                   parent=self.root)
            return

        self.cfg["hvn_filtro"] = self.v_filtro.get()
        _cfg_save(self.cfg)

        self.btn.configure(state="disabled", text="⏳  Procesando…")
        threading.Thread(target=self._run_comparacion, args=(hp, np_),
                         daemon=True).start()

    def _run_comparacion(self, helisa_path, nube_path):
        try:
            self._hacer_comparacion(helisa_path, nube_path)
        except Exception as e:
            self._emit(f"\n✗ Error inesperado: {e}", "err")
        finally:
            # SIEMPRE re-habilitar botón desde hilo principal
            self.root.after(0, lambda: self.btn.configure(
                state="normal", text="⚡  COMPARAR  HELISA  vs  NUBE"))

    def _hacer_comparacion(self, helisa_path, nube_path):
        # Limpiar log desde hilo principal antes de empezar
        self.root.after(0, lambda: (
            self.log.configure(state="normal"),
            self.log.delete("1.0", "end"),
            self.log.configure(state="disabled")
        ))
        # Normalizar rutas (backslash/forward slash, espacios finales)
        helisa_path = os.path.normpath(helisa_path)
        nube_path   = os.path.normpath(nube_path)

        col_tipo   = self.v_tipo.get().strip()
        col_num    = self.v_num.get().strip()
        col_fecha  = self.v_fecha.get().strip()
        col_ter    = self.v_ter.get().strip()
        col_fuente = self.v_fuente.get().strip()
        filtro     = self.v_filtro.get().strip().upper()
        año        = self.v_año.get().strip()

        self._emit("═" * 54, "hdr")
        self._emit("  AUDITORÍA  HELISA  vs  NUBE", "hdr")
        self._emit(f"  {datetime.now().strftime('%d/%m/%Y  %H:%M:%S')}", "hdr")
        self._emit("═" * 54, "hdr")
        self._emit("")

        # ── Escanear nube primero ──────────────────────────────────────────────
        self._emit("▶ Escaneando carpeta en la nube…", "info")
        self._emit(f"  Ruta: {nube_path}", "info")
        carpetas = self._escanear_nube(nube_path)
        self._emit(f"  → {len(carpetas)} identificadores en la nube (carpetas + archivos)", "ok")

        if len(carpetas) == 0:
            self._emit("", "")
            self._emit("⚠  La carpeta de la nube está vacía o no es accesible.", "warn")
            self._emit("   Verifica que la ruta sea correcta y que esté sincronizada.", "warn")
            return

        # ── Leer Helisa (auto-detección de modo) ──────────────────────────────
        self._emit("")
        self._emit("▶ Leyendo archivo Helisa…", "info")

        modo_usado = "numdoc"
        docs = None

        # 1. Intentar TIPODOC + NUMDOC
        if col_num:
            docs = self._leer_helisa(helisa_path, col_tipo, col_num, col_fecha, col_ter, filtro)

        # 2. Probar cuántos documentos coinciden con la nube (muestra de 20)
        if docs and col_fuente:
            muestra = list(docs.keys())[:20]
            hits_direct = sum(1 for d in muestra if self._esta_en_nube(d, carpetas, año))

            if hits_direct == 0:
                # Sin coincidencias directas → probar DOC_FUENTE
                docs_fuente = self._leer_helisa_fuente(
                    helisa_path, col_fuente, col_fecha, col_ter, filtro)
                if docs_fuente:
                    muestra_f = list(docs_fuente.keys())[:20]
                    hits_fuente = sum(1 for d in muestra_f
                                      if self._esta_en_nube(d, carpetas, año))
                    if hits_fuente > hits_direct:
                        docs = docs_fuente
                        modo_usado = "fuente"
        elif not docs and col_fuente:
            docs = self._leer_helisa_fuente(
                helisa_path, col_fuente, col_fecha, col_ter, filtro)
            if docs:
                modo_usado = "fuente"

        if docs is None:
            self._emit("✗  No se pudo leer el archivo Helisa. Verifica las columnas.", "err")
            return
        if len(docs) == 0:
            self._emit("⚠  No se encontraron documentos en Helisa con las columnas indicadas.", "warn")
            self._emit("   Revisa que las columnas 'Tipo' y 'Número' sean correctas.", "warn")
            return
        label_modo = "DOC_FUENTE (auto)" if modo_usado == "fuente" else "TIPODOC + NUMDOC (auto)"
        self._emit(f"  → Modo detectado: {label_modo}", "info")
        self._emit(f"  → {len(docs)} documentos únicos leídos", "ok")
        if filtro:
            self._emit(f"  → Filtro activo: prefijo '{filtro}'", "info")

        # ── Comparar ───────────────────────────────────────────────────────────
        self._emit("")
        self._emit("▶ Comparando…", "info")

        faltantes   = []
        encontrados = []

        for doc_id, info in sorted(docs.items()):
            if self._esta_en_nube(doc_id, carpetas, año):
                encontrados.append(doc_id)
            else:
                # Buscar posibles coincidencias
                sugs = self._sugerir(doc_id, carpetas)
                info["_sugerencias"] = sugs
                faltantes.append((doc_id, info))

        # ── Resumen ────────────────────────────────────────────────────────────
        self._emit("")
        self._emit("═" * 54, "hdr")
        self._emit("  RESUMEN", "hdr")
        self._emit("═" * 54, "hdr")
        self._emit(f"  Total en Helisa   : {len(docs):>5}", "info")
        self._emit(f"  Encontrados nube  : {len(encontrados):>5}", "ok")
        self._emit(f"  FALTANTES         : {len(faltantes):>5}",
                   "err" if faltantes else "ok")
        self._emit("")

        if faltantes:
            self._emit(f"⚠  Documentos en Helisa NO encontrados en la nube "
                       f"({len(faltantes)}):", "warn")
            for doc_id, info in faltantes[:40]:
                ter  = (info.get("tercero") or "")[:25]
                fec  = str(info.get("fecha") or "")[:10]
                sugs = info.get("_sugerencias", [])
                linea = f"  ✗  {doc_id:<22}  {fec}  {ter}"
                self._emit(linea, "err")
                if sugs:
                    self._emit(f"       ↳ posible: {', '.join(sugs)}", "warn")
            if len(faltantes) > 40:
                self._emit(f"     … y {len(faltantes)-40} más. Ver Excel para lista completa.", "warn")
        else:
            self._emit("✓  TODOS los documentos de Helisa están en la nube.", "ok")

        # ── Excel ──────────────────────────────────────────────────────────────
        self._emit("")
        self._emit("▶ Generando reporte Excel…", "info")
        ts = datetime.now().strftime("%Y%m%d_%H%M%S")
        out_dir  = os.path.dirname(helisa_path)
        out_path = os.path.join(out_dir, f"faltantes_nube_{ts}.xlsx")
        try:
            self._excel(docs, faltantes, encontrados, helisa_path, nube_path, out_path)
            self._emit(f"✓  Reporte guardado:", "ok")
            self._emit(f"   {out_path}", "info")
        except Exception as e:
            self._emit(f"✗  Error generando Excel: {e}", "err")

    # ── Lectura por DOC_FUENTE (Helisa SGI: "LG261335-L8547" → "LG26-1335") ────
    _RE_ID = re.compile(r"([A-Z]{1,4})(\d{2,4})(\d{3,6})", re.IGNORECASE)

    def _leer_helisa_fuente(self, path, col_fuente, col_fecha, col_ter, filtro):
        """
        Lee Helisa y extrae el ID de documento de la columna DOC_FUENTE.
        Convierte "LG261335" → "LG26-1335", "RG26032" → "RG26-032", etc.
        """
        try:
            wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
            ws = wb.active

            hdrs = None; hdr_fi = 0
            for i, row in enumerate(ws.iter_rows(values_only=True, max_row=10)):
                vals_up = [str(v).strip().upper() for v in row if v is not None]
                if col_fuente.upper() in vals_up:
                    hdrs = [str(v).strip() if v is not None else "" for v in row]
                    hdr_fi = i + 1; break

            if hdrs is None:
                self._emit(f"✗ Columna '{col_fuente}' no encontrada.", "err")
                wb.close(); return None

            idx = {h.upper(): j for j, h in enumerate(hdrs)}
            i_fut = idx.get(col_fuente.upper(), -1)
            i_fec = idx.get(col_fecha.upper(), -1) if col_fecha else -1
            i_ter = idx.get(col_ter.upper(), -1) if col_ter else -1

            # También incluye col TIPODOC para info
            i_tipo = idx.get("TIPODOC", -1)
            i_num  = idx.get("NUMDOC", -1)

            docs = {}

            for row in ws.iter_rows(min_row=hdr_fi+1, values_only=True):
                fut = row[i_fut] if i_fut >= 0 and i_fut < len(row) else None
                if not fut or str(fut).strip() in ("None", ""): continue
                fut_s = str(fut).strip()

                # Extraer IDs: "LG261335-L8547" → ("LG26", "1335") → "LG26-1335"
                # Pattern: letras + 2 dígitos (año) + N dígitos (número)
                # e.g. LG261335 = LG + 26 + 1335
                found_ids = set()
                for m in self._RE_ID.finditer(fut_s):
                    pfx_let = m.group(1).upper()     # "LG"
                    pfx_yr  = m.group(2)             # "26"
                    num_part = m.group(3)            # "1335"
                    # Reconstruir con guión: LG26-1335
                    doc_id = f"{pfx_let}{pfx_yr}-{int(num_part):04d}"
                    found_ids.add(doc_id)

                if not found_ids: continue

                for doc_id in found_ids:
                    # Aplicar filtro
                    if filtro and not doc_id.upper().startswith(filtro): continue

                    if doc_id not in docs:
                        fec  = row[i_fec]  if i_fec  >= 0 and i_fec  < len(row) else None
                        ter  = row[i_ter]  if i_ter  >= 0 and i_ter  < len(row) else None
                        tipo = row[i_tipo] if i_tipo >= 0 and i_tipo < len(row) else ""
                        num  = row[i_num]  if i_num  >= 0 and i_num  < len(row) else ""
                        docs[doc_id] = {
                            "tipo":    re.sub(r"\s+", "", str(tipo)).upper() if tipo else "",
                            "num":     str(num).strip() if num else "",
                            "fecha":   str(fec)[:10] if fec else "",
                            "tercero": str(ter).strip() if ter else "",
                            "fuente":  fut_s,
                        }
            wb.close()
            return docs

        except Exception as e:
            self._emit(f"✗ Error leyendo Helisa (modo fuente): {e}", "err")
            return None

    # ── Lectura Helisa ─────────────────────────────────────────────────────────
    def _leer_helisa(self, path, col_tipo, col_num, col_fecha, col_ter, filtro):
        try:
            wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
            ws = wb.active

            # Encontrar fila de encabezados
            hdrs   = None
            hdr_fi = 0
            for i, row in enumerate(ws.iter_rows(values_only=True, max_row=10)):
                vals_up = [str(v).strip().upper() for v in row if v is not None]
                if col_num.upper() in vals_up:
                    hdrs   = [str(v).strip() if v is not None else "" for v in row]
                    hdr_fi = i + 1
                    break

            if hdrs is None:
                # Try again with partial match
                for i, row in enumerate(ws.iter_rows(values_only=True, max_row=10)):
                    vals = [str(v).strip() for v in row if v is not None]
                    if any(col_num.upper() in v.upper() for v in vals):
                        hdrs   = [str(v).strip() if v is not None else "" for v in row]
                        hdr_fi = i + 1
                        break

            if hdrs is None:
                self._emit(f"✗ Columna '{col_num}' no encontrada en las primeras 10 filas.", "err")
                available = []
                for row in ws.iter_rows(values_only=True, max_row=5):
                    vals = [str(v).strip() for v in row if v is not None]
                    if len(vals) >= 2:
                        available = vals
                        break
                self._emit(f"  Columnas disponibles: {', '.join(available[:12])}", "warn")
                wb.close()
                return None

            # Mapa nombre→índice
            idx = {h.upper(): j for j, h in enumerate(hdrs)}

            def col_idx(name):
                if not name:
                    return -1
                n = name.upper()
                if n in idx:
                    return idx[n]
                for k, v in idx.items():
                    if name.upper() in k:
                        return v
                return -1

            i_tipo = col_idx(col_tipo)
            i_num  = col_idx(col_num)
            i_fec  = col_idx(col_fecha)
            i_ter  = col_idx(col_ter)

            if i_num == -1:
                self._emit(f"✗ No se encontró índice para columna '{col_num}'.", "err")
                wb.close()
                return None

            docs = {}  # doc_id → info dict

            for row in ws.iter_rows(min_row=hdr_fi + 1, values_only=True):
                try:
                    num_raw = row[i_num] if i_num < len(row) else None
                    if num_raw is None:
                        continue
                    num_s = str(num_raw).strip()
                    if not num_s or num_s.upper() in ("NONE", "NULL", ""):
                        continue

                    tipo_s = ""
                    if i_tipo >= 0 and i_tipo < len(row):
                        tipo_s = re.sub(r"\s+", "", str(row[i_tipo])).upper()

                    # Construir doc_id — preservar ceros si ya vienen en NUMDOC
                    if tipo_s:
                        if num_s.startswith("0") and len(num_s) > 1:
                            # Ya viene zero-padded (ej: "00024060") → usar tal cual
                            doc_id = f"{tipo_s}-{num_s}"
                        else:
                            try:
                                n = int(float(num_s))
                                doc_id = f"{tipo_s}-{n}"
                            except ValueError:
                                doc_id = f"{tipo_s}-{num_s}"
                    else:
                        doc_id = num_s

                    # Filtrar por tipo
                    if filtro and not doc_id.upper().startswith(filtro):
                        continue

                    if doc_id not in docs:
                        fec = row[i_fec] if i_fec >= 0 and i_fec < len(row) else None
                        ter = row[i_ter] if i_ter >= 0 and i_ter < len(row) else None
                        docs[doc_id] = {
                            "tipo":    tipo_s,
                            "num":     num_s,
                            "fecha":   fec,
                            "tercero": str(ter).strip() if ter else "",
                        }
                except Exception:
                    continue

            wb.close()
            return docs

        except Exception as e:
            self._emit(f"✗ Error leyendo Helisa: {e}", "err")
            return None

    # ── Escanear nube ──────────────────────────────────────────────────────────
    # Recolecta tanto CARPETAS como prefijos de ARCHIVOS (ej: LG26-0001 de LG26-0001.pdf)
    _PREFIJO   = re.compile(r"^([A-Z]+\d*-\d+)", re.IGNORECASE)
    _RE_SEP_MIL = re.compile(r"^([A-Z][A-Z0-9]*-)(.+)$")   # separadores de miles

    @staticmethod
    def _norm_id(ident):
        """
        Normaliza separadores de miles en la parte numérica.
        DSE-25,330 → DSE-25330
        P1-25.330  → P1-25330
        L1-25/330  → L1-25330
        """
        m = re.match(r"^([A-Z][A-Z0-9]*-)(.+)$", ident.upper())
        if m:
            num = re.sub(r"[,./]", "", m.group(2))
            return m.group(1) + num
        return ident.upper()

    def _escanear_nube_rapido(self, nube_path):
        """Escaneo rápido (solo nivel 1 y 2) para auto-detectar modo."""
        ids = set()
        try:
            for entry in os.scandir(nube_path):
                if entry.is_dir():
                    ids.add(entry.name.upper())
                    try:
                        for sub in os.scandir(entry.path):
                            if sub.is_dir():
                                ids.add(sub.name.upper())
                            else:
                                stem = os.path.splitext(sub.name)[0]
                                m = self._PREFIJO.match(stem)
                                if m:
                                    ids.add(m.group(1).upper())
                    except Exception:
                        pass
        except Exception:
            pass
        return ids

    def _escanear_nube(self, nube_path):
        identificadores = set()
        carpetas_nivel1 = []
        total_dirs = 0

        def _procesar_dir(path, nivel):
            nonlocal total_dirs
            try:
                entradas = list(os.scandir(path))
            except PermissionError:
                return
            except Exception:
                return

            for entry in entradas:
                try:
                    if entry.is_dir(follow_symlinks=False):
                        total_dirs += 1
                        up = entry.name.upper()
                        identificadores.add(up)
                        norm = self._norm_id(up)
                        if norm != up:
                            identificadores.add(norm)
                        if nivel == 0:
                            carpetas_nivel1.append(entry.name)
                        # Progreso cada 50 carpetas
                        if total_dirs % 50 == 0:
                            self._emit(f"  … escaneando ({total_dirs} carpetas)…", "info")
                        # Recursivo hasta nivel 6 (evita recorrer demasiado)
                        if nivel < 6:
                            _procesar_dir(entry.path, nivel + 1)
                    else:
                        stem = os.path.splitext(entry.name)[0]
                        m = self._PREFIJO.match(stem)
                        if m:
                            up = m.group(1).upper()
                            identificadores.add(up)
                            norm = self._norm_id(up)
                            if norm != up:
                                identificadores.add(norm)
                except Exception:
                    continue

        _procesar_dir(nube_path, 0)

        if carpetas_nivel1:
            self._emit(f"  → Carpetas en raíz ({len(carpetas_nivel1)}):", "info")
            for c in sorted(carpetas_nivel1)[:8]:
                self._emit(f"      📁 {c}", "info")
            if len(carpetas_nivel1) > 8:
                self._emit(f"      … y {len(carpetas_nivel1)-8} más", "info")
        self._emit(f"  → Total carpetas recorridas: {total_dirs}", "info")
        return identificadores

    # ── Sugerencias de posibles coincidencias ──────────────────────────────────
    def _sugerir(self, doc_id, identificadores, max_s=3):
        """
        Devuelve sugerencias cuando el mismo número aparece con otro formato:
          DSE-25330 ↔ DSE-25,330  DSE-25.330  DSE-25/330
        O cuando la similitud de texto es muy alta (ceros extra, etc.)
        """
        doc_up   = doc_id.upper()
        doc_norm = self._norm_id(doc_up)   # versión sin separadores de miles

        # Candidatos con el mismo prefijo (originales Y normalizados)
        m = re.match(r"^([A-Z]+\d*)-", doc_up)
        if m:
            pfx = m.group(1)
            candidatos_orig = [c for c in identificadores if c.startswith(pfx + "-")]
        else:
            candidatos_orig = [c for c in identificadores if re.match(r"^[A-Z]", c)]

        if not candidatos_orig:
            return []

        # 1. Coincidencia exacta por número normalizado
        #    DSE-25330 → busca candidatos que al normalizar sean iguales
        sugs = []
        nm_target = re.match(r"^[A-Z\d]+-0*(\d+)$", doc_norm)
        if nm_target:
            target_n = int(nm_target.group(1))
            for c in candidatos_orig:
                c_norm = self._norm_id(c)
                nm_c = re.match(r"^[A-Z\d]+-0*(\d+)$", c_norm)
                if nm_c and int(nm_c.group(1)) == target_n and c not in sugs:
                    sugs.append(c)
                    if len(sugs) >= max_s:
                        break

        # 2. Similitud de texto alta (ceros extra, variantes de formato)
        if not sugs:
            norm_map = {self._norm_id(c): c for c in candidatos_orig}
            matches  = difflib.get_close_matches(
                doc_norm, norm_map.keys(), n=max_s, cutoff=0.80)
            sugs = [norm_map[s] for s in matches]

        # 3. Proximidad numérica: documentos más cercanos en la nube
        #    Útil para detectar posibles con otro nombre o subidos con número diferente
        if not sugs:
            nm_t = re.match(r"^[A-Z\d]+-0*(\d+)$", doc_norm)
            if nm_t:
                target_n = int(nm_t.group(1))
                dists = []
                for c in candidatos_orig:
                    nm_c = re.match(r"^[A-Z\d]+-0*(\d+)$", self._norm_id(c))
                    if nm_c:
                        dist = abs(int(nm_c.group(1)) - target_n)
                        dists.append((dist, c))
                dists.sort()
                # Solo los 3 más cercanos; mostrar distancia para que sea claro
                sugs = [f"{c} (Δ{d})" for d, c in dists[:max_s] if d > 0]

        return sugs

    # ── Búsqueda flexible ──────────────────────────────────────────────────────
    def _esta_en_nube(self, doc_id, carpetas, año="26"):
        doc_up = doc_id.upper()

        # 1. Exacto
        if doc_up in carpetas:
            return True

        # 2. Con variaciones de padding (hasta 10 dígitos): DSE-24060 → DSE-00024060
        m = re.match(r"^([A-Z]+\d*)-(\d+)$", doc_up)
        if m:
            pfx, num = m.group(1), int(m.group(2))
            for pad in range(1, 11):
                if f"{pfx}-{str(num).zfill(pad)}" in carpetas:
                    return True
            # Con año: LG-1 → LG26-0001, LG26-00001...
            if año and re.match(r"^[A-Z]+$", pfx):
                for pad in range(1, 11):
                    if f"{pfx}{año}-{str(num).zfill(pad)}" in carpetas:
                        return True

        # 3. Tiene año, buscar sin año: LG26-0001 → LG-0001
        m2 = re.match(r"^([A-Z]+)\d{2}-(\d+)$", doc_up)
        if m2:
            pfx2, num2 = m2.group(1), int(m2.group(2))
            for pad in range(1, 11):
                if f"{pfx2}-{str(num2).zfill(pad)}" in carpetas:
                    return True

        # 4. Matching por número normalizado: strip ceros de ambos lados
        #    "DSE-00024060" ↔ "DSE-24060" ↔ "DSE-024060"
        m3 = re.match(r"^([A-Z]+\d*)-0*(\d+)$", doc_up)
        if m3:
            pfx3, bare = m3.group(1), m3.group(2)
            pat = re.compile(rf"^{re.escape(pfx3)}-0*{re.escape(bare)}$")
            for c in carpetas:
                if pat.match(c):
                    return True

        # 5. Carpeta/archivo empieza por doc_id
        for c in carpetas:
            if c.startswith(doc_up + "-") or c.startswith(doc_up + "_"):
                return True

        return False

    # ── Excel de reporte ───────────────────────────────────────────────────────
    def _excel(self, docs, faltantes, encontrados, helisa_path, nube_path, out_path):
        C_H_ROJO  = "C0392B"
        C_H_VERDE = "1A7A44"
        C_H_AZUL  = "0A7674"
        C_L_ROJO  = "FADBD8"
        C_L_VER   = "D5F5E3"
        C_L_ALT   = "EBF5FB"

        thin = Border(
            left=Side("thin", color="CCCCCC"),
            right=Side("thin", color="CCCCCC"),
            top=Side("thin", color="CCCCCC"),
            bottom=Side("thin", color="CCCCCC"),
        )

        def cabecera(ws, fila, col, val, color=C_H_AZUL):
            c = ws.cell(row=fila, column=col, value=val)
            c.fill      = PatternFill("solid", start_color=color)
            c.font      = Font(bold=True, color="FFFFFF", name="Calibri", size=10)
            c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            c.border    = thin
            return c

        def celda(ws, fila, col, val, bg=None, bold=False, color=None):
            c = ws.cell(row=fila, column=col, value=val)
            if bg:
                c.fill = PatternFill("solid", start_color=bg)
            c.font      = Font(name="Calibri", size=10, bold=bold,
                               color=color if color else "000000")
            c.alignment = Alignment(vertical="center")
            c.border    = thin
            return c

        wb = openpyxl.Workbook()
        falt_set = {d[0] for d in faltantes}

        # ── Hoja 1: FALTANTES ─────────────────────────────────────────────────
        ws1 = wb.active
        ws1.title = "FALTANTES"
        ws1.row_dimensions[1].height = 28

        enc1 = ["#", "ID Documento", "Tipo", "Número", "Fecha",
                "Tercero/Nombre", "Estado", "Posible en Nube"]
        for j, h in enumerate(enc1, 1):
            cabecera(ws1, 1, j, h, C_H_ROJO)

        C_DORADO_H = "B7770D"
        C_DORADO_L = "FFF3CD"

        for i, (doc_id, info) in enumerate(sorted(faltantes), 2):
            bg   = C_L_ROJO if i % 2 == 0 else "FFF3F2"
            sugs = info.get("_sugerencias", [])
            celda(ws1, i, 1, i - 1, bg)
            celda(ws1, i, 2, doc_id, bg, bold=True)
            celda(ws1, i, 3, info.get("tipo", ""), bg)
            celda(ws1, i, 4, info.get("num", ""), bg)
            fec = info.get("fecha")
            celda(ws1, i, 5, str(fec)[:10] if fec else "", bg)
            celda(ws1, i, 6, info.get("tercero", "")[:60], bg)
            celda(ws1, i, 7, "FALTANTE EN NUBE", C_H_ROJO, bold=True, color="FFFFFF")
            if sugs:
                txt_sugs = "  /  ".join(sugs)
                celda(ws1, i, 8, txt_sugs, C_DORADO_L, color=C_DORADO_H)
            else:
                celda(ws1, i, 8, "Sin coincidencia cercana", bg)

        ws1.column_dimensions["A"].width = 6
        ws1.column_dimensions["B"].width = 24
        ws1.column_dimensions["C"].width = 10
        ws1.column_dimensions["D"].width = 14
        ws1.column_dimensions["E"].width = 14
        ws1.column_dimensions["F"].width = 38
        ws1.column_dimensions["G"].width = 22
        ws1.column_dimensions["H"].width = 40
        ws1.freeze_panes = "A2"

        # ── Hoja 2: TODOS ─────────────────────────────────────────────────────
        ws2 = wb.create_sheet("TODOS")
        ws2.row_dimensions[1].height = 28

        enc2 = ["#", "ID Documento", "Tipo", "Número", "Fecha", "Tercero/Nombre", "Estado"]
        for j, h in enumerate(enc2, 1):
            cabecera(ws2, 1, j, h, C_H_AZUL)

        for i, (doc_id, info) in enumerate(sorted(docs.items()), 2):
            es_falt = doc_id in falt_set
            bg = C_L_ROJO if es_falt else (C_L_ALT if i % 2 == 0 else "FFFFFF")
            celda(ws2, i, 1, i - 1, bg)
            celda(ws2, i, 2, doc_id, bg, bold=es_falt)
            celda(ws2, i, 3, info.get("tipo", ""), bg)
            celda(ws2, i, 4, info.get("num", ""), bg)
            fec = info.get("fecha")
            celda(ws2, i, 5, str(fec)[:10] if fec else "", bg)
            celda(ws2, i, 6, info.get("tercero", "")[:60], bg)
            estado = "FALTANTE" if es_falt else "OK"
            col_e  = C_H_ROJO if es_falt else C_H_VERDE
            celda(ws2, i, 7, estado, col_e, bold=True, color="FFFFFF")

        for col, w in zip("ABCDEFG", [6, 24, 10, 14, 14, 38, 22]):
            ws2.column_dimensions[col].width = w
        ws2.freeze_panes = "A2"

        # ── Hoja 3: RESUMEN ───────────────────────────────────────────────────
        ws3 = wb.create_sheet("RESUMEN")

        def res(r, c, v, bold=False, bg=None, fg="000000"):
            cell = ws3.cell(row=r, column=c, value=v)
            cell.font      = Font(name="Calibri", size=11, bold=bold, color=fg)
            cell.alignment = Alignment(vertical="center", horizontal="left")
            if bg:
                cell.fill = PatternFill("solid", start_color=bg)
            return cell

        ws3.row_dimensions[1].height = 36
        t = ws3.cell(row=1, column=1, value="AUDITORÍA  HELISA  vs  NUBE")
        t.font      = Font(name="Calibri", size=14, bold=True, color="FFFFFF")
        t.fill      = PatternFill("solid", start_color=C_H_AZUL)
        t.alignment = Alignment(horizontal="center", vertical="center")
        ws3.merge_cells("A1:C1")

        res(3, 1, "Archivo Helisa:", bold=True)
        res(3, 2, os.path.basename(helisa_path))
        res(4, 1, "Carpeta nube:", bold=True)
        res(4, 2, nube_path)
        res(5, 1, "Fecha auditoría:", bold=True)
        res(5, 2, datetime.now().strftime("%d/%m/%Y  %H:%M:%S"))

        res(7, 1, "Total en Helisa:", bold=True)
        res(7, 2, len(docs))
        res(8, 1, "Encontrados en nube:", bold=True, fg=C_H_VERDE)
        res(8, 2, len(encontrados), bg=C_L_VER)
        res(9, 1, "FALTANTES en nube:", bold=True, fg=C_H_ROJO)
        res(9, 2, len(faltantes), bold=True, bg=C_L_ROJO, fg=C_H_ROJO)
        pct = len(encontrados) / len(docs) * 100 if docs else 0
        res(10, 1, "Cobertura:", bold=True)
        res(10, 2, f"{pct:.1f}%", bold=True)

        ws3.column_dimensions["A"].width = 28
        ws3.column_dimensions["B"].width = 20
        ws3.column_dimensions["C"].width = 60

        wb.save(out_path)

    # ─── Helpers ──────────────────────────────────────────────────────────────
    def _emit(self, msg, tag=""):
        def _do():
            self.log.configure(state="normal")
            self.log.insert("end", msg + "\n", tag)
            self.log.see("end")
            self.log.configure(state="disabled")
        self.root.after(0, _do)

    def run(self):
        self.root.mainloop()


def main(on_volver=None):
    App().run()


if __name__ == "__main__":
    main()
