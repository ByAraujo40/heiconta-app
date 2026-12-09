# -*- coding: utf-8 -*-
"""
CONSULTA ESTADO DIAN
====================
Lee NITs desde un Excel (columna A, desde fila 2), calcula el dígito de
verificación automáticamente, consulta el portal MUISCA de la DIAN en
paralelo y guarda los resultados en un Excel de salida.

Columnas de salida:
  A: NIT | B: DV | C: RAZON SOCIAL | D: PRIMER APELLIDO | E: SEGUNDO APELLIDO
  F: PRIMER NOMBRE | G: SEGUNDO NOMBRE | H: FECHA CONSULTA | I: ESTADO | J: MENSAJE | K: ERROR
"""

import asyncio
import aiohttp
from bs4 import BeautifulSoup
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment
from datetime import datetime
import os
import threading
import tkinter as tk
from tkinter import ttk, filedialog, messagebox

# ── Paleta HEICONTA ───────────────────────────────────────────────────────────
BG       = "#FEFEFE"
BG2      = "#EEF5F5"
BG3      = "#E0F0F0"
PRIMARIO = "#0A7674"
ACENTO   = "#007878"
GRAFITO  = "#2C2C2A"
TEXT_DIM = "#6B6B69"
ROJO     = "#C0392B"
FUENTE   = "Segoe UI"

# ── Configuración ─────────────────────────────────────────────────────────────
URL_DIAN    = "https://muisca.dian.gov.co/WebGestionmasiva/DefSelPublicacionesExterna.faces"
MAX_WORKERS = 15

# ── 1. Calcular dígito de verificación ────────────────────────────────────────
def calcular_dv(nit: str) -> int:
    pesos = [3, 7, 13, 17, 19, 23, 29, 37, 41, 43, 47, 53, 59, 67, 71]
    nit_str = str(nit).strip().replace(".", "").replace("-", "")
    total = sum(int(nit_str[-(i + 1)]) * pesos[i] for i in range(len(nit_str)))
    residuo = total % 11
    return residuo if residuo < 2 else 11 - residuo

# Nombres fijos de campos (descubiertos inspeccionando el formulario)
_FORM_PREFIX = "vistaSelPublicacionesExterna:formSelPublicacionesExterna"
_CAMPO_NIT   = f"{_FORM_PREFIX}:numNit"
_CAMPO_DV    = f"{_FORM_PREFIX}:dv"
_CAMPO_BTN_X = f"{_FORM_PREFIX}:btnBuscar.x"
_CAMPO_BTN_Y = f"{_FORM_PREFIX}:btnBuscar.y"
_CAMPO_VIEW  = "com.sun.faces.VIEW"

# ── 2. Descubrir ViewState y action desde el GET inicial ──────────────────────
async def descubrir_campos(session: aiohttp.ClientSession) -> dict:
    async with session.get(URL_DIAN) as resp:
        html = await resp.text()
    soup = BeautifulSoup(html, "html.parser")
    campos = {}
    vs = soup.find("input", {"name": _CAMPO_VIEW})
    campos["viewstate_value"] = vs["value"] if vs else ""
    form = soup.find("form")
    if form:
        action = form.get("action", URL_DIAN)
        if not action.startswith("http"):
            action = "https://muisca.dian.gov.co" + action
        campos["form_action"] = action
    campos["hidden_fijos"] = {}
    for inp in soup.find_all("input", {"type": "hidden"}):
        n = inp.get("name", "")
        v = inp.get("value", "")
        if n and n != _CAMPO_VIEW:
            campos["hidden_fijos"][n] = v
    return campos

# ── 3. Consultar un NIT ───────────────────────────────────────────────────────
async def consultar_nit(session: aiohttp.ClientSession,
                        nit: str, dv: int,
                        campos: dict,
                        semaforo: asyncio.Semaphore) -> dict:
    resultado = {
        "nit": nit, "dv": str(dv),
        "razon_social": "", "primer_apellido": "", "segundo_apellido": "",
        "primer_nombre": "", "segundo_nombre": "",
        "fecha_consulta": "", "estado": "", "mensaje": "", "error": ""
    }
    async with semaforo:
        ultimo_error = ""
        for intento in range(4):  # 1 intento original + 3 reintentos
            try:
                if intento > 0:
                    await asyncio.sleep(2 * intento)  # espera creciente entre reintentos

                async with session.get(URL_DIAN) as r:
                    html_get = await r.text()
                soup_get = BeautifulSoup(html_get, "html.parser")
                vs_inp   = soup_get.find("input", {"name": _CAMPO_VIEW})
                vs_val   = vs_inp["value"] if vs_inp else campos.get("viewstate_value", "")

                form_get = soup_get.find("form")
                action   = campos.get("form_action", URL_DIAN)
                if form_get:
                    a = form_get.get("action", "")
                    if a and not a.startswith("http"):
                        a = "https://muisca.dian.gov.co" + a
                    if a:
                        action = a

                payload = dict(campos.get("hidden_fijos", {}))
                payload[_CAMPO_VIEW]  = vs_val
                payload[_CAMPO_NIT]   = nit
                payload[_CAMPO_DV]    = str(dv)
                payload[_CAMPO_BTN_X] = "1"
                payload[_CAMPO_BTN_Y] = "1"

                async with session.post(action, data=payload) as r:
                    html_post = await r.text()

                resultado.update(_parsear_respuesta(html_post))
                ultimo_error = ""
                break  # éxito — salir del loop de reintentos

            except Exception as e:
                ultimo_error = str(e)

        if ultimo_error:
            resultado["error"] = ultimo_error

    return resultado

# ── 4. Parsear respuesta HTML ─────────────────────────────────────────────────
def _parsear_respuesta(html: str) -> dict:
    soup  = BeautifulSoup(html, "html.parser")
    datos = {}
    texto_pagina = soup.get_text(" ", strip=True)
    texto_upper  = texto_pagina.upper()

    # ── Caso 1: Error NIT Inválido ────────────────────────────────────────────
    if "NIT INVÁLIDO" in texto_upper or "NIT INVALIDO" in texto_upper or \
       "NO ES VÁLIDO" in texto_upper or "NO ES VALIDO" in texto_upper or \
       "NO SE ENCUENTRE REGISTRADO" in texto_upper or \
       "REGISTRADO EN EL RUT" in texto_upper:
        datos["estado"] = "NO INSCRITO"
        # Capturar el elemento más corto que contenga el mensaje (evita contenedores)
        candidatos = []
        for elem in soup.find_all(["p", "td", "div", "span"]):
            t = elem.get_text(" ", strip=True)
            if ("no es válido" in t.lower() or "no es valido" in t.lower()
                    or "registrado en el rut" in t.lower()):
                if len(t) > 10:
                    candidatos.append(t)
        if candidatos:
            datos["mensaje"] = min(candidatos, key=len)
        datos["fecha_consulta"] = datetime.now().strftime("%d/%m/%Y")
        return datos

    # ── Caso 2: Mensaje de inconsistencias ───────────────────────────────────
    # Buscar el texto del cuadro de inconsistencias (solo en <p>)
    msg_inconsistencias = ""
    tiene_inconsistencias = False
    parrafos = []
    for p in soup.find_all("p"):
        t = p.get_text(" ", strip=True)
        tu = t.upper()
        if "INCONSISTENCIAS" not in tu or len(t) < 20:
            continue
        if tu.startswith("CONSULTA DOCUMENTOS"):
            continue
        parrafos.append(t)
        if "NO SE ENCONTRARON" not in tu and "SE HA" in tu:
            tiene_inconsistencias = True
    if parrafos:
        msg_inconsistencias = " ".join(parrafos)

    # ── Tablas: datos del contribuyente + fila de inconsistencias ────────────
    for tabla in soup.find_all("table"):
        for fila in tabla.find_all("tr"):
            celdas = [td.get_text(strip=True) for td in fila.find_all(["td", "th"])]

            # Detectar fila del mensaje de inconsistencias en tabla
            inconsistencias_idx = next(
                (i for i, c in enumerate(celdas) if "CONSULTA DOCUMENTOS" in c.upper()), -1)
            if inconsistencias_idx >= 0:
                valor_msg = celdas[inconsistencias_idx + 1] if inconsistencias_idx + 1 < len(celdas) else ""
                if not valor_msg:
                    for c in celdas:
                        if c and "CONSULTA DOCUMENTOS" not in c.upper() and len(c) > 5:
                            valor_msg = c
                            break
                if valor_msg and not datos.get("mensaje"):
                    datos["mensaje"] = valor_msg
                continue

            # Procesar de 2 en 2 (etiqueta, valor)
            for i in range(0, len(celdas) - 1, 2):
                etiqueta = celdas[i].upper()
                valor    = celdas[i + 1] if i + 1 < len(celdas) else ""
                if not etiqueta or not valor:
                    continue
                if "RAZÓN SOCIAL" in etiqueta or "RAZON SOCIAL" in etiqueta:
                    datos["razon_social"] = valor
                elif "PRIMER APELLIDO" in etiqueta:
                    datos["primer_apellido"] = valor
                elif "SEGUNDO APELLIDO" in etiqueta:
                    datos["segundo_apellido"] = valor
                elif "PRIMER NOMBRE" in etiqueta:
                    datos["primer_nombre"] = valor
                elif "OTROS NOMBRES" in etiqueta or "SEGUNDO NOMBRE" in etiqueta:
                    datos["segundo_nombre"] = valor
                elif "FECHA" in etiqueta:
                    datos["fecha_consulta"] = valor

    # ── Estado ────────────────────────────────────────────────────────────────
    for estado in ("SUSPENDIDO", "CANCELADO", "NO INSCRITO", "INSCRITO"):
        if estado in texto_upper:
            datos["estado"] = estado
            break

    tiene_datos = any(datos.get(k) for k in
                      ("razon_social", "primer_apellido", "primer_nombre"))
    if tiene_datos and not datos.get("estado"):
        datos["estado"] = "INSCRITO"
    elif not tiene_datos and not datos.get("estado"):
        datos["estado"] = "NO INSCRITO"

    # Guardar mensaje de inconsistencias; cambiar estado solo si realmente hay problemas
    if msg_inconsistencias and not datos.get("mensaje"):
        datos["mensaje"] = msg_inconsistencias
    if tiene_inconsistencias and datos.get("estado") == "INSCRITO":
        datos["estado"] = "CON INCONSISTENCIA"

    if not datos.get("fecha_consulta"):
        datos["fecha_consulta"] = datetime.now().strftime("%d/%m/%Y")

    return datos

# ── 5. Leer NITs del Excel de entrada ─────────────────────────────────────────
def leer_nits(ruta: str) -> list:
    wb = openpyxl.load_workbook(ruta, read_only=True, data_only=True)
    ws = wb.active
    nits = []
    for fila in ws.iter_rows(min_row=1, max_col=1, values_only=True):
        val = fila[0]
        if val is None or not str(val).strip():
            continue
        nit_raw = str(val).strip().replace(".", "")
        # Si viene con guion (ej. 860008198-6), tomar solo la parte antes del guion
        nit_raw = nit_raw.split("-")[0].strip()
        # Ignorar si no es numérico (ej. encabezado "IDENTIFICACION")
        if nit_raw and nit_raw.isdigit():
            nits.append(nit_raw)
    wb.close()
    return nits

# ── 6. Guardar resultados en Excel ────────────────────────────────────────────
ENCABEZADOS = [
    "NIT", "DV", "RAZON SOCIAL",
    "PRIMER APELLIDO", "SEGUNDO APELLIDO",
    "PRIMER NOMBRE", "SEGUNDO NOMBRE",
    "FECHA CONSULTA", "ESTADO", "MENSAJE", "ERROR"
]

COLOR_INSCRITO    = "D5F5E3"
COLOR_NO_INSCRITO = "FADBD8"
COLOR_SUSPENDIDO  = "FEF9E7"
COLOR_ERROR       = "F2F3F4"

def guardar_excel(resultados: list, ruta: str):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Consulta DIAN"

    for c, txt in enumerate(ENCABEZADOS, 1):
        cell = ws.cell(row=1, column=c, value=txt)
        cell.font      = Font(bold=True, color="FFFFFF")
        cell.fill      = PatternFill("solid", fgColor="2E4057")
        cell.alignment = Alignment(horizontal="center")

    anchos = [14, 5, 40, 18, 18, 16, 16, 14, 14, 60, 30]
    for i, w in enumerate(anchos, 1):
        ws.column_dimensions[ws.cell(1, i).column_letter].width = w

    for r, d in enumerate(resultados, 2):
        estado = d.get("estado", "")
        if d.get("error"):
            color = COLOR_ERROR
        elif "NO INSCRITO" in estado:
            color = COLOR_NO_INSCRITO
        elif "CON INCONSISTENCIA" in estado:
            color = COLOR_SUSPENDIDO        # amarillo
        elif "SUSPENDIDO" in estado or "CANCELADO" in estado:
            color = "FAD7A0"                # naranja claro
        elif "INSCRITO" in estado:
            color = COLOR_INSCRITO
        else:
            color = None

        valores = [
            d["nit"], d["dv"], d.get("razon_social", ""),
            d.get("primer_apellido", ""), d.get("segundo_apellido", ""),
            d.get("primer_nombre", ""), d.get("segundo_nombre", ""),
            d.get("fecha_consulta", ""), estado,
            d.get("mensaje", ""), d.get("error", "")
        ]
        for c, val in enumerate(valores, 1):
            cell = ws.cell(row=r, column=c, value=val)
            if color:
                cell.fill = PatternFill("solid", fgColor=color)

    wb.save(ruta)

# ── 7. Motor principal async ──────────────────────────────────────────────────
async def main_async(archivo_entrada: str, archivo_salida: str,
                     progreso_cb=None, log_cb=None):
    nits = leer_nits(archivo_entrada)
    total = len(nits)
    if log_cb:
        log_cb(f"Se encontraron {total} NITs.\n")

    headers = {
        "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
                      "AppleWebKit/537.36 (KHTML, like Gecko) "
                      "Chrome/120.0.0.0 Safari/537.36",
        "Accept": "text/html,application/xhtml+xml,application/xml;q=0.9,*/*;q=0.8",
        "Accept-Language": "es-CO,es;q=0.9",
    }
    semaforo = asyncio.Semaphore(MAX_WORKERS)
    timeout  = aiohttp.ClientTimeout(total=30)
    conn     = aiohttp.TCPConnector(limit=MAX_WORKERS + 5)

    async with aiohttp.ClientSession(headers=headers, timeout=timeout, connector=conn) as session:
        if log_cb:
            log_cb("Conectando con la DIAN...\n")
        campos = await descubrir_campos(session)
        if log_cb:
            log_cb("Conexión establecida. Iniciando consultas...\n")

        tareas = [consultar_nit(session, nit, calcular_dv(nit), campos, semaforo)
                  for nit in nits]

        resultados = []
        for i, coro in enumerate(asyncio.as_completed(tareas), 1):
            res = await coro
            resultados.append(res)
            estado = res.get("estado") or res.get("error") or "sin datos"
            if log_cb:
                log_cb(f"[{i:>5}/{total}]  NIT {res['nit']}  DV {res['dv']}  →  {estado}\n")
            if progreso_cb:
                progreso_cb(i, total)

    orden = {n: idx for idx, n in enumerate(nits)}
    resultados.sort(key=lambda r: orden.get(r["nit"], 9999))
    guardar_excel(resultados, archivo_salida)
    return total

# ══════════════════════════════════════════════════════════════════════════════
# INTERFAZ GRÁFICA
# ══════════════════════════════════════════════════════════════════════════════
class AppDian(tk.Tk):
    def __init__(self, on_volver=None):
        super().__init__()
        self._on_volver = on_volver
        self.protocol("WM_DELETE_WINDOW", self._volver_al_menu)
        self.title("Consulta Estado DIAN — HEICONTA")
        self.configure(bg=BG)
        self.resizable(False, False)
        self._running = False
        self._build()
        self.update_idletasks()
        w, h = self.winfo_width(), self.winfo_height()
        x = (self.winfo_screenwidth()  - w) // 2
        y = (self.winfo_screenheight() - h) // 2
        self.geometry(f"+{x}+{y}")

    def _volver_al_menu(self):
        self.destroy()
        if self._on_volver:
            self._on_volver()

    # ── Construcción UI ───────────────────────────────────────────────────────
    def _build(self):
        self._build_header()
        self._build_card()
        self._build_log()
        self._build_footer()

    def _build_header(self):
        hdr = tk.Frame(self, bg=PRIMARIO, height=56)
        hdr.pack(fill="x")
        hdr.pack_propagate(False)

        marca = tk.Frame(hdr, bg=PRIMARIO)
        marca.pack(side="left", padx=20, pady=10)
        tk.Label(marca, text="HEICONTA", font=(FUENTE, 14, "bold"),
                 bg=PRIMARIO, fg=ACENTO).pack(side="left")
        tk.Label(marca, text="  |  CONSULTA ESTADO DIAN",
                 font=(FUENTE, 10), bg=PRIMARIO, fg="#FFFFFF").pack(side="left")

        tk.Label(hdr, text="DIAN · MUISCA", font=(FUENTE, 8),
                 bg=PRIMARIO, fg="#7FBBDD").pack(side="right", padx=20)

    def _build_card(self):
        card = tk.Frame(self, bg=BG, padx=24, pady=20)
        card.pack(fill="x", padx=20, pady=(16, 0))

        # ── Archivo de entrada ─────────────────────────────────────────────
        tk.Label(card, text="📂  Excel con NITs", font=(FUENTE, 9, "bold"),
                 bg=BG, fg=GRAFITO).grid(row=0, column=0, sticky="w", pady=(0, 4))

        fila_ent = tk.Frame(card, bg=BG)
        fila_ent.grid(row=1, column=0, sticky="ew", pady=(0, 12))
        card.columnconfigure(0, weight=1)

        self._var_entrada = tk.StringVar()
        ent = tk.Entry(fila_ent, textvariable=self._var_entrada,
                       font=(FUENTE, 9), relief="flat", bd=1,
                       highlightthickness=1, highlightbackground="#D0D8E4",
                       highlightcolor=ACENTO, bg=BG2, fg=GRAFITO,
                       insertbackground=ACENTO, width=52)
        ent.pack(side="left", ipady=5, fill="x", expand=True)

        tk.Button(fila_ent, text="Buscar", font=(FUENTE, 9, "bold"),
                  bg=ACENTO, fg=BG, activebackground="#12967F",
                  activeforeground=BG, relief="flat", bd=0,
                  padx=12, pady=5, cursor="hand2",
                  command=self._buscar_entrada).pack(side="left", padx=(6, 0))

        # ── Archivo de salida ──────────────────────────────────────────────
        tk.Label(card, text="💾  Archivo de salida (Excel)", font=(FUENTE, 9, "bold"),
                 bg=BG, fg=GRAFITO).grid(row=2, column=0, sticky="w", pady=(0, 4))

        fila_sal = tk.Frame(card, bg=BG)
        fila_sal.grid(row=3, column=0, sticky="ew", pady=(0, 4))

        self._var_salida = tk.StringVar()
        ent2 = tk.Entry(fila_sal, textvariable=self._var_salida,
                        font=(FUENTE, 9), relief="flat", bd=1,
                        highlightthickness=1, highlightbackground="#D0D8E4",
                        highlightcolor=ACENTO, bg=BG2, fg=GRAFITO,
                        insertbackground=ACENTO, width=52)
        ent2.pack(side="left", ipady=5, fill="x", expand=True)

        tk.Button(fila_sal, text="Buscar", font=(FUENTE, 9, "bold"),
                  bg=ACENTO, fg=BG, activebackground="#12967F",
                  activeforeground=BG, relief="flat", bd=0,
                  padx=12, pady=5, cursor="hand2",
                  command=self._buscar_salida).pack(side="left", padx=(6, 0))

        tk.Label(card, text="Si lo dejas en blanco se guarda junto al archivo de entrada.",
                 font=(FUENTE, 7), bg=BG, fg=TEXT_DIM).grid(row=4, column=0, sticky="w")


    def _build_log(self):
        marco = tk.Frame(self, bg=BG, padx=20, pady=12)
        marco.pack(fill="both", expand=True)

        # Barra de progreso
        self._progreso_var = tk.DoubleVar(value=0)
        style = ttk.Style(self)
        style.theme_use("clam")
        style.configure("DIAN.Horizontal.TProgressbar",
                         troughcolor=BG2, background=ACENTO,
                         thickness=8, borderwidth=0)
        self._barra = ttk.Progressbar(marco, variable=self._progreso_var,
                                       maximum=100, length=580,
                                       style="DIAN.Horizontal.TProgressbar")
        self._barra.pack(fill="x", pady=(0, 6))

        self._lbl_prog = tk.Label(marco, text="", font=(FUENTE, 8),
                                   bg=BG, fg=TEXT_DIM)
        self._lbl_prog.pack(anchor="w", pady=(0, 6))

        # Log de texto
        txt_frame = tk.Frame(marco, bg=BG)
        txt_frame.pack(fill="both", expand=True)

        self._log = tk.Text(txt_frame, font=("Consolas", 8), bg=GRAFITO, fg="#EAEAEA",
                             relief="flat", bd=0, height=14, wrap="none",
                             insertbackground=ACENTO, state="disabled")
        sb_v = tk.Scrollbar(txt_frame, command=self._log.yview, bg=BG2, relief="flat")
        self._log.configure(yscrollcommand=sb_v.set)
        sb_v.pack(side="right", fill="y")
        self._log.pack(side="left", fill="both", expand=True)

    def _build_footer(self):
        footer = tk.Frame(self, bg=BG2, padx=20, pady=14)
        footer.pack(fill="x")

        self._btn_iniciar = tk.Button(footer, text="▶  INICIAR CONSULTA",
                                       font=(FUENTE, 10, "bold"),
                                       bg=PRIMARIO, fg=BG,
                                       activebackground="#0a2f5a",
                                       activeforeground=BG,
                                       relief="flat", bd=0,
                                       padx=20, pady=10, cursor="hand2",
                                       command=self._iniciar)
        self._btn_iniciar.pack(side="left")

        self._lbl_estado = tk.Label(footer, text="Listo para iniciar.",
                                     font=(FUENTE, 9), bg=BG2, fg=TEXT_DIM)
        self._lbl_estado.pack(side="left", padx=16)

    # ── Acciones ──────────────────────────────────────────────────────────────
    def _buscar_entrada(self):
        ruta = filedialog.askopenfilename(
            title="Seleccionar Excel con NITs",
            filetypes=[("Excel", "*.xlsx *.xls"), ("Todos", "*.*")])
        if ruta:
            self._var_entrada.set(ruta)
            # Proponer ruta de salida automática
            if not self._var_salida.get():
                carpeta = os.path.dirname(ruta)
                nombre  = f"RESULTADO_DIAN_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"
                self._var_salida.set(os.path.join(carpeta, nombre))

    def _buscar_salida(self):
        ruta = filedialog.asksaveasfilename(
            title="Guardar resultado como",
            defaultextension=".xlsx",
            filetypes=[("Excel", "*.xlsx")])
        if ruta:
            self._var_salida.set(ruta)

    def _log_append(self, texto: str):
        self._log.configure(state="normal")
        self._log.insert("end", texto)
        self._log.see("end")
        self._log.configure(state="disabled")

    def _set_progreso(self, actual: int, total: int):
        pct = (actual / total * 100) if total else 0
        self._progreso_var.set(pct)
        self._lbl_prog.configure(text=f"{actual} / {total} NITs consultados")

    def _iniciar(self):
        if self._running:
            return

        entrada = self._var_entrada.get().strip()
        if not entrada or not os.path.exists(entrada):
            messagebox.showerror("Archivo no encontrado",
                                 "Selecciona un archivo Excel válido con los NITs.")
            return

        salida = self._var_salida.get().strip()
        if not salida:
            carpeta = os.path.dirname(entrada)
            salida  = os.path.join(carpeta,
                       f"RESULTADO_DIAN_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx")
            self._var_salida.set(salida)


        # Limpiar log y barra
        self._log.configure(state="normal")
        self._log.delete("1.0", "end")
        self._log.configure(state="disabled")
        self._progreso_var.set(0)
        self._lbl_prog.configure(text="")

        self._running = True
        self._btn_iniciar.configure(state="disabled", text="⏳  Consultando...")
        self._lbl_estado.configure(text="Consultando la DIAN...", fg=ACENTO)

        # Correr en hilo separado para no bloquear la UI
        def hilo():
            try:
                loop = asyncio.new_event_loop()
                asyncio.set_event_loop(loop)

                def log_cb(msg):
                    self.after(0, self._log_append, msg)

                def prog_cb(actual, total):
                    self.after(0, self._set_progreso, actual, total)

                total = loop.run_until_complete(
                    main_async(entrada, salida, prog_cb, log_cb))
                loop.close()

                self.after(0, self._finalizado, total, salida)
            except Exception as exc:
                self.after(0, self._error, str(exc))

        threading.Thread(target=hilo, daemon=True).start()

    def _finalizado(self, total: int, salida: str):
        self._running = False
        self._btn_iniciar.configure(state="normal", text="▶  INICIAR CONSULTA")
        self._lbl_estado.configure(
            text=f"✓  {total} NITs procesados. Archivo guardado.", fg="#1A7A4A")
        self._log_append(f"\n✓ Listo. Resultado guardado en:\n   {salida}\n")
        self._progreso_var.set(100)
        self._lbl_prog.configure(text=f"{total} / {total} NITs consultados")
        messagebox.showinfo("Consulta completada",
                            f"{total} NITs procesados.\n\nArchivo guardado en:\n{salida}")

    def _error(self, msg: str):
        self._running = False
        self._btn_iniciar.configure(state="normal", text="▶  INICIAR CONSULTA")
        self._lbl_estado.configure(text="Error en la consulta.", fg=ROJO)
        self._log_append(f"\n✗ ERROR: {msg}\n")
        messagebox.showerror("Error", msg)


# ── Punto de entrada ──────────────────────────────────────────────────────────
def main(on_volver=None):
    app = AppDian(on_volver=on_volver)
    app.mainloop()

if __name__ == "__main__":
    main()
