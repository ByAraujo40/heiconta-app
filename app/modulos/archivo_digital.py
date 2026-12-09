"""
PROCESO COMPLETO - Organización de PDFs
Con interfaz gráfica estilo HEICONTA.
"""

import os
import re
import shutil
import zipfile
import tempfile
import sys
import openpyxl
import tkinter as tk
from tkinter import ttk, filedialog, messagebox
from pathlib import Path
import threading
from datetime import datetime

try:
    from PIL import Image, ImageTk
    PIL_OK = True
except ImportError:
    PIL_OK = False

try:
    import fitz  # PyMuPDF — lee el texto y separa páginas del PDF grande de INVENTARIO
    FITZ_OK = True
except ImportError:
    FITZ_OK = False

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

EXTENSIONES = {".pdf", ".xlsx", ".xls", ".docx", ".jpg", ".jpeg", ".png"}

def activar_dpi_aware():
    """
    Sin esto, Windows escala la ventana de Tkinter a nivel de sistema en
    pantallas con escalado (125%/150%, típico en portátiles), agrandándola
    más de lo pedido y empujando el pie de la ventana (botón Ejecutar) fuera
    del área visible. Hay que llamarla lo antes posible en el proceso, antes
    de crear cualquier ventana.
    """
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

def ruta_larga(path):
    """
    En Windows, las rutas de más de 260 caracteres (MAX_PATH) provocan
    [WinError 3] El sistema no puede encontrar la ruta especificada,
    aunque el archivo exista. Anteponiendo el prefijo \\\\?\\ se le pide
    a Windows que ignore ese límite clásico.
    """
    if os.name != "nt":
        return path
    path = os.path.abspath(path)
    if path.startswith("\\\\?\\"):
        return path
    if path.startswith("\\\\"):
        # Ruta de red UNC (\\servidor\recurso\...)
        return "\\\\?\\UNC\\" + path.lstrip("\\")
    return "\\\\?\\" + path

def _normalizar_ruta(path):
    """
    Compara rutas sin importar si traen o no el prefijo de ruta_larga()
    (ej. al comparar un archivo devuelto por os.walk(ruta_larga(x)) contra
    uno devuelto por os.walk(x) sin envolver, como hace buscar_pdf).
    """
    path = os.path.abspath(path)
    if path.startswith("\\\\?\\UNC\\"):
        path = "\\\\" + path[8:]
    elif path.startswith("\\\\?\\"):
        path = path[4:]
    return os.path.normcase(path)

GUIONES = ("-", "–", "—", "−", "‐", "‑")  # normal, en dash, em dash, menos, y variantes que Word/Excel meten solos

def tipo_documento(carpeta_origen):
    """
    Todo lo que está antes del primer guion de la columna "carpeta origen"
    del Excel (ej. 'R1-00002345' -> 'R1', 'L2-00008765' -> 'L2'), usado
    para decidir a qué carpeta destino configurada por el usuario va cada
    documento cuando se separan carpetas destino por tipo de documento.
    Tolera variantes de guion (Word/Excel a veces autocorrige "-" a un
    guion largo "–") y espacios como separador ("R1 00002345").
    """
    valor = (carpeta_origen or "").strip()
    for guion in GUIONES:
        if guion in valor:
            return valor.split(guion, 1)[0].strip().upper()
    if " " in valor:
        return valor.split(" ", 1)[0].strip().upper()
    return valor.upper()

def generar_plantilla_excel(ruta_destino, modo="ASESORA"):
    """
    Genera un Excel de ejemplo con el formato que espera el Paso 2 — cada
    modo usa columnas distintas:
      - ASESORA: solo A (documento) y B (carpeta). La relación
        causación<->soporte se hace con dos filas que comparten la MISMA
        columna B.
      - TAXAC: A, B, y además C (CUFE, busca el soporte por separado) y D
        (nombre con el que debe quedar ese soporte).
    """
    from openpyxl.styles import Font, PatternFill
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Plantilla"
    if modo == "TAXAC":
        ws.append(["DOC CONTABLE", "NOMBRE DE LA CARPETA (CONSECUTIVO)", "CUFE", "NOMBRE DEL CUFE"])
        ws.append(["RG26-0237-", "R1-00009858", "", ""])
        ws.append(["LG260631-L6561 L6572", "Consignación julio 2026", "", ""])
        ws.append(["RG26-0555-", "R1-00009900", "SOPORTE-XYZ", "Soporte transferencia julio"])
        anchos = (35, 35, 30, 30)
    else:
        ws.append(["DOC CONTABLE", "NOMBRE DE LA CARPETA (CONSECUTIVO)"])
        ws.append(["RG26-0237-", "R1-00009858"])
        # dos filas con la MISMA columna B -> la causación y su soporte
        # terminan juntas ahí, aunque el soporte tenga un nombre distinto
        ws.append(["LG260631-L6561 L6572", "L2-00025933"])
        ws.append(["SOPORTE-XYZ-SIN-RELACION", "L2-00025933"])
        anchos = (35, 35)
    for cell in ws[1]:
        cell.font = Font(bold=True, color="FFFFFF", size=10)
        cell.fill = PatternFill("solid", fgColor="0097B2")
    for letra, ancho in zip("ABCD", anchos):
        ws.column_dimensions[letra].width = ancho
    wb.save(ruta_larga(ruta_destino))

def extraer_clave(nombre, modo="ASESORA"):
    if modo == "TAXAC":
        return extraer_clave_taxac(nombre)
    return extraer_clave_asesora(nombre)

def extraer_clave_taxac(nombre):
    """
    Reglas de extracción de clave para TAXAC.
    TODO: pendiente definir las reglas específicas de TAXAC.
    Por ahora usa como base las mismas reglas de ASESORA.
    """
    return extraer_clave_asesora(nombre)

def extraer_clave_asesora(nombre):
    import re
    nombre = nombre.strip()
    nombre_upper = nombre.upper()

    # 1. Paréntesis al final: extrae todo el contenido sin el guion separador
    # Cubre (RTL-1030), (FE1A-8002), (TV43-10588454), (4004-166297), (-FELC609687)
    match = re.search(r'\(-?([A-Z0-9]+)-?(\d*)\)\s*$', nombre, re.IGNORECASE)
    if match:
        parte1 = match.group(1)
        parte2 = match.group(2)
        return parte1 + parte2 if parte2 else parte1

    # 2. Excel sin paréntesis — LG especial: LG260530-6223 → 0530
    if nombre_upper.startswith("LG"):
        match = re.search(r'LG\d{2}-(\d{4})', nombre, re.IGNORECASE)
        if match:
            return match.group(1)
        match = re.search(r'LG\d{2}(\d{4})', nombre, re.IGNORECASE)
        if match:
            return match.group(1)

    # 3. Excel sin paréntesis — M especial: M119226- → 1192 (4 dígitos, año de 2 dígitos al final)
    if nombre_upper.startswith("M") and not nombre_upper.startswith("MR"):
        # Formato largo: M-1192-2026 YENNY → "1192"
        match = re.search(r'^M-(\d+)-', nombre, re.IGNORECASE)
        if match:
            return match.group(1)
        # Formato compacto: M119226- → "119226" → quitar 2 dígitos del año → "1192"
        match = re.search(r'^M(\d+)', nombre, re.IGNORECASE)
        if match:
            digits = match.group(1)
            return digits[:-2] if len(digits) > 2 else digits

    # 4. Excel sin paréntesis — prefijo letras + número: RTL1030, FEV10701, BASC5760
    # También cubre prefijo con guion antes del consecutivo real: RG26-0237, RG26-0238
    # (si no se captura lo que sigue al guion, todos los "RG26-XXXX" comparten
    # la misma clave "RG26" y se confunden entre sí)
    match = re.match(r'^([A-Z][A-Z0-9]{1,5})(\d+)(?:-(\d+))?', nombre, re.IGNORECASE)
    if match:
        return match.group(1) + match.group(2) + (match.group(3) or "")

    # 5. Prefijo con varios guiones (ej. "FC-16-0700000398"): el consecutivo
    # ÚNICO casi siempre es el ÚLTIMO segmento, no el que sigue al primer
    # guion — ese suele ser un código de serie/año COMPARTIDO por todos los
    # documentos del lote (ej. "16"), y si se usara ese, "FC-16-0700000398"
    # y "FC-16-0700000388" darían la misma clave y se confundirían entre sí
    # (con solo 2 partes da igual, ahí no hay diferencia con el segmento 1).
    # Se le pega el prefijo de letras (ej. "FC", "NCT") para que dos TIPOS
    # de documento distintos que comparten el mismo consecutivo final (ej.
    # "NCT-04-0700000002" y "FC-16-0700000002") no se confundan entre sí.
    partes = [p for p in nombre.split("-") if p]
    if len(partes) >= 2:
        prefijo_match = re.match(r'^([A-Za-z]+)', partes[0])
        prefijo = prefijo_match.group(1).upper() if prefijo_match else ""
        digitos = re.sub(r'\D', '', partes[-1])
        if digitos:
            return prefijo + digitos
        digitos = re.sub(r'\D', '', partes[1])
        if digitos:
            return prefijo + digitos

    return nombre

_ZIP_EXTRAIDOS_CACHE = {}

def _descomprimir_zip(ruta_zip, log=None):
    """
    Descomprime un .zip encontrado como soporte en una carpeta TEMPORAL del
    sistema (no al lado del .zip original) — antes se dejaba una carpeta
    suelta por cada soporte comprimido (con el nombre del zip, que suele
    ser el CUFE) directamente en la carpeta de causación/soportes,
    ensuciándola con una carpeta por cada documento. Los archivos de
    adentro se copian de todas formas a la carpeta final del documento;
    esta carpeta temporal es solo un paso intermedio. Si el mismo .zip ya
    se descomprimió antes EN ESTA MISMA CORRIDA, reutiliza esa carpeta en
    vez de descomprimir de nuevo.
    """
    def _log(msg):
        if log:
            log(msg)
    clave_zip = _normalizar_ruta(ruta_zip)
    carpeta_destino = _ZIP_EXTRAIDOS_CACHE.get(clave_zip)
    if not carpeta_destino or not os.path.isdir(carpeta_destino):
        try:
            carpeta_destino = tempfile.mkdtemp(prefix="archivodigital_zip_")
            with zipfile.ZipFile(ruta_larga(ruta_zip)) as zf:
                zf.extractall(carpeta_destino)
            _ZIP_EXTRAIDOS_CACHE[clave_zip] = carpeta_destino
            _log(f"    📦 Descomprimido: {os.path.basename(ruta_zip)} (carpeta temporal, no queda en la carpeta de causación)")
        except Exception as ex:
            _log(f"    ✗ ERROR descomprimiendo '{os.path.basename(ruta_zip)}': {ex}")
            return []
    encontrados = []
    for root, _dirs, files in os.walk(carpeta_destino):
        for f in files:
            if os.path.splitext(f)[1].lower() in EXTENSIONES:
                encontrados.append(os.path.join(root, f))
    return encontrados

def buscar_pdf(nombre_pdf, carpetas_origen, log=None, modo="ASESORA"):
    """
    Busca un documento dentro de una o varias carpetas BASE, recorriendo
    también todas sus subcarpetas, sin importar la profundidad (os.walk).
    """
    def _log(msg):
        if log:
            log(msg)

    nombre_pdf = nombre_pdf.strip().strip('"').strip("'").strip()
    # Quitar separadores finales que aparecen cuando el nombre viene truncado desde Excel
    # Ej: "M120626 - 260803 ALQ MOTOBOMBA... RODRIGUEZ -" → "...RODRIGUEZ"
    nombre_pdf = nombre_pdf.rstrip(" \t-–—")

    # Si el nombre que viene del Excel YA trae la extensión (ej. "FEV1030.pdf"),
    # la separamos para no terminar buscando "FEV1030.pdf.pdf"
    base_sin_ext, ext_incluida = os.path.splitext(nombre_pdf)
    if ext_incluida.lower() in EXTENSIONES:
        nombre_pdf = base_sin_ext

    clave = extraer_clave(nombre_pdf, modo)

    # Validar que las carpetas realmente existan (si no, avisamos por el log)
    carpetas_validas = []
    for carpeta in carpetas_origen:
        carpeta = (carpeta or "").strip()
        if carpeta and os.path.isdir(carpeta):
            carpetas_validas.append(carpeta)
        elif carpeta:
            _log(f"    ✗ La carpeta no existe o no es accesible: {carpeta}")

    # 1. Búsqueda exacta — nombre idéntico al del Excel (cualquier extensión),
    #    en la carpeta base y en TODAS sus subcarpetas, a cualquier profundidad.
    for carpeta in carpetas_validas:
        for root, _dirs, files in os.walk(carpeta):
            files_set = set(files)
            for ext in EXTENSIONES:
                candidato = nombre_pdf + ext
                if candidato in files_set:
                    return [os.path.join(root, candidato)]
            # Comparación insensible a mayúsculas/minúsculas también
            nombre_lower = nombre_pdf.lower()
            for f in files:
                f_base, f_ext = os.path.splitext(f)
                if f_ext.lower() in EXTENSIONES and f_base.lower() == nombre_lower:
                    return [os.path.join(root, f)]
            # Búsqueda por prefijo largo: cuando el Excel trunca el nombre del DSE soporte
            # (ej. Excel tiene 90 chars del nombre real que tiene 95), el prefijo compartido
            # es suficiente para identificar el archivo único de forma inequívoca.
            if len(nombre_pdf) > 40:
                prefijo_busq = nombre_lower[:50]
                for f in files:
                    f_base, f_ext = os.path.splitext(f)
                    if f_ext.lower() in EXTENSIONES and f_base.lower().startswith(prefijo_busq):
                        return [os.path.join(root, f)]
            # El soporte puede venir comprimido (.zip) — se descomprime y se
            # usan los documentos de adentro como si fueran el soporte
            for f in files:
                f_base, f_ext = os.path.splitext(f)
                if f_ext.lower() == ".zip" and f_base.lower() == nombre_lower:
                    encontrados_zip = _descomprimir_zip(os.path.join(root, f), log)
                    if encontrados_zip:
                        return encontrados_zip

    # 2. Búsqueda por clave — compara prefijo+número para evitar colisiones
    # Ej: FE355 y VP355 tienen clave distinta, no se mezclan
    if not clave or clave == nombre_pdf:
        _log(f"    ↳ no se pudo extraer una clave útil de: '{nombre_pdf}' (revisar formato/paréntesis)")
        return []

    import re
    prefijo_match = re.match(r'^([A-Za-z]+)', clave)
    prefijo_letras = prefijo_match.group(1).upper() if prefijo_match else None

    encontrados = []
    similares = []
    for carpeta in carpetas_validas:
        for root, _dirs, files in os.walk(carpeta):
            for archivo in files:
                ext = os.path.splitext(archivo)[1].lower()
                es_zip = ext == ".zip"
                if not es_zip and ext not in EXTENSIONES:
                    continue
                nombre_sin_ext = os.path.splitext(archivo)[0]
                clave_archivo = extraer_clave(nombre_sin_ext, modo)
                if clave_archivo and clave == clave_archivo:
                    if es_zip:
                        # el soporte viene comprimido — se descomprime y se
                        # usan los documentos de adentro
                        encontrados.extend(_descomprimir_zip(os.path.join(root, archivo), log))
                    else:
                        encontrados.append(os.path.join(root, archivo))
                elif (prefijo_letras and clave_archivo
                      and clave_archivo.upper().startswith(prefijo_letras)):
                    similares.append(clave_archivo)

    if not encontrados:
        if similares:
            muestra = ", ".join(sorted(set(similares))[:8])
            _log(f"    ↳ clave buscada: '{clave}'  |  claves similares en la carpeta: {muestra}")
        else:
            _log(f"    ↳ clave buscada: '{clave}'  |  ninguna clave con el mismo prefijo de letras en la carpeta")

    return encontrados if encontrados else []

def _con_timeout(func, args, log, descripcion, timeout=30):
    """
    Ejecuta una operación de archivo (copiar/mover) con límite de tiempo.
    Si el archivo está en la nube (Nextcloud) y no se puede descargar a
    tiempo (sin internet, se liberó espacio en disco, etc.), la llamada
    normal de Python se queda esperando indefinidamente sin avisar. Con
    esto, tras `timeout` segundos se registra como fallo y el proceso
    sigue con el siguiente archivo en vez de quedar congelado para siempre.
    El hilo colgado se descarta como daemon: no bloquea el cierre del programa.
    """
    resultado = {}
    def _worker():
        try:
            func(*args)
            resultado["ok"] = True
        except Exception as ex:
            resultado["error"] = ex
    hilo = threading.Thread(target=_worker, daemon=True)
    hilo.start()
    hilo.join(timeout)
    if hilo.is_alive():
        log(f"    ⏱ Tiempo de espera agotado ({timeout}s) {descripcion} "
            f"— ¿archivo en la nube sin descargar? Se omite y se continúa.")
        return False
    if "error" in resultado:
        raise resultado["error"]
    return resultado.get("ok", False)

def _valor_con_timeout(func, args, log, descripcion, valor_por_defecto, timeout=15):
    """
    Como _con_timeout, pero para operaciones que devuelven un valor (por
    ejemplo, listar el contenido de una carpeta). Si se agota el tiempo,
    devuelve `valor_por_defecto` en vez de quedarse esperando para siempre
    — típico si la carpeta está en la nube y no responde.
    """
    resultado = {}
    def _worker():
        try:
            resultado["valor"] = func(*args)
        except Exception as ex:
            resultado["error"] = ex
    hilo = threading.Thread(target=_worker, daemon=True)
    hilo.start()
    hilo.join(timeout)
    if hilo.is_alive():
        log(f"    ⏱ Tiempo de espera agotado ({timeout}s) {descripcion} "
            f"— ¿carpeta en la nube sin sincronizar? Se omite.")
        return valor_por_defecto
    if "error" in resultado:
        log(f"    ✗ ERROR {descripcion}: {resultado['error']}")
        return valor_por_defecto
    return resultado.get("valor", valor_por_defecto)

def paso1_organizar_pdfs(carpeta_pdf, log):
    log("═" * 48)
    log("PASO 1 — Creando carpetas y organizando documentos")
    log("═" * 48)
    carpeta = Path(carpeta_pdf)
    if not carpeta.exists():
        log(f"✗ La carpeta no existe: {carpeta}")
        return 0
    archivos = []
    for ext in EXTENSIONES:
        archivos.extend(carpeta.glob(f"*{ext}"))
    # Excluir Excels para que no se muevan antes del Paso 2
    archivos = [a for a in archivos if a.suffix.lower() not in {".xlsx", ".xls"}]
    if not archivos:
        log("⚠  No se encontraron documentos sueltos.")
        return 0
    log(f"📄 Documentos encontrados: {len(archivos)}")
    procesados = 0
    for archivo in archivos:
        log(f"  Procesando: {archivo.name}")
        try:
            carpeta_destino = carpeta / archivo.stem
            destino = carpeta_destino / archivo.name
            if os.path.exists(ruta_larga(str(carpeta_destino))) and os.path.exists(ruta_larga(str(destino))):
                log(f"  ⚠  Ya existe, se omite: {archivo.stem}/")
                continue
            os.makedirs(ruta_larga(str(carpeta_destino)), exist_ok=True)
            ok = _con_timeout(shutil.move, (ruta_larga(str(archivo)), ruta_larga(str(destino))),
                              log, f"moviendo '{archivo.name}'")
            if not ok:
                continue
            log(f"  ✓ {archivo.name}  →  {archivo.stem}/")
            procesados += 1
        except Exception as ex:
            log(f"  ✗ ERROR con '{archivo.name}': {ex}")
            continue
    log(f"✓ Paso 1 completo. {procesados} documentos organizados.\n")
    return procesados

def _sufijo_en_limite(largo, corto):
    """
    True si `corto` es exactamente el FINAL de `largo`, empezando justo
    después de un separador (guion/espacio) o al inicio de `largo`.
    Evita que dos consecutivos DISTINTOS que solo comparten los últimos
    dígitos se confundan entre sí (ej. '00002345' NO debe relacionarse con
    'L2-00092345' solo porque ambos terminan pareciéndose si se comparara
    letra por letra sin respetar el separador).
    """
    largo_up, corto_up = largo.upper(), corto.upper()
    if not largo_up.endswith(corto_up):
        return False
    pos = len(largo_up) - len(corto_up)
    return pos == 0 or not largo_up[pos - 1].isalnum()


def _prefijo_en_limite(corto, largo):
    """
    True si `corto` es exactamente el INICIO de `largo`, y lo que sigue en
    `largo` arranca con un separador (o `largo` es idéntico a `corto`).
    Caso del Paso 1 dejando la carpeta con el nombre puro y el Excel
    pidiendo ese mismo nombre con texto agregado detrás (ej. la empresa).
    """
    corto_up, largo_up = corto.upper(), largo.upper()
    if not largo_up.startswith(corto_up):
        return False
    return len(largo_up) == len(corto_up) or not largo_up[len(corto_up)].isalnum()


def _extraer_numero_lg(nombre):
    """
    Extrae el número COMPLETO que sigue a "LG" al inicio del texto (ej.
    "LG260977-CAJA MENOR" -> "260977", "LG260986 - 0237 SERV HOSPEDAJE..."
    -> "260986"). Se usa SOLO para agrupar, dentro de un mismo Excel, las
    filas que pertenecen a la MISMA nota/legalización aunque tengan
    nombres de carpeta distintos (ver _agrupar_por_numero_lg) — a
    diferencia de extraer_clave_asesora, que toma solo los últimos 4
    dígitos para BUSCAR el archivo, no para agrupar filas entre sí.
    None si el texto no empieza con "LG" + dígitos.
    """
    m = re.match(r'^\s*LG(\d+)', nombre, re.IGNORECASE)
    return m.group(1) if m else None


def _agrupar_por_numero_lg(filas):
    """
    Agrupa las filas del Excel (modo ASESORA) por el número que sigue a
    "LG" en la columna A (ver _extraer_numero_lg). Devuelve
    (numero_lg_por_fila, grupos): `numero_lg_por_fila` es {índice de fila:
    número LG}; `grupos` es {número LG: {"ds": [índices], "otras":
    [índices]}}, separando las filas cuya columna B empieza por "DS"
    (documentos soporte / DSE) de las demás (L1, L2, L3, L4, etc.).

    Caso real que motivó esto: una legalización de caja menor u hospedaje
    trae UNA fila con la nota contable (ej. "LG260977-CAJA MENOR" ->
    carpeta "L2-00026480") y VARIAS filas con los soportes de cada gasto
    (ej. "LG260977 - 260703 SERV TRACTOR..." -> carpeta "DS2631"), todas
    con el MISMO número LG pero apuntando hoy a carpetas distintas — sin
    esto, la nota y sus soportes terminan repartidos en carpetas
    separadas en vez de juntos.
    """
    grupos = {}
    numero_lg_por_fila = {}
    for i, fila in enumerate(filas):
        nombre_pdf = fila[0]
        carpeta = fila[1] if len(fila) > 1 else None
        if not nombre_pdf or not carpeta:
            continue
        numero_lg = _extraer_numero_lg(str(nombre_pdf).strip())
        if not numero_lg:
            continue
        numero_lg_por_fila[i] = numero_lg
        es_ds = str(carpeta).strip().upper().startswith("DS")
        grupo = grupos.setdefault(numero_lg, {"ds": [], "otras": []})
        (grupo["ds"] if es_ds else grupo["otras"]).append(i)
    return numero_lg_por_fila, grupos


def resolver_carpeta_destino(carpeta_base, carpeta, log=None):
    """
    El valor de la columna 'carpeta origen' del Excel puede venir INCOMPLETO
    respecto al nombre real del PDF/carpeta (ej. Excel trae '102194' pero
    la carpeta y el PDF real se llaman 'P9-00102194'). Si no existe una
    carpeta con el nombre EXACTO que trae el Excel, se busca entre las
    carpetas que ya existen en carpeta_base una cuyo nombre TERMINE con
    ese valor (respetando un separador real, ver _sufijo_en_limite), y se
    usa esa (con su nombre completo) como destino real.

    También puede pasar al revés: el Paso 1 ya creó la carpeta con el
    nombre PURO del archivo (ej. 'FC-16-0700000006'), y ahora se pide una
    carpeta con ese mismo nombre pero MÁS LARGO, con la empresa agregada
    (ej. 'FC-16-0700000006 DISFRUVER JUAN GUILLERMO...') — si se creara
    una carpeta nueva aparte para eso, la causación quedaría duplicada en
    dos carpetas (la vieja del Paso 1, suelta, y la nueva con el soporte).
    En ese caso se RENOMBRA la carpeta que ya existe al nombre completo,
    en vez de crear una segunda.

    Si el valor del Excel calza con MÁS DE UNA carpeta existente (cada vez
    más probable a medida que se acumulan carpetas de corridas anteriores),
    no se adivina cuál es la correcta: se avisa por el log y se crea una
    carpeta nueva, para no mezclar archivos de documentos distintos.
    """
    def _log(msg):
        if log:
            log(msg)

    ruta_exacta = os.path.join(carpeta_base, carpeta)
    if os.path.isdir(ruta_larga(ruta_exacta)):
        return ruta_exacta

    candidatos_reusar = []
    candidatos_renombrar = []
    try:
        for nombre in os.listdir(ruta_larga(carpeta_base)):
            ruta_candidata = os.path.join(carpeta_base, nombre)
            if not os.path.isdir(ruta_larga(ruta_candidata)):
                continue
            if _sufijo_en_limite(nombre, carpeta):
                candidatos_reusar.append((nombre, ruta_candidata))
            elif _prefijo_en_limite(nombre, carpeta):
                candidatos_renombrar.append((nombre, ruta_candidata))
    except Exception as ex:
        _log(f"  ✗ ERROR buscando carpeta relacionada con '{carpeta}': {ex}")
        return ruta_exacta

    total = len(candidatos_reusar) + len(candidatos_renombrar)
    if total > 1:
        nombres = ", ".join(n for n, _ in candidatos_reusar + candidatos_renombrar)
        _log(f"  ⚠ '{carpeta}' coincide con VARIAS carpetas existentes ({nombres}) — "
             f"no se puede saber cuál es la correcta, se crea una carpeta nueva en vez de adivinar")
        return ruta_exacta

    if len(candidatos_reusar) == 1:
        nombre, ruta_candidata = candidatos_reusar[0]
        _log(f"  ↳ relacionando '{carpeta}' con carpeta existente: {nombre}")
        return ruta_candidata

    if len(candidatos_renombrar) == 1:
        nombre, ruta_candidata = candidatos_renombrar[0]
        try:
            os.rename(ruta_larga(ruta_candidata), ruta_larga(ruta_exacta))
            _log(f"  ↳ '{nombre}' ya existía con el nombre corto (del Paso 1) — renombrada a '{carpeta}'")
            return ruta_exacta
        except Exception as ex:
            _log(f"  ✗ ERROR renombrando '{nombre}' a '{carpeta}': {ex}")
            return ruta_exacta

    # No se encontró ninguna carpeta relacionada: se crea tal cual viene del Excel
    return ruta_exacta

def _copiar_lista_archivos(archivos, ruta_destino, nombre_deseado, log):
    """
    Copia cada archivo de `archivos` a `ruta_destino`. Con `nombre_deseado`
    vacío, cada uno conserva su nombre original; si no, se usa ese nombre
    (con la extensión del archivo si no trae una).
    Devuelve (cantidad_copiada, [nombres_con_error]).
    """
    copiados = 0
    errores_local = []
    for archivo_origen in archivos:
        if nombre_deseado:
            ext_original = os.path.splitext(archivo_origen)[1]
            nombre_archivo = nombre_deseado
            # ojo: nombres como "MAPFRE ... S.A.S. 29352025" tienen un
            # punto (el de "S.A.S.") que NO es una extensión real —
            # os.path.splitext lo confunde con una, así que se compara
            # contra las extensiones que el programa realmente conoce en
            # vez de solo mirar si hay un punto
            ext_detectada = os.path.splitext(nombre_archivo)[1].lower()
            if ext_detectada not in EXTENSIONES:
                nombre_archivo += ext_original
        else:
            nombre_archivo = os.path.basename(archivo_origen)
        archivo_dest = os.path.join(ruta_destino, nombre_archivo)
        if os.path.exists(ruta_larga(archivo_dest)):
            log(f"  ⚠  Ya existe, se omite: {nombre_archivo}")
            continue
        try:
            ok = _con_timeout(shutil.copy2, (ruta_larga(archivo_origen), ruta_larga(archivo_dest)),
                              log, f"copiando '{nombre_archivo}'")
            if not ok:
                errores_local.append(nombre_archivo)
                continue
            log(f"  ✓ {nombre_archivo}  →  {os.path.basename(ruta_destino)}/ (copiado)")
            copiados += 1
        except Exception as ex:
            log(f"  ✗ ERROR copiando '{archivo_origen}' → '{archivo_dest}': {ex}")
            errores_local.append(nombre_archivo)
    return copiados, errores_local

def _parse_rango_paginas(texto):
    """
    Regla ASESORA extendida (3ra columna, "N° DE HOJAS"): convierte un
    rango de páginas escrito como al imprimir un PDF (ej. "1,3,5" o "1-4"
    o "1,3-5,8") en una lista de índices 0-based EN ORDEN, para usar con
    fitz. Vacío/None -> None, que significa "todas las páginas" (no se
    recorta nada, se copia el archivo completo).
    """
    if texto is None:
        return None
    texto = str(texto).strip()
    if not texto:
        return None
    paginas = []
    for parte in re.split(r'[,;]', texto):
        parte = parte.strip()
        if not parte:
            continue
        if '-' in parte:
            ini, _, fin = parte.partition('-')
            try:
                ini_n, fin_n = int(ini.strip()), int(fin.strip())
            except ValueError:
                continue
            paso = 1 if ini_n <= fin_n else -1
            paginas.extend(range(ini_n, fin_n + paso, paso))
        else:
            try:
                paginas.append(int(parte))
            except ValueError:
                continue
    return [p - 1 for p in paginas if p >= 1]

def leer_dse_de_pdf(archivo_pdf, paginas_num, log=None):
    """Lee el número DSE de las páginas indicadas del PDF.
    Busca 'Número: DSXXXX' en el texto y retorna el número (ej. 'DS2657').
    Retorna None si no se encuentra o si ocurre algún error."""
    if not FITZ_OK:
        return None
    try:
        doc = fitz.open(ruta_larga(archivo_pdf))
        for pag in paginas_num:
            idx = pag - 1  # fitz usa índice 0
            if 0 <= idx < doc.page_count:
                texto = doc[idx].get_text()
                m = re.search(r'[Nn][uú]mero[:\s]+([A-Za-z]{1,3}\d+)', texto)
                if m:
                    doc.close()
                    return m.group(1).upper()
        doc.close()
    except Exception as ex:
        if log:
            log(f"    ↳ No se pudo leer DSE del PDF: {ex}")
    return None


def _copiar_con_paginas(archivos, ruta_destino, paginas, log):
    """
    Como _copiar_lista_archivos, pero si `paginas` no es None, cada PDF de
    la lista se copia SOLO con esas páginas (en vez del archivo completo) —
    mismo criterio que elegir páginas al imprimir en un lector de PDF. Los
    archivos que no sean PDF (imágenes, etc.) siempre se copian completos,
    porque no tienen páginas que recortar.
    """
    if paginas is None:
        return _copiar_lista_archivos(archivos, ruta_destino, "", log)
    if not FITZ_OK:
        log("  ⚠ No se puede recortar páginas (falta la librería PyMuPDF/fitz) — se copia el archivo completo")
        return _copiar_lista_archivos(archivos, ruta_destino, "", log)

    copiados = 0
    errores_local = []
    for archivo_origen in archivos:
        if os.path.splitext(archivo_origen)[1].lower() != ".pdf":
            c, e = _copiar_lista_archivos([archivo_origen], ruta_destino, "", log)
            copiados += c
            errores_local.extend(e)
            continue

        nombre_archivo = os.path.basename(archivo_origen)
        archivo_dest = os.path.join(ruta_destino, nombre_archivo)
        if os.path.exists(ruta_larga(archivo_dest)):
            log(f"  ⚠  Ya existe, se omite: {nombre_archivo}")
            continue
        doc = None
        try:
            doc = fitz.open(ruta_larga(archivo_origen))
            total_paginas = doc.page_count
            paginas_validas = [p for p in paginas if 0 <= p < total_paginas]
            if not paginas_validas:
                # PDF de 1 página (DSE soporte ya extraído): copiar completo en vez de omitir
                log(f"  ⚠ '{nombre_archivo}': páginas pedidas fuera del rango del PDF "
                    f"({total_paginas} pág.) — se copia el archivo completo")
                doc.close()
                doc = None
                try:
                    shutil.copy2(ruta_larga(archivo_origen), ruta_larga(archivo_dest))
                    log(f"  ✓ {nombre_archivo}  →  {os.path.basename(ruta_destino)}/ (copiado)")
                    copiados += 1
                except Exception as ex:
                    log(f"  ✗ ERROR copiando '{nombre_archivo}': {ex}")
                    errores_local.append(nombre_archivo)
                continue
            if len(paginas_validas) != len(paginas):
                log(f"  ⚠ '{nombre_archivo}': se pidieron páginas fuera de rango, se usan solo las válidas "
                    f"(el PDF tiene {total_paginas} página(s))")
            doc.select(paginas_validas)
            doc.save(ruta_larga(archivo_dest))
            log(f"  ✓ {nombre_archivo}  →  {os.path.basename(ruta_destino)}/ "
                f"(solo página(s) {', '.join(str(p + 1) for p in paginas_validas)})")
            copiados += 1
        except Exception as ex:
            log(f"  ✗ ERROR recortando páginas de '{archivo_origen}': {ex}")
            errores_local.append(nombre_archivo)
        finally:
            if doc is not None:
                doc.close()
    return copiados, errores_local

def _copiar_carpetas_por_tipo(carpetas_resueltas, destinos_por_tipo, log, errores):
    """
    Reparto por tipo de documento, IGUAL para todas las pestañas (ASESORA,
    TAXAC, ORDEN DE COMPRA): cada carpeta ya se armó COMPLETA (causación +
    soportes) en la carpeta base — esto NO decide dónde se arma nada, solo
    copia, DESPUÉS de que ya está completa, cada carpeta entera hacia la
    carpeta configurada para su tipo de documento (si hay alguna
    configurada para ese tipo). Así el reparto por tipo nunca parte la
    causación y el soporte en dos destinos distintos.

    `carpetas_resueltas`: dict {valor_carpeta_o_documento: ruta_ya_armada}.
    El tipo se calcula con tipo_documento() sobre esa clave (lo que está
    antes del guion, ej. 'L2' de 'L2-00025933' o 'P1' de 'P1-00001234').
    """
    if not destinos_por_tipo:
        return
    log("  Copiando carpetas completas (causación + soportes) a las carpetas configuradas por tipo de documento...")
    vistas = set()
    for carpeta_valor, ruta_origen_carpeta in carpetas_resueltas.items():
        if ruta_origen_carpeta in vistas:
            continue
        vistas.add(ruta_origen_carpeta)
        tipo = tipo_documento(carpeta_valor)
        if tipo not in destinos_por_tipo:
            continue
        ruta_destino_tipo = resolver_carpeta_destino(destinos_por_tipo[tipo], carpeta_valor, log)
        try:
            os.makedirs(ruta_larga(ruta_destino_tipo), exist_ok=True)
            nombres = [f for f in os.listdir(ruta_larga(ruta_origen_carpeta))
                       if os.path.isfile(ruta_larga(os.path.join(ruta_origen_carpeta, f)))]
            for nombre_archivo in nombres:
                origen_archivo = os.path.join(ruta_origen_carpeta, nombre_archivo)
                destino_archivo = os.path.join(ruta_destino_tipo, nombre_archivo)
                if not os.path.exists(ruta_larga(destino_archivo)):
                    shutil.copy2(ruta_larga(origen_archivo), ruta_larga(destino_archivo))
            log(f"    ↳ tipo '{tipo}': '{os.path.basename(ruta_origen_carpeta)}' → {ruta_destino_tipo} "
                f"({len(nombres)} archivo(s), causación + soportes juntos)")
        except Exception as ex:
            log(f"    ✗ ERROR copiando '{ruta_origen_carpeta}' al destino del tipo '{tipo}': {ex}")
            errores.append(carpeta_valor)

def paso2_mover_segun_excel(excel, carpetas_origen, carpeta_base, log, modo="ASESORA", destinos_por_tipo=None):
    """
    Dos procesos DISTINTOS según `modo`, no solo una variante de reglas de
    clave:
      - "ASESORA" (proceso original): cada documento (columna A) se busca
        y se copia a una carpeta con SU PROPIO nombre. buscar_pdf ya puede
        devolver varios archivos si comparten la misma clave (ej. la
        causación y un soporte con nombre parecido) — todos van juntos a
        esa carpeta, cada uno con su nombre original. No usa las columnas
        C/D (CUFE) ni separa por tipo de documento.
      - "TAXAC" (proceso nuevo): usa la columna B como nombre real de la
        carpeta (o el de la columna A si viene vacía, máx. 40 caracteres),
        busca el soporte POR SEPARADO con la columna C (CUFE) y lo
        renombra con la D, descomprime .zip si hace falta, y separa por
        tipo de documento si hay carpetas configuradas (`destinos_por_tipo`).

    `destinos_por_tipo`: dict opcional {"RG": "C:\\...", ...} — solo se usa
    en modo TAXAC.
    """
    destinos_por_tipo = destinos_por_tipo or {}
    log("═" * 48)
    log("PASO 2 — Clasificando documentos según el Excel")
    log(f"  Modo: {modo}")
    log("═" * 48)
    if modo == "TAXAC" and destinos_por_tipo:
        log("  Carpetas destino configuradas por tipo de documento:")
        for tipo, carpeta_tipo in destinos_por_tipo.items():
            log(f"    · {tipo} → {carpeta_tipo}")
    if not os.path.exists(excel):
        log(f"✗ No se encontró el Excel: {excel}")
        return 0, []
    log("  Leyendo Excel...")
    wb = openpyxl.load_workbook(excel)
    ws = wb.active
    movidos = 0
    errores = []
    # "carpeta" -> carpeta destino ya resuelta en ESTA corrida. Así, si dos
    # filas comparten carpeta (ej. una viene truncada, '00025933' en vez de
    # 'L2-00025933'), la segunda encuentra la misma carpeta por el valor
    # lógico, no por el nombre físico ya creado/renombrado. (Solo se usa en
    # modo TAXAC.)
    carpetas_resueltas = {}

    def _copiar_archivos_a_carpeta(archivos, ruta_destino, nombre_deseado):
        return _copiar_lista_archivos(archivos, ruta_destino, nombre_deseado, log)

    filas = list(ws.iter_rows(min_row=2, values_only=True))
    log(f"  Filas en Excel: {len(filas)}")
    import re

    if modo != "TAXAC":
        # ── ASESORA: proceso original ──────────────────────────────
        # La relación causación<->soporte se define con DOS filas del
        # Excel que comparten la MISMA columna B ("carpeta origen"): una
        # fila para el documento contable y otra para su soporte (cada una
        # con su propio nombre en la columna A) — ambas resuelven a la
        # misma carpeta destino y terminan juntas ahí. No hay columnas C/D
        # en este modo, pero SÍ separa por tipo de documento si hay
        # carpetas configuradas (`destinos_por_tipo`), igual que TAXAC.
        #
        # REGLA EXTENDIDA (opcional): si el Excel trae una 3ra columna con
        # encabezado (ej. "N° DE HOJAS"), se activan dos cosas extra sin
        # afectar los Excels de solo 2 columnas de siempre:
        #   - La columna B TAMBIÉN se busca como archivo (mismas reglas de
        #     siempre) — si aparece algo, se copia igual a la carpeta,
        #     junto con lo de la columna A. Si no aparece nada, no pasa
        #     nada raro: la carpeta se crea igual con el nombre literal de
        #     B y los archivos de A adentro (como ya funcionaba). Solo se
        #     intenta UNA vez por carpeta ya resuelta, no por cada fila.
        #   - La columna C indica qué páginas del archivo de A hay que
        #     copiar (formato tipo "imprimir en PDF": "1,3,5" o "1-4" o
        #     mezclado); vacía = el archivo completo, como siempre.
        encabezados_fila1 = [c.value for c in ws[1]]
        modo_extendido = len(encabezados_fila1) > 2 and encabezados_fila1[2] not in (None, "")
        if modo_extendido:
            log(f"  ↳ 3ra columna detectada ('{encabezados_fila1[2]}') — regla extendida activa: "
                f"columna B también se busca como archivo, columna C recorta páginas del archivo de A")
        carpetas_con_b_buscado = set()

        # Fusión por número LG (ver _agrupar_por_numero_lg): filas que NO
        # son DS (L1, L2, L3, L4, etc.) pero comparten el mismo número LG
        # con una o más filas DS, se copian DENTRO de cada una de esas
        # carpetas DS en vez de armar su propia carpeta — las carpetas DS
        # nunca se mezclan entre sí, cada una sigue siendo su propio
        # destino. Filas sin número LG, o cuyo LG no coincide con ninguna
        # fila DS, funcionan exactamente igual que siempre.
        numero_lg_por_fila, grupos_lg = _agrupar_por_numero_lg(filas)
        filas_fusionan = set()
        for numero_lg, grupo in grupos_lg.items():
            if grupo["ds"] and grupo["otras"]:
                filas_fusionan.update(grupo["otras"])
                log(f"  ↳ LG{numero_lg}: {len(grupo['otras'])} fila(s) se fusionan dentro de "
                    f"{len(grupo['ds'])} carpeta(s) DS de ese mismo número")

        info_filas = {}  # i -> {"archivos", "consecutivo", "carpeta", "rango_paginas_texto", "ruta_destino"}

        for i, fila in enumerate(filas):
            nombre_pdf = fila[0]
            carpeta    = fila[1] if len(fila) > 1 else None
            rango_paginas_texto = fila[2] if modo_extendido and len(fila) > 2 else None
            if not nombre_pdf or not carpeta:
                continue
            nombre_pdf = str(nombre_pdf).strip().strip('"').strip()
            carpeta = str(carpeta).strip()

            archivos_encontrados = buscar_pdf(nombre_pdf, carpetas_origen, log, modo)
            if re.match(r'^\d{4}-\d{2}-\d{2}', nombre_pdf):
                consecutivo = nombre_pdf
            else:
                consecutivo = nombre_pdf.split()[0]
                if not archivos_encontrados:
                    archivos_encontrados = buscar_pdf(consecutivo, carpetas_origen, log, modo)

            log(f"  [{i+1}/{len(filas)}] Buscando: {nombre_pdf.split()[0]}")
            if not archivos_encontrados:
                log(f"  ⚠  No encontrado: {consecutivo}")
                errores.append(consecutivo)
                continue

            # (los archivos de causación para filas DS se buscan y copian
            # por separado más abajo, en el bloque de copia)

            # Para filas con páginas en modo extendido: leer el número DSE del propio
            # PDF y usarlo como nombre de carpeta (ej. "DS2657" desde el contenido
            # de página 9). Esto identifica automáticamente a qué DSE pertenece el
            # archivo sin depender de que la columna B esté llenada correctamente.
            if modo_extendido and rango_paginas_texto not in (None, ""):
                paginas_lectura = [p + 1 for p in _parse_rango_paginas(rango_paginas_texto)]
                for arch_pdf in archivos_encontrados:
                    if arch_pdf.lower().endswith('.pdf'):
                        dse_leido = leer_dse_de_pdf(arch_pdf, paginas_lectura, log)
                        if dse_leido:
                            log(f"    ↳ DSE identificado en el PDF: {dse_leido}")
                            carpeta = dse_leido
                            break

            info_filas[i] = {
                "archivos": archivos_encontrados, "consecutivo": consecutivo,
                "carpeta": carpeta, "rango_paginas_texto": rango_paginas_texto,
            }

            # (las filas fusionadas también crean su propia carpeta — no hay continue)

            # carpeta según la columna B (o el DSE leído del PDF) — dos filas con
            # la misma carpeta
            # (una para el documento, otra para su soporte) van a parar
            # aquí juntas. SIEMPRE se arma primero en la carpeta base
            # (carpeta_base), igual que el proceso original — el reparto
            # por tipo de documento (si hay carpetas configuradas) se hace
            # DESPUÉS de terminar de armar todo, copiando la carpeta YA
            # COMPLETA (causación + soportes) entera a la carpeta del tipo
            # correspondiente, para no partir la causación y el soporte en
            # dos destinos distintos (ver bloque después de este for).
            if carpeta in carpetas_resueltas:
                carpeta_relacionada = carpeta
            else:
                coincidencias = [clave for clave in carpetas_resueltas
                                  if _sufijo_en_limite(clave, carpeta) or _sufijo_en_limite(carpeta, clave)]
                if len(coincidencias) > 1:
                    log(f"    ⚠ '{carpeta}' coincide con varias carpetas ya resueltas en esta corrida "
                        f"({', '.join(coincidencias)}) — no se puede saber cuál es la correcta, "
                        f"se resuelve como una carpeta nueva")
                    carpeta_relacionada = None
                else:
                    carpeta_relacionada = coincidencias[0] if coincidencias else None
            if carpeta_relacionada:
                ruta_destino = carpetas_resueltas[carpeta_relacionada]
            else:
                ruta_destino = resolver_carpeta_destino(carpeta_base, carpeta, log)
            carpetas_resueltas[carpeta] = ruta_destino

            try:
                os.makedirs(ruta_larga(ruta_destino), exist_ok=True)
            except Exception as ex:
                log(f"  ✗ ERROR creando carpeta destino '{ruta_destino}': {ex}")
                errores.append(consecutivo)
                continue

            info_filas[i]["ruta_destino"] = ruta_destino

            # regla extendida: columna B también se busca como archivo,
            # una sola vez por carpeta ya resuelta (no por cada fila que
            # comparta esa misma carpeta)
            if modo_extendido and ruta_destino not in carpetas_con_b_buscado:
                carpetas_con_b_buscado.add(ruta_destino)
                archivos_de_b = buscar_pdf(carpeta, carpetas_origen, log, modo)
                if archivos_de_b:
                    copiados_b, errores_b = _copiar_archivos_a_carpeta(archivos_de_b, ruta_destino, "")
                    movidos += copiados_b
                    errores.extend(errores_b)
                else:
                    log(f"    ↳ '{carpeta}' no coincide con ningún archivo — se usa solo como nombre de carpeta")

            # Copia principal: el archivo de columna A.
            # - Filas DS con páginas: el DSE soporte se copia COMPLETO; la extracción
            #   de páginas se aplica abajo sobre la causación (el documento de más páginas).
            # - Resto de filas con páginas: extracción normal sobre col A (comportamiento original).
            es_ds_con_paginas = (modo_extendido
                                 and rango_paginas_texto not in (None, "")
                                 and str(carpeta).strip().upper().startswith("DS"))
            if modo_extendido and rango_paginas_texto not in (None, "") and not es_ds_con_paginas:
                copiados, errores_fila = _copiar_con_paginas(
                    archivos_encontrados, ruta_destino, _parse_rango_paginas(rango_paginas_texto), log)
            else:
                copiados, errores_fila = _copiar_archivos_a_carpeta(archivos_encontrados, ruta_destino, "")
            movidos += copiados
            errores.extend(errores_fila)

            # Filas DS con páginas: buscar causación y copiarla RECORTANDO las páginas
            # indicadas en la columna C. Si hay varios candidatos, se usa el de MÁS PÁGINAS
            # (sin contar el DSE soporte). Para archivos M (ej. M119226): la clave "1192"
            # también coincide con otros DSE soportes del mismo número — se excluyen.
            if es_ds_con_paginas:
                archivos_causacion = buscar_pdf(consecutivo, carpetas_origen, log, modo)
                if archivos_causacion:
                    nombres_ya_dse = {os.path.basename(a).lower() for a in archivos_encontrados}
                    consecutivo_lower = consecutivo.lower()
                    es_m_tipo = bool(re.match(r'm\d{4,}', consecutivo_lower))
                    causacion_nueva = [
                        a for a in archivos_causacion
                        if os.path.basename(a).lower() not in nombres_ya_dse
                        and (not es_m_tipo
                             or not os.path.basename(a).lower().startswith(consecutivo_lower))
                    ]
                    if causacion_nueva:
                        if len(causacion_nueva) > 1:
                            def _num_paginas(p):
                                if FITZ_OK:
                                    try:
                                        d = fitz.open(ruta_larga(p))
                                        n = d.page_count
                                        d.close()
                                        return n
                                    except Exception:
                                        pass
                                try:
                                    return os.path.getsize(ruta_larga(p))
                                except Exception:
                                    return 0
                            causacion_nueva = [max(causacion_nueva, key=_num_paginas)]
                            log(f"    ↳ varios documentos con nombre parecido — se usa el de más páginas: {os.path.basename(causacion_nueva[0])}")
                        c2, ef2 = _copiar_con_paginas(
                            causacion_nueva, ruta_destino, _parse_rango_paginas(rango_paginas_texto), log)
                        movidos += c2
                        errores.extend(ef2)

        # Filas fusionadas: para cuando ya se llegue aquí, TODAS las
        # carpetas DS (procesadas arriba, nunca entran a filas_fusionan)
        # ya están creadas — ahora sí se puede copiar cada fila dentro de
        # las carpetas DS de su mismo número LG.
        for i in sorted(filas_fusionan):
            if i not in info_filas:
                continue
            datos = info_filas[i]
            numero_lg = numero_lg_por_fila[i]
            destinos_ds = [info_filas[j]["ruta_destino"] for j in grupos_lg[numero_lg]["ds"]
                           if j in info_filas and "ruta_destino" in info_filas[j]]

            if not destinos_ds:
                # ninguna carpeta DS del grupo llegó a tener destino válido
                # (ej. ninguna encontró archivo) -> se cae al comportamiento
                # normal, arma su propia carpeta con el nombre de columna B
                carpeta = datos["carpeta"]
                ruta_destino = carpetas_resueltas.get(carpeta) or resolver_carpeta_destino(carpeta_base, carpeta, log)
                carpetas_resueltas[carpeta] = ruta_destino
                try:
                    os.makedirs(ruta_larga(ruta_destino), exist_ok=True)
                except Exception as ex:
                    log(f"  ✗ ERROR creando carpeta destino '{ruta_destino}': {ex}")
                    errores.append(datos["consecutivo"])
                    continue
                destinos_ds = [ruta_destino]
                log(f"    ⚠ LG{numero_lg}: ninguna carpeta DS de este grupo tiene destino válido, "
                    f"'{datos['consecutivo']}' usa su propia carpeta '{carpeta}'")

            for ruta_ds in destinos_ds:
                if modo_extendido and datos["rango_paginas_texto"] not in (None, ""):
                    copiados, errores_fila = _copiar_con_paginas(
                        datos["archivos"], ruta_ds, _parse_rango_paginas(datos["rango_paginas_texto"]), log)
                else:
                    copiados, errores_fila = _copiar_archivos_a_carpeta(datos["archivos"], ruta_ds, "")
                movidos += copiados
                errores.extend(errores_fila)
            log(f"    ↳ '{datos['consecutivo']}' (LG{numero_lg}) fusionado dentro de "
                f"{len(destinos_ds)} carpeta(s): {', '.join(os.path.basename(r) for r in destinos_ds)}")

        _copiar_carpetas_por_tipo(carpetas_resueltas, destinos_por_tipo, log, errores)

    else:
        # ── TAXAC: proceso nuevo (columna B/carpeta directa, CUFE, tipos) ──
        for i, fila in enumerate(filas):
            nombre_pdf = fila[0]
            carpeta    = fila[1]
            if not nombre_pdf:
                continue
            nombre_pdf = str(nombre_pdf).strip().strip('"').strip()
            # "carpeta" (columna B, "NOMBRE DE LA CARPETA (CONSECUTIVO)")
            # hace doble función: sigue siendo la clave para el tipo/
            # relación de carpetas, y es directamente el nombre real que
            # va a tener la carpeta — nunca pasa de 40 caracteres, lo que
            # sobre se corta. Si viene VACÍA, se usa el propio nombre del
            # documento (columna A) como nombre de carpeta, en vez de
            # saltarse la fila.
            carpeta = str(carpeta).strip() if carpeta else nombre_pdf
            if len(carpeta) > 40:
                carpeta = carpeta[:40].strip()
            # columnas opcionales C y D: CUFE (clave para buscar, por
            # separado, el archivo del soporte de este mismo documento) y
            # el nombre con el que debe quedar ese soporte al copiarse
            cufe = str(fila[2]).strip() if len(fila) > 2 and fila[2] else ""
            nombre_cufe_deseado = str(fila[3]).strip() if len(fila) > 3 and fila[3] else ""

            # 1. Buscar por nombre exacto del archivo
            archivos_encontrados = buscar_pdf(nombre_pdf, carpetas_origen, log, modo)

            # 2. Si no encontró, extraer consecutivo y buscar por clave
            if re.match(r'^\d{4}-\d{2}-\d{2}', nombre_pdf):
                consecutivo = nombre_pdf
            else:
                consecutivo = nombre_pdf.split()[0]
                if not archivos_encontrados:
                    archivos_encontrados = buscar_pdf(consecutivo, carpetas_origen, log, modo)

            log(f"  [{i+1}/{len(filas)}] Buscando: {nombre_pdf.split()[0]}")
            if not archivos_encontrados:
                log(f"  ⚠  No encontrado: {consecutivo}")
                errores.append(consecutivo)
                continue
            # SIEMPRE se arma primero en la carpeta base (carpeta_base) —
            # igual que en ASESORA y ORDEN DE COMPRA. El reparto por tipo
            # de documento (si hay carpetas configuradas) se hace DESPUÉS
            # de terminar de armar todo, copiando la carpeta YA COMPLETA
            # entera a la carpeta del tipo correspondiente (ver
            # _copiar_carpetas_por_tipo al final de este bloque).
            if carpeta in carpetas_resueltas:
                carpeta_relacionada = carpeta
            else:
                coincidencias = [clave for clave in carpetas_resueltas
                                  if _sufijo_en_limite(clave, carpeta) or _sufijo_en_limite(carpeta, clave)]
                if len(coincidencias) > 1:
                    log(f"    ⚠ '{carpeta}' coincide con varias carpetas ya resueltas en esta corrida "
                        f"({', '.join(coincidencias)}) — no se puede saber cuál es la correcta, "
                        f"se resuelve como una carpeta nueva")
                    carpeta_relacionada = None
                else:
                    carpeta_relacionada = coincidencias[0] if coincidencias else None
            if carpeta_relacionada:
                ruta_destino = carpetas_resueltas[carpeta_relacionada]
                log(f"    ↳ carpeta origen '{carpeta}' → ya resuelta en esta corrida (relacionada con "
                    f"'{carpeta_relacionada}'): {ruta_destino}")
            else:
                ruta_destino = resolver_carpeta_destino(carpeta_base, carpeta, log)

            carpetas_resueltas[carpeta] = ruta_destino
            try:
                os.makedirs(ruta_larga(ruta_destino), exist_ok=True)
            except Exception as ex:
                log(f"  ✗ ERROR creando carpeta destino '{ruta_destino}': {ex}")
                errores.append(consecutivo)
                continue

            # el documento principal SIEMPRE conserva su nombre original —
            # la carpeta destino no cambia el nombre de la causación, solo
            # dónde queda guardada
            copiados_doc, errores_doc = _copiar_archivos_a_carpeta(archivos_encontrados, ruta_destino, "")
            movidos += copiados_doc
            errores.extend(errores_doc)

            # CUFE (columna C, opcional): busca por separado el soporte de
            # este mismo documento y lo copia a la MISMA carpeta, renombrado
            # al valor de la columna D si se dio uno
            if cufe:
                archivos_cufe = buscar_pdf(cufe, carpetas_origen, log, modo)
                if not archivos_cufe:
                    log(f"  ⚠  CUFE no encontrado: {cufe}")
                    errores.append(cufe)
                else:
                    copiados_cufe, errores_cufe = _copiar_archivos_a_carpeta(archivos_cufe, ruta_destino, nombre_cufe_deseado)
                    movidos += copiados_cufe
                    errores.extend(errores_cufe)

        _copiar_carpetas_por_tipo(carpetas_resueltas, destinos_por_tipo, log, errores)

    log(f"✓ Clasificados: {movidos}   ⚠  Errores: {len(errores)}")
    log(f"✓ Paso 2 completo.\n")
    return movidos, errores

def _valor_columna(fila, letra):
    """Valor de la columna `letra` (ej. 'E', 'AA') de una fila de
    ws.iter_rows(values_only=True), o "" si esa fila no llega hasta ahí.
    Si la celda es puramente numérica (ej. una referencia como '526514'),
    Excel/openpyxl la puede leer como número (526514.0) en vez de texto —
    sin esto, compararla contra el nombre real de la carpeta ('526514')
    nunca coincidiría por el '.0' de más. Se normaliza a texto entero."""
    idx = openpyxl.utils.column_index_from_string(letra) - 1
    if idx >= len(fila) or fila[idx] is None:
        return ""
    valor = fila[idx]
    if isinstance(valor, float) and valor.is_integer():
        return str(int(valor))
    return str(valor).strip()

def _buscar_carpeta_proveedor_referencia(carpeta_madre, proveedor, referencia, log=None):
    """
    Para el modo ORDEN DE COMPRA: idealmente, dentro de `carpeta_madre` se
    busca una subcarpeta con el nombre EXACTO de `proveedor` (en cualquier
    nivel), y dentro de esa (normalmente separada por meses) se navega
    recursivamente hasta encontrar una subcarpeta con el nombre EXACTO de
    `referencia`. Pero la carpeta madre real que entrega el usuario no
    siempre tiene ese nivel de empresa (a veces ya viene acotada a una
    empresa/categoría, con las carpetas de referencia sueltas ahí mismo) —
    así que si no se encuentra la empresa, o se encuentra pero la
    referencia no aparece adentro, como respaldo se busca la referencia
    EXACTA en TODA la carpeta madre, sin depender de haber encontrado antes
    la empresa. Devuelve la ruta encontrada, o None si tampoco aparece así.
    """
    def _log(msg):
        if log:
            log(msg)
    if not carpeta_madre or not os.path.isdir(ruta_larga(carpeta_madre)):
        _log(f"    ✗ La carpeta madre de proveedores no existe o no es accesible: {carpeta_madre}")
        return None

    referencia_norm = referencia.strip().upper()
    proveedor_norm = proveedor.strip().upper()

    def _buscar_referencia_en(carpeta_raiz):
        try:
            for root, dirs, _files in os.walk(ruta_larga(carpeta_raiz)):
                for d in dirs:
                    if d.strip().upper() == referencia_norm:
                        return os.path.join(root, d)
        except Exception as ex:
            _log(f"    ✗ ERROR navegando '{carpeta_raiz}' buscando '{referencia}': {ex}")
        return None

    carpeta_proveedor = None
    try:
        for root, dirs, _files in os.walk(ruta_larga(carpeta_madre)):
            for d in dirs:
                if d.strip().upper() == proveedor_norm:
                    carpeta_proveedor = os.path.join(root, d)
                    break
            if carpeta_proveedor:
                break
    except Exception as ex:
        _log(f"    ✗ ERROR buscando la carpeta del proveedor '{proveedor}': {ex}")
        carpeta_proveedor = None

    if carpeta_proveedor:
        encontrada = _buscar_referencia_en(carpeta_proveedor)
        if encontrada:
            return encontrada
        _log(f"    ↳ se encontró la carpeta del proveedor '{proveedor}', pero no una subcarpeta "
             f"llamada '{referencia}' adentro — se busca '{referencia}' en toda la carpeta madre como respaldo")
    else:
        _log(f"    ↳ no se encontró la carpeta del proveedor '{proveedor}' en '{carpeta_madre}' "
             f"— se busca '{referencia}' en toda la carpeta madre como respaldo")

    encontrada = _buscar_referencia_en(carpeta_madre)
    if encontrada:
        return encontrada

    _log(f"    ↳ tampoco se encontró ninguna carpeta llamada '{referencia}' en toda la carpeta madre")
    return None

def paso2_orden_de_compra(excel, carpetas_origen, carpeta_base, carpeta_madre, log, modo="ASESORA", destinos_por_tipo=None):
    """
    Modo "ORDEN DE COMPRA". El Excel de entrada es el archivo FUENTE (trae
    muchas más columnas que solo A/B) — por cada fila arma internamente:
      - documento = columna E (tipo, ej. 'P1') + '-' + columna F
        (consecutivo, ej. '00001234') -> 'P1-00001234'. Se busca en
        `carpetas_origen` igual que en los otros modos (buscar_pdf).
      - referencia = columna AA (documento fuente, ej. 'ADS23251') y
        proveedor = columna P (ej. 'ASOARCA').
    El soporte NO se busca por nombre: se NAVEGA por carpetas dentro de
    `carpeta_madre` — primero la carpeta exacta del proveedor, y dentro de
    esa (separada por meses) se navega hasta la carpeta exacta de la
    referencia (ver _buscar_carpeta_proveedor_referencia). Se traen TODOS
    los PDF/Excel que haya adentro de esa carpeta, sin importar su nombre.
    Todo (el documento + esos archivos) se copia junto a una carpeta con
    el nombre del documento, SIEMPRE dentro de `carpeta_base` primero —
    igual que en ASESORA y TAXAC, el reparto por tipo de documento (si hay
    carpetas configuradas en `destinos_por_tipo`) se hace DESPUÉS, copiando
    cada carpeta ya completa a la carpeta de su tipo (columna E).
    """
    destinos_por_tipo = destinos_por_tipo or {}
    log("═" * 48)
    log("PASO 2 — Clasificando documentos (ORDEN DE COMPRA)")
    log("═" * 48)
    if not os.path.exists(excel):
        log(f"✗ No se encontró el Excel: {excel}")
        return 0, []
    if not carpeta_madre or not os.path.isdir(ruta_larga(carpeta_madre)):
        log(f"✗ La carpeta madre de proveedores no existe o no es accesible: {carpeta_madre}")
        return 0, []
    log("  Leyendo Excel...")
    wb = openpyxl.load_workbook(excel)
    ws = wb.active
    movidos = 0
    errores = []
    ext_soporte = {".pdf", ".xlsx", ".xls"}

    filas = list(ws.iter_rows(min_row=2, values_only=True))
    log(f"  Filas en Excel: {len(filas)}")

    carpetas_resueltas = {}
    documentos_procesados = set()
    for i, fila in enumerate(filas):
        tipo        = _valor_columna(fila, "E")
        consecutivo = _valor_columna(fila, "F")
        doc_fuente  = _valor_columna(fila, "AA")
        proveedor   = _valor_columna(fila, "P")
        if not tipo or not consecutivo:
            continue
        documento = f"{tipo}-{consecutivo}"

        # si la misma clave (tipo+consecutivo) aparece varias veces en el
        # Excel, se procesa solo la primera vez y se omiten las repetidas
        clave = documento.upper()
        if clave in documentos_procesados:
            log(f"  [{i+1}/{len(filas)}] Omitida (clave duplicada): {documento}")
            continue
        documentos_procesados.add(clave)

        log(f"  [{i+1}/{len(filas)}] Buscando: {documento}")
        archivos_doc = buscar_pdf(documento, carpetas_origen, log, modo)
        if not archivos_doc:
            log(f"  ⚠  No encontrado: {documento}")
            errores.append(documento)
            continue

        ruta_destino = resolver_carpeta_destino(carpeta_base, documento, log)
        carpetas_resueltas[documento] = ruta_destino
        try:
            os.makedirs(ruta_larga(ruta_destino), exist_ok=True)
        except Exception as ex:
            log(f"  ✗ ERROR creando carpeta destino '{ruta_destino}': {ex}")
            errores.append(documento)
            continue

        copiados, errores_doc = _copiar_lista_archivos(archivos_doc, ruta_destino, "", log)
        movidos += copiados
        errores.extend(errores_doc)

        if not doc_fuente or not proveedor:
            log(f"  ⚠  Fila sin proveedor y/o documento fuente (columna P='{proveedor}', "
                f"columna AA='{doc_fuente}') — no se busca soporte para {documento}")
            continue

        carpeta_encontrada = _buscar_carpeta_proveedor_referencia(carpeta_madre, proveedor, doc_fuente, log)
        if not carpeta_encontrada:
            log(f"  ⚠  No se encontró la carpeta de soporte para '{doc_fuente}-{proveedor}'")
            errores.append(f"{doc_fuente}-{proveedor}")
            continue

        try:
            archivos_soporte = [
                os.path.join(carpeta_encontrada, f)
                for f in os.listdir(ruta_larga(carpeta_encontrada))
                if os.path.splitext(f)[1].lower() in ext_soporte
                and os.path.isfile(ruta_larga(os.path.join(carpeta_encontrada, f)))
            ]
        except Exception as ex:
            log(f"  ✗ ERROR listando la carpeta de soporte '{carpeta_encontrada}': {ex}")
            continue

        if not archivos_soporte:
            log(f"  ⚠  La carpeta de soporte '{os.path.basename(carpeta_encontrada)}' no tiene PDF/Excel adentro")
            continue

        copiados_sop, errores_sop = _copiar_lista_archivos(archivos_soporte, ruta_destino, "", log)
        movidos += copiados_sop
        errores.extend(errores_sop)

    _copiar_carpetas_por_tipo(carpetas_resueltas, destinos_por_tipo, log, errores)

    log(f"✓ Clasificados: {movidos}   ⚠  Errores: {len(errores)}")
    log(f"✓ Paso 2 completo.\n")
    return movidos, errores

TIPOS_AUDITORIA_TRES_ARCHIVOS = {"P1", "DSE", "P11"}


# ══════════════════════════════════════════════════════════
#  MODO "INVENTARIO" — proceso aparte, en dos fases:
#
#   Fase 1: separa un PDF grande (varias facturas de causación seguidas)
#           en un PDF individual por documento — uno por carpeta, nombrado
#           igual que la llave del documento (ej. "CC-0000004815.pdf"
#           dentro de una carpeta "CC-0000004815").
#
#   Fase 2: por cada documento, arma una llave distinta (número de serie
#           de la factura + NIT del proveedor, ej. "1111-901295795") y la
#           busca dentro de un banco de CUFE (facturas electrónicas DIAN,
#           entregadas comprimidas en .zip); si encuentra el PDF que hace
#           match, lo copia dentro de la misma carpeta del documento
#           RENOMBRADO como "<RAZÓN SOCIAL> - <NÚMERO DE FACTURA>" (ambos
#           datos salen del propio PDF del CUFE, sección "Datos del
#           Emisor / Vendedor").
# ══════════════════════════════════════════════════════════

# Fase 1 — llave del documento: "No: CC - 0000004815" -> "CC-0000004815"
_PATRON_LLAVE_CAUSACION = re.compile(r"No\.?:?\s*([A-Za-z]{1,4})\s*-\s*(\d{4,})")
# Fase 1/2 — NIT del proveedor, tal como aparece en el PDF de causación. El
# sistema contable de origen lo etiqueta "Tercero" (no "Proveedor") en el
# encabezado del documento (ej. "Tercero     : 900902715") — se acepta
# cualquiera de las dos etiquetas por si el formato cambia entre plantillas.
_PATRON_NIT_PROVEEDOR = re.compile(r"(?:Proveedor|Tercero)\s*:\s*(\d+)")
# Fase 1/2 — número de serie de la factura dentro del detalle contable: una
# fila trae "<CÓDIGO DE 2-4 LETRAS> <NÚMERO> <FECHA AAAA/MM/DD>" (ej.
# "FA 1111 2026/08/18"); el código (FA en el ejemplo) es solo una guía de
# dónde suele aparecer, NO se exige literalmente — cualquier código de
# letras seguido de número y esa fecha cuenta.
_PATRON_SERIE_CAUSACION = re.compile(r"\b[A-Za-z]{2,4}\s+(\d{1,8})\s+\d{4}/\d{2}/\d{2}\b")
# Fase 1/2 — serie ALTERNA: algunas líneas del detalle no traen "FA", sino
# "E :15380 ASEO Y LIMPIEZA" (código de la línea contable, sin fecha al
# lado). En ciertos casos (ej. reversiones de una entrada de mercancía) el
# número que de verdad cruza con el CUFE es este, no el de "FA" — se arma
# como respaldo y solo se usa en la Fase 2 si la llave de "FA" no cruzó con
# ningún CUFE (ver paso_inventario_buscar_cufes).
_PATRON_SERIE_E_CAUSACION = re.compile(r"\bE\s*:\s*(\d{1,8})\b")
# Fase 2 — del lado del CUFE: "Número de Factura: FESM-173" -> el número
# de serie es lo que va DESPUÉS del guion ("173"); "Nit del Emisor: NNNN".
# El PDF real a veces trae un espacio extra entre el guion y el número
# (ej. "104- 1189472"), por eso el \s* después del guion.
_PATRON_NUMERO_FACTURA_CUFE = re.compile(r"N[uú]mero de Factura\s*:\s*[A-Za-z0-9]*-\s*(\d+)")
_PATRON_NIT_EMISOR_CUFE = re.compile(r"Nit del Emisor\s*:\s*(\d+)")
# Fase 2 — para el RENOMBRE del CUFE copiado (no para el cruce/matching,
# que sigue usando los dos patrones de arriba): número de factura COMPLETO
# tal como se ve ("FESM-173", con prefijo) y razón social del emisor. Ojo:
# el PDF también trae "Nombre o Razón Social" pero es del ADQUIRIENTE
# (comprador) — por eso se busca solo en la parte del texto ANTES de
# "Datos del Adquiriente", para no agarrar esa por error.
_PATRON_NUMERO_FACTURA_COMPLETO_CUFE = re.compile(r"N[uú]mero de Factura\s*:\s*([A-Za-z0-9]*-\s*\d+)")
_PATRON_RAZON_SOCIAL_EMISOR_CUFE = re.compile(r"Raz[oó]n Social\s*:\s*(.+)")


def _sanitizar_nombre_archivo(texto, respaldo="documento"):
    """Deja `texto` usable como nombre de archivo de Windows: quita
    caracteres prohibidos (\\ / : * ? " < > |), colapsa espacios y recorta
    a un largo razonable. Si queda vacío, usa `respaldo`."""
    limpio = re.sub(r'[\\/:*?"<>|]', " ", texto).strip()
    limpio = re.sub(r"\s+", " ", limpio)
    limpio = limpio[:120].strip()
    return limpio or respaldo


def _nombre_archivo_disponible(carpeta, nombre_base, ext=".pdf"):
    """Si ya existe un archivo con ese nombre en `carpeta` (de una corrida
    anterior de INVENTARIO), no lo sobrescribe: le agrega ' (2)', ' (3)'...
    hasta encontrar un nombre libre."""
    candidato = f"{nombre_base}{ext}"
    if not os.path.exists(ruta_larga(os.path.join(carpeta, candidato))):
        return candidato
    n = 2
    while True:
        candidato = f"{nombre_base} ({n}){ext}"
        if not os.path.exists(ruta_larga(os.path.join(carpeta, candidato))):
            return candidato
        n += 1


def paso_inventario_dividir_pdf(pdf_grande, carpeta_destino, log):
    """
    FASE 1. Recibe UN solo PDF grande que trae varias facturas de
    causación seguidas, y lo separa en un PDF individual por cada
    documento:
      - la LLAVE (nombre de la carpeta Y del PDF individual, ej.
        "CC-0000004815") sale de "No: <PREFIJO> - <NÚMERO>" en el
        encabezado de la primera página del documento.
      - un documento puede ocupar más de una página: toda página que NO
        traiga su propio "No: ..." se considera continuación del anterior.
      - de paso, de esa misma primera página, se intenta armar la llave
        que se va a usar en la Fase 2 para buscar el CUFE correspondiente
        (NIT del proveedor + número de serie de la factura).
    Cada PDF individual se guarda dentro de una carpeta con el nombre de
    su llave, DENTRO de `carpeta_destino`. Si esa carpeta ya existe de una
    corrida anterior no se toca nada de lo que tenga adentro; si el nombre
    del PDF coincide con uno que ya existe, se le agrega un sufijo
    " (2)", " (3)"... para no sobrescribir.

    Devuelve una lista de dicts, uno por documento encontrado:
      {"llave_causacion", "carpeta", "nit_proveedor", "serie", "llave_cufe"}
    ("llave_cufe" es None si no se pudo armar por faltar NIT y/o serie).
    """
    log("═" * 48)
    log("INVENTARIO — Fase 1: separando el PDF grande por causación")
    log("═" * 48)
    documentos = []
    if not FITZ_OK:
        log("✗ Falta instalar PyMuPDF para leer el PDF: pip install pymupdf")
        return documentos
    if not pdf_grande or not os.path.exists(ruta_larga(pdf_grande)):
        log(f"✗ No se encontró el PDF: {pdf_grande}")
        return documentos
    if not carpeta_destino or not os.path.isdir(ruta_larga(carpeta_destino)):
        log(f"✗ La carpeta destino no existe o no es accesible: {carpeta_destino}")
        return documentos

    try:
        doc_grande = fitz.open(ruta_larga(pdf_grande))
    except Exception as ex:
        log(f"✗ ERROR abriendo el PDF: {ex}")
        return documentos

    log(f"  Páginas en el PDF: {len(doc_grande)}")

    # Agrupa páginas consecutivas por documento: cada página con su propio
    # "No: PREFIJO-NÚMERO" abre un grupo nuevo; las que no traen ese
    # encabezado se suman al grupo abierto más reciente.
    grupos = []
    grupo_actual = None
    paginas_sin_llave = 0
    for i in range(len(doc_grande)):
        texto = doc_grande[i].get_text()
        m_llave = _PATRON_LLAVE_CAUSACION.search(texto)
        if m_llave:
            if grupo_actual:
                grupos.append(grupo_actual)
            llave = f"{m_llave.group(1).strip().upper()}-{m_llave.group(2).strip()}"
            grupo_actual = {"llave": llave, "pagina_ini": i, "pagina_fin": i, "texto_ini": texto}
        elif grupo_actual:
            grupo_actual["pagina_fin"] = i
        else:
            paginas_sin_llave += 1
    if grupo_actual:
        grupos.append(grupo_actual)

    log(f"  Documentos detectados: {len(grupos)}")
    if paginas_sin_llave:
        log(f"  ⚠  {paginas_sin_llave} página(s) al inicio del PDF sin un 'No: PREFIJO-NÚMERO' "
            f"reconocible (antes de cualquier documento) — se omiten")

    for idx, g in enumerate(grupos, start=1):
        llave = g["llave"]
        rango = (f"pág. {g['pagina_ini']+1}" if g["pagina_ini"] == g["pagina_fin"]
                  else f"págs. {g['pagina_ini']+1}-{g['pagina_fin']+1}")

        m_nit = _PATRON_NIT_PROVEEDOR.search(g["texto_ini"])
        nit = m_nit.group(1).strip() if m_nit else None
        m_serie = _PATRON_SERIE_CAUSACION.search(g["texto_ini"])
        serie = m_serie.group(1).strip() if m_serie else None
        llave_cufe = f"{serie}-{nit}" if serie and nit else None

        # llave alterna armada con el número de la línea "E :" en vez del
        # de "FA" — solo se usa en la Fase 2 si la de "FA" no cruza con
        # ningún CUFE (ver _PATRON_SERIE_E_CAUSACION)
        m_serie_e = _PATRON_SERIE_E_CAUSACION.search(g["texto_ini"])
        serie_e = m_serie_e.group(1).strip() if m_serie_e else None
        llave_cufe_alterna = (f"{serie_e}-{nit}" if serie_e and nit and serie_e != serie else None)

        extra_log = f"  (alterna por 'E': {llave_cufe_alterna})" if llave_cufe_alterna else ""
        log(f"  [{idx}/{len(grupos)}] {llave}  ({rango})  →  llave CUFE: {llave_cufe or '(no se pudo armar)'}{extra_log}")

        carpeta_doc = os.path.join(carpeta_destino, llave)
        try:
            os.makedirs(ruta_larga(carpeta_doc), exist_ok=True)
        except Exception as ex:
            log(f"    ✗ ERROR creando carpeta '{llave}': {ex}")
            continue

        nombre_pdf = _nombre_archivo_disponible(carpeta_doc, _sanitizar_nombre_archivo(llave))
        ruta_pdf = os.path.join(carpeta_doc, nombre_pdf)
        try:
            nuevo = fitz.open()
            nuevo.insert_pdf(doc_grande, from_page=g["pagina_ini"], to_page=g["pagina_fin"])
            nuevo.save(ruta_larga(ruta_pdf))
            nuevo.close()
        except Exception as ex:
            log(f"    ✗ ERROR guardando '{nombre_pdf}': {ex}")
            continue

        documentos.append({
            "llave_causacion": llave, "carpeta": carpeta_doc,
            "nit_proveedor": nit, "serie": serie, "llave_cufe": llave_cufe,
            "llave_cufe_alterna": llave_cufe_alterna,
        })

    doc_grande.close()
    log(f"✓ PDFs individuales generados: {len(documentos)}")
    log(f"✓ Fase 1 completa.\n")
    return documentos


def _indexar_pdf_cufe(ruta_pdf, indice, log):
    """
    Lee un PDF de CUFE y, si trae "Número de Factura" y "Nit del Emisor"
    reconocibles, lo agrega a `indice` (in-place) con su llave de cruce.
    """
    nombre_archivo = os.path.basename(ruta_pdf)
    try:
        doc_cufe = fitz.open(ruta_larga(ruta_pdf))
        texto = doc_cufe[0].get_text()
        doc_cufe.close()
    except Exception as ex:
        log(f"    ✗ ERROR leyendo '{nombre_archivo}': {ex}")
        return
    m_num = _PATRON_NUMERO_FACTURA_CUFE.search(texto)
    m_nit = _PATRON_NIT_EMISOR_CUFE.search(texto)
    if not (m_num and m_nit):
        return
    llave = f"{m_num.group(1).strip()}-{m_nit.group(1).strip()}"

    # datos para el renombre (best-effort: si no salen, se cae de vuelta al
    # nombre original del PDF del CUFE)
    m_num_completo = _PATRON_NUMERO_FACTURA_COMPLETO_CUFE.search(texto)
    # la razón social del EMISOR sale antes de "Datos del Adquiriente" —
    # esa sección trae su propia "Nombre o Razón Social" (del comprador,
    # no nos sirve)
    m_razon = _PATRON_RAZON_SOCIAL_EMISOR_CUFE.search(texto.split("Datos del Adquiriente")[0])

    indice[llave] = {
        "ruta": ruta_pdf,
        "razon_social": m_razon.group(1).strip() if m_razon else None,
        "numero_factura": m_num_completo.group(1).replace(" ", "").strip() if m_num_completo else None,
    }


def _indexar_cufes(carpeta_zips, carpeta_temporal, log):
    """
    FASE 2 (parte 1). Arma un índice {llave: info} con todos los PDF de
    CUFE que haya en `carpeta_zips`, tanto los que vienen SUELTOS ahí
    directamente como los que vienen dentro de un .zip (se descomprimen
    primero en `carpeta_temporal`) — el banco de CUFE que entrega la DIAN
    suele traer una mezcla de ambos, no todo empaquetado en .zip. De cada
    PDF se lee su "Número de Factura" (el número después del guion) y su
    "Nit del Emisor" para armar la llave de cruce, y de paso también el
    número de factura COMPLETO y la razón social del emisor (para
    renombrar el archivo cuando se copie, en `paso_inventario_buscar_cufes`).
    Cada `info` es {"ruta", "razon_social", "numero_factura"} (estos dos
    últimos quedan en None si no se pudieron leer del PDF).
    """
    indice = {}
    if not carpeta_zips or not os.path.isdir(ruta_larga(carpeta_zips)):
        log(f"✗ La carpeta de CUFE (.zip) no existe o no es accesible: {carpeta_zips}")
        return indice

    archivos = os.listdir(ruta_larga(carpeta_zips))
    pdfs_sueltos = [f for f in archivos if f.lower().endswith(".pdf")]
    zips = [f for f in archivos if f.lower().endswith(".zip")]
    log(f"  PDF sueltos encontrados: {len(pdfs_sueltos)}  |  Archivos .zip encontrados: {len(zips)}")

    for nombre_pdf in pdfs_sueltos:
        _indexar_pdf_cufe(os.path.join(carpeta_zips, nombre_pdf), indice, log)

    for nombre_zip in zips:
        ruta_zip = os.path.join(carpeta_zips, nombre_zip)
        destino_extraccion = os.path.join(carpeta_temporal, _sanitizar_nombre_archivo(os.path.splitext(nombre_zip)[0], "zip"))
        try:
            with zipfile.ZipFile(ruta_larga(ruta_zip)) as z:
                z.extractall(ruta_larga(destino_extraccion))
        except Exception as ex:
            log(f"  ✗ ERROR descomprimiendo '{nombre_zip}': {ex}")
            continue

        for root, _dirs, files in os.walk(ruta_larga(destino_extraccion)):
            for nombre_archivo in files:
                if not nombre_archivo.lower().endswith(".pdf"):
                    continue
                _indexar_pdf_cufe(os.path.join(root, nombre_archivo), indice, log)

    log(f"  PDF de CUFE indexados (con llave reconocible): {len(indice)}")
    return indice


def paso_inventario_buscar_cufes(documentos, carpeta_zips_cufe, log):
    """
    FASE 2 (parte 2). Por cada documento de la Fase 1 (con su "llave_cufe"
    ya armada), busca en el banco de CUFE (.zip descomprimidos en una
    carpeta temporal, borrada al final) el PDF que corresponde y, si lo
    encuentra, lo copia dentro de la carpeta de ese documento RENOMBRADO
    como "<RAZÓN SOCIAL> - <NÚMERO DE FACTURA>" (los dos salen del propio
    PDF del CUFE). Si por lo que sea no se pudo leer alguno de los dos
    datos del PDF, se cae de vuelta al nombre original del archivo (para
    no perder la copia solo por no poder renombrarla bien).
    """
    log("═" * 48)
    log("INVENTARIO — Fase 2: buscando los CUFE correspondientes")
    log("═" * 48)
    if not FITZ_OK:
        log("✗ Falta instalar PyMuPDF para leer los PDF de CUFE: pip install pymupdf")
        return 0
    if not documentos:
        log("  (nada que buscar: la Fase 1 no generó ningún documento)")
        return 0

    carpeta_temp = tempfile.mkdtemp(prefix="inventario_cufe_")
    try:
        indice = _indexar_cufes(carpeta_zips_cufe, carpeta_temp, log)
        encontrados = 0
        for doc_info in documentos:
            llave_causacion = doc_info["llave_causacion"]
            llave_cufe = doc_info.get("llave_cufe")
            llave_cufe_alterna = doc_info.get("llave_cufe_alterna")
            if not llave_cufe and not llave_cufe_alterna:
                log(f"  ⚠  {llave_causacion}: no se pudo armar la llave CUFE "
                    f"(falta el NIT y/o el número de serie en el PDF de causación) — se omite")
                continue

            info_cufe = indice.get(llave_cufe) if llave_cufe else None
            llave_usada = llave_cufe
            if not info_cufe and llave_cufe_alterna:
                # la llave de "FA" no cruzó con ningún CUFE — se reintenta
                # con la llave alterna armada desde la línea "E :"
                info_cufe = indice.get(llave_cufe_alterna)
                if info_cufe:
                    llave_usada = llave_cufe_alterna
                    log(f"    ↳ {llave_causacion}: la llave FA '{llave_cufe}' no cruzó — "
                        f"sí cruzó con la llave alterna 'E' '{llave_cufe_alterna}'")
            if not info_cufe:
                llaves_probadas = ", ".join(l for l in (llave_cufe, llave_cufe_alterna) if l)
                log(f"  ⚠  {llave_causacion}: no encontré ningún CUFE con la(s) llave(s) '{llaves_probadas}'")
                continue
            ruta_cufe = info_cufe["ruta"]
            razon_social = info_cufe.get("razon_social")
            numero_factura = info_cufe.get("numero_factura")
            if razon_social and numero_factura:
                nombre_deseado = _sanitizar_nombre_archivo(f"{razon_social} - {numero_factura}")
            else:
                # no se pudo leer razón social y/o número de factura del
                # PDF del CUFE -> se cae al nombre original, en vez de
                # perder la copia por no poder armar el nombre bonito
                faltante = "razón social" if not razon_social else "número de factura"
                log(f"    ⚠  {llave_causacion}: no pude leer {faltante} del PDF del CUFE — "
                    f"lo copio con su nombre original")
                nombre_deseado = os.path.splitext(os.path.basename(ruta_cufe))[0]
            nombre_final = _nombre_archivo_disponible(doc_info["carpeta"], nombre_deseado)
            try:
                shutil.copy2(ruta_larga(ruta_cufe), ruta_larga(os.path.join(doc_info["carpeta"], nombre_final)))
                encontrados += 1
                log(f"  ✓ {llave_causacion}: CUFE encontrado (llave '{llave_usada}') y copiado como '{nombre_final}'")
            except Exception as ex:
                log(f"  ✗ ERROR copiando el CUFE de '{llave_causacion}': {ex}")
    finally:
        shutil.rmtree(carpeta_temp, ignore_errors=True)

    log(f"✓ CUFE encontrados y copiados: {encontrados} de {len(documentos)} documento(s)")
    log(f"✓ Fase 2 completa.\n")
    return encontrados


def paso_inventario(pdf_grande, carpeta_destino, carpeta_zips_cufe, log):
    """Orquesta las dos fases del modo INVENTARIO, una detrás de otra."""
    documentos = paso_inventario_dividir_pdf(pdf_grande, carpeta_destino, log)
    encontrados = paso_inventario_buscar_cufes(documentos, carpeta_zips_cufe, log)
    return documentos, encontrados


def paso3_auditar(carpeta_destino, reporte_excel, log, tipos_tres_archivos=None):
    """
    tipos_tres_archivos: conjunto opcional de códigos de tipo de documento
    (lo que va antes del guion en el nombre de la carpeta, ej. 'P1' en
    'P1-00001234') que para estar COMPLETA necesitan 3 archivos en vez de
    2 (regla exclusiva del modo ORDEN DE COMPRA, para P1/DSE/P11 —
    "NOTA CREDITO"). Si es None, se usa la regla normal (2+ = completa)
    para todas las carpetas.
    """
    log("═" * 48)
    log("PASO 3 — Auditando carpetas")
    log("═" * 48)
    if not os.path.isdir(ruta_larga(carpeta_destino)):
        log(f"✗ La carpeta a auditar no existe o no es accesible: {carpeta_destino}")
        return
    carpetas_1 = []
    carpetas_2 = []
    vacias     = []
    subcarpetas = _valor_con_timeout(
        lambda: [f for f in os.listdir(ruta_larga(carpeta_destino))
                 if os.path.isdir(ruta_larga(os.path.join(carpeta_destino, f)))],
        (), log, f"listando '{carpeta_destino}'", [], timeout=30)
    subcarpetas = sorted(subcarpetas)
    total = len(subcarpetas)
    log(f"📂 Total carpetas: {total}")
    for idx, carpeta in enumerate(subcarpetas, start=1):
        if idx == 1 or idx == total or idx % 20 == 0:
            log(f"  [{idx}/{total}] Auditando: {carpeta}")
        ruta = os.path.join(carpeta_destino, carpeta)
        archivos = _valor_con_timeout(
            lambda r=ruta: [f for f in os.listdir(ruta_larga(r)) if os.path.isfile(ruta_larga(os.path.join(r, f)))],
            (), log, f"listando la carpeta '{carpeta}'", [], timeout=15)
        n = len(archivos)
        minimo_completa = 2
        if tipos_tres_archivos and tipo_documento(carpeta) in tipos_tres_archivos:
            minimo_completa = 3
        if n == 0:
            vacias.append(carpeta)
        elif n < minimo_completa:
            carpetas_1.append((carpeta, archivos))
        else:
            carpetas_2.append((carpeta, archivos))
    log(f"✓ Completas: {len(carpetas_2)}  ⚠  Incompletas: {len(carpetas_1)}  ✗ Vacías: {len(vacias)}")

    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    from openpyxl.utils import get_column_letter
    THIN      = Border(left=Side(style="thin"), right=Side(style="thin"),
                       top=Side(style="thin"),  bottom=Side(style="thin"))
    FONT_HDR  = Font(bold=True, color="FFFFFF", size=10)
    COLOR_HDR   = "0097B2"
    COLOR_OK    = "C6EFCE"
    COLOR_FALTA = "FFCCCC"
    COLOR_VACIA = "FFE5CC"

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Reporte Completo"
    headers = ["CARPETA", "ARCHIVOS", "ESTADO"]
    for col, h in enumerate(headers, start=1):
        cell = ws.cell(row=1, column=col, value=h)
        cell.font = FONT_HDR
        cell.fill = PatternFill("solid", fgColor=COLOR_HDR)
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = THIN
    fila = 2
    for carpeta, archivos in carpetas_2:
        ws.cell(row=fila, column=1, value=carpeta).border = THIN
        ws.cell(row=fila, column=2, value=", ".join(archivos)).border = THIN
        ws.cell(row=fila, column=3, value="✓ Completa").border = THIN
        for col in range(1, 4):
            ws.cell(row=fila, column=col).fill = PatternFill("solid", fgColor=COLOR_OK)
            ws.cell(row=fila, column=col).alignment = Alignment(vertical="center")
        fila += 1
    for carpeta, archivos in carpetas_1:
        ws.cell(row=fila, column=1, value=carpeta).border = THIN
        ws.cell(row=fila, column=2, value=", ".join(archivos)).border = THIN
        ws.cell(row=fila, column=3, value="⚠ Falta archivo").border = THIN
        for col in range(1, 4):
            ws.cell(row=fila, column=col).fill = PatternFill("solid", fgColor=COLOR_FALTA)
            ws.cell(row=fila, column=col).alignment = Alignment(vertical="center")
        fila += 1
    for carpeta in vacias:
        ws.cell(row=fila, column=1, value=carpeta).border = THIN
        ws.cell(row=fila, column=2, value="").border = THIN
        ws.cell(row=fila, column=3, value="✗ Vacía").border = THIN
        for col in range(1, 4):
            ws.cell(row=fila, column=col).fill = PatternFill("solid", fgColor=COLOR_VACIA)
            ws.cell(row=fila, column=col).alignment = Alignment(vertical="center")
        fila += 1
    for col in ws.columns:
        max_len = max(len(str(cell.value or "")) for cell in col)
        ws.column_dimensions[get_column_letter(col[0].column)].width = min(max_len + 4, 80)
    if carpetas_1:
        ws2 = wb.create_sheet("Incompletas")
        for col, h in enumerate(["CARPETA", "ARCHIVO"], start=1):
            cell = ws2.cell(row=1, column=col, value=h)
            cell.font = FONT_HDR
            cell.fill = PatternFill("solid", fgColor=COLOR_HDR)
            cell.alignment = Alignment(horizontal="center", vertical="center")
            cell.border = THIN
        for i, (carpeta, archivos) in enumerate(carpetas_1, start=2):
            ws2.cell(row=i, column=1, value=carpeta).border = THIN
            ws2.cell(row=i, column=2, value=", ".join(archivos)).border = THIN
            for col in range(1, 3):
                ws2.cell(row=i, column=col).fill = PatternFill("solid", fgColor=COLOR_FALTA)
        for col in ws2.columns:
            max_len = max(len(str(cell.value or "")) for cell in col)
            ws2.column_dimensions[get_column_letter(col[0].column)].width = min(max_len + 4, 80)
    wb.save(ruta_larga(reporte_excel))
    log(f"✓ Reporte guardado en: {reporte_excel}")
    log(f"✓ Paso 3 completo.\n")


# ══════════════════════════════════════════════════════════
#  INTERFAZ GRÁFICA
# ══════════════════════════════════════════════════════════

class AppArchivoDigital(tk.Tk):
    def __init__(self, on_volver=None):
        super().__init__()
        self.title("HEICONTA — Archivo Digital")
        self.configure(bg=BG)
        self._ajustar_geometria(860, 640, min_w=760, min_h=520)
        self._font     = "Segoe UI"
        self._logo_img = None
        self._on_volver = on_volver
        self.protocol("WM_DELETE_WINDOW", self._volver_al_menu)

        self.v_carpeta_pdf       = tk.StringVar()
        self.v_excel             = tk.StringVar()
        self.v_reporte           = tk.StringVar()
        self.v_carpeta_auditoria = tk.StringVar()
        self.v_carpeta_soportes  = tk.StringVar()
        self.v_carpeta_madre     = tk.StringVar()
        self.v_pdf_grande        = tk.StringVar()
        self.v_carpeta_zips_cufe = tk.StringVar()
        self.v_reporte_inventario = tk.StringVar()
        self.v_modo              = tk.StringVar(value="ASESORA")

        self._build_header()
        self._build_footer()
        self._build_log_panel()
        cuerpo = self._build_area_scrollable()
        self._build_modo(cuerpo)
        self._build_rutas(cuerpo)
        self._actualizar_visibilidad_modo()

    def _ajustar_geometria(self, ancho_pref, alto_pref, min_w, min_h):
        """
        Calcula el tamaño de ventana según la pantalla real (evita que en
        pantallas pequeñas, como la de un portátil, el pie con el botón
        Ejecutar quede fuera del área visible) y la centra.
        """
        self.update_idletasks()
        pantalla_w = self.winfo_screenwidth()
        pantalla_h = self.winfo_screenheight()
        margen_h = 80  # deja espacio para la barra de tareas de Windows
        ancho = max(min(ancho_pref, pantalla_w - 20), min(min_w, pantalla_w - 20))
        alto  = max(min(alto_pref, pantalla_h - margen_h), min(min_h, pantalla_h - margen_h))
        x = max(0, (pantalla_w - ancho) // 2)
        y = max(0, (pantalla_h - alto) // 2 - 10)
        self.geometry(f"{ancho}x{alto}+{x}+{y}")
        self.minsize(min(min_w, ancho), min(min_h, alto))

    def _build_area_scrollable(self):
        """
        Contenedor para las tarjetas de configuración (modo, Paso 1/2/3,
        carpetas por tipo): se lleva todo el espacio entre el encabezado y
        el pie (el registro del proceso ya no se muestra en pantalla, ver
        _build_log_panel). Trae su propia barra de scroll como respaldo,
        por si en una pantalla chica de verdad no cabe todo.
        """
        contenedor = tk.Frame(self, bg=BG2)
        contenedor.pack(fill="both", expand=True, side="top")

        canvas = tk.Canvas(contenedor, bg=BG2, highlightthickness=0)
        vscroll = ttk.Scrollbar(contenedor, orient="vertical", command=canvas.yview)
        canvas.configure(yscrollcommand=vscroll.set)
        canvas.pack(side="left", fill="both", expand=True)
        vscroll.pack(side="right", fill="y")

        cuerpo = tk.Frame(canvas, bg=BG2)
        ventana_id = canvas.create_window((0, 0), window=cuerpo, anchor="nw")

        def _on_cuerpo_config(_e):
            canvas.configure(scrollregion=canvas.bbox("all"))
        cuerpo.bind("<Configure>", _on_cuerpo_config)

        def _on_canvas_config(e):
            canvas.itemconfig(ventana_id, width=e.width)
        canvas.bind("<Configure>", _on_canvas_config)

        def _on_mousewheel(e):
            canvas.yview_scroll(int(-1 * (e.delta / 120)), "units")
        # Solo captura la rueda del mouse mientras el cursor esté sobre esta
        # área — si fuera global (bind_all permanente), le robaría el scroll
        # al panel de registro del proceso, que es un widget aparte.
        canvas.bind("<Enter>", lambda e: canvas.bind_all("<MouseWheel>", _on_mousewheel))
        canvas.bind("<Leave>", lambda e: canvas.unbind_all("<MouseWheel>"))

        return cuerpo

    def _build_modo(self, parent):
        outer = tk.Frame(parent, bg=BG2)
        outer.pack(fill="x")
        card = tk.Frame(outer, bg=BG, bd=0, relief="flat",
                        highlightbackground=BORDER, highlightthickness=1)
        card.pack(fill="x", padx=24, pady=(14, 0))
        hdr = tk.Frame(card, bg=ACCENT)
        hdr.pack(fill="x")
        tk.Label(hdr, text="  EMPRESA / REGLAS DE CLASIFICACIÓN", font=(self._font, 9, "bold"),
                 bg=ACCENT, fg=BG, pady=6).pack(side="left")
        body = tk.Frame(card, bg=BG, padx=16, pady=10)
        body.pack(fill="x")

        self.btn_modo_asesora = tk.Button(body, text="ASESORA", command=lambda: self._set_modo("ASESORA"),
                                          font=(self._font, 10, "bold"), relief="flat", bd=0,
                                          padx=20, pady=8, cursor="hand2")
        self.btn_modo_asesora.pack(side="left", padx=(0, 8))
        self.btn_modo_taxac = tk.Button(body, text="TAXAC", command=lambda: self._set_modo("TAXAC"),
                                        font=(self._font, 10, "bold"), relief="flat", bd=0,
                                        padx=20, pady=8, cursor="hand2")
        self.btn_modo_taxac.pack(side="left", padx=(8, 0))
        self.btn_modo_orden_compra = tk.Button(body, text="ORDEN DE COMPRA", command=lambda: self._set_modo("ORDEN_COMPRA"),
                                        font=(self._font, 10, "bold"), relief="flat", bd=0,
                                        padx=20, pady=8, cursor="hand2")
        self.btn_modo_orden_compra.pack(side="left", padx=(8, 0))
        self.btn_modo_inventario = tk.Button(body, text="INVENTARIO", command=lambda: self._set_modo("INVENTARIO"),
                                        font=(self._font, 10, "bold"), relief="flat", bd=0,
                                        padx=20, pady=8, cursor="hand2")
        self.btn_modo_inventario.pack(side="left", padx=(8, 0))
        self._actualizar_botones_modo()

    def _set_modo(self, modo):
        self.v_modo.set(modo)
        self._actualizar_botones_modo()
        self._actualizar_visibilidad_modo()

    def _actualizar_botones_modo(self):
        activo = self.v_modo.get()
        for btn, nombre in ((self.btn_modo_asesora, "ASESORA"), (self.btn_modo_taxac, "TAXAC"),
                             (self.btn_modo_orden_compra, "ORDEN_COMPRA"),
                             (self.btn_modo_inventario, "INVENTARIO")):
            if nombre == activo:
                btn.config(bg=ACCENT, fg=BG, activebackground=ACCENT2, activeforeground=BG)
            else:
                btn.config(bg=BG3, fg=TEXT, activebackground=CARD, activeforeground=TEXT)

    def _actualizar_visibilidad_modo(self):
        """El campo 'carpeta madre de proveedores' solo aplica en ORDEN DE
        COMPRA; el campo 'carpeta base con documentos soporte' no aplica
        ahí (el soporte se busca navegando en la carpeta madre, no por
        nombre) — se muestra/oculta cada uno según el modo activo.
        INVENTARIO es un proceso totalmente aparte (separa un PDF grande y
        cruza contra CUFE, sin Excel ni Paso 3 de auditoría): oculta las
        tarjetas de Paso 1/2/3 y muestra su propia tarjeta en su lugar."""
        if not hasattr(self, "fila_carpeta_madre"):
            return
        if self.v_modo.get() == "ORDEN_COMPRA":
            self.fila_carpeta_soportes.pack_forget()
            self.fila_carpeta_madre.pack(fill="x")
            self.btn_descargar_plantilla.pack_forget()
        else:
            self.fila_carpeta_madre.pack_forget()
            self.fila_carpeta_soportes.pack(fill="x")
            self.btn_descargar_plantilla.pack(side="right", padx=8)

        if self.v_modo.get() == "INVENTARIO":
            self.card_paso1.pack_forget()
            self.card_paso2.pack_forget()
            self.card_tipos.pack_forget()
            self.card_paso3.pack_forget()
            self.card_inventario.pack(fill="x", padx=24, pady=(14, 0))
            self.btn_solo_auditar.config(state="disabled")
        else:
            self.card_inventario.pack_forget()
            self.card_paso1.pack(fill="x", padx=24, pady=(14, 0))
            self.card_paso2.pack(fill="x", padx=24, pady=(14, 0))
            self.card_tipos.pack(fill="x", padx=24, pady=(14, 0))
            self.card_paso3.pack(fill="x", padx=24, pady=(14, 0))
            self.btn_solo_auditar.config(state="normal")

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
        tk.Label(title_frame, text="ARCHIVO DIGITAL",
                 font=(self._font, 13, "bold"), bg=BG, fg=TEXT).pack(anchor="w")
        tk.Label(title_frame, text="Proceso completo de clasificación de documentos",
                 font=(self._font, 9), bg=BG, fg=TEXT_DIM).pack(anchor="w")

        tk.Frame(self, bg=ACCENT, height=3).pack(fill="x")
        banner = tk.Frame(self, bg=ACCENT, pady=12)
        banner.pack(fill="x")
        tk.Label(banner, text="Organiza documentos en carpetas  ·  Clasifica según Excel  ·  Audita faltantes",
                 font=(self._font, 9), bg=ACCENT, fg=BG).pack()
        tk.Frame(self, bg=BORDER, height=1).pack(fill="x")

    def _build_rutas(self, parent):
        outer = tk.Frame(parent, bg=BG2)
        outer.pack(fill="x", pady=(0, 14))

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
                elif t == "archivo":
                    ruta = filedialog.askopenfilename(title=lbl, filetypes=[("Excel", "*.xlsx *.xls")])
                elif t == "archivo_pdf":
                    ruta = filedialog.askopenfilename(title=lbl, filetypes=[("PDF", "*.pdf")])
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

        def _card(titulo, hdr_extra=None):
            c = tk.Frame(outer, bg=BG, bd=0, relief="flat",
                         highlightbackground=BORDER, highlightthickness=1)
            c.pack(fill="x", padx=24, pady=(14, 0))
            hdr = tk.Frame(c, bg=ACCENT)
            hdr.pack(fill="x")
            tk.Label(hdr, text=f"  {titulo}", font=(self._font, 9, "bold"),
                     bg=ACCENT, fg=BG, pady=6).pack(side="left")
            if hdr_extra:
                hdr_extra(hdr)
            return c

        def _agregar_boton_plantilla(hdr):
            btn = tk.Button(hdr, text="📥  Descargar plantilla", command=self._descargar_plantilla,
                            bg=ACCENT2, fg=BG, relief="flat", bd=0,
                            font=(self._font, 8, "bold"), padx=10, pady=4, cursor="hand2")
            btn.pack(side="right", padx=8)
            btn.bind("<Enter>", lambda e: btn.config(bg=BTN_GEN_HOV))
            btn.bind("<Leave>", lambda e: btn.config(bg=ACCENT2))
            self.btn_descargar_plantilla = btn

        c1 = _card("PASO 1 — Documentos de causación a organizar")
        _fila_simple(c1, "📄  Carpeta con documentos de causación", self.v_carpeta_pdf, "carpeta")

        c2 = _card("PASO 2 — Clasificar documentos según Excel", hdr_extra=_agregar_boton_plantilla)
        _fila_simple(c2, "📊  Archivo Excel", self.v_excel, "archivo")

        self.fila_carpeta_soportes = _fila_simple(c2, "🗂  Carpeta base con\ndocumentos soporte",
                     self.v_carpeta_soportes, "carpeta")

        self.fila_carpeta_madre = _fila_simple(c2, "🏢  Carpeta madre de\nproveedores (Orden de Compra)",
                     self.v_carpeta_madre, "carpeta")

        c_tipos = _card("🗂  CARPETAS DESTINO POR TIPO DE DOCUMENTO (opcional)")
        tk.Label(c_tipos, bg=BG, fg=TEXT_DIM, font=(self._font, 8), justify="left",
                 wraplength=760,
                 text="El tipo es lo que está antes del primer guion de la columna 'carpeta origen' "
                      "del Excel (ej. R1-00002345 → tipo 'R1', L2-00008765 → tipo 'L2'). "
                      "Si no agregas ningún tipo aquí, todo se copia a la carpeta del Paso 1 (como hasta ahora)."
                 ).pack(anchor="w", padx=16, pady=(8, 0))
        self.frame_destinos_tipo = tk.Frame(c_tipos, bg=BG)
        self.frame_destinos_tipo.pack(fill="x")
        self.destinos_tipo_filas = []
        btn_agregar_tipo = tk.Button(c_tipos, text="+  Agregar tipo de documento",
                                     command=lambda: self._agregar_fila_tipo(self.frame_destinos_tipo),
                                     bg=BG3, fg=ACCENT2, relief="flat", bd=0,
                                     font=(self._font, 9, "bold"), padx=12, pady=6, cursor="hand2")
        btn_agregar_tipo.pack(anchor="w", padx=16, pady=(6, 12))
        btn_agregar_tipo.bind("<Enter>", lambda e: btn_agregar_tipo.config(bg=CARD))
        btn_agregar_tipo.bind("<Leave>", lambda e: btn_agregar_tipo.config(bg=BG3))

        c3 = _card("PASO 3 — Reporte de auditoría")
        _fila_simple(c3, "🔍  Carpeta a auditar",    self.v_carpeta_auditoria, "carpeta")
        _fila_simple(c3, "💾  Guardar reporte como", self.v_reporte,           "guardar")

        # referencias para poder ocultar/mostrar cada tarjeta completa según
        # el modo (ver _actualizar_visibilidad_modo) — INVENTARIO es un
        # proceso aparte, no usa ninguna de estas tres
        self.card_paso1 = c1
        self.card_paso2 = c2
        self.card_tipos = c_tipos
        self.card_paso3 = c3

        c4 = _card("INVENTARIO — Separar por causación y cruzar contra CUFE")
        tk.Label(c4, bg=BG, fg=TEXT_DIM, font=(self._font, 8), justify="left",
                 wraplength=760,
                 text="Fase 1: separa un PDF con varias facturas de causación en un PDF individual por "
                      "documento (nombrado con su llave, ej. 'CC-0000004815'), dentro de una carpeta con "
                      "ese mismo nombre. Fase 2: arma otra llave (serie de la factura + NIT del proveedor) "
                      "y busca dentro de un banco de CUFE (comprimidos en .zip) la factura electrónica "
                      "correspondiente; si la encuentra, la copia tal cual dentro de esa misma carpeta."
                 ).pack(anchor="w", padx=16, pady=(8, 6))
        _fila_simple(c4, "📄  PDF grande con varias facturas", self.v_pdf_grande, "archivo_pdf")
        _fila_simple(c4, "📁  Carpeta destino (se crean ahí\nlas carpetas de causación)",
                     self.v_carpeta_pdf, "carpeta")
        _fila_simple(c4, "🗜  Carpeta con los .zip de CUFE", self.v_carpeta_zips_cufe, "carpeta")
        _fila_simple(c4, "💾  Guardar reporte de auditoría\ncomo", self.v_reporte_inventario, "guardar")
        self.card_inventario = c4

    def _build_log_panel(self):
        """
        Panel de registro chico y discreto (alto fijo, con su propio scroll
        interno) — para ver en vivo en qué paso va el proceso y detectar en
        qué se queda colgado, sin quitarle espacio a las tarjetas de
        configuración. También se sigue guardando en un archivo .txt al
        terminar cada corrida (ver _guardar_log_archivo/_done).
        """
        outer = tk.Frame(self, bg=BG2, height=95)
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

    def _agregar_fila_tipo(self, contenedor, tipo_inicial="", carpeta_inicial=""):
        fila = tk.Frame(contenedor, bg=BG, padx=16, pady=4)
        fila.pack(fill="x")
        v_tipo = tk.StringVar(value=tipo_inicial)
        v_carpeta = tk.StringVar(value=carpeta_inicial)

        entry_tipo = tk.Entry(fila, textvariable=v_tipo, width=8, bg=BG2, fg=TEXT,
                              insertbackground=ACCENT, relief="flat", font=(self._font, 9, "bold"),
                              bd=1, highlightbackground=BORDER, highlightthickness=1, justify="center")
        entry_tipo.pack(side="left", ipady=8)

        tk.Label(fila, text="→", bg=BG, fg=TEXT_DIM, font=(self._font, 9)).pack(side="left", padx=6)

        entry_carpeta = tk.Entry(fila, textvariable=v_carpeta, bg=BG2, fg=TEXT,
                                 insertbackground=ACCENT, relief="flat", font=(self._font, 9),
                                 bd=1, highlightbackground=BORDER, highlightthickness=1)
        entry_carpeta.pack(side="left", fill="x", expand=True, ipady=8, padx=(0, 6))

        def _navegar():
            ruta = filedialog.askdirectory(title=f"Carpeta destino para tipo '{v_tipo.get() or '...'}'")
            if ruta:
                v_carpeta.set(ruta)
        btn_nav = tk.Button(fila, text="···", command=_navegar, bg=BG3, fg=TEXT,
                            relief="flat", bd=0, font=(self._font, 9, "bold"),
                            padx=10, pady=6, cursor="hand2")
        btn_nav.pack(side="left", padx=(0, 4))

        registro = {"tipo": v_tipo, "carpeta": v_carpeta, "frame": fila}
        def _quitar():
            fila.destroy()
            self.destinos_tipo_filas.remove(registro)
        btn_quitar = tk.Button(fila, text="✕", command=_quitar, bg=BG, fg="#C0392B",
                               relief="flat", bd=0, font=(self._font, 10, "bold"),
                               padx=8, cursor="hand2")
        btn_quitar.pack(side="left")

        self.destinos_tipo_filas.append(registro)

    def _obtener_destinos_por_tipo(self):
        destinos = {}
        for fila in self.destinos_tipo_filas:
            tipo = fila["tipo"].get().strip().upper()
            carpeta = fila["carpeta"].get().strip()
            if tipo and carpeta:
                destinos[tipo] = carpeta
        return destinos

    def _descargar_plantilla(self):
        modo = self.v_modo.get()
        descargas = os.path.join(os.path.expanduser("~"), "Downloads")
        if not os.path.isdir(ruta_larga(descargas)):
            descargas = os.getcwd()
        base_nombre = f"Plantilla_Archivo_Digital_{modo}"
        ruta = os.path.join(descargas, f"{base_nombre}.xlsx")
        contador = 1
        while os.path.exists(ruta_larga(ruta)):
            contador += 1
            ruta = os.path.join(descargas, f"{base_nombre} ({contador}).xlsx")
        try:
            generar_plantilla_excel(ruta, modo)
            messagebox.showinfo("Plantilla descargada", f"Plantilla de modo {modo} guardada en:\n{ruta}")
        except Exception as ex:
            messagebox.showerror("Error", f"No se pudo generar la plantilla:\n{ex}")

    def _build_footer(self):
        # Todo el pie va en UN contenedor fijado al fondo de la ventana, para
        # que quede siempre visible sin importar cuánto contenido haya arriba
        # (ver _build_area_scrollable).
        contenedor = tk.Frame(self, bg=BG)
        contenedor.pack(fill="x", side="bottom")
        tk.Frame(contenedor, bg=ACCENT, height=2).pack(fill="x", side="top")
        footer = tk.Frame(contenedor, bg=BG, pady=14)
        footer.pack(fill="x", side="top")
        tk.Label(footer, text="HEICONTA  ·  Archivo Digital 2026",
                 font=(self._font, 8), bg=BG, fg=TEXT_DIM).pack(side="left", padx=24)

        if self._on_volver is not None:
            self.btn_volver = tk.Button(footer, text="←  Menú principal",
                                        command=self._volver_al_menu,
                                        bg=BG3, fg=ACCENT2, relief="flat", bd=1,
                                        font=(self._font,9,"bold"), padx=14, pady=8,
                                        cursor="hand2", highlightbackground=BORDER)
            self.btn_volver.pack(side="left", padx=(4,0))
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

        self.btn_solo_auditar = tk.Button(footer, text="🔍  SOLO AUDITAR",
                                          command=self._ejecutar_solo_auditoria,
                                          bg=BG3, fg=ACCENT2, relief="flat", bd=1,
                                          font=(self._font, 9, "bold"), padx=14, pady=8,
                                          cursor="hand2", highlightbackground=BORDER)
        self.btn_solo_auditar.pack(side="right", padx=(0, 8))
        self.btn_solo_auditar.bind("<Enter>", lambda e: self.btn_solo_auditar.config(bg=CARD))
        self.btn_solo_auditar.bind("<Leave>", lambda e: self.btn_solo_auditar.config(bg=BG3))

    def _volver_al_menu(self):
        self.destroy()
        if self._on_volver:
            self._on_volver()

    def _log(self, msg):
        def _do():
            self.txt_log.insert("end", str(msg) + "\n")
            self.txt_log.see("end")
        self.after(0, _do)

    def _guardar_log_archivo(self):
        try:
            contenido = self.txt_log.get("1.0", "end")
            carpeta_destino = self.v_carpeta_pdf.get().strip() or os.getcwd()
            timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
            ruta_log = os.path.join(carpeta_destino, f"log_proceso_{timestamp}.txt")
            with open(ruta_log, "w", encoding="utf-8") as f:
                f.write(contenido)
            return ruta_log
        except Exception:
            return None

    def _done(self, ok, msg):
        def _do():
            self.progress.stop()
            self.progress.pack_forget()
            self.btn_gen.config(state="normal", text="⚡   EJECUTAR PROCESO", bg=BTN_GEN)
            solo_auditar_estado = "disabled" if self.v_modo.get() == "INVENTARIO" else "normal"
            self.btn_solo_auditar.config(state=solo_auditar_estado, text="🔍  SOLO AUDITAR", bg=BG3)
            ruta_log = self._guardar_log_archivo()
            extra = f"\n\nLog guardado en:\n{ruta_log}" if ruta_log else ""
            if ok:
                messagebox.showinfo("¡Listo!", f"Proceso completado exitosamente.\nReporte en:\n{msg}{extra}")
            else:
                messagebox.showerror("Error", f"{msg}{extra}")
        self.after(0, _do)

    def _ejecutar(self):
        if self.v_modo.get() == "INVENTARIO":
            campos = [
                (self.v_pdf_grande.get(),          "PDF grande con varias facturas"),
                (self.v_carpeta_pdf.get(),         "Carpeta destino"),
                (self.v_carpeta_zips_cufe.get(),   "Carpeta con los .zip de CUFE"),
                (self.v_reporte_inventario.get(),  "Guardar reporte de auditoría"),
            ]
        elif self.v_modo.get() == "ORDEN_COMPRA":
            campos = [
                (self.v_carpeta_pdf.get(),       "Carpeta con documentos de causación (Paso 1)"),
                (self.v_excel.get(),             "Archivo Excel (Paso 2)"),
                (self.v_carpeta_madre.get(),     "Carpeta madre de proveedores (Paso 2)"),
                (self.v_carpeta_auditoria.get(), "Carpeta a auditar (Paso 3)"),
                (self.v_reporte.get(),           "Guardar reporte (Paso 3)"),
            ]
        else:
            campos = [
                (self.v_carpeta_pdf.get(),       "Carpeta con documentos de causación (Paso 1)"),
                (self.v_excel.get(),             "Archivo Excel (Paso 2)"),
                (self.v_carpeta_soportes.get(),  "Carpeta base con documentos soporte (Paso 2)"),
                (self.v_carpeta_auditoria.get(), "Carpeta a auditar (Paso 3)"),
                (self.v_reporte.get(),           "Guardar reporte (Paso 3)"),
            ]
        for valor, nombre in campos:
            if not valor.strip():
                messagebox.showwarning("Campo requerido", f"Por favor selecciona:\n{nombre}")
                return
        self.btn_gen.config(state="disabled", text="  Procesando...", bg=TEXT_DIM)
        self.btn_solo_auditar.config(state="disabled")
        self.progress.pack(side="right", padx=(0, 12))
        self.progress.start(12)
        threading.Thread(target=self._proceso, daemon=True).start()

    def _proceso(self):
        try:
            self._log(f"➤ Modo de clasificación: {self.v_modo.get()}\n")
            if self.v_modo.get() == "INVENTARIO":
                documentos, encontrados = paso_inventario(
                    self.v_pdf_grande.get(), self.v_carpeta_pdf.get(),
                    self.v_carpeta_zips_cufe.get(), self._log)
                paso3_auditar(self.v_carpeta_pdf.get(), self.v_reporte_inventario.get(), self._log)
                resumen = (f"{len(documentos)} documento(s) separados en:\n{self.v_carpeta_pdf.get()}"
                           f"\n\nCUFE encontrados: {encontrados} de {len(documentos)}"
                           f"\n\nReporte de auditoría: {self.v_reporte_inventario.get()}")
                self.after(0, lambda: self._done(True, resumen))
                return
            paso1_organizar_pdfs(self.v_carpeta_pdf.get(), self._log)
            if self.v_modo.get() == "ORDEN_COMPRA":
                carpetas_origen = [self.v_carpeta_pdf.get()]
                paso2_orden_de_compra(self.v_excel.get(), carpetas_origen,
                                      self.v_carpeta_pdf.get(), self.v_carpeta_madre.get(),
                                      self._log, self.v_modo.get(), self._obtener_destinos_por_tipo())
            else:
                carpetas_origen = [self.v_carpeta_pdf.get(), self.v_carpeta_soportes.get()]
                paso2_mover_segun_excel(self.v_excel.get(), carpetas_origen,
                                        self.v_carpeta_pdf.get(), self._log, self.v_modo.get(),
                                        self._obtener_destinos_por_tipo())
            tipos_tres = TIPOS_AUDITORIA_TRES_ARCHIVOS if self.v_modo.get() == "ORDEN_COMPRA" else None
            paso3_auditar(self.v_carpeta_auditoria.get(), self.v_reporte.get(), self._log, tipos_tres)
            self.after(0, lambda: self._done(True, self.v_reporte.get()))
        except Exception as e:
            import traceback
            err_msg = str(e)
            err_trace = traceback.format_exc()
            self._log(f"\n✗ ERROR: {err_msg}")
            self._log(err_trace)
            self.after(0, lambda: self._done(False, err_msg))

    def _ejecutar_solo_auditoria(self):
        campos = [
            (self.v_carpeta_auditoria.get(), "Carpeta a auditar (Paso 3)"),
            (self.v_reporte.get(),           "Guardar reporte (Paso 3)"),
        ]
        for valor, nombre in campos:
            if not valor.strip():
                messagebox.showwarning("Campo requerido", f"Por favor selecciona:\n{nombre}")
                return
        self.btn_gen.config(state="disabled")
        self.btn_solo_auditar.config(state="disabled", text="  Auditando...", bg=TEXT_DIM)
        self.progress.pack(side="right", padx=(0, 12))
        self.progress.start(12)
        threading.Thread(target=self._proceso_solo_auditoria, daemon=True).start()

    def _proceso_solo_auditoria(self):
        try:
            tipos_tres = TIPOS_AUDITORIA_TRES_ARCHIVOS if self.v_modo.get() == "ORDEN_COMPRA" else None
            paso3_auditar(self.v_carpeta_auditoria.get(), self.v_reporte.get(), self._log, tipos_tres)
            self.after(0, lambda: self._done(True, self.v_reporte.get()))
        except Exception as e:
            import traceback
            err_msg = str(e)
            err_trace = traceback.format_exc()
            self._log(f"\n✗ ERROR: {err_msg}")
            self._log(err_trace)
            self.after(0, lambda: self._done(False, err_msg))
                                                    

def main(on_volver=None):
    activar_dpi_aware()
    import ctypes
    try:
        ctypes.windll.user32.ShowWindow(ctypes.windll.kernel32.GetConsoleWindow(), 0)
    except Exception:
        pass
    app = AppArchivoDigital(on_volver=on_volver)
    style = ttk.Style(app)
    style.theme_use("clam")
    style.configure("Vertical.TScrollbar",
                    background=BG3, troughcolor=BG2,
                    bordercolor=BG2, arrowcolor=TEXT_DIM, relief="flat")
    app.mainloop()


# ══════════════════════════════════════════════════════════
if __name__ == "__main__":
    main()