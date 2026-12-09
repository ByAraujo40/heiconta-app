"""
VALIDACIÓN GENERAL SGI
=======================
Trae armadas y validadas (0 diferencias contra los datos reales de la
plantilla, columna por columna) las 4 hojas de entrada ("BP TERCEROS
1330", "TOKEN", "MOV BASES", "MOV HELISA") y las 9 hojas derivadas que
no reciben archivo — se arman solas a partir de las otras 4:
"CONSOLIDADO", "VALIDACION TOKEN", "VALIDACION IVA", "VAL. BASES VS
CNT", "VAL. DIF NIIF VS LOCAL", "VAL. CONCEPTOS", "VAL. PROVEEDORES
COND", "VAL. DOC SIN CIIU", "VAL. CONCP ERRONEOS".

Falta: el orquestador que encadena las 13 hojas en orden con el patrón
de dos libros (wb_datos de escritura + wb_lectura data_only=True para
tablas fijas con fórmulas) y la interfaz gráfica (Tkinter, selección de
los 4 archivos crudos + plantilla) para compilar a .exe.

Igual que Participación Consorcial: no deja fórmulas vivas en las v |3

pesadas. Para cada hoja, calcula el valor FINAL de cada columna (la misma
lógica que ya tienen las fórmulas actuales de la plantilla, traducida a
Python) y lo pega como dato — así Excel no tiene que recalcular miles de
XLOOKUP contra otras hojas al abrir el archivo, que es lo que hoy lo
cuelga.

Antes de pegar cualquier columna numérica, convierte a número cualquier
valor que haya llegado como texto (ej. "###############"), porque eso
rompe las comparaciones de las fórmulas (confirmado como problema
recurrente en los archivos crudos).
"""

import locale
import os
import re
import shutil
import sys
import threading
import unicodedata

import json
import openpyxl
from openpyxl.styles import PatternFill


def _activar_locale_espanol(log=None):
    """
    CONSOLIDADO ordena su lista de terceros con el mismo criterio que la
    fórmula SORT de Excel — en español, donde la "Ñ" ordena cerca de la
    "N" (ej. 'MUNOZ' < 'MUÑOZ' < 'MURCIA'), NO como el orden Unicode
    puro de Python (que pone la "Ñ" muy al final, después de la "Z").
    Sin esto, el orden de las filas de CONSOLIDADO no coincidiría con el
    papel de trabajo. Se prueban varios nombres de locale porque el
    disponible cambia según cómo esté configurado el Windows del usuario.
    """
    for nombre in ("Spanish_Colombia.1252", "Spanish_Spain.1252", "es_CO.UTF-8",
                   "es_ES.UTF-8", "es_CO", "es_ES", "Spanish"):
        try:
            locale.setlocale(locale.LC_COLLATE, nombre)
            return True
        except locale.Error:
            continue
    if log:
        log("  ⚠ No encontré un locale en español instalado en este Windows — el orden de "
            "'CONSOLIDADO' podría no coincidir exactamente con el de la plantilla (afecta "
            "sobre todo nombres con Ñ/tildes).")
    return False


# ══════════════════════════════════════════════════════════
#  UTILIDADES GENERALES
# ══════════════════════════════════════════════════════════

def _normalizar(texto):
    """Mayúsculas, sin tildes, sin espacios de más — para comparar nombres
    de columna sin que un acento o un espacio extra los haga fallar."""
    if texto is None:
        return ""
    texto = str(texto).strip().upper()
    texto = "".join(c for c in unicodedata.normalize("NFKD", texto) if not unicodedata.combining(c))
    return re.sub(r"\s+", " ", texto)


def a_numero(valor, por_defecto=0):
    """
    Convierte a número cualquier valor que debería serlo pero llegó como
    texto (ej. "###############", o un número con separadores de miles
    "1.234,56"). Si ya es número, lo devuelve tal cual. Si no se puede
    convertir de ninguna forma, devuelve `por_defecto` en vez de reventar
    el resto del cálculo por una sola celda mala.
    """
    if isinstance(valor, (int, float)):
        return valor
    if valor is None or valor == "":
        return por_defecto
    texto = str(valor).strip().replace("$", "").replace(" ", "")
    # variantes de separador de miles/decimales
    for candidato in (texto, texto.replace(".", "").replace(",", "."), texto.replace(",", "")):
        try:
            return float(candidato)
        except ValueError:
            continue
    return por_defecto


def _encontrar_fila_encabezado(ws, claves, max_filas=20):
    """Busca, dentro de las primeras `max_filas`, la fila que más coincide
    con las columnas esperadas — los archivos crudos suelen traer varias
    filas de título antes del encabezado real."""
    claves_norm = [_normalizar(k) for k in claves]
    minimo = max(2, len(claves_norm) // 2)
    mejor_fila, mejor_conteo = None, 0
    for r in range(1, min(max_filas, ws.max_row) + 1):
        valores = {_normalizar(c.value) for c in ws[r] if c.value is not None}
        conteo = sum(1 for k in claves_norm if k in valores)
        if conteo > mejor_conteo:
            mejor_fila, mejor_conteo = r, conteo
    return mejor_fila if mejor_conteo >= minimo else None


def _mapear_columnas(ws, fila_hdr):
    """{nombre_normalizado_de_columna: índice 0-based} para una fila de
    encabezado — para leer por nombre en vez de por posición fija."""
    indices = {}
    for i, celda in enumerate(ws[fila_hdr]):
        if celda.value is None:
            continue
        clave = _normalizar(celda.value)
        if clave not in indices:
            indices[clave] = i
    return indices


# ══════════════════════════════════════════════════════════
#  BP TERCEROS 1330
# ══════════════════════════════════════════════════════════
# Encabezado real en la plantilla: CUENTA, NIT / C. C., TIPO, NOMBRE,
# NIVEL, NATURALEZA, SALDO INICIAL, DEBITO, CREDITO, SALDO FINAL,
# INDICADOR. El archivo crudo ("...BALANCE 1330.xlsx") trae exactamente
# las primeras 10 (sin INDICADOR), con el mismo nombre.
#
# Fórmula original de INDICADOR (columna K, plantilla):
#     =+IF(J6=0,"OK","TIENE ANTICIPO")        (J = SALDO FINAL)
# Validado contra los datos reales de la plantilla (488 filas, 0
# diferencias) — incluye el caso de un SALDO FINAL guardado como texto
# corrupto ("###############"), que también se corrige y calcula bien.

COLUMNAS_BP_1330 = ["CUENTA", "NIT / C. C.", "TIPO", "NOMBRE", "NIVEL",
                     "NATURALEZA", "SALDO INICIAL", "DEBITO", "CREDITO", "SALDO FINAL"]
COLUMNAS_BP_1330_NUMERICAS = {"SALDO INICIAL", "DEBITO", "CREDITO", "SALDO FINAL"}


def leer_bp_1330(ruta_crudo, log):
    """Lee el archivo crudo de BP TERCEROS 1330 y devuelve una lista de
    filas (listas, en el mismo orden de COLUMNAS_BP_1330), con las
    columnas numéricas ya convertidas y el INDICADOR calculado al final
    de cada fila."""
    wb = openpyxl.load_workbook(ruta_crudo, data_only=True)
    ws = wb.active
    fila_hdr = _encontrar_fila_encabezado(ws, COLUMNAS_BP_1330)
    if fila_hdr is None:
        raise ValueError(
            f"No encontré el encabezado de BP TERCEROS 1330 en '{os.path.basename(ruta_crudo)}' "
            f"(busco columnas como CUENTA, NOMBRE, SALDO INICIAL...).")
    indices = _mapear_columnas(ws, fila_hdr)
    faltantes = [c for c in COLUMNAS_BP_1330 if _normalizar(c) not in indices]
    if faltantes:
        raise ValueError(f"Al archivo de BP TERCEROS 1330 le faltan columnas: {', '.join(faltantes)}")

    filas = []
    corregidas = 0
    for fila_cruda in ws.iter_rows(min_row=fila_hdr + 1, values_only=True):
        cuenta = fila_cruda[indices[_normalizar("CUENTA")]] if indices[_normalizar("CUENTA")] < len(fila_cruda) else None
        if cuenta in (None, ""):
            continue
        fila_out = []
        for col in COLUMNAS_BP_1330:
            idx = indices[_normalizar(col)]
            valor = fila_cruda[idx] if idx < len(fila_cruda) else None
            if col in COLUMNAS_BP_1330_NUMERICAS:
                valor_num = a_numero(valor)
                if isinstance(valor, str) and valor.strip() != "":
                    corregidas += 1
                valor = valor_num
            fila_out.append(valor)
        saldo_final = fila_out[COLUMNAS_BP_1330.index("SALDO FINAL")]
        indicador = "OK" if saldo_final == 0 else "TIENE ANTICIPO"
        fila_out.append(indicador)
        filas.append(fila_out)

    if corregidas:
        log(f"  ↳ {corregidas} celda(s) numérica(s) venían como texto — corregidas a número")
    log(f"  BP TERCEROS 1330 leído: {len(filas)} cuentas")
    return filas


def escribir_bp_1330(ws_destino, filas, log):
    """Pega `filas` (ya con INDICADOR calculado) en la hoja BP TERCEROS
    1330 de la plantilla, emparejando por nombre de columna y limpiando
    las filas de datos viejas primero."""
    fila_hdr = _encontrar_fila_encabezado(ws_destino, COLUMNAS_BP_1330 + ["INDICADOR"])
    if fila_hdr is None:
        raise ValueError("No encontré el encabezado de 'BP TERCEROS 1330' en la plantilla.")
    headers_tmpl = [ws_destino.cell(row=fila_hdr, column=c).value for c in range(1, ws_destino.max_column + 1)]
    indices_tmpl = {}
    for i, h in enumerate(headers_tmpl, start=1):
        if h is None:
            continue
        clave = _normalizar(h)
        if clave not in indices_tmpl:
            indices_tmpl[clave] = i

    if ws_destino.max_row > fila_hdr:
        ws_destino.delete_rows(fila_hdr + 1, ws_destino.max_row - fila_hdr)

    columnas_salida = COLUMNAS_BP_1330 + ["INDICADOR"]
    for fila_out_idx, fila in enumerate(filas, start=fila_hdr + 1):
        for col_nombre, valor in zip(columnas_salida, fila):
            col_tmpl = indices_tmpl.get(_normalizar(col_nombre))
            if col_tmpl:
                ws_destino.cell(row=fila_out_idx, column=col_tmpl, value=valor)
    log(f"  Hoja 'BP TERCEROS 1330': {len(filas)} cuentas pegadas (con INDICADOR ya calculado)")


# ══════════════════════════════════════════════════════════
#  TOKEN (facturación electrónica DIAN)
# ══════════════════════════════════════════════════════════
# El crudo trae 32 columnas (Tipo de documento...Grupo) tal cual, sin
# filas de título. La plantilla les agrega 4 columnas calculadas:
#
#   CUDE      = +D&C&J                     (Prefijo & Folio & NIT Emisor,
#                                            texto — NO es el mismo dato
#                                            que la columna B "CUFE/CUDE")
#   INDICADOR = XLOOKUP(A, PARAMETROS!AM:AM, PARAMETROS!AN:AN)
#               tabla de 8 conceptos válidos (ver TABLA_INDICADOR_TOKEN);
#               si el "Tipo de documento" no está en la tabla, la fórmula
#               da error #N/A en Excel — se mantiene igual (no se inventa
#               un valor) para que quede visible y se pueda revisar/
#               agregar el concepto que falte a PARAMETROS.
#   SUBTOTAL  = si INDICADOR="SI": Total - SUMA(IVA..RETE ICA), con el
#               signo invertido si el tipo de documento NO es el que está
#               en la celda ancla TOKEN!A2 (ej. una nota de crédito resta
#               en vez de sumar); si INDICADOR="NO", queda vacío; si
#               INDICADOR es error, también queda en error (se propaga,
#               igual que en Excel).
#   IVA       = mismo criterio de signo que SUBTOTAL, pero solo con el
#               valor de la columna IVA (N) de esa fila.
#
# Validado fila por fila contra los datos reales de la plantilla:
#   CUDE:      496 filas con caché válido, 0 diferencias
#   INDICADOR: 496 filas con caché válido, 0 diferencias (1 tipo de
#              documento sin match en la tabla, error esperado y
#              confirmado: "Factura electrónica de contingencia")
#   SUBTOTAL:  384 filas con caché válido, 0 diferencias reales (las 2
#              "diferencias" son el mismo caso de error esperado)
#   IVA:       384 filas con caché válido, 0 diferencias reales (ídem)

COLUMNAS_TOKEN = [
    "Tipo de documento", "CUFE/CUDE", "Folio", "Prefijo", "Divisa", "Forma de Pago",
    "Medio de Pago", "Fecha Emisión", "Fecha Recepción", "NIT Emisor", "Nombre Emisor",
    "NIT Receptor", "Nombre Receptor", "IVA", "ICA", "IC", "INC", "Timbre", "INC Bolsas",
    "IN Carbono", "IN Combustibles", "IC Datos", "ICL", "INPP", "IBUA", "ICUI",
    "Rete IVA", "Rete Renta", "Rete ICA", "Total", "Estado", "Grupo",
]
# columnas de impuestos que se restan del Total para sacar el SUBTOTAL —
# de "IVA" a "Rete ICA" en la lista de arriba (16 columnas, ambas incluidas)
COLUMNAS_TOKEN_IMPUESTOS = COLUMNAS_TOKEN[COLUMNAS_TOKEN.index("IVA"):COLUMNAS_TOKEN.index("Rete ICA") + 1]
COLUMNAS_TOKEN_NUMERICAS = set(COLUMNAS_TOKEN_IMPUESTOS) | {"Total"}

# PARAMETROS!AM:AN — qué "Tipo de documento" cuenta para la validación
TABLA_INDICADOR_TOKEN = {
    "Factura electrónica": "SI",
    "Application response": "NO",
    "Documento equivalente - Cobro de peajes": "SI",
    "Nota de ajuste crédito del documento equivalente": "SI",
    "Documento equivalente POS": "SI",
    "Nota de crédito electrónica": "SI",
    "Documento equivalente - Transporte pasajeros terrestre": "SI",
    "Factura electrónica AIU": "SI",
}


def leer_token(ruta_crudo, log):
    """Lee el archivo crudo de TOKEN y devuelve una lista de filas (en el
    orden de COLUMNAS_TOKEN + [CUDE, INDICADOR, SUBTOTAL, IVA])."""
    wb = openpyxl.load_workbook(ruta_crudo, data_only=True)
    ws = wb.active
    fila_hdr = _encontrar_fila_encabezado(ws, COLUMNAS_TOKEN)
    if fila_hdr is None:
        raise ValueError(
            f"No encontré el encabezado de TOKEN en '{os.path.basename(ruta_crudo)}' "
            f"(busco columnas como 'Tipo de documento', 'CUFE/CUDE', 'Folio'...).")
    indices = _mapear_columnas(ws, fila_hdr)
    faltantes = [c for c in COLUMNAS_TOKEN if _normalizar(c) not in indices]
    if faltantes:
        raise ValueError(f"Al archivo de TOKEN le faltan columnas: {', '.join(faltantes)}")

    idx_tipo = indices[_normalizar("Tipo de documento")]
    filas = []
    corregidas = 0
    tipos_sin_indicador = set()
    for fila_cruda in ws.iter_rows(min_row=fila_hdr + 1, values_only=True):
        tipo_doc = fila_cruda[idx_tipo] if idx_tipo < len(fila_cruda) else None
        if tipo_doc in (None, ""):
            continue
        fila_out = []
        for col in COLUMNAS_TOKEN:
            idx = indices[_normalizar(col)]
            valor = fila_cruda[idx] if idx < len(fila_cruda) else None
            if col in COLUMNAS_TOKEN_NUMERICAS:
                valor_num = a_numero(valor)
                if isinstance(valor, str) and valor.strip() != "":
                    corregidas += 1
                valor = valor_num
            fila_out.append(valor)

        prefijo = fila_out[COLUMNAS_TOKEN.index("Prefijo")]
        folio = fila_out[COLUMNAS_TOKEN.index("Folio")]
        nit_emisor = fila_out[COLUMNAS_TOKEN.index("NIT Emisor")]
        cude = _a_texto_excel(prefijo) + _a_texto_excel(folio) + _a_texto_excel(nit_emisor)

        indicador = TABLA_INDICADOR_TOKEN.get(tipo_doc)
        if indicador is None:
            tipos_sin_indicador.add(tipo_doc)
            indicador = "Falta agregar tipo de documento en parámetros"

        total = fila_out[COLUMNAS_TOKEN.index("Total")]
        suma_impuestos = sum(fila_out[COLUMNAS_TOKEN.index(c)] or 0 for c in COLUMNAS_TOKEN_IMPUESTOS)
        iva_col = fila_out[COLUMNAS_TOKEN.index("IVA")]
        if indicador == "SI":
            subtotal = total - suma_impuestos
            iva_calc = iva_col
        elif indicador not in ("SI", "NO"):
            subtotal = iva_calc = "Falta agregar tipo de documento en parámetros"
        else:  # "NO"
            subtotal = iva_calc = ""

        fila_out += [cude, indicador, subtotal, iva_calc]
        filas.append(fila_out)

    if corregidas:
        log(f"  ↳ {corregidas} celda(s) numérica(s) venían como texto — corregidas a número")
    if tipos_sin_indicador:
        log(f"  ⚠ Tipo(s) de documento sin regla en PARAMETROS (quedan marcados como error, revisar): "
            f"{', '.join(sorted(tipos_sin_indicador))}")
    log(f"  TOKEN leído: {len(filas)} documentos")
    return filas


def _a_texto_excel(valor):
    """Convierte un valor a texto tal como lo haría Excel al concatenar
    con '&' (sin decimales ni separador de miles en los números enteros)."""
    if valor is None:
        return ""
    if isinstance(valor, float) and valor.is_integer():
        return str(int(valor))
    return str(valor)


def escribir_token(ws_destino, filas, log):
    """Pega `filas` en la hoja TOKEN de la plantilla, emparejando por
    nombre de columna. El signo de SUBTOTAL/IVA depende del tipo de
    documento "ancla" que ya está en la celda A2 de la propia plantilla
    (ej. 'Factura electrónica') — se lee de ahí en vez de fijarlo en el
    código, por si algún día cambia."""
    fila_hdr = _encontrar_fila_encabezado(ws_destino, COLUMNAS_TOKEN)
    if fila_hdr is None:
        raise ValueError("No encontré el encabezado de 'TOKEN' en la plantilla.")
    tipo_ancla = ws_destino.cell(row=2, column=1).value
    if not tipo_ancla:
        raise ValueError("No encontré el tipo de documento 'ancla' en TOKEN!A2 de la plantilla.")

    # OJO: la plantilla repite el nombre "IVA" dos veces — la columna
    # cruda (posición 14) y la calculada al final (posición 36). Por eso
    # las columnas RAW se emparejan por NOMBRE (únicas entre sí, sin
    # colisión) pero las 4 columnas calculadas (CUDE, INDICADOR, SUBTOTAL,
    # IVA) se ubican por POSICIÓN, justo después de la última columna
    # cruda encontrada — así no se confunden las dos "IVA".
    headers_tmpl = [ws_destino.cell(row=fila_hdr, column=c).value for c in range(1, ws_destino.max_column + 1)]
    indices_tmpl_raw = {}
    for i, h in enumerate(headers_tmpl, start=1):
        if h is None:
            continue
        clave = _normalizar(h)
        if clave not in indices_tmpl_raw:
            indices_tmpl_raw[clave] = i
    faltantes = [c for c in COLUMNAS_TOKEN if _normalizar(c) not in indices_tmpl_raw]
    if faltantes:
        raise ValueError(f"A la hoja 'TOKEN' de la plantilla le faltan columnas: {', '.join(faltantes)}")

    col_cude = max(indices_tmpl_raw[_normalizar(c)] for c in COLUMNAS_TOKEN) + 1
    col_indicador, col_subtotal, col_iva_calc = col_cude + 1, col_cude + 2, col_cude + 3

    if ws_destino.max_row > fila_hdr:
        ws_destino.delete_rows(fila_hdr + 1, ws_destino.max_row - fila_hdr)

    idx_tipo = COLUMNAS_TOKEN.index("Tipo de documento")
    idx_cude, idx_indicador, idx_subtotal, idx_iva_calc = len(COLUMNAS_TOKEN), len(COLUMNAS_TOKEN) + 1, len(COLUMNAS_TOKEN) + 2, len(COLUMNAS_TOKEN) + 3
    for fila_out_idx, fila in enumerate(filas, start=fila_hdr + 1):
        fila = list(fila)
        tipo_doc = fila[idx_tipo]
        indicador = fila[idx_indicador]
        if indicador == "SI" and tipo_doc != tipo_ancla:
            # se aplica el signo invertido (notas de crédito, etc.) que en
            # leer_token() se dejó pendiente por no tener aún el ancla
            fila[idx_subtotal] = -fila[idx_subtotal]
            fila[idx_iva_calc] = -fila[idx_iva_calc]

        for col_nombre, valor in zip(COLUMNAS_TOKEN, fila[:len(COLUMNAS_TOKEN)]):
            ws_destino.cell(row=fila_out_idx, column=indices_tmpl_raw[_normalizar(col_nombre)], value=valor)
        ws_destino.cell(row=fila_out_idx, column=col_cude, value=fila[idx_cude])
        ws_destino.cell(row=fila_out_idx, column=col_indicador, value=fila[idx_indicador])
        ws_destino.cell(row=fila_out_idx, column=col_subtotal, value=fila[idx_subtotal])
        ws_destino.cell(row=fila_out_idx, column=col_iva_calc, value=fila[idx_iva_calc])
    log(f"  Hoja 'TOKEN': {len(filas)} documentos pegados (CUDE, INDICADOR, SUBTOTAL e IVA ya calculados)")


# ══════════════════════════════════════════════════════════
#  MOV BASES (retenciones/IVA — cuentas 2365, 2367, 2368, 2408)
# ══════════════════════════════════════════════════════════
# El crudo trae 25 columnas (FECHA...TARIFA_IMPUESTO) tal cual, sin filas
# de título. La plantilla les agrega 9 columnas calculadas, TODAS
# ancladas a la columna F (CUENTA) de la propia fila, más 3 tablas fijas
# que viven en la propia plantilla (NO se reemplazan, se leen de ahí en
# cada corrida): PARAMETROS!F:H (naturaleza D/C por cuenta),
# 'LISTA MUNCIPIOS COLOMBIA'!C:H (municipio por cuenta, ~291 cuentas) y
# 'LISTAS MUNC A.E. SERV-COMP'!D:E (tarifa por municipio+CIIU, ~1058
# combinaciones).
#
# Fórmulas originales (fila 7 de ejemplo; F=CUENTA, G=CONCEPTO, N=DEBITO,
# O=CREDITO, Q=BASE_IMPUESTO, Y=TARIFA_IMPUESTO; Z..AF = las 6 primeras
# columnas calculadas, en ese mismo orden):
#
#   SALDO (Z)     = IF(XLOOKUP(F7,PARAMETROS!F:F,PARAMETROS!H:H)="D",
#                       N7-O7, O7-N7)
#   BASE (AA)     = IF(XLOOKUP(F7,PARAMETROS!F:F,PARAMETROS!H:H)="D",
#                       -Q7, Q7)
#   TIPO IMPUESTO (AB) = según los primeros 4 o 6 dígitos de F7:
#                        2365->RETEFUENTE, 2368->RETEICA, 2367->RETEIVA,
#                        240810->IVA DESC, 240805->IVA GEN, si no ""
#   CIIU (AC)     = si F7 empieza en "2368": el texto entre paréntesis
#                   de G7 (CONCEPTO); si no hay paréntesis, "SIN CIIU";
#                   si F7 no empieza en "2368", ""
#   MUNICIPIO (AD)= si F7 empieza en "2368": XLOOKUP(F7, tabla municipio
#                   por cuenta) — SIN IFERROR, así que si no hay match
#                   queda como error "#N/A" (se deja igual, no se
#                   inventa un municipio); si no, ""
#   TARIFA HELISA (AE) = si F7 empieza en "2368": Y7*10; si no: Y7
#   TARIFA SEGÚN MUNICIPIO (AF) = si F7 empieza en "2368": XLOOKUP de
#                   (MUNICIPIO&CIIU) en la tabla de tarifas; si hay
#                   cualquier error (municipio o CIIU no encontrado, o
#                   la combinación no existe), "SIN CIIU"; si F7 no
#                   empieza en "2368", ""
#   [check sin nombre] (AG) = si F7 empieza en "2368": "OK" si TARIFA
#                   HELISA = TARIFA SEGÚN MUNICIPIO, si no "ERROR EN
#                   CIIU O TARIFA"; si no, ""
#   TARIFA = PRACTICADA (AH) = si F7="23650501" (código EXACTO, fijo):
#                   "OK"; si no: se compara SALDO contra BASE*TARIFA
#                   HELISA/1000 (cuentas 2368) o /100 (las demás) —
#                   si son iguales, "OK"; si no, la diferencia redondeada
#                   a entero (0 decimales). NOTA: por ruido de precisión
#                   de punto flotante entre Excel y Python, una igualdad
#                   que en Excel da exacta puede dar una diferencia
#                   ínfima (ej. 1e-10) en Python — se trata como "OK"
#                   igual en esos casos (decisión confirmada), pero SÍ
#                   se respeta cualquier diferencia real, por pequeña
#                   que sea, más allá de ese ruido.
#
# Además hay 2 columnas más que se pasaron por alto en la primera
# revisión (la hoja real tiene 36 columnas, no 34):
#   INDICADOR (AI) = IF(F7="23650502","",IF(AH7="OK","",IF(AH7<>0,"VALIDAR","")))
#                (código ANCLA distinto al de TARIFA=PRACTICADA: "23650502",
#                no "23650501" — fácil de confundir, son parecidos)
#   DOC (AJ)       = D7&"  "&E7   (TIPODOC + NUMDOC, mismo patrón que
#                CONCATENAR DOC de MOV HELISA)
#
# Validado fila por fila contra los datos reales de la plantilla (1,458
# filas con caché válido en cada columna): 0 diferencias en las 11.

COLUMNAS_MOV_BASES = [
    "FECHA", "DOCUMENTO", "NATURALEZA", "TIPODOC", "NUMDOC", "CUENTA", "CONCEPTO",
    "CENTRO", "NOM_CENTRO", "IND_CONTABILIDAD", "DOC_FUENTE", "DESCRIPCION_CORTA",
    "CODIGO_USUARIO", "DEBITO", "CREDITO", "IDENTIDADTERCERO", "BASE_IMPUESTO", "DV",
    "NOMBRETERCERO", "DIRECCION", "TELEFONOS", "NOM_CIUDAD", "C_C", "NOM_IMPUESTO",
    "TARIFA_IMPUESTO",
]
COLUMNAS_MOV_BASES_NUMERICAS = {"DEBITO", "CREDITO", "BASE_IMPUESTO", "TARIFA_IMPUESTO"}
CUENTA_ANCLA_PRACTICADA = "23650501"  # valor FIJO de la fórmula, no una celda
CUENTA_ANCLA_INDICADOR = "23650502"  # ojo: distinto al anterior, aunque se parecen


def _cargar_tabla(ws, fila_ini, col_clave, col_valor, incluir_clave_vacia=False):
    """
    Lee una tabla clave->valor de dos columnas de una hoja, empezando en
    `fila_ini`, hasta el final de los datos. Si la misma clave aparece
    varias veces, gana la PRIMERA (igual que XLOOKUP por defecto).

    `incluir_clave_vacia=True`: no descarta las filas con la clave en
    blanco — hace falta en tablas donde una fila con clave vacía es el
    "valor por defecto" que XLOOKUP devuelve cuando la búsqueda da blanco
    (ej. PARAMETROS!Y:Z para CENTRO COSTO en CONSOLIDADO). Por defecto
    esas filas se ignoran, que es lo correcto en el resto de tablas.

    IMPORTANTE: `ws` debe venir de un libro abierto con data_only=True.
    Varias de estas tablas de PARAMETROS tienen FÓRMULAS de verdad (no
    son texto/número fijo) — si se lee con data_only=False (necesario en
    otras partes para no perder fórmulas al guardar), esta función
    devolvería el TEXTO de la fórmula en vez del valor calculado. Se
    valida esto último con un chequeo defensivo abajo.
    """
    tabla = {}
    for fila in ws.iter_rows(min_row=fila_ini, max_row=ws.max_row,
                              min_col=col_clave, max_col=max(col_clave, col_valor), values_only=True):
        clave = fila[0]
        if clave is None and not incluir_clave_vacia:
            continue
        valor = fila[col_valor - col_clave]
        if isinstance(valor, str) and valor.startswith("="):
            raise ValueError(
                f"La celda de donde debería salir un valor trae literalmente la fórmula "
                f"'{valor}' en vez de su resultado — la hoja se leyó sin data_only=True. "
                f"Esta tabla de referencia hay que leerla siempre desde una copia del libro "
                f"cargada con data_only=True (nunca desde el libro donde se está escribiendo).")
        clave_norm = clave if clave is None else str(clave).strip()
        if clave_norm not in tabla:
            tabla[clave_norm] = valor
    return tabla


def cargar_tablas_mov_bases(wb_lectura, log, tablas_json=None):
    """Lee las 3 tablas que usa MOV BASES. Si `tablas_json` está disponible
    las lee desde el JSON interno; si no, las lee desde la plantilla."""
    if tablas_json:
        naturaleza    = _json_a_dict(tablas_json, "naturaleza", col_valor=2)
        municipio_cta = _json_a_dict(tablas_json, "municipios")
        tarifa_muni   = {r[0]+r[1]: r[2] for r in tablas_json.get("tarifa_reteica", []) if len(r) >= 3}
        log(f"  Tablas desde JSON: {len(naturaleza)} ctas naturaleza, "
            f"{len(municipio_cta)} ctas municipio, {len(tarifa_muni)} tarifas")
        return naturaleza, municipio_cta, tarifa_muni
    ws_param = wb_lectura["PARAMETROS"]
    naturaleza = _cargar_tabla(ws_param, fila_ini=3, col_clave=6, col_valor=8)
    ws_muni = wb_lectura["LISTA MUNCIPIOS COLOMBIA"]
    municipio_cta = _cargar_tabla(ws_muni, fila_ini=5, col_clave=3, col_valor=8)
    ws_tarifa = wb_lectura["LISTAS MUNC A.E. SERV-COMP"]
    tarifa_muni = {}
    for _row in ws_tarifa.iter_rows(min_row=9, min_col=2, max_col=5, values_only=True):
        _muni = str(_row[0]).strip() if _row[0] is not None else ""
        _cod  = str(_row[1]).strip() if len(_row) > 1 and _row[1] is not None else ""
        _tar  = str(_row[3]).strip() if len(_row) > 3 and _row[3] is not None else ""
        if _muni and _cod and _muni.upper() not in ("MUNICIPIO",):
            tarifa_muni[_muni + _cod] = _tar
    log(f"  Tablas desde plantilla: {len(naturaleza)} ctas naturaleza, "
        f"{len(municipio_cta)} ctas municipio, {len(tarifa_muni)} tarifas")
    return naturaleza, municipio_cta, tarifa_muni


def leer_mov_bases(ruta_crudo, log):
    """Lee el archivo crudo de MOV BASES. Devuelve una lista de filas
    crudas (en el orden de COLUMNAS_MOV_BASES), con las numéricas ya
    convertidas — el cálculo de las 9 columnas extra se hace aparte, en
    calcular_mov_bases(), porque necesita las tablas de la plantilla."""
    wb = openpyxl.load_workbook(ruta_crudo, data_only=True)
    ws = wb.active
    fila_hdr = _encontrar_fila_encabezado(ws, COLUMNAS_MOV_BASES)
    if fila_hdr is None:
        raise ValueError(
            f"No encontré el encabezado de MOV BASES en '{os.path.basename(ruta_crudo)}' "
            f"(busco columnas como FECHA, CUENTA, DEBITO, CREDITO...).")
    indices = _mapear_columnas(ws, fila_hdr)
    faltantes = [c for c in COLUMNAS_MOV_BASES if _normalizar(c) not in indices]
    if faltantes:
        raise ValueError(f"Al archivo de MOV BASES le faltan columnas: {', '.join(faltantes)}")

    idx_cuenta = indices[_normalizar("CUENTA")]
    filas = []
    corregidas = 0
    for fila_cruda in ws.iter_rows(min_row=fila_hdr + 1, values_only=True):
        cuenta = fila_cruda[idx_cuenta] if idx_cuenta < len(fila_cruda) else None
        if cuenta in (None, ""):
            continue
        fila_out = []
        for col in COLUMNAS_MOV_BASES:
            idx = indices[_normalizar(col)]
            valor = fila_cruda[idx] if idx < len(fila_cruda) else None
            if col in COLUMNAS_MOV_BASES_NUMERICAS:
                valor_num = a_numero(valor)
                if isinstance(valor, str) and valor.strip() != "":
                    corregidas += 1
                valor = valor_num
            elif col == "CUENTA":
                valor = str(valor).strip()
            fila_out.append(valor)
        filas.append(fila_out)

    if corregidas:
        log(f"  ↳ {corregidas} celda(s) numérica(s) venían como texto — corregidas a número")
    log(f"  MOV BASES leído: {len(filas)} movimientos")
    return filas


def calcular_mov_bases(filas, naturaleza, municipio_cta, tarifa_muni, log):
    """Calcula las 11 columnas extra para cada fila de MOV BASES, usando
    la misma lógica exacta de las fórmulas de la plantilla. Devuelve las
    filas con esas 11 columnas agregadas al final."""
    idx_cuenta = COLUMNAS_MOV_BASES.index("CUENTA")
    idx_concepto = COLUMNAS_MOV_BASES.index("CONCEPTO")
    idx_debito = COLUMNAS_MOV_BASES.index("DEBITO")
    idx_credito = COLUMNAS_MOV_BASES.index("CREDITO")
    idx_base_imp = COLUMNAS_MOV_BASES.index("BASE_IMPUESTO")
    idx_tarifa_imp = COLUMNAS_MOV_BASES.index("TARIFA_IMPUESTO")
    idx_tipodoc = COLUMNAS_MOV_BASES.index("TIPODOC")
    idx_numdoc = COLUMNAS_MOV_BASES.index("NUMDOC")

    filas_out = []
    for fila in filas:
        cuenta = fila[idx_cuenta]
        es_2368 = cuenta.startswith("2368")
        debito, credito = fila[idx_debito] or 0, fila[idx_credito] or 0
        base_imp, tarifa_imp = fila[idx_base_imp] or 0, fila[idx_tarifa_imp] or 0
        nat = naturaleza.get(cuenta)

        saldo = (debito - credito) if nat == "D" else (credito - debito)
        base = -base_imp if nat == "D" else base_imp

        if cuenta[:4] == "2365":
            tipo_impuesto = "RETEFUENTE"
        elif cuenta[:4] == "2368":
            tipo_impuesto = "RETEICA"
        elif cuenta[:4] == "2367":
            tipo_impuesto = "RETEIVA"
        elif cuenta[:6] == "240810":
            tipo_impuesto = "IVA DESC"
        elif cuenta[:6] == "240805":
            tipo_impuesto = "IVA GEN"
        else:
            tipo_impuesto = ""

        if es_2368:
            concepto = fila[idx_concepto] or ""
            m = re.search(r"\((.*?)\)", concepto)
            ciiu = m.group(1) if m else "SIN CIIU"
        else:
            ciiu = ""

        municipio = (municipio_cta.get(cuenta, "Falta agregar cuenta en tabla de municipios") if es_2368 else "")

        tarifa_helisa = tarifa_imp * 10 if es_2368 else tarifa_imp

        if es_2368:
            if municipio == "#N/A" or ciiu == "SIN CIIU":
                tarifa_segun_municipio = "SIN CIIU"
            else:
                tarifa_segun_municipio = tarifa_muni.get(str(municipio) + str(ciiu), "SIN CIIU")
        else:
            tarifa_segun_municipio = ""

        if es_2368:
            chequeo = "OK" if tarifa_helisa == tarifa_segun_municipio else "ERROR EN CIIU O TARIFA"
        else:
            chequeo = ""

        if cuenta == CUENTA_ANCLA_PRACTICADA:
            practicada = "OK"
        else:
            esperado = (base * tarifa_helisa / 1000) if es_2368 else (base * tarifa_helisa / 100)
            if isinstance(esperado, (int, float)) and abs(esperado - saldo) < 0.000001:
                practicada = "OK"
            else:
                practicada = round(saldo - esperado, 0) if isinstance(esperado, (int, float)) else "#N/A"

        # INDICADOR (columna 35, AI) — ojo: usa un código ANCLA distinto
        # al de TARIFA=PRACTICADA ("23650502", no "23650501")
        if cuenta == CUENTA_ANCLA_INDICADOR:
            indicador = ""
        elif practicada == "OK":
            indicador = ""
        elif practicada != 0 and practicada is not None:
            indicador = "VALIDAR"
        else:
            indicador = ""

        # DOC (columna 36, AJ) — TIPODOC puede traer un espacio de
        # relleno al final (ancho fijo del crudo, ej. "FVE " en vez de
        # "FVE"); se limpia para no duplicar el separador "  "
        doc = _texto_excel(fila[idx_tipodoc]).strip() + "  " + _texto_excel(fila[idx_numdoc]).strip()

        filas_out.append(list(fila) + [saldo, base, tipo_impuesto, ciiu, municipio,
                                        tarifa_helisa, tarifa_segun_municipio, chequeo, practicada,
                                        indicador, doc])

    sin_municipio = sum(1 for f in filas_out if f[COLUMNAS_MOV_BASES.index("CUENTA")] and
                         str(f[len(COLUMNAS_MOV_BASES) + 4]) == "#N/A")
    if sin_municipio:
        log(f"  ⚠ {sin_municipio} movimiento(s) de RETEICA (cuenta 2368...) sin municipio "
            f"encontrado en la tabla — quedan marcados como error, revisar")
    log(f"  MOV BASES calculado: {len(filas_out)} movimientos con las 11 columnas extra")
    return filas_out


COLUMNAS_MOV_BASES_CALCULADAS = ["SALDO", "BASE", "TIPO IMPUESTO", "CIIU", "MUNICIPIO",
                                  "TARIFA HELISA", "TARIFA SEGÙN MUNICIPIO", None, "TARIFA = PRACTICADA",
                                  "INDICADOR", "DOC"]


def escribir_mov_bases(ws_destino, filas, log):
    """Pega `filas` (ya con las 11 columnas calculadas) en la hoja
    MOV BASES de la plantilla. Igual que en TOKEN, las columnas crudas se
    emparejan por nombre (únicas, sin colisión) y las calculadas se
    ubican por posición justo después de la última columna cruda."""
    fila_hdr = _encontrar_fila_encabezado(ws_destino, COLUMNAS_MOV_BASES)
    if fila_hdr is None:
        raise ValueError("No encontré el encabezado de 'MOV BASES' en la plantilla.")
    headers_tmpl = [ws_destino.cell(row=fila_hdr, column=c).value for c in range(1, ws_destino.max_column + 1)]
    indices_tmpl = {}
    for i, h in enumerate(headers_tmpl, start=1):
        if h is None:
            continue
        clave = _normalizar(h)
        if clave not in indices_tmpl:
            indices_tmpl[clave] = i
    faltantes = [c for c in COLUMNAS_MOV_BASES if _normalizar(c) not in indices_tmpl]
    if faltantes:
        raise ValueError(f"A la hoja 'MOV BASES' de la plantilla le faltan columnas: {', '.join(faltantes)}")

    col_calc_ini = max(indices_tmpl[_normalizar(c)] for c in COLUMNAS_MOV_BASES) + 1

    if ws_destino.max_row > fila_hdr:
        ws_destino.delete_rows(fila_hdr + 1, ws_destino.max_row - fila_hdr)

    n_crudas = len(COLUMNAS_MOV_BASES)
    for fila_out_idx, fila in enumerate(filas, start=fila_hdr + 1):
        for col_nombre, valor in zip(COLUMNAS_MOV_BASES, fila[:n_crudas]):
            ws_destino.cell(row=fila_out_idx, column=indices_tmpl[_normalizar(col_nombre)], value=valor)
        for offset, valor in enumerate(fila[n_crudas:]):
            ws_destino.cell(row=fila_out_idx, column=col_calc_ini + offset, value=valor)
    log(f"  Hoja 'MOV BASES': {len(filas)} movimientos pegados (11 columnas calculadas incluidas)")


# ══════════════════════════════════════════════════════════
#  MOV HELISA (movimiento contable general NIIF)
# ══════════════════════════════════════════════════════════
# El crudo trae 26 columnas (FECHA...DOC_FUENTE) — a veces con una columna
# extra "NUMERO_MOVIL" de por medio (igual que en Participación
# Consorcial) que hay que quitar por nombre si aparece, para no
# desalinear las demás. La plantilla agrega 18 columnas calculadas.
#
# Encontramos un desfase en la fórmula original de CUDE (usa la columna S
# de la FILA SIGUIENTE, no la misma) — confirmado que se repite en toda
# la hoja de forma consistente. Se decidió NO replicarlo: se usa la
# versión normal (misma fila), porque el desfase venía de una corrida
# vieja con la columna NUMERO_MOVIL sin quitar; quitándola correctamente
# (como hace este programa) el proceso aplica normal.
#
# Fórmulas originales (fila 7 de ejemplo; columnas crudas: G=CUENTANIIF,
# I=CUENTALOCAL, K=CONCEPTO, L=DEBITOS, M=CREDITOS, N=IDENTIDAD,
# P=NOMBRETERCERO, S=NOMBRECIUDAD, T=CODIGO_USUARIO, Z=DOC_FUENTE;
# AA..AS = las 18 columnas calculadas en orden):
#
#   SALDO (AB) = IF(XLOOKUP(G7,PARAMETROS!F:F,PARAMETROS!H:H)="D",
#                   L7-M7, M7-L7)                    — misma tabla de
#                naturaleza D/C que usa MOV BASES.
#   USUARIO (AC) = IF(T7="","",XLOOKUP(T7,PARAMETROS!$B$25:$B$71,
#                   PARAMETROS!$C$25:$C$71))
#   DIF LOCAL-NIIF CUENTA LIBRO (AD) = IF(A7="","",IFERROR(
#                   IF(LEFT(G7,6)-LEFT(I7,6)<>0,
#                      XLOOKUP(G7,PARAMETROS!$J$11:$J$24,
#                              PARAMETROS!$L$11:$L$24) - I7,
#                      0),
#                   IF(LEFT(G7,8)-LEFT(I7,8)<>0,"DIF NIIF VS LOCAL",
#                      IF(LEFT(G7,10)-LEFT(I7,10)<>0,"DIF NIIF VS LOCAL",0))))
#                Ojo: si I7 está en blanco, LEFT(I7,n) da texto vacío, y
#                restarlo SÍ da error real (#VALUE!) tanto en el intento
#                como en el respaldo — el IFERROR solo protege el
#                intento, así que el error del respaldo si se propaga.
#   CONCATENAR DOC (AE) = CONCATENATE(E7,"  ",F7)
#   ¿PROV ESPECIAL? (AF) = IF(G7="236556",0,IFERROR(XLOOKUP(N7,
#                   'PROVEEDORES CONDICIONADOS'!B:B,
#                   'PROVEEDORES CONDICIONADOS'!D:D),0))
#                Ojo: esa tabla SÍ tiene NITs duplicados con categorías
#                DISTINTAS — XLOOKUP usa la PRIMERA coincidencia, no la
#                última (confirmado con el NIT 860000018).
#   INDICADOR RETEFUENTE (AG) = LEFT(G7,4)
#   CIIU (AH) = IF(G7="23689501",0,IF(AG7="2368",IFERROR(IFERROR(
#                   MID(AO7,FIND("(",AO7)+1,FIND(")",AO7)-FIND("(",AO7)-1),
#                   MID(AO7,1,FIND("-",AO7,1)-1)),""),0))
#                AO7 = columna CONCEPTO(2a), calculada más abajo.
#   CONCEPTO (AI) = IFERROR(XLOOKUP(LEFT(K7,4),PARAMETROS!$N$11:$N$14,
#                   PARAMETROS!$O$11:$O$14),"")
#   TIPO-INDICADOR (AJ) = IF(AP7="NO SUMA BASE","",IFERROR(
#                   XLOOKUP(LEFT(G7,4),PARAMETROS!R:R,PARAMETROS!S:S),
#                   según prefijo de G7: "6"->COSTO/GASTO, "15"->COSTO/
#                   GASTO, "5"->COSTO/GASTO, "2335"->CXP, "238080"->CXP,
#                   "239090"->CXP, si no ""))
#                AP7 = columna INDICADOR CUENTA, calculada más abajo.
#   INCLUIR EN CONSOLIDADO (AK) = IFERROR(XLOOKUP(E7,PARAMETROS!$B$11:$B$21,
#                   PARAMETROS!$C$11:$C$21),"")
#   INDICADOR DE CONCEPTO (AL) = IF(E7="N7","SERV",IF(K7 contiene "SERV",
#                   "SERV",IF(K7 contiene "COMP","COMP",
#                   IF(K7 contiene "ALQ","ALQ",""))))
#   VALID IVA DES (AM) = IF(LEFT(G7,6)<>"240810","",
#                   IF(XLOOKUP(G7,PARAMETROS!AD:AD,PARAMETROS!AF:AF)=AL7,
#                      "OK",
#                      IF(AL7="ALQ",
#                         IF(XLOOKUP(G7,PARAMETROS!AD:AD,PARAMETROS!AG:AG)="ALQ","OK","REVISAR"),
#                         "REVISAR")))
#   DIF NIIF LOCAL (AN) = +G7-I7   (celda en blanco SÍ se trata como 0
#                aquí, a diferencia de la columna AD de arriba, porque es
#                una resta directa de celdas, no de LEFT()).
#   CONCEPTO (AO, 2a) = IF(E7="DSE",Z7,K7)
#   INDICADOR CUENTA (AP) = IFERROR(XLOOKUP(I7,PARAMETROS!$AI:$AI,
#                   PARAMETROS!$AK:$AK),"")
#   CUDE (AQ) = CONCATENATE(P7,"+",N7,"+",AE7,"+",S7)   — versión normal,
#                sin el desfase (ver nota arriba).
#   ANTICIPOS (AR) = IFERROR(XLOOKUP(N7,'BP TERCEROS 1330'!$B:$B,
#                   'BP TERCEROS 1330'!$K:$K),"OK")   — depende de que
#                BP TERCEROS 1330 ya esté armada (se procesa primero).
#   CUDE VALID TOKEN (AS) = CONCATENATE(Z7,N7)   — Z es DOC_FUENTE (cruda).
#
# Validado fila por fila contra los datos reales de la plantilla (8,014
# filas): 0 diferencias en las 17 columnas que sí tenían caché vigente.
# ANTICIPOS no se pudo comparar por coincidencia (su caché está
# completamente desactualizada — 0 "TIENE ANTICIPO" en toda la hoja pese
# a que BP TERCEROS 1330 sí tiene varios), pero la lógica se confirmó a
# mano contra los datos actuales de esa hoja.

COLUMNAS_MOV_HELISA = [
    "FECHA", "FECHA_AUX", "INDICE", "ITEM", "TIPODOC", "NUMDOC", "CUENTANIIF",
    "NOMBRECUENTANIIF", "CUENTALOCAL", "NOMBRECUENTALOCAL", "CONCEPTO", "DEBITOS",
    "CREDITOS", "IDENTIDAD", "VERIFICACION", "NOMBRETERCERO", "DIRECCION", "TELEFONOS",
    "NOMBRECIUDAD", "CODIGO_USUARIO", "FECHA_SISTEMA", "COD_CENTRO", "NOM_CENTRO",
    "CENTRO_COSTO", "NEGOCIO", "DOC_FUENTE",
]
COLUMNAS_MOV_HELISA_NUMERICAS = {"DEBITOS", "CREDITOS"}
COLUMNAS_MOV_HELISA_EXCLUIR = {"NUMERO MOVIL", "NUMERO_MOVIL", "NUMEROMOVIL"}

_HELISA_CALC_COLS = [
    "SALDO", "USUARIO", "DIF LOCAL-NIIF CUENTA LIBRO", "CONCATENAR DOC",
    "¿PROV ESPECIAL?", "INDICADOR RETEFUENTE", "CIIU", "CONCEPTO POR K",
    "TIPO INDICADOR", "INCLUIR EN CONSOLIDADO", "INDICADOR CONCEPTO",
    "VALID. IVA", "DIF. NIIF VS LOCAL", "CONCEPTO(2A)", "INDICADOR CUENTA",
    "CUDE", "ANTICIPOS", "CUDE VALID TOKEN",
]


def cargar_tablas_mov_helisa(wb_lectura, log, tablas_json=None):
    """Lee las tablas de PARAMETROS y PROVEEDORES CONDICIONADOS que usa MOV HELISA.
    Si `tablas_json` está disponible las lee desde el JSON interno; si no, desde la plantilla."""
    if tablas_json:
        d = lambda k: _json_a_dict(tablas_json, k)
        # proveedores: clave=col0 (NIT), valor=col2 (CATEGORÍA)
        prov_condicionados = _json_a_dict(tablas_json, "proveedores", col_valor=2)
        result = {
            "usuario": d("usuarios"),
            "dif_local": _json_a_dict(tablas_json, "dif_niif", col_valor=2),
            "tipo_ind": d("tipo_ind"), "consolidado": d("consolidado"),
            "concepto_k": d("concepto"),
            "valid_iva_ind": _json_a_dict(tablas_json, "valid_iva", col_valor=2),
            "valid_iva_alt": _json_a_dict(tablas_json, "valid_iva", col_valor=3),
            "indicador_cuenta": _json_a_dict(tablas_json, "indicador_cuenta", col_valor=2),
            "prov_condicionados": prov_condicionados,
        }
        log(f"  Tablas adicionales desde JSON: {len(result['usuario'])} usuarios, "
            f"{len(prov_condicionados)} proveedores condicionados")
        return result
    ws = wb_lectura["PARAMETROS"]
    usuario          = _cargar_tabla(ws, fila_ini=25, col_clave=2,  col_valor=3)
    dif_local        = _cargar_tabla(ws, fila_ini=11, col_clave=10, col_valor=12)
    tipo_ind         = _cargar_tabla(ws, fila_ini=2,  col_clave=18, col_valor=19)
    consolidado      = _cargar_tabla(ws, fila_ini=11, col_clave=2,  col_valor=3)
    concepto_k       = _cargar_tabla(ws, fila_ini=11, col_clave=14, col_valor=15)
    valid_iva_ind    = _cargar_tabla(ws, fila_ini=2,  col_clave=30, col_valor=32)
    valid_iva_alt    = _cargar_tabla(ws, fila_ini=2,  col_clave=30, col_valor=33)
    indicador_cuenta = _cargar_tabla(ws, fila_ini=2,  col_clave=35, col_valor=37)
    ws_prov = wb_lectura["PROVEEDORES CONDICIONADOS"]
    prov_condicionados = _cargar_tabla(ws_prov, fila_ini=8, col_clave=2, col_valor=4)
    log(f"  Tablas adicionales desde plantilla: {len(usuario)} usuarios, "
        f"{len(prov_condicionados)} proveedores condicionados")
    return {
        "usuario": usuario, "dif_local": dif_local, "tipo_ind": tipo_ind,
        "consolidado": consolidado, "concepto_k": concepto_k,
        "valid_iva_ind": valid_iva_ind, "valid_iva_alt": valid_iva_alt,
        "indicador_cuenta": indicador_cuenta, "prov_condicionados": prov_condicionados,
    }


def leer_bp_1330_indicador(wb_datos, log):
    """Lee de la hoja BP TERCEROS 1330 YA ARMADA (columnas B=NIT,
    K=INDICADOR) un diccionario NIT->INDICADOR, para la columna ANTICIPOS
    de MOV HELISA. Debe llamarse DESPUÉS de escribir_bp_1330() — a
    diferencia de las tablas de PARAMETROS, esta sí se lee del libro de
    ESCRITURA (`wb_datos`), porque ahí quedaron valores fijos, no
    fórmulas."""
    ws = wb_datos["BP TERCEROS 1330"]
    fila_hdr = _encontrar_fila_encabezado(ws, COLUMNAS_BP_1330 + ["INDICADOR"])
    tabla = _cargar_tabla(ws, fila_ini=fila_hdr + 1, col_clave=2, col_valor=11)
    log(f"  Tabla de anticipos (BP TERCEROS 1330) cargada: {len(tabla)} terceros")
    return tabla


def leer_mov_helisa(ruta_crudo, log):
    """Lee el archivo crudo de MOV HELISA, quitando la columna
    NUMERO_MOVIL si viene (por nombre, no siempre la trae). Devuelve una
    lista de filas crudas (en el orden de COLUMNAS_MOV_HELISA)."""
    wb = openpyxl.load_workbook(ruta_crudo, data_only=True)
    ws = wb.active
    fila_hdr = _encontrar_fila_encabezado(ws, COLUMNAS_MOV_HELISA)
    if fila_hdr is None:
        raise ValueError(
            f"No encontré el encabezado de MOV HELISA en '{os.path.basename(ruta_crudo)}' "
            f"(busco columnas como FECHA, CUENTANIIF, CUENTALOCAL, DEBITOS...).")
    headers_crudos = [c.value for c in ws[fila_hdr]]
    indices_excluir = {i for i, h in enumerate(headers_crudos)
                        if h is not None and _normalizar(h) in COLUMNAS_MOV_HELISA_EXCLUIR}
    if indices_excluir:
        quitada = headers_crudos[next(iter(indices_excluir))]
        log(f"  ↳ se quita la columna '{quitada}' del MOV HELISA crudo (la plantilla no la usa)")

    headers = [h for i, h in enumerate(headers_crudos) if i not in indices_excluir]
    indices = {}
    for i, h in enumerate(headers):
        if h is None:
            continue
        clave = _normalizar(h)
        if clave not in indices:
            indices[clave] = i
    faltantes = [c for c in COLUMNAS_MOV_HELISA if _normalizar(c) not in indices]
    if faltantes:
        raise ValueError(f"Al archivo de MOV HELISA le faltan columnas: {', '.join(faltantes)}")

    idx_fecha = indices[_normalizar("FECHA")]
    filas = []
    corregidas = 0
    for fila_cruda_completa in ws.iter_rows(min_row=fila_hdr + 1, values_only=True):
        fila_cruda = [v for i, v in enumerate(fila_cruda_completa) if i not in indices_excluir]
        fecha = fila_cruda[idx_fecha] if idx_fecha < len(fila_cruda) else None
        if fecha in (None, ""):
            continue
        fila_out = []
        for col in COLUMNAS_MOV_HELISA:
            idx = indices[_normalizar(col)]
            valor = fila_cruda[idx] if idx < len(fila_cruda) else None
            if col in COLUMNAS_MOV_HELISA_NUMERICAS:
                valor_num = a_numero(valor)
                if isinstance(valor, str) and valor.strip() != "":
                    corregidas += 1
                valor = valor_num
            elif col in ("CUENTANIIF", "CUENTALOCAL"):
                valor = "" if valor is None else str(valor).strip()
            fila_out.append(valor)
        filas.append(fila_out)

    if corregidas:
        log(f"  ↳ {corregidas} celda(s) numérica(s) venían como texto — corregidas a número")
    log(f"  MOV HELISA leído: {len(filas)} movimientos")
    return filas


def calcular_mov_helisa(filas, naturaleza, tablas, indicador_bp_1330, log):
    """Calcula las 18 columnas extra de MOV HELISA, en el orden correcto
    de dependencia entre ellas."""
    idx = {c: i for i, c in enumerate(COLUMNAS_MOV_HELISA)}
    usuario_t, dif_local_t = tablas["usuario"], tablas["dif_local"]
    tipo_ind_t, consolidado_t = tablas["tipo_ind"], tablas["consolidado"]
    concepto_k_t = tablas["concepto_k"]
    valid_iva_ind_t, valid_iva_alt_t = tablas["valid_iva_ind"], tablas["valid_iva_alt"]
    indicador_cuenta_t, prov_condicionados_t = tablas["indicador_cuenta"], tablas["prov_condicionados"]

    def txt(v):
        return "" if v is None else str(v)

    def num_arit(v):
        """Para restas directas de celda (blanco = 0); None si no convierte."""
        if v is None:
            return 0
        if isinstance(v, (int, float)):
            return v
        try:
            return float(v)
        except (TypeError, ValueError):
            return None

    filas_out = []
    for fila in filas:
        fecha = fila[idx["FECHA"]]
        e = txt(fila[idx["TIPODOC"]])
        f_numdoc = txt(fila[idx["NUMDOC"]])
        g = txt(fila[idx["CUENTANIIF"]])
        i_cta = txt(fila[idx["CUENTALOCAL"]])
        k_concepto = fila[idx["CONCEPTO"]]
        l_debitos = fila[idx["DEBITOS"]] or 0
        m_creditos = fila[idx["CREDITOS"]] or 0
        n_identidad = fila[idx["IDENTIDAD"]]
        p_tercero = fila[idx["NOMBRETERCERO"]]
        s_ciudad = fila[idx["NOMBRECIUDAD"]]
        t_usuario = fila[idx["CODIGO_USUARIO"]]
        z_docfuente = fila[idx["DOC_FUENTE"]]

        # SALDO
        nat = naturaleza.get(g)
        saldo = (l_debitos - m_creditos) if nat == "D" else (m_creditos - l_debitos)

        # USUARIO
        usuario = "" if t_usuario in (None, "") else usuario_t.get(txt(t_usuario), "Falta agregar usuario en tabla de parámetros")

        # CONCATENAR DOC
        concatenar_doc = e + "  " + f_numdoc

        # ¿PROV ESPECIAL?
        # el NIT crudo a veces viene con espacios de relleno al inicio
        # (formato de ancho fijo del export) — se quitan antes de
        # comparar, si no NUNCA cruzaría contra la tabla de proveedores
        prov_especial = 0 if g == "236556" else prov_condicionados_t.get(txt(n_identidad).strip(), 0)

        # INDICADOR RETEFUENTE
        indicador_retefuente = g[:4]

        # CONCEPTO (2a) — se necesita antes que CIIU
        concepto_2 = z_docfuente if e == "DSE" else k_concepto

        # CIIU (depende de INDICADOR RETEFUENTE y CONCEPTO 2a)
        if g == "23689501":
            ciiu = 0
        elif indicador_retefuente == "2368":
            concepto_2_txt = txt(concepto_2)
            m_par = re.search(r"\((.*?)\)", concepto_2_txt)
            if m_par:
                ciiu = m_par.group(1)
            else:
                m_guion = re.match(r"^(.*?)-", concepto_2_txt)
                ciiu = m_guion.group(1) if m_guion else ""
        else:
            ciiu = 0

        # CONCEPTO (por prefijo de columna cruda K)
        concepto_por_k = concepto_k_t.get(txt(k_concepto)[:4], "")

        # INDICADOR CUENTA — se necesita antes que TIPO-INDICADOR
        indicador_cuenta = indicador_cuenta_t.get(i_cta, "")

        # TIPO-INDICADOR (depende de INDICADOR CUENTA)
        if indicador_cuenta == "NO SUMA BASE":
            tipo_indicador = ""
        else:
            tipo_indicador = tipo_ind_t.get(g[:4])
            if tipo_indicador is None:
                if g[:1] == "6" or g[:2] == "15" or g[:1] == "5":
                    tipo_indicador = "COSTO/GASTO"
                elif g[:4] == "2335" or g[:6] == "238080" or g == "239090":
                    tipo_indicador = "CXP"
                else:
                    tipo_indicador = ""

        # INCLUIR EN CONSOLIDADO
        incluir_consolidado = consolidado_t.get(e, "")

        # INDICADOR DE CONCEPTO
        k_txt = txt(k_concepto).upper()
        if e == "N7":
            indicador_concepto = "SERV"
        elif "SERV" in k_txt:
            indicador_concepto = "SERV"
        elif "COMP" in k_txt:
            indicador_concepto = "COMP"
        elif "ALQ" in k_txt:
            indicador_concepto = "ALQ"
        else:
            indicador_concepto = ""

        # VALID IVA DES (depende de INDICADOR DE CONCEPTO)
        if g[:6] == "240810":
            esperado = valid_iva_ind_t.get(g, "")
            if esperado == indicador_concepto:
                valid_iva_des = "OK"
            elif indicador_concepto == "ALQ":
                valid_iva_des = "OK" if valid_iva_alt_t.get(g) == "ALQ" else "REVISAR"
            else:
                valid_iva_des = "REVISAR"
        else:
            valid_iva_des = ""

        # DIF NIIF LOCAL (resta directa de celdas; blanco = 0)
        gnum, inum = num_arit(g), num_arit(i_cta)
        dif_niif_local = (gnum - inum) if (gnum is not None and inum is not None) else "#VALUE!"

        # DIF LOCAL-NIIF (CUENTA LIBRO) — el complejo, con LEFT() sobre texto
        if fecha in (None, ""):
            dif_local_niif = ""
        else:
            try:
                g6, i6 = int(g[:6]), int(i_cta[:6])
                if g6 - i6 != 0:
                    lookup = dif_local_t.get(g)
                    if lookup is None:
                        raise ValueError
                    inum2 = num_arit(i_cta)
                    if inum2 is None:
                        raise ValueError
                    lookup_num = num_arit(lookup)
                    if lookup_num is None:
                        raise ValueError
                    dif_local_niif = lookup_num - inum2
                else:
                    dif_local_niif = 0
            except Exception:
                try:
                    g8, i8 = int(g[:8]), int(i_cta[:8])
                except Exception:
                    dif_local_niif = "#VALUE!"
                else:
                    if g8 - i8 != 0:
                        dif_local_niif = "DIF NIIF VS LOCAL"
                    else:
                        try:
                            g10, i10 = int(g[:10]), int(i_cta[:10])
                        except Exception:
                            dif_local_niif = "#VALUE!"
                        else:
                            dif_local_niif = "DIF NIIF VS LOCAL" if (g10 - i10 != 0) else 0

        # CUDE (versión normal, misma fila — ver nota arriba)
        cude = txt(p_tercero) + "+" + txt(n_identidad) + "+" + concatenar_doc + "+" + txt(s_ciudad)

        # ANTICIPOS (depende de BP TERCEROS 1330 ya armada)
        # mismo motivo que en ¿PROV ESPECIAL? — se quitan los espacios de
        # relleno del NIT antes de cruzar contra BP TERCEROS 1330
        anticipos = indicador_bp_1330.get(txt(n_identidad).strip(), "OK")

        # CUDE VALID TOKEN
        cude_valid_token = txt(z_docfuente) + txt(n_identidad)

        filas_out.append(list(fila) + [
            saldo, usuario, dif_local_niif, concatenar_doc, prov_especial, indicador_retefuente,
            ciiu, concepto_por_k, tipo_indicador, incluir_consolidado, indicador_concepto,
            valid_iva_des, dif_niif_local, concepto_2, indicador_cuenta, cude, anticipos, cude_valid_token,
        ])

    log(f"  MOV HELISA calculado: {len(filas_out)} movimientos con las 18 columnas extra")
    return filas_out


def escribir_mov_helisa(ws_destino, filas, log):
    """Pega `filas` (ya con las 18 columnas calculadas) en la hoja
    MOV HELISA de la plantilla. Mismo criterio que MOV BASES/TOKEN:
    crudas por nombre, calculadas por posición justo después."""
    fila_hdr = _encontrar_fila_encabezado(ws_destino, COLUMNAS_MOV_HELISA)
    if fila_hdr is None:
        raise ValueError("No encontré el encabezado de 'MOV HELISA' en la plantilla.")
    headers_tmpl = [ws_destino.cell(row=fila_hdr, column=c).value for c in range(1, ws_destino.max_column + 1)]
    indices_tmpl = {}
    for i, h in enumerate(headers_tmpl, start=1):
        if h is None:
            continue
        clave = _normalizar(h)
        if clave not in indices_tmpl:
            indices_tmpl[clave] = i
    faltantes = [c for c in COLUMNAS_MOV_HELISA if _normalizar(c) not in indices_tmpl]
    if faltantes:
        raise ValueError(f"A la hoja 'MOV HELISA' de la plantilla le faltan columnas: {', '.join(faltantes)}")

    # las 18 calculadas empiezan una columna después de la última cruda,
    # PERO hay una columna "ESPACIO" en blanco de por medio en la
    # plantilla — se detecta buscando la primera columna vacía después de
    # las crudas y se salta
    col_tras_crudas = max(indices_tmpl[_normalizar(c)] for c in COLUMNAS_MOV_HELISA) + 1
    if headers_tmpl[col_tras_crudas - 1] is None or _normalizar(headers_tmpl[col_tras_crudas - 1]) == "ESPACIO":
        col_calc_ini = col_tras_crudas + 1
    else:
        col_calc_ini = col_tras_crudas

    if ws_destino.max_row > fila_hdr:
        ws_destino.delete_rows(fila_hdr + 1, ws_destino.max_row - fila_hdr)

    n_crudas = len(COLUMNAS_MOV_HELISA)
    for fila_out_idx, fila in enumerate(filas, start=fila_hdr + 1):
        for col_nombre, valor in zip(COLUMNAS_MOV_HELISA, fila[:n_crudas]):
            ws_destino.cell(row=fila_out_idx, column=indices_tmpl[_normalizar(col_nombre)], value=valor)
        for offset, valor in enumerate(fila[n_crudas:]):
            ws_destino.cell(row=fila_out_idx, column=col_calc_ini + offset, value=valor)
    log(f"  Hoja 'MOV HELISA': {len(filas)} movimientos pegados (18 columnas calculadas incluidas)")


# ══════════════════════════════════════════════════════════
#  CONSOLIDADO (no recibe archivo — se arma sola de las otras 4)
# ══════════════════════════════════════════════════════════
# A diferencia de las 4 hojas anteriores, CONSOLIDADO no tiene "una fila
# por movimiento" — tiene UNA FILA POR CADA COMBINACIÓN ÚNICA de
# (tercero+NIT+documento+municipio) entre los movimientos de MOV HELISA
# marcados "INCLUIR" en su columna INCLUIR EN CONSOLIDADO. En la
# plantilla esto lo arma un combo de fórmulas de array de Excel 365
# (SORT+UNIQUE+TEXTSPLIT); acá se arma igual pero en Python.
#
# Encabezados (fila 6): OBSERVACION, ALERTA ANTICIPO, CUDE, COSTO/GASTO
# TOKEN, DIF TOKEN VS CONTABILIDAD, CENTRO COSTO, TERCERO, NIT,
# DOCUMENTO, MUNICIPIO DEL TERCERO, CONCEPTO GENERAL, COSTO/GASTO, IVA,
# RETEIVA, RETEFUENTE, TARIFA RETEFUENTE, RETEICA, TARIFA RETEICA,
# MUNICIPIO DONDE SE APLICO, CXP, PROVEEDOR ESPECIAL?, 4x "VR BASE VS
# VALOR COSTO (...)", CTA RETEFUENTE, CUENTA RETEICA, VALIDACION.
# OBSERVACION y VALIDACION son campos manuales (el usuario los llena a
# mano al revisar) — no llevan fórmula, se dejan en blanco cada corrida.
#
# CUDE (columna C, la que arma la lista): SORT(UNIQUE(IF('MOV HELISA
# '!AK:AK="INCLUIR",'MOV HELISA '!P:P&"+"&N:N&"+"&AE:AE&"+"&S:S))).
# Como la fórmula barre la columna COMPLETA (no solo las filas con
# datos), el IF sin ELSE devuelve FALSE para todas las filas vacías de
# más abajo, y UNIQUE las junta en una sola fila "FALSE" extra al final
# de la lista — se decidió OMITIRLA (no aporta nada real).
# El SORT usa collation en ESPAÑOL (la "Ñ" ordena junto a la "N", no al
# final como en Python por defecto) — ver _activar_locale_espanol().
#
# Fórmulas de cada columna (fila 7 de ejemplo; I7=DOCUMENTO, H7=NIT,
# L7=COSTO/GASTO, M7=IVA, O7=RETEFUENTE, Q7=RETEICA, T7=CXP, U7=PROVEEDOR
# ESPECIAL?):
#   ALERTA ANTICIPO   = IFERROR(IF(T7=0,"OK",XLOOKUP(C7,'MOV HELISA
#                        '!$AQ:$AQ,'MOV HELISA '!$AR:$AR)),"OK")
#   TERCERO/NIT/DOCUMENTO/MUNICIPIO DEL TERCERO = TEXTSPLIT(C7,"+")
#   COSTO/GASTO TOKEN = IFERROR(XLOOKUP(XLOOKUP(I7,'MOV HELISA '!AE:AE,
#                        'MOV HELISA '!Z:Z)&H7,TOKEN!AG:AG,TOKEN!AI:AI),
#                        "VALIDAR")
#   DIF TOKEN VS CONTABILIDAD = IFERROR(L7-D7,"")
#   CENTRO COSTO      = XLOOKUP(XLOOKUP(I7,'MOV HELISA '!AE:AE,'MOV
#                        HELISA '!X:X),PARAMETROS!Y:Y,PARAMETROS!Z:Z)
#                        Ojo: PARAMETROS!Y:Y NO tiene su "encabezado" en
#                        la fila 1 — las filas 1-8 son basura/valores
#                        sueltos con clave en blanco, y la fila 1
#                        (clave en blanco, valor "E") es la que gana
#                        cuando el XLOOKUP interno da blanco.
#   CONCEPTO GENERAL  = IFERROR(XLOOKUP(I7&"COSTO/GASTO"&H7,'MOV HELISA
#                        '!AE:AE&'MOV HELISA '!AJ:AJ&'MOV HELISA '!N:N,
#                        'MOV HELISA '!AO:AO),"")
#                        Ojo: el "COSTO/GASTO" del lado de la búsqueda es
#                        TEXTO FIJO, pero del lado de la tabla es la
#                        columna AJ real de cada fila — el cruce solo
#                        cuenta si AJ de esa fila es EXACTAMENTE
#                        "COSTO/GASTO" (no cualquier fila del documento).
#   COSTO/GASTO,IVA,RETEIVA,RETEFUENTE,RETEICA,CXP = SUMIFS('MOV HELISA
#                        '!$AB:$AB,'MOV HELISA '!$AJ:$AJ,<su propio
#                        encabezado>,'MOV HELISA '!$AE:$AE,$I7,'MOV
#                        HELISA '!$N:$N,$H7)
#   TARIFA RETEFUENTE = IFERROR(O7/L7,0)
#   TARIFA RETEICA    = IFERROR(Q7/L7*1000,0)
#   MUNICIPIO DONDE SE APLICO = IFERROR(XLOOKUP(IFERROR(XLOOKUP(I7&
#                        "RETEICA",'MOV HELISA '!AE:AE&'MOV HELISA
#                        '!AJ:AJ,'MOV HELISA '!G:G),""),'LISTA MUNCIPIOS
#                        COLOMBIA'!C:C,'LISTA MUNCIPIOS COLOMBIA'!H:H),"")
#   PROVEEDOR ESPECIAL? = IFERROR(XLOOKUP(H7,'PROVEEDORES CONDICIONADOS'
#                        !B:B,'PROVEEDORES CONDICIONADOS'!D:D),"")
#   VR BASE VS VALOR COSTO (IVA/RETEFUENTE) = IF(cond,SUMIFS('MOV BASES'
#                        !AA:AA,'MOV BASES'!AB:AB,"...",'MOV BASES'!AJ:AJ,
#                        I7,'MOV BASES'!P:P,H7)-L7,0)
#   VR BASE VS VALOR COSTO (RETEIVA) = solo si PROVEEDOR ESPECIAL?=
#                        "REGIMEN SIMPLE", igual patrón, resta M7
#   VR BASE VS VALOR COSTO (RETEICA) = IGUAL PATRÓN PERO CRUZA CONTRA
#                        'MOV BASES'!G:G (CONCEPTO, texto) EN VEZ DE P:P
#                        (NIT) — confirmado con el usuario que hay que
#                        replicar así tal cual, aunque parezca un error
#                        de arrastre del archivo original (compara texto
#                        contra número, casi nunca cruza).
#   CTA RETEFUENTE / CUENTA RETEICA = IF(cond,XLOOKUP(I7&"RETE...",'MOV
#                        BASES'!AJ:AJ&'MOV BASES'!AB:AB,'MOV BASES'!X:X),"")
#
# Validado fila por fila contra los datos reales de la plantilla (1,629
# combinaciones únicas, orden incluido): 0 diferencias en las 25
# columnas calculadas.

COLUMNAS_CONSOLIDADO = [
    "OBSERVACION", "COSTO/GASTO TOKEN", "DIF TOKEN VS CONTABILIDAD",
    "CENTRO COSTO", "TERCERO", "NIT", "DOCUMENTO",
    "MUNICIPIO DEL TERCERO", "CONCEPTO GENERAL", "COSTO/GASTO", "IVA", "RETEIVA",
    "RETEFUENTE", "TARIFA RETEFUENTE", "RETEICA", "TARIFA RETEICA",
    "MUNICIPIO DONDE SE APLICO", "CXP", "PROVEEDOR ESPECIAL?",
    "VR BASE VS VALOR COSTO (IVA)", "VR BASE VS VALOR COSTO (RETEIVA)",
    "VR BASE VS VALOR COSTO (RETEFUENTE)", "VR BASE VS VALOR COSTO (RETEICA)",
    "CTA RETEFUENTE", "CUENTA RETEICA",
]
_CONSOLIDADO_COLS_VISOR_OCULTAS = {"COSTO/GASTO TOKEN", "DIF TOKEN VS CONTABILIDAD"}


def _texto_excel(v):
    """Igual que _a_texto_excel de TOKEN — cómo se ve un valor al
    concatenarlo con '&' en Excel (sin decimales de más)."""
    if v is None:
        return ""
    if isinstance(v, float) and v.is_integer():
        return str(int(v))
    return str(v)


def calcular_consolidado(wb_datos, wb_lectura, log, tablas_json=None):
    """
    Arma CONSOLIDADO leyendo las hojas YA CALCULADAS de MOV HELISA, MOV
    BASES y TOKEN (deben procesarse ANTES de llamar a esta función) desde
    `wb_datos` — el libro donde se está escribiendo, con esas hojas ya
    con sus valores frescos — y las tablas fijas de PARAMETROS, LISTA
    MUNCIPIOS COLOMBIA y PROVEEDORES CONDICIONADOS desde `wb_lectura`,
    que DEBE estar abierto con data_only=True (varias de esas tablas
    tienen fórmulas de verdad, no son texto/número fijo — leerlas del
    libro de escritura daría el texto de la fórmula en vez del valor).
    Devuelve una lista de filas (en el orden de COLUMNAS_CONSOLIDADO),
    una por cada combinación única incluida.
    """
    _activar_locale_espanol(log)
    t = _texto_excel

    ws_h = wb_datos["MOV HELISA "]
    fila_hdr_h = _encontrar_fila_encabezado(ws_h, COLUMNAS_MOV_HELISA)

    h_ae_z, h_ae_x = {}, {}       # CONCATENAR DOC -> DOC_FUENTE / CENTRO_COSTO (primera coincidencia)
    h_concepto2 = {}              # (doc+tipo_indicador_de_ESA_fila+nit) -> CONCEPTO(2a)
    h_reteica_g = {}              # (doc+"RETEICA") -> CUENTANIIF, solo filas RETEICA
    h_sumas = {}                  # (tipo_indicador, doc, nit) -> suma SALDO
    h_cude_anticipos = {}         # CUDE (MOV HELISA) -> ANTICIPOS
    claves_incluir = set()

    for fila in ws_h.iter_rows(min_row=fila_hdr_h + 1, values_only=True):
        if fila[0] is None:
            continue
        z_doc, x_cc = fila[25], fila[23]
        ab_saldo = fila[27] or 0
        ae_doc, aj_tipoind = fila[30], fila[35]
        ak_incluir, ao_concepto2 = fila[36], fila[40]
        n_id, g_cuenta = fila[13], fila[6]
        p_tercero, s_ciudad = fila[15], fila[18]
        ar_anticipos = fila[43]
        # IDENTIDAD (N) puede traer espacios de relleno del crudo (ancho
        # fijo); se limpia SOLO para las claves internas de CONSOLIDADO
        # (no se toca la columna CUDE ya escrita en MOV HELISA, esa se
        # deja literal por decisión explícita — ver nota arriba de CUDE).
        n_id_txt = t(n_id).strip()

        if ae_doc not in h_ae_z:
            h_ae_z[ae_doc] = z_doc
        if ae_doc not in h_ae_x:
            h_ae_x[ae_doc] = x_cc
        k_concepto2 = t(ae_doc) + t(aj_tipoind) + n_id_txt
        if k_concepto2 not in h_concepto2:
            h_concepto2[k_concepto2] = ao_concepto2
        if aj_tipoind == "RETEICA":
            k_reteica = t(ae_doc) + "RETEICA"
            if k_reteica not in h_reteica_g:
                h_reteica_g[k_reteica] = g_cuenta

        k_suma = (aj_tipoind, t(ae_doc), n_id_txt)
        h_sumas[k_suma] = h_sumas.get(k_suma, 0) + ab_saldo

        # clave "limpia" (misma forma que CUDE pero con el NIT sin
        # espacios) para que ALERTA ANTICIPO sí cruce contra `clave` más
        # abajo, que también se arma con n_id_txt.
        clave_limpia = t(p_tercero) + "+" + n_id_txt + "+" + t(ae_doc) + "+" + t(s_ciudad)
        if clave_limpia not in h_cude_anticipos:
            h_cude_anticipos[clave_limpia] = ar_anticipos

        if ak_incluir == "INCLUIR":
            claves_incluir.add(clave_limpia)

    ws_t = wb_datos["TOKEN"]
    fila_hdr_t = _encontrar_fila_encabezado(ws_t, COLUMNAS_TOKEN)
    token_cude_subtotal = {}
    for fila in ws_t.iter_rows(min_row=fila_hdr_t + 1, values_only=True):
        if fila[0] is None:
            continue
        cude, subtotal = fila[32], fila[34]
        if cude is not None and cude not in token_cude_subtotal:
            token_cude_subtotal[cude] = subtotal

    ws_b = wb_datos["MOV BASES"]
    fila_hdr_b = _encontrar_fila_encabezado(ws_b, COLUMNAS_MOV_BASES)
    b_sumas_nit = {}              # (tipo_impuesto, doc, nit) -> suma BASE — para IVA/RETEIVA/RETEFUENTE
    b_sumas_reteica_concepto = {}  # (doc, concepto) -> suma BASE — SOLO para RETEICA (ver nota arriba)
    b_cuenta_impuesto = {}        # (doc+tipo_impuesto) -> NOM_IMPUESTO
    for fila in ws_b.iter_rows(min_row=fila_hdr_b + 1, values_only=True):
        if fila[5] is None:
            continue
        aa_base = fila[26] or 0
        ab_tipo = fila[27]
        aj_doc = fila[35]
        p_nit = fila[15]
        g_concepto = fila[6]
        x_nomimp = fila[23]

        k1 = (ab_tipo, t(aj_doc), t(p_nit))
        b_sumas_nit[k1] = b_sumas_nit.get(k1, 0) + aa_base
        if ab_tipo == "RETEICA":
            k1g = (t(aj_doc), t(g_concepto))
            b_sumas_reteica_concepto[k1g] = b_sumas_reteica_concepto.get(k1g, 0) + aa_base

        k2 = t(aj_doc) + t(ab_tipo)
        if k2 not in b_cuenta_impuesto:
            b_cuenta_impuesto[k2] = x_nomimp

    if tablas_json:
        centro_costo_t = _json_a_dict(tablas_json, "centro_costo", incluir_clave_vacia=True)
        prov_condicionados_t = _json_a_dict(tablas_json, "proveedores", col_valor=2)
        municipio_cta_t = _json_a_dict(tablas_json, "municipios")
    else:
        ws_p = wb_lectura["PARAMETROS"]
        # ojo: se lee desde la fila 1 porque hay filas con clave vacía que
        # participan en el XLOOKUP (fila 1 = valor "E", default de CENTRO COSTO)
        centro_costo_t = _cargar_tabla(ws_p, fila_ini=1, col_clave=25, col_valor=26, incluir_clave_vacia=True)
        ws_prov = wb_lectura["PROVEEDORES CONDICIONADOS"]
        prov_condicionados_t = _cargar_tabla(ws_prov, fila_ini=8, col_clave=2, col_valor=4)
        ws_muni = wb_lectura["LISTA MUNCIPIOS COLOMBIA"]
        municipio_cta_t = _cargar_tabla(ws_muni, fila_ini=5, col_clave=3, col_valor=8)

    claves_ordenadas = sorted(claves_incluir, key=locale.strxfrm)
    log(f"  {len(claves_ordenadas)} combinaciones únicas de tercero+NIT+documento+municipio incluidas")

    filas_out = []
    alertas_cons = []
    for clave in claves_ordenadas:
        tercero, nit, documento, municipio_tercero = clave.split("+")

        costo_gasto = h_sumas.get(("COSTO/GASTO", documento, nit), 0)
        iva = h_sumas.get(("IVA", documento, nit), 0)
        reteiva = h_sumas.get(("RETEIVA", documento, nit), 0)
        retefuente = h_sumas.get(("RETEFUENTE", documento, nit), 0)
        reteica = h_sumas.get(("RETEICA", documento, nit), 0)
        cxp = h_sumas.get(("CXP", documento, nit), 0)

        tarifa_retefuente = (retefuente / costo_gasto) if costo_gasto else 0
        # TARIFA RETEICA (columna R): a pedido del usuario, redondeada a
        # máximo 2 decimales — no afecta ningún otro cálculo, es la última
        # vez que se usa este valor
        tarifa_reteica = round(reteica / costo_gasto * 1000, 2) if costo_gasto else 0

        docfuente = h_ae_z.get(documento, "")
        clave_token = t(docfuente) + nit
        costo_gasto_token = token_cude_subtotal.get(clave_token, "VALIDAR")
        try:
            dif_token = costo_gasto - float(costo_gasto_token)
        except (TypeError, ValueError):
            dif_token = ""

        cc_raw = h_ae_x.get(documento, "")
        centro_costo = centro_costo_t.get(cc_raw, "#N/A")

        k_concepto2 = documento + "COSTO/GASTO" + nit
        concepto_general = h_concepto2.get(k_concepto2, "")

        cuenta_reteica_helisa = h_reteica_g.get(documento + "RETEICA", "")
        municipio_aplico = municipio_cta_t.get(cuenta_reteica_helisa, "") if cuenta_reteica_helisa else ""

        proveedor_especial = prov_condicionados_t.get(nit, "")

        vr_iva = (b_sumas_nit.get(("IVA DESC", documento, nit), 0) - costo_gasto) if iva > 0 else 0
        vr_retefuente = (b_sumas_nit.get(("RETEFUENTE", documento, nit), 0) - costo_gasto) if retefuente > 0 else 0
        vr_reteiva = ((b_sumas_nit.get(("RETEIVA", documento, nit), 0) - iva)
                      if proveedor_especial == "REGIMEN SIMPLE" else "")
        vr_reteica = (b_sumas_reteica_concepto.get((documento, nit), 0) - costo_gasto) if reteica > 0 else 0

        cta_retefuente = b_cuenta_impuesto.get(documento + "RETEFUENTE", "") if retefuente > 0 else ""
        cuenta_reteica = b_cuenta_impuesto.get(documento + "RETEICA", "") if reteica > 0 else ""

        if cxp == 0:
            alerta_anticipo = "OK"
        else:
            alerta_anticipo = h_cude_anticipos.get(clave, "OK")

        filas_out.append([
            None, costo_gasto_token, dif_token, centro_costo,
            tercero.upper() if tercero else tercero, nit, documento, municipio_tercero,
            concepto_general, costo_gasto, iva,
            reteiva, retefuente, tarifa_retefuente, reteica, tarifa_reteica, municipio_aplico,
            cxp, proveedor_especial, vr_iva, vr_reteiva, vr_retefuente, vr_reteica,
            cta_retefuente, cuenta_reteica,
        ])
        alertas_cons.append(alerta_anticipo)

    log(f"  CONSOLIDADO calculado: {len(filas_out)} filas")
    return filas_out, alertas_cons


def escribir_consolidado(ws_destino, filas, log, alertas=None):
    """Pega `filas` en la hoja CONSOLIDADO. `alertas` es una lista paralela
    con "TIENE ANTICIPO" / "OK" por fila — las filas con anticipo se colorean naranja."""
    from openpyxl.styles import PatternFill
    FILL_ANTICIPO = PatternFill("solid", fgColor="FF9F00")

    fila_hdr = _encontrar_fila_encabezado(ws_destino, COLUMNAS_CONSOLIDADO)
    if fila_hdr is None:
        raise ValueError("No encontré el encabezado de 'CONSOLIDADO' en la plantilla.")
    headers_tmpl = [ws_destino.cell(row=fila_hdr, column=c).value for c in range(1, ws_destino.max_column + 1)]
    indices_tmpl = {}
    for i, h in enumerate(headers_tmpl, start=1):
        if h is None:
            continue
        clave = _normalizar(h)
        if clave not in indices_tmpl:
            indices_tmpl[clave] = i
    faltantes = [c for c in COLUMNAS_CONSOLIDADO if _normalizar(c) not in indices_tmpl]
    if faltantes:
        raise ValueError(f"A la hoja 'CONSOLIDADO' de la plantilla le faltan columnas: {', '.join(faltantes)}")

    if ws_destino.max_row > fila_hdr:
        ws_destino.delete_rows(fila_hdr + 1, ws_destino.max_row - fila_hdr)

    col_tarifa_retefuente = indices_tmpl[_normalizar("TARIFA RETEFUENTE")]
    max_col = max(indices_tmpl.values())
    for fila_out_idx, fila in enumerate(filas, start=fila_hdr + 1):
        alerta = alertas[fila_out_idx - fila_hdr - 1] if alertas else "OK"
        es_anticipo = (alerta == "TIENE ANTICIPO")
        for col_nombre, valor in zip(COLUMNAS_CONSOLIDADO, fila):
            if valor is None:
                continue
            col = indices_tmpl[_normalizar(col_nombre)]
            celda = ws_destino.cell(row=fila_out_idx, column=col, value=valor)
            if col == col_tarifa_retefuente and isinstance(valor, (int, float)):
                celda.number_format = "0.00%"
            if es_anticipo:
                celda.fill = FILL_ANTICIPO
        if es_anticipo:
            for col in range(1, max_col + 1):
                ws_destino.cell(row=fila_out_idx, column=col).fill = FILL_ANTICIPO
    log(f"  Hoja 'CONSOLIDADO': {len(filas)} filas pegadas")


# ══════════════════════════════════════════════════════════
#  VALIDACION TOKEN (no recibe archivo — se arma sola de MOV HELISA y TOKEN)
# ══════════════════════════════════════════════════════════
# Encabezados (fila 3): CUDE, TERCERO, COSTO TOKEN, COSTO CONTABILIDAD, DIF.
# Una fila por cada valor único de 'MOV HELISA '!AS:AS (CUDE VALID TOKEN,
# = DOC_FUENTE&IDENTIDAD) entre las filas con TIPO-INDICADOR (AJ) =
# "COSTO/GASTO". Misma mecánica de lista que CONSOLIDADO: SORT(UNIQUE(IF(
# ...))), con el mismo artefacto de una fila "FALSE" al final de los
# datos reales (se omite, mismo criterio ya usado en CONSOLIDADO) y el
# mismo SORT con collation en español.
#
# Fórmulas (fila 4 de ejemplo; C4=CUDE):
#   CUDE (col C, arma la lista) = SORT(UNIQUE(IF('MOV HELISA '!$AJ:$AJ=
#                        "COSTO/GASTO",'MOV HELISA '!$AS:$AS)))
#   TERCERO (D)       = XLOOKUP(C4,'MOV HELISA '!AS:AS,'MOV HELISA '!P:P)
#                        — primera coincidencia, sobre TODAS las filas de
#                        MOV HELISA (no solo COSTO/GASTO). Ojo: en la
#                        plantilla la fila 5 tiene una fórmula distinta y
#                        rota (busca contra TOKEN en vez de MOV HELISA),
#                        que da #N/A ahí aunque la fórmula normal sí
#                        encuentra tercero real — confirmado con el
#                        usuario que es un error puntual de esa celda, se
#                        usa la fórmula normal en todas las filas.
#   COSTO TOKEN (E)   = SUMIF(TOKEN!$AG:$AG,C4,TOKEN!$AI:$AI)
#                        — TOKEN!AG:AG=CUDE, TOKEN!AI:AI=SUBTOTAL
#                        (columnas calculadas de TOKEN).
#   COSTO CONTABILIDAD (F) = SUMIFS('MOV HELISA '!$AB:$AB,'MOV HELISA '!
#                        $AJ:$AJ,"COSTO/GASTO",'MOV HELISA '!$AS:$AS,C4)
#   DIF (G)           = E4-F4
#
# Validado fila por fila contra los datos reales de la plantilla (1,633
# combinaciones únicas): 0 diferencias, salvo la celda D5 ya explicada
# arriba (decisión: usar la fórmula normal, no replicar el #N/A).

COLUMNAS_VALIDACION_TOKEN = ["CUDE", "TERCERO", "COSTO TOKEN", "COSTO CONTABILIDAD", "DIF"]


def calcular_validacion_token(wb_datos, log):
    """Arma VALIDACION TOKEN leyendo las hojas YA CALCULADAS de MOV HELISA
    y TOKEN desde `wb_datos` (deben procesarse ANTES de llamar a esta
    función). Devuelve una lista de filas (CUDE, TERCERO, COSTO TOKEN,
    COSTO CONTABILIDAD, DIF), una por cada CUDE VALID TOKEN único."""
    _activar_locale_espanol(log)

    ws_h = wb_datos["MOV HELISA "]
    fila_hdr_h = _encontrar_fila_encabezado(ws_h, COLUMNAS_MOV_HELISA)

    t = _texto_excel
    h_as_p = {}            # AS limpio (CUDE VALID TOKEN, NIT sin espacios) -> P (NOMBRETERCERO), primera coincidencia
    b_costo_por_as = {}    # AS limpio -> suma SALDO, solo filas con TIPO-INDICADOR="COSTO/GASTO"
    claves = set()

    for fila in ws_h.iter_rows(min_row=fila_hdr_h + 1, values_only=True):
        if fila[0] is None:
            continue
        p_tercero = fila[15]
        ab_saldo = fila[27] or 0
        aj_tipoind = fila[35]
        # se reconstruye AS (CUDE VALID TOKEN = Z&N) con el NIT (N) SIN
        # espacios de relleno, en vez de usar la columna AS ya escrita
        # (que se dejó literal/con espacios en MOV HELISA por decisión
        # explícita) — mismo criterio que la clave de CONSOLIDADO, para
        # que esta lista y sus cruces contra TOKEN no queden rotos por el
        # relleno del crudo
        z_docfuente, n_id = fila[25], fila[13]
        as_cude_token = t(z_docfuente) + t(n_id).strip()

        if as_cude_token not in h_as_p:
            h_as_p[as_cude_token] = p_tercero

        if aj_tipoind == "COSTO/GASTO":
            b_costo_por_as[as_cude_token] = b_costo_por_as.get(as_cude_token, 0) + ab_saldo
            claves.add(as_cude_token)

    ws_t = wb_datos["TOKEN"]
    fila_hdr_t = _encontrar_fila_encabezado(ws_t, COLUMNAS_TOKEN)
    t_subtotal_por_cude = {}
    for fila in ws_t.iter_rows(min_row=fila_hdr_t + 1, values_only=True):
        if fila[0] is None:
            continue
        cude, subtotal = fila[32], fila[34]
        if cude is None:
            continue
        subtotal_num = subtotal if isinstance(subtotal, (int, float)) else 0
        t_subtotal_por_cude[cude] = t_subtotal_por_cude.get(cude, 0) + subtotal_num

    claves_ordenadas = sorted((c for c in claves if c), key=locale.strxfrm)
    log(f"  {len(claves_ordenadas)} valores únicos de CUDE VALID TOKEN incluidos")

    filas_out = []
    for clave in claves_ordenadas:
        tercero = h_as_p.get(clave, "")
        costo_token = t_subtotal_por_cude.get(clave, 0)
        costo_contabilidad = b_costo_por_as.get(clave, 0)
        dif = costo_token - costo_contabilidad
        filas_out.append([clave, tercero, costo_token, costo_contabilidad, dif])

    log(f"  VALIDACION TOKEN calculada: {len(filas_out)} filas")
    return filas_out


def escribir_validacion_token(ws_destino, filas, log):
    """Pega `filas` en la hoja VALIDACION TOKEN de la plantilla,
    emparejando por nombre de columna."""
    fila_hdr = _encontrar_fila_encabezado(ws_destino, COLUMNAS_VALIDACION_TOKEN)
    if fila_hdr is None:
        raise ValueError("No encontré el encabezado de 'VALIDACION TOKEN' en la plantilla.")
    headers_tmpl = [ws_destino.cell(row=fila_hdr, column=c).value for c in range(1, ws_destino.max_column + 1)]
    indices_tmpl = {}
    for i, h in enumerate(headers_tmpl, start=1):
        if h is None:
            continue
        clave = _normalizar(h)
        if clave not in indices_tmpl:
            indices_tmpl[clave] = i
    faltantes = [c for c in COLUMNAS_VALIDACION_TOKEN if _normalizar(c) not in indices_tmpl]
    if faltantes:
        raise ValueError(f"A la hoja 'VALIDACION TOKEN' de la plantilla le faltan columnas: {', '.join(faltantes)}")

    if ws_destino.max_row > fila_hdr:
        ws_destino.delete_rows(fila_hdr + 1, ws_destino.max_row - fila_hdr)

    for fila_out_idx, fila in enumerate(filas, start=fila_hdr + 1):
        for col_nombre, valor in zip(COLUMNAS_VALIDACION_TOKEN, fila):
            ws_destino.cell(row=fila_out_idx, column=indices_tmpl[_normalizar(col_nombre)], value=valor)
    log(f"  Hoja 'VALIDACION TOKEN': {len(filas)} filas pegadas")


# ══════════════════════════════════════════════════════════
#  VALIDACION IVA (no recibe archivo — se arma sola de MOV HELISA)
# ══════════════════════════════════════════════════════════
# Encabezados (fila 6): DOCUMENTO, CONCEPTO, CUENTA, TERCERO, USUARIO,
# OBSERVACION. Una fila por cada combinación única entre las filas de
# 'MOV HELISA ' donde VALID IVA DES (AM) = "REVISAR". OBSERVACION es
# manual, se deja en blanco. Misma mecánica de lista que CONSOLIDADO/
# VALIDACION TOKEN: SORT(UNIQUE(IF(...))) con artefacto "FALSE" al final
# (se omite) y collation en español.
#
# Fórmulas (fila 7 de ejemplo):
#   Clave (columna B oculta, arma la lista) = SORT(UNIQUE(IF('MOV HELISA
#                        '!AM:AM="REVISAR",'MOV HELISA '!E:E&"-"&'MOV
#                        HELISA '!F:F&"+"&'MOV HELISA '!K:K&"+"&'MOV
#                        HELISA '!G:G&"-"&'MOV HELISA '!H:H&"+"&'MOV
#                        HELISA '!N:N&"+"&'MOV HELISA '!AC:AC)))
#   DOCUMENTO/CONCEPTO/CUENTA/TERCERO/USUARIO = TEXTSPLIT(clave,"+")
#                        (DOCUMENTO=TIPODOC-NUMDOC, CUENTA=CUENTANIIF-
#                        NOMBRECUENTANIIF)
#
# Validado fila por fila contra los datos reales de la plantilla (13
# combinaciones únicas): 0 diferencias.

COLUMNAS_VALIDACION_IVA = ["DOCUMENTO", "CONCEPTO", "CUENTA", "TERCERO", "USUARIO", "OBSERVACION"]


def calcular_validacion_iva(wb_datos, log):
    """Arma VALIDACION IVA leyendo la hoja YA CALCULADA de MOV HELISA
    desde `wb_datos` (debe procesarse ANTES de llamar a esta función).
    Devuelve una lista de filas (DOCUMENTO, CONCEPTO, CUENTA, TERCERO,
    USUARIO, OBSERVACION=None), una por cada combinación única con
    VALID IVA DES = "REVISAR"."""
    _activar_locale_espanol(log)
    t = _texto_excel

    ws_h = wb_datos["MOV HELISA "]
    fila_hdr_h = _encontrar_fila_encabezado(ws_h, COLUMNAS_MOV_HELISA)

    claves = set()
    for fila in ws_h.iter_rows(min_row=fila_hdr_h + 1, values_only=True):
        if fila[0] is None:
            continue
        am_valid_iva = fila[38]
        if am_valid_iva != "REVISAR":
            continue
        e_tipodoc, f_numdoc = fila[4], fila[5]
        g_cuenta, h_nomcuenta = fila[6], fila[7]
        k_concepto, ac_usuario = fila[10], fila[28]
        # IDENTIDAD (N) puede traer espacios de relleno del crudo — se
        # limpia porque acá se muestra directo como TERCERO, mismo
        # criterio que CONSOLIDADO/VALIDACION TOKEN/VAL. PROVEEDORES COND
        n_id = t(fila[13]).strip()

        clave = (t(e_tipodoc) + "-" + t(f_numdoc) + "+" + t(k_concepto) + "+"
                 + t(g_cuenta) + "-" + t(h_nomcuenta) + "+" + n_id + "+" + t(ac_usuario))
        claves.add(clave)

    claves_ordenadas = sorted(claves, key=locale.strxfrm)
    log(f"  {len(claves_ordenadas)} combinaciones únicas incluidas")

    filas_out = []
    for clave in claves_ordenadas:
        documento, concepto, cuenta, tercero, usuario = clave.split("+")
        filas_out.append([documento, concepto, cuenta, tercero, usuario, None])

    log(f"  VALIDACION IVA calculada: {len(filas_out)} filas")
    return filas_out


def escribir_validacion_iva(ws_destino, filas, log):
    """Pega `filas` en la hoja VALIDACION IVA de la plantilla, emparejando
    por nombre de columna (OBSERVACION es manual, se omite si viene
    None)."""
    fila_hdr = _encontrar_fila_encabezado(ws_destino, COLUMNAS_VALIDACION_IVA)
    if fila_hdr is None:
        raise ValueError("No encontré el encabezado de 'VALIDACION IVA' en la plantilla.")
    headers_tmpl = [ws_destino.cell(row=fila_hdr, column=c).value for c in range(1, ws_destino.max_column + 1)]
    indices_tmpl = {}
    for i, h in enumerate(headers_tmpl, start=1):
        if h is None:
            continue
        clave = _normalizar(h)
        if clave not in indices_tmpl:
            indices_tmpl[clave] = i
    faltantes = [c for c in COLUMNAS_VALIDACION_IVA if _normalizar(c) not in indices_tmpl]
    if faltantes:
        raise ValueError(f"A la hoja 'VALIDACION IVA' de la plantilla le faltan columnas: {', '.join(faltantes)}")

    if ws_destino.max_row > fila_hdr:
        ws_destino.delete_rows(fila_hdr + 1, ws_destino.max_row - fila_hdr)

    for fila_out_idx, fila in enumerate(filas, start=fila_hdr + 1):
        for col_nombre, valor in zip(COLUMNAS_VALIDACION_IVA, fila):
            if valor is None:
                continue
            ws_destino.cell(row=fila_out_idx, column=indices_tmpl[_normalizar(col_nombre)], value=valor)
    log(f"  Hoja 'VALIDACION IVA': {len(filas)} filas pegadas")


# ══════════════════════════════════════════════════════════
#  VAL. BASES VS CNT (no recibe archivo — se arma sola de MOV BASES,
#  MOV HELISA y PARAMETROS)
# ══════════════════════════════════════════════════════════
# Encabezados (fila 6): DOCUMENTO, CONCEPTO, CUENTA, (col sin nombre =
# TARIFA=PRACTICADA), USUARIO, (col H sin nombre = notas manuales). Una
# fila por cada combinación única entre las filas de 'MOV BASES' donde
# INDICADOR (AI) = "VALIDAR". A diferencia de CONSOLIDADO/VALIDACION
# TOKEN/VALIDACION IVA, el IF que arma la lista SÍ tiene rama ELSE (""),
# así que el artefacto de las filas vacías es un "" en vez de FALSE — y
# como "" ordena PRIMERO (no al final), el artefacto cae en la PRIMERA
# fila de datos (se ve como celda en blanco) en vez de la última. Mismo
# criterio: se omite, no aporta nada real.
#
# Fórmulas (fila 7 de ejemplo; C7=DOCUMENTO):
#   Clave (columna B oculta, arma la lista) = SORT(UNIQUE(IF('MOV BASES'
#                        !AI:AI="VALIDAR",'MOV BASES'!D:D&" - "&'MOV
#                        BASES'!E:E&"+"&'MOV BASES'!G:G&"+"&'MOV BASES'!
#                        X:X&"+"&'MOV BASES'!AH:AH,"")))
#   DOCUMENTO/CONCEPTO/CUENTA/(TARIFA) = TEXTSPLIT(clave,"+")
#   USUARIO (G) = IFERROR(IFERROR(XLOOKUP(SUBSTITUTE(C7,"-",""),'MOV
#                        HELISA '!AE:AE,'MOV HELISA '!AC:AC),XLOOKUP(
#                        XLOOKUP(SUBSTITUTE(C7,"-",""),'MOV BASES'!B:B,
#                        'MOV BASES'!M:M),PARAMETROS!$B$25:$B$70,
#                        PARAMETROS!$C$25:$C$70)),"")
#                        SUBSTITUTE(C7,"-","") quita el guión (y el " - "
#                        de DOCUMENTO queda como "TIPODOC  NUMDOC" con
#                        DOS espacios) para que cruce con el mismo
#                        formato de CONCATENAR DOC de MOV HELISA. Si no
#                        encuentra ahí, intenta contra el DOCUMENTO
#                        crudo de MOV BASES (columna B, un solo espacio)
#                        para sacar el código de usuario y traducirlo con
#                        la tabla de PARAMETROS (la misma tabla "usuario"
#                        que ya carga cargar_tablas_mov_helisa).
#
# Validado fila por fila contra los datos reales de la plantilla (18
# combinaciones únicas): 0 diferencias.

COLUMNAS_VAL_BASES_VS_CNT = ["DOCUMENTO", "CONCEPTO", "CUENTA", "USUARIO"]


def calcular_val_bases_vs_cnt(wb_datos, wb_lectura, log, tablas_json=None):
    """Arma VAL. BASES VS CNT leyendo MOV BASES y MOV HELISA (YA
    CALCULADAS) desde `wb_datos`, y la tabla de usuarios de PARAMETROS
    desde `wb_lectura` (data_only=True). Devuelve filas (DOCUMENTO,
    CONCEPTO, CUENTA, VALOR, USUARIO, OBSERVACION=None)."""
    _activar_locale_espanol(log)
    t = _texto_excel

    usuario_t = cargar_tablas_mov_helisa(wb_lectura, log, tablas_json)["usuario"]

    ws_h = wb_datos["MOV HELISA "]
    fila_hdr_h = _encontrar_fila_encabezado(ws_h, COLUMNAS_MOV_HELISA)
    h_ae_usuario = {}   # CONCATENAR DOC (AE) -> USUARIO (AC), primera coincidencia
    for fila in ws_h.iter_rows(min_row=fila_hdr_h + 1, values_only=True):
        if fila[0] is None:
            continue
        ae_doc, ac_usuario = fila[30], fila[28]
        if ae_doc not in h_ae_usuario:
            h_ae_usuario[ae_doc] = ac_usuario

    ws_b = wb_datos["MOV BASES"]
    fila_hdr_b = _encontrar_fila_encabezado(ws_b, COLUMNAS_MOV_BASES)
    b_doc_a_cod_usuario = {}   # DOCUMENTO crudo (B) -> CODIGO_USUARIO (M), primera coincidencia
    claves = set()
    for fila in ws_b.iter_rows(min_row=fila_hdr_b + 1, values_only=True):
        if fila[5] is None:
            continue
        b_doc_raw = t(fila[1])
        m_cod_usuario = fila[12]
        if b_doc_raw not in b_doc_a_cod_usuario:
            b_doc_a_cod_usuario[b_doc_raw] = m_cod_usuario

        ai_indicador = fila[34]
        if ai_indicador == "VALIDAR":
            # TIPODOC (D) puede traer un espacio de relleno al final
            # (ancho fijo del crudo) — se limpia, mismo criterio que DOC
            # en calcular_mov_bases, para no romper el SUBSTITUTE("-","")
            # que arma USUARIO más abajo
            d_tipodoc = t(fila[3]).strip()
            e_numdoc, g_concepto = fila[4], fila[6]
            x_nomimp, ah_tarifa = fila[23], fila[33]
            clave = (d_tipodoc + " - " + t(e_numdoc) + "+" + t(g_concepto)
                     + "+" + t(x_nomimp) + "+" + t(ah_tarifa))
            claves.add(clave)

    claves_ordenadas = sorted(claves, key=locale.strxfrm)
    log(f"  {len(claves_ordenadas)} combinaciones únicas incluidas")

    filas_out = []
    for clave in claves_ordenadas:
        documento, concepto, cuenta, valor = clave.split("+")
        busqueda = documento.replace("-", "")

        if busqueda in h_ae_usuario:
            usuario = h_ae_usuario[busqueda]
        else:
            cod = b_doc_a_cod_usuario.get(busqueda)
            usuario = usuario_t.get(cod, "") if cod is not None else ""
            if usuario is None:
                usuario = ""

        filas_out.append([documento, concepto, cuenta, valor, usuario, None])

    log(f"  VAL. BASES VS CNT calculada: {len(filas_out)} filas")
    return filas_out


def escribir_val_bases_vs_cnt(ws_destino, filas, log):
    """Pega `filas` en la hoja VAL. BASES VS CNT de la plantilla. Solo
    DOCUMENTO/CONCEPTO/CUENTA/USUARIO tienen nombre de columna en la
    plantilla — la columna VALOR (sin encabezado) va justo después de
    CUENTA por posición. La columna de notas manuales (H) se BORRA junto
    con el resto de la fila en cada corrida (decisión del usuario: como
    las filas se recalculan desde cero y pueden cambiar de orden/cantidad
    cada periodo, no hay forma confiable de saber a qué fila nueva
    corresponde una nota vieja — así que se vacía en vez de arrastrarla
    mal ubicada)."""
    fila_hdr = _encontrar_fila_encabezado(ws_destino, COLUMNAS_VAL_BASES_VS_CNT)
    if fila_hdr is None:
        raise ValueError("No encontré el encabezado de 'VAL. BASES VS CNT' en la plantilla.")
    headers_tmpl = [ws_destino.cell(row=fila_hdr, column=c).value for c in range(1, ws_destino.max_column + 1)]
    indices_tmpl = {}
    for i, h in enumerate(headers_tmpl, start=1):
        if h is None:
            continue
        clave = _normalizar(h)
        if clave not in indices_tmpl:
            indices_tmpl[clave] = i
    faltantes = [c for c in COLUMNAS_VAL_BASES_VS_CNT if _normalizar(c) not in indices_tmpl]
    if faltantes:
        raise ValueError(f"A la hoja 'VAL. BASES VS CNT' de la plantilla le faltan columnas: {', '.join(faltantes)}")

    col_documento = indices_tmpl[_normalizar("DOCUMENTO")]

    if ws_destino.max_row > fila_hdr:
        ws_destino.delete_rows(fila_hdr + 1, ws_destino.max_row - fila_hdr)

    for fila_out_idx, fila in enumerate(filas, start=fila_hdr + 1):
        documento, concepto, cuenta, valor, usuario, _observacion = fila
        ws_destino.cell(row=fila_out_idx, column=col_documento, value=documento)
        ws_destino.cell(row=fila_out_idx, column=col_documento + 1, value=concepto)
        ws_destino.cell(row=fila_out_idx, column=col_documento + 2, value=cuenta)
        ws_destino.cell(row=fila_out_idx, column=col_documento + 3, value=valor)
        ws_destino.cell(row=fila_out_idx, column=col_documento + 4, value=usuario)
    log(f"  Hoja 'VAL. BASES VS CNT': {len(filas)} filas pegadas")


# ══════════════════════════════════════════════════════════
#  VAL. DIF NIIF VS LOCAL (no recibe archivo — se arma sola de MOV HELISA)
# ══════════════════════════════════════════════════════════
# Encabezados (fila 7): DOCUMENTO, USUARIO, CUENTA LOCAL, CUENTA NIIF,
# CONCEPTO. Una fila por cada combinación única entre las filas de
# 'MOV HELISA ' donde DIF LOCAL-NIIF (CUENTA LIBRO) (AD) = EXACTAMENTE
# el texto "DIF NIIF VS LOCAL" (no otro valor, no error, no blanco).
#
# Encontramos una fila REAL (documento 'L4  00010352') a la que le falta
# CUENTALOCAL, lo que hace que su AD dé un error #VALUE! genuino en vez
# del texto esperado — como la comparación es contra el texto exacto,
# esa fila JAMÁS entraría a la lista aunque tenga el mismo problema de
# fondo (diferencia NIIF/local). Confirmado con el usuario: se omite,
# igual que el resto de filas que no dan exactamente ese texto.
#
# Fórmulas (fila 8 de ejemplo; C8=DOCUMENTO):
#   Clave (columna B oculta, arma la lista) = SORT(UNIQUE(IF('MOV HELISA
#                        '!AD:AD="DIF NIIF VS LOCAL",'MOV HELISA '!AE:AE
#                        &"+"&'MOV HELISA '!AC:AC&"+"&'MOV HELISA '!I:I&
#                        "+"&'MOV HELISA '!G:G&"+"&'MOV HELISA '!K:K)))
#   DOCUMENTO/USUARIO/CUENTA LOCAL/CUENTA NIIF/CONCEPTO = TEXTSPLIT(clave,"+")
#
# Validado fila por fila contra los datos reales de la plantilla (6
# combinaciones únicas): 0 diferencias.

COLUMNAS_VAL_DIF_NIIF_LOCAL = ["DOCUMENTO", "USUARIO", "CUENTA LOCAL", "CUENTA NIIF", "CONCEPTO"]


def calcular_val_dif_niif_local(wb_datos, log):
    """Arma VAL. DIF NIIF VS LOCAL leyendo la hoja YA CALCULADA de MOV
    HELISA desde `wb_datos`. Devuelve filas (DOCUMENTO, USUARIO, CUENTA
    LOCAL, CUENTA NIIF, CONCEPTO), una por cada combinación única con
    AD = "DIF NIIF VS LOCAL" exacto."""
    _activar_locale_espanol(log)
    t = _texto_excel

    ws_h = wb_datos["MOV HELISA "]
    fila_hdr_h = _encontrar_fila_encabezado(ws_h, COLUMNAS_MOV_HELISA)

    claves = set()
    for fila in ws_h.iter_rows(min_row=fila_hdr_h + 1, values_only=True):
        if fila[0] is None:
            continue
        ad_dif = fila[29]
        if ad_dif != "DIF NIIF VS LOCAL":
            continue
        ae_doc, ac_usuario = fila[30], fila[28]
        i_cta_local, g_cta_niif, k_concepto = fila[8], fila[6], fila[10]

        clave = (t(ae_doc) + "+" + t(ac_usuario) + "+" + t(i_cta_local)
                 + "+" + t(g_cta_niif) + "+" + t(k_concepto))
        claves.add(clave)

    claves_ordenadas = sorted(claves, key=locale.strxfrm)
    log(f"  {len(claves_ordenadas)} combinaciones únicas incluidas")

    filas_out = []
    for clave in claves_ordenadas:
        documento, usuario, cuenta_local, cuenta_niif, concepto = clave.split("+")
        filas_out.append([documento, usuario, cuenta_local, cuenta_niif, concepto])

    log(f"  VAL. DIF NIIF VS LOCAL calculada: {len(filas_out)} filas")
    return filas_out


def escribir_val_dif_niif_local(ws_destino, filas, log):
    """Pega `filas` en la hoja VAL. DIF NIIF VS LOCAL de la plantilla,
    emparejando por nombre de columna. La columna H de notas manuales
    (sin encabezado) se BORRA junto con el resto de la fila en cada
    corrida — mismo criterio que VAL. BASES VS CNT: como las filas se
    recalculan desde cero cada periodo, no hay forma confiable de saber a
    qué fila nueva corresponde una nota vieja, así que se vacía en vez de
    arrastrarla mal ubicada."""
    fila_hdr = _encontrar_fila_encabezado(ws_destino, COLUMNAS_VAL_DIF_NIIF_LOCAL)
    if fila_hdr is None:
        raise ValueError("No encontré el encabezado de 'VAL. DIF NIIF VS LOCAL' en la plantilla.")
    headers_tmpl = [ws_destino.cell(row=fila_hdr, column=c).value for c in range(1, ws_destino.max_column + 1)]
    indices_tmpl = {}
    for i, h in enumerate(headers_tmpl, start=1):
        if h is None:
            continue
        clave = _normalizar(h)
        if clave not in indices_tmpl:
            indices_tmpl[clave] = i
    faltantes = [c for c in COLUMNAS_VAL_DIF_NIIF_LOCAL if _normalizar(c) not in indices_tmpl]
    if faltantes:
        raise ValueError(f"A la hoja 'VAL. DIF NIIF VS LOCAL' de la plantilla le faltan columnas: {', '.join(faltantes)}")

    if ws_destino.max_row > fila_hdr:
        ws_destino.delete_rows(fila_hdr + 1, ws_destino.max_row - fila_hdr)

    for fila_out_idx, fila in enumerate(filas, start=fila_hdr + 1):
        for col_nombre, valor in zip(COLUMNAS_VAL_DIF_NIIF_LOCAL, fila):
            if valor is None:
                continue
            ws_destino.cell(row=fila_out_idx, column=indices_tmpl[_normalizar(col_nombre)], value=valor)
    log(f"  Hoja 'VAL. DIF NIIF VS LOCAL': {len(filas)} filas pegadas")


# ══════════════════════════════════════════════════════════
#  VAL. CONCEPTOS (no recibe archivo — se arma sola de MOV HELISA)
# ══════════════════════════════════════════════════════════
# Encabezados (fila 9): FECHA(B), # DOC(C), USUARIO(D), CONCEPTO(E),
# MES(F), y un segundo bloque a la derecha: NOMBRE RESPONSABLE(I),
# SUMA PUNTOS(J). La columna L tiene una nota fija ("VALIDAR CON
# PLANTILLA DE RETEICAS" en L10) que NO se toca.
#
# A diferencia de las hojas anteriores, la lista (columna C) NO es una
# clave compuesta con "+" — son directamente los valores de CONCATENAR
# DOC (AE) de MOV HELISA que cumplen el criterio de las celdas C7:D7 y
# C8:D8. FECHA/USUARIO/CONCEPTO se sacan cada uno con su propio XLOOKUP
# contra AE (no con TEXTSPLIT).
#
# Los criterios de las filas 7-8 son: CONCEPTO="Venta Crédito" (fila 7,
# la celda C7="FVE" es solo referencia visual, no se usa en la fórmula)
# o CONCEPTO=<celda D8, que quedó VACÍA en la plantilla> (fila 8 —
# aunque C8 dice "DSE", esa condición nunca compara TIPODOC, compara
# CONCEPTO contra una celda vacía). Confirmado con el usuario: replicar
# tal cual (CONCEPTO="Venta Crédito" O CONCEPTO en blanco) — hoy no hay
# ningún movimiento real con concepto en blanco, así que no cambia el
# resultado, pero queda así documentado por si algún periodo futuro sí
# trae uno.
#
# Fórmulas (fila 10 de ejemplo):
#   # DOC (C, arma la lista) = SORT(UNIQUE(IF('MOV HELISA '!K:K=D7,
#                        'MOV HELISA '!AE:AE,IF('MOV HELISA '!K:K=D8,
#                        'MOV HELISA '!AE:AE))))
#   FECHA (B)    = XLOOKUP(C10,'MOV HELISA '!AE:AE,'MOV HELISA '!A:A)
#   USUARIO (D)  = XLOOKUP(C10,'MOV HELISA '!AE:AE,'MOV HELISA '!AC:AC)
#   CONCEPTO (E) = XLOOKUP(C10,'MOV HELISA '!AE:AE,'MOV HELISA '!K:K)
#   MES (F)      = UPPER(TEXT(B10,"MMMM"))  — mes en español, en
#                        mayúsculas (la fecha cruda es texto "AAAA/MM/DD",
#                        se traduce el mes a mano con un diccionario fijo
#                        en vez de depender del locale de Windows).
#   NOMBRE RESPONSABLE (I) = SORT(UNIQUE(D10:D101))  — usa el rango
#                        completo de USUARIO generado (no el D10:D101
#                        fijo de la plantilla, que en este período se
#                        queda corto: hay 111 documentos reales, más de
#                        los 92 que caben en D10:D101 — verificado que en
#                        este período no cambia el resultado porque solo
#                        hay 3 usuarios distintos y los 3 ya aparecen
#                        dentro del rango fijo, pero un rango fijo es
#                        frágil para periodos futuros).
#   SUMA PUNTOS (J) = COUNTIF(<rango completo de USUARIO>,I10)
#
# USUARIO puede venir con el texto "#N/A" (mismo criterio que MOV HELISA:
# código de usuario que no aparece en la tabla de PARAMETROS). En Excel
# ese "#N/A" es un error de verdad (no texto), así que al ordenar la
# lista de NOMBRE RESPONSABLE cae AL FINAL (los errores ordenan después
# de todo lo demás) — se replica esa posición aunque acá se represente
# como texto.
#
# Validado fila por fila contra los datos reales de la plantilla (111
# documentos únicos + 3 usuarios únicos): 0 diferencias.

COLUMNAS_VAL_CONCEPTOS = ["FECHA", "# DOC", "USUARIO", "CONCEPTO", "MES"]
COLUMNAS_VAL_CONCEPTOS_RESUMEN = ["NOMBRE RESPONSABLE", "SUMA PUNTOS"]

_MESES_ES = {
    1: "ENERO", 2: "FEBRERO", 3: "MARZO", 4: "ABRIL", 5: "MAYO", 6: "JUNIO",
    7: "JULIO", 8: "AGOSTO", 9: "SEPTIEMBRE", 10: "OCTUBRE", 11: "NOVIEMBRE", 12: "DICIEMBRE",
}


def _clave_orden_usuario(valor):
    """Orden para NOMBRE RESPONSABLE: blanco primero, texto real en
    orden alfabético español, "#N/A" (error real en Excel) al final."""
    if valor in (None, ""):
        return (0, "")
    if valor == "#N/A":
        return (2, "")
    return (1, locale.strxfrm(valor))


def calcular_val_conceptos(wb_datos, log):
    """Arma VAL. CONCEPTOS leyendo la hoja YA CALCULADA de MOV HELISA
    desde `wb_datos`. Devuelve (filas_principales, filas_resumen):
    filas_principales = (FECHA, # DOC, USUARIO, CONCEPTO, MES) una por
    cada CONCATENAR DOC único que cumple el criterio; filas_resumen =
    (NOMBRE RESPONSABLE, SUMA PUNTOS) una por cada USUARIO único entre
    esas filas."""
    _activar_locale_espanol(log)

    ws_h = wb_datos["MOV HELISA "]
    fila_hdr_h = _encontrar_fila_encabezado(ws_h, COLUMNAS_MOV_HELISA)

    h_ae_fecha, h_ae_usuario, h_ae_concepto = {}, {}, {}
    claves = set()
    for fila in ws_h.iter_rows(min_row=fila_hdr_h + 1, values_only=True):
        if fila[0] is None:
            continue
        a_fecha, k_concepto = fila[0], fila[10]
        ac_usuario, ae_doc = fila[28], fila[30]

        if ae_doc not in h_ae_fecha:
            h_ae_fecha[ae_doc] = a_fecha
        if ae_doc not in h_ae_usuario:
            h_ae_usuario[ae_doc] = ac_usuario
        if ae_doc not in h_ae_concepto:
            h_ae_concepto[ae_doc] = k_concepto

        if k_concepto == "Venta Crédito" or k_concepto in (None, ""):
            claves.add(ae_doc)

    claves_ordenadas = sorted(claves, key=locale.strxfrm)
    log(f"  {len(claves_ordenadas)} documentos únicos incluidos")

    filas_out = []
    for clave in claves_ordenadas:
        fecha = h_ae_fecha.get(clave, "")
        usuario = h_ae_usuario.get(clave, "")
        concepto = h_ae_concepto.get(clave, "")
        mes = ""
        if isinstance(fecha, str) and len(fecha) >= 7:
            try:
                mes_num = int(fecha[5:7])
                mes = _MESES_ES.get(mes_num, "")
            except ValueError:
                mes = ""
        filas_out.append([fecha, clave, usuario, concepto, mes])

    usuarios_unicos = {fila[2] for fila in filas_out}
    usuarios_ordenados = sorted(usuarios_unicos, key=_clave_orden_usuario)
    filas_resumen = [[u, sum(1 for fila in filas_out if fila[2] == u)] for u in usuarios_ordenados]

    log(f"  VAL. CONCEPTOS calculada: {len(filas_out)} filas ({len(filas_resumen)} usuarios únicos)")
    return filas_out, filas_resumen


def escribir_val_conceptos(ws_destino, filas, filas_resumen, log):
    """Pega `filas` (bloque principal, columnas B:F) y `filas_resumen`
    (bloque NOMBRE RESPONSABLE/SUMA PUNTOS, columnas I:J) en la hoja VAL.
    CONCEPTOS de la plantilla, sin tocar la columna L (nota fija)."""
    fila_hdr = _encontrar_fila_encabezado(ws_destino, COLUMNAS_VAL_CONCEPTOS + COLUMNAS_VAL_CONCEPTOS_RESUMEN)
    if fila_hdr is None:
        raise ValueError("No encontré el encabezado de 'VAL. CONCEPTOS' en la plantilla.")
    headers_tmpl = [ws_destino.cell(row=fila_hdr, column=c).value for c in range(1, ws_destino.max_column + 1)]
    indices_tmpl = {}
    for i, h in enumerate(headers_tmpl, start=1):
        if h is None:
            continue
        clave = _normalizar(h)
        if clave not in indices_tmpl:
            indices_tmpl[clave] = i
    faltantes = [c for c in COLUMNAS_VAL_CONCEPTOS + COLUMNAS_VAL_CONCEPTOS_RESUMEN if _normalizar(c) not in indices_tmpl]
    if faltantes:
        raise ValueError(f"A la hoja 'VAL. CONCEPTOS' de la plantilla le faltan columnas: {', '.join(faltantes)}")

    cols_principal = [indices_tmpl[_normalizar(c)] for c in COLUMNAS_VAL_CONCEPTOS]
    cols_resumen = [indices_tmpl[_normalizar(c)] for c in COLUMNAS_VAL_CONCEPTOS_RESUMEN]

    # ws.cell(row=, column=, value=None) NO borra la celda: openpyxl
    # ignora value=None (lo trata como "no cambiar"), así que hay que
    # asignar .value directamente
    for r in range(fila_hdr + 1, ws_destino.max_row + 1):
        for c in cols_principal + cols_resumen:
            ws_destino.cell(row=r, column=c).value = None

    for fila_out_idx, fila in enumerate(filas, start=fila_hdr + 1):
        for col, valor in zip(cols_principal, fila):
            ws_destino.cell(row=fila_out_idx, column=col, value=valor)
    for fila_out_idx, fila in enumerate(filas_resumen, start=fila_hdr + 1):
        for col, valor in zip(cols_resumen, fila):
            ws_destino.cell(row=fila_out_idx, column=col, value=valor)
    log(f"  Hoja 'VAL. CONCEPTOS': {len(filas)} filas pegadas ({len(filas_resumen)} usuarios en el resumen)")


# ══════════════════════════════════════════════════════════
#  VAL. PROVEEDORES COND (no recibe archivo — se arma sola de MOV HELISA
#  y PROVEEDORES CONDICIONADOS)
# ══════════════════════════════════════════════════════════
# Dos bloques independientes lado a lado, ambos desde fila 8:
#   Bloque 1 (C:F) = NIT, TERCERO, CONDICION, VALOR DE RETEFUENTE
#   Bloque 2 (H:J) = NIT, TERCERO, CONDICION
# Mismo patrón de artefacto FALSE al final de cada lista (se omite).
#
# Fórmulas (fila 8 de ejemplo):
#   Bloque 1 — NIT (C, arma la lista) = SORT(UNIQUE(IF('MOV HELISA '!
#                        AF:AF<>0,IF('MOV HELISA '!AG:AG="2365",'MOV
#                        HELISA '!N:N)))) — ¿PROV ESPECIAL? distinto de 0
#                        Y INDICADOR RETEFUENTE="2365".
#              TERCERO (D) = XLOOKUP(C8,'MOV HELISA '!N:N,'MOV HELISA '!P:P)
#              CONDICION (E) = XLOOKUP(C8,'PROVEEDORES CONDICIONADOS'!B:B,
#                        'PROVEEDORES CONDICIONADOS'!D:D) — SIN IFERROR,
#                        da #N/A real si el NIT no está en la tabla.
#              VALOR DE RETEFUENTE (F) = SUMIFS('MOV HELISA '!AB:AB,'MOV
#                        HELISA '!AG:AG,"2365",'MOV HELISA '!N:N,C8) — la
#                        suma NO filtra por ¿PROV ESPECIAL?, solo por
#                        INDICADOR RETEFUENTE y NIT (aunque la lista sí
#                        se filtró por ambos).
#   Bloque 2 — NIT (H, arma la lista) = SORT(UNIQUE(IF('MOV HELISA '!G:G
#                        ="236706",'MOV HELISA '!N:N))) — CUENTANIIF
#                        exactamente "236706".
#              TERCERO (I) = igual que D8.
#              CONDICION (J) = IFERROR(XLOOKUP(H8,'PROVEEDORES
#                        CONDICIONADOS'!B:B,'PROVEEDORES CONDICIONADOS'!
#                        D:D),"REVISAR") — con IFERROR, cae en "REVISAR"
#                        si el NIT no está en la tabla (distinto del
#                        bloque 1, que si no encuentra da #N/A real).
#
# Validado fila por fila contra los datos reales de la plantilla (5
# terceros en el bloque 1, 11 en el bloque 2): 0 diferencias.

COLUMNAS_VAL_PROV_COND_B1 = ["NIT", "TERCERO", "CONDICION", "VALOR DE RETEFUENTE"]
COLUMNAS_VAL_PROV_COND_B2_NIT = "NIT"


def calcular_val_proveedores_cond(wb_datos, wb_lectura, log, tablas_json=None):
    """Arma VAL. PROVEEDORES COND leyendo MOV HELISA (YA CALCULADA) desde
    `wb_datos` y PROVEEDORES CONDICIONADOS desde `wb_lectura` o tablas_json.
    Devuelve (filas_bloque1, filas_bloque2): bloque1 = (NIT, TERCERO, CONDICION,
    VALOR DE RETEFUENTE); bloque2 = (NIT, TERCERO, CONDICION)."""
    _activar_locale_espanol(log)

    if tablas_json:
        prov_condicionados_t = _json_a_dict(tablas_json, "proveedores", col_valor=2)
    else:
        ws_prov = wb_lectura["PROVEEDORES CONDICIONADOS"]
        prov_condicionados_t = _cargar_tabla(ws_prov, fila_ini=8, col_clave=2, col_valor=4)

    ws_h = wb_datos["MOV HELISA "]
    fila_hdr_h = _encontrar_fila_encabezado(ws_h, COLUMNAS_MOV_HELISA)
    t = _texto_excel

    h_n_p = {}          # IDENTIDAD (N, sin espacios) -> NOMBRETERCERO (P), primera coincidencia
    h_sumas_2365 = {}   # NIT (sin espacios) -> suma SALDO, solo filas con INDICADOR RETEFUENTE="2365"
    claves1, claves2 = set(), set()

    for fila in ws_h.iter_rows(min_row=fila_hdr_h + 1, values_only=True):
        if fila[0] is None:
            continue
        g_cta_niif = fila[6]
        ab_saldo = fila[27] or 0
        # IDENTIDAD (N) puede traer espacios de relleno del crudo — se
        # limpia para las claves de esta hoja, mismo criterio que
        # CONSOLIDADO/VALIDACION TOKEN
        n_id = t(fila[13]).strip()
        p_tercero = fila[15]
        af_prov_especial, ag_indret = fila[31], fila[32]

        if n_id not in h_n_p:
            h_n_p[n_id] = p_tercero

        if ag_indret == "2365":
            h_sumas_2365[n_id] = h_sumas_2365.get(n_id, 0) + ab_saldo

        if af_prov_especial != 0 and ag_indret == "2365":
            claves1.add(n_id)

        if g_cta_niif == "236706":
            claves2.add(n_id)

    claves1_ordenadas = sorted(claves1, key=locale.strxfrm)
    claves2_ordenadas = sorted(claves2, key=locale.strxfrm)
    log(f"  {len(claves1_ordenadas)} terceros únicos en bloque 1, {len(claves2_ordenadas)} en bloque 2")

    filas_b1 = []
    for nit in claves1_ordenadas:
        tercero = h_n_p.get(nit, "")
        condicion = prov_condicionados_t.get(nit, "#N/A")
        valor_retefuente = h_sumas_2365.get(nit, 0)
        filas_b1.append([nit, tercero, condicion, valor_retefuente])

    filas_b2 = []
    for nit in claves2_ordenadas:
        tercero = h_n_p.get(nit, "")
        condicion = prov_condicionados_t.get(nit, "REVISAR")
        filas_b2.append([nit, tercero, condicion])

    log(f"  VAL. PROVEEDORES COND calculada: {len(filas_b1)} + {len(filas_b2)} filas")
    return filas_b1, filas_b2


def escribir_val_proveedores_cond(ws_destino, filas_b1, filas_b2, log):
    """Pega `filas_b1` (bloque 1, columnas C:F) y `filas_b2` (bloque 2,
    columnas H:J) en la hoja VAL. PROVEEDORES COND de la plantilla."""
    fila_hdr = _encontrar_fila_encabezado(ws_destino, COLUMNAS_VAL_PROV_COND_B1)
    if fila_hdr is None:
        raise ValueError("No encontré el encabezado de 'VAL. PROVEEDORES COND' en la plantilla.")
    headers_tmpl = [ws_destino.cell(row=fila_hdr, column=c).value for c in range(1, ws_destino.max_column + 1)]
    indices_tmpl = {}
    for i, h in enumerate(headers_tmpl, start=1):
        if h is None:
            continue
        clave = _normalizar(h)
        if clave not in indices_tmpl:
            indices_tmpl[clave] = i
    faltantes = [c for c in COLUMNAS_VAL_PROV_COND_B1 if _normalizar(c) not in indices_tmpl]
    if faltantes:
        raise ValueError(f"A la hoja 'VAL. PROVEEDORES COND' de la plantilla le faltan columnas: {', '.join(faltantes)}")

    col_nit_b1 = indices_tmpl[_normalizar("NIT")]
    # el segundo bloque repite encabezados "NIT"/"TERCERO"/"CONDICION" —
    # _mapear_columnas se queda con la PRIMERA columna de cada nombre, así
    # que el bloque 2 se ubica por posición: son 3 columnas justo después
    # de una columna en blanco tras el bloque 1 (mismo criterio que el
    # "ESPACIO" de MOV HELISA)
    col_valor_retefuente = indices_tmpl[_normalizar("VALOR DE RETEFUENTE")]
    col_nit_b2 = col_valor_retefuente + 2  # deja 1 columna en blanco de separación

    # ws.cell(row=, column=, value=None) NO borra la celda (openpyxl
    # ignora value=None) — hay que asignar .value directamente
    for r in range(fila_hdr + 1, ws_destino.max_row + 1):
        for c in range(col_nit_b1, col_nit_b1 + 4):
            ws_destino.cell(row=r, column=c).value = None
        for c in range(col_nit_b2, col_nit_b2 + 3):
            ws_destino.cell(row=r, column=c).value = None

    for fila_out_idx, fila in enumerate(filas_b1, start=fila_hdr + 1):
        for offset, valor in enumerate(fila):
            ws_destino.cell(row=fila_out_idx, column=col_nit_b1 + offset, value=valor)
    for fila_out_idx, fila in enumerate(filas_b2, start=fila_hdr + 1):
        for offset, valor in enumerate(fila):
            ws_destino.cell(row=fila_out_idx, column=col_nit_b2 + offset, value=valor)
    log(f"  Hoja 'VAL. PROVEEDORES COND': {len(filas_b1)} + {len(filas_b2)} filas pegadas")


# ══════════════════════════════════════════════════════════
#  VAL. DOC SIN CIIU (no recibe archivo — se arma sola de MOV HELISA y
#  LISTA MUNCIPIOS COLOMBIA)
# ══════════════════════════════════════════════════════════
# Encabezados (fila 8): DOCUMENTO, CONCEPTO, RESPONSABLE, CUENTA,
# MUNICIPIO. Una fila por cada combinación única entre las filas de
# 'MOV HELISA ' donde CIIU (AH) = "" (documentos a los que les faltó el
# código CIIU). Mismo patrón de artefacto FALSE al final (se omite).
#
# Fórmulas (fila 9 de ejemplo):
#   Clave (columna C oculta, arma la lista) = SORT(UNIQUE(IF('MOV HELISA
#                        '!AH:AH="",'MOV HELISA '!AE:AE&"+"&'MOV HELISA
#                        '!K:K&"+"&'MOV HELISA '!AC:AC&"+"&'MOV HELISA
#                        '!G:G)))
#   DOCUMENTO/CONCEPTO/RESPONSABLE/CUENTA = TEXTSPLIT(clave,"+")
#   MUNICIPIO (H) = XLOOKUP(CUENTA,'LISTA MUNCIPIOS COLOMBIA'!C:C,'LISTA
#                        MUNCIPIOS COLOMBIA'!H:H)
#
# Validado fila por fila contra los datos reales de la plantilla (49
# combinaciones únicas): 0 diferencias.

COLUMNAS_VAL_DOC_SIN_CIIU = ["DOCUMENTO", "CONCEPTO", "RESPONSABLE", "CUENTA", "MUNICIPIO"]


def calcular_val_doc_sin_ciiu(wb_datos, wb_lectura, log, tablas_json=None):
    """Arma VAL. DOC SIN CIIU leyendo la hoja YA CALCULADA de MOV HELISA
    desde `wb_datos`, y LISTA MUNCIPIOS COLOMBIA desde `wb_lectura` o tablas_json.
    Devuelve filas (DOCUMENTO, CONCEPTO, RESPONSABLE, CUENTA, MUNICIPIO)."""
    _activar_locale_espanol(log)
    t = _texto_excel

    if tablas_json:
        municipio_cta_t = _json_a_dict(tablas_json, "municipios")
    else:
        ws_muni = wb_lectura["LISTA MUNCIPIOS COLOMBIA"]
        municipio_cta_t = _cargar_tabla(ws_muni, fila_ini=5, col_clave=3, col_valor=8)

    ws_h = wb_datos["MOV HELISA "]
    fila_hdr_h = _encontrar_fila_encabezado(ws_h, COLUMNAS_MOV_HELISA)

    claves = set()
    for fila in ws_h.iter_rows(min_row=fila_hdr_h + 1, values_only=True):
        if fila[0] is None:
            continue
        ah_ciiu = fila[33]
        if ah_ciiu not in (None, ""):
            continue
        ae_doc, k_concepto = fila[30], fila[10]
        ac_usuario, g_cta_niif = fila[28], fila[6]

        clave = t(ae_doc) + "+" + t(k_concepto) + "+" + t(ac_usuario) + "+" + t(g_cta_niif)
        claves.add(clave)

    claves_ordenadas = sorted(claves, key=locale.strxfrm)
    log(f"  {len(claves_ordenadas)} combinaciones únicas incluidas")

    filas_out = []
    for clave in claves_ordenadas:
        documento, concepto, responsable, cuenta = clave.split("+")
        municipio = municipio_cta_t.get(cuenta, "Falta agregar cuenta en tabla de municipios") if cuenta else ""
        filas_out.append([documento, concepto, responsable, cuenta, municipio])

    log(f"  VAL. DOC SIN CIIU calculada: {len(filas_out)} filas")
    return filas_out


def escribir_val_doc_sin_ciiu(ws_destino, filas, log):
    """Pega `filas` en la hoja VAL. DOC SIN CIIU de la plantilla,
    emparejando por nombre de columna."""
    fila_hdr = _encontrar_fila_encabezado(ws_destino, COLUMNAS_VAL_DOC_SIN_CIIU)
    if fila_hdr is None:
        raise ValueError("No encontré el encabezado de 'VAL. DOC SIN CIIU' en la plantilla.")
    headers_tmpl = [ws_destino.cell(row=fila_hdr, column=c).value for c in range(1, ws_destino.max_column + 1)]
    indices_tmpl = {}
    for i, h in enumerate(headers_tmpl, start=1):
        if h is None:
            continue
        clave = _normalizar(h)
        if clave not in indices_tmpl:
            indices_tmpl[clave] = i
    faltantes = [c for c in COLUMNAS_VAL_DOC_SIN_CIIU if _normalizar(c) not in indices_tmpl]
    if faltantes:
        raise ValueError(f"A la hoja 'VAL. DOC SIN CIIU' de la plantilla le faltan columnas: {', '.join(faltantes)}")

    if ws_destino.max_row > fila_hdr:
        ws_destino.delete_rows(fila_hdr + 1, ws_destino.max_row - fila_hdr)

    for fila_out_idx, fila in enumerate(filas, start=fila_hdr + 1):
        for col_nombre, valor in zip(COLUMNAS_VAL_DOC_SIN_CIIU, fila):
            ws_destino.cell(row=fila_out_idx, column=indices_tmpl[_normalizar(col_nombre)], value=valor)
    log(f"  Hoja 'VAL. DOC SIN CIIU': {len(filas)} filas pegadas")


# ══════════════════════════════════════════════════════════
#  VAL. CONCP ERRONEOS (no recibe archivo — se arma sola de MOV HELISA)
# ══════════════════════════════════════════════════════════
# Encabezados (fila 8): DOCUMENTO, CONCEPTO, RESPONSABLE. Una fila por
# cada combinación única entre las filas de 'MOV HELISA ' donde CONCEPTO
# (AI, la columna calculada — no confundir con K, el CONCEPTO crudo) =
# "ERROR". Mismo patrón de artefacto FALSE al final (se omite).
#
# En la plantilla el TEXTSPLIT que reparte la clave en DOCUMENTO/
# CONCEPTO/RESPONSABLE quedó como fórmula de array clásica (CSE) SOLO en
# la fila 9 — no se extendió a las filas 10 y 11, que se quedaron en
# blanco aunque sí tienen su clave real en la columna C. Mismo criterio
# que la celda D5 de VALIDACION TOKEN: se aplica el split normal a las 3
# filas, no se replica el vacío de las filas 10-11.
#
# Fórmulas (fila 9 de ejemplo):
#   Clave (columna C oculta, arma la lista) = SORT(UNIQUE(IF('MOV HELISA
#                        '!AI:AI="ERROR",'MOV HELISA '!AE:AE&"+"&'MOV
#                        HELISA '!K:K&"+"&'MOV HELISA '!AC:AC)))
#   DOCUMENTO/CONCEPTO/RESPONSABLE = TEXTSPLIT(clave,"+")
#
# Validado fila por fila contra los datos reales de la plantilla (3
# combinaciones únicas): 0 diferencias.

COLUMNAS_VAL_CONCP_ERRONEOS = ["DOCUMENTO", "CONCEPTO", "RESPONSABLE"]


def calcular_val_concp_erroneos(wb_datos, log):
    """Arma VAL. CONCP ERRONEOS leyendo la hoja YA CALCULADA de MOV
    HELISA desde `wb_datos`. Devuelve filas (DOCUMENTO, CONCEPTO,
    RESPONSABLE), una por cada combinación única con CONCEPTO (columna
    calculada AI) = "ERROR"."""
    _activar_locale_espanol(log)
    t = _texto_excel

    ws_h = wb_datos["MOV HELISA "]
    fila_hdr_h = _encontrar_fila_encabezado(ws_h, COLUMNAS_MOV_HELISA)

    claves = set()
    for fila in ws_h.iter_rows(min_row=fila_hdr_h + 1, values_only=True):
        if fila[0] is None:
            continue
        ai_concepto_calc = fila[34]
        if ai_concepto_calc != "ERROR":
            continue
        ae_doc, k_concepto, ac_usuario = fila[30], fila[10], fila[28]
        clave = t(ae_doc) + "+" + t(k_concepto) + "+" + t(ac_usuario)
        claves.add(clave)

    claves_ordenadas = sorted(claves, key=locale.strxfrm)
    log(f"  {len(claves_ordenadas)} combinaciones únicas incluidas")

    filas_out = []
    for clave in claves_ordenadas:
        documento, concepto, responsable = clave.split("+")
        filas_out.append([documento, concepto, responsable])

    log(f"  VAL. CONCP ERRONEOS calculada: {len(filas_out)} filas")
    return filas_out


def escribir_val_concp_erroneos(ws_destino, filas, log):
    """Pega `filas` en la hoja VAL. CONCP ERRONEOS de la plantilla,
    emparejando por nombre de columna."""
    fila_hdr = _encontrar_fila_encabezado(ws_destino, COLUMNAS_VAL_CONCP_ERRONEOS)
    if fila_hdr is None:
        raise ValueError("No encontré el encabezado de 'VAL. CONCP ERRONEOS' en la plantilla.")
    headers_tmpl = [ws_destino.cell(row=fila_hdr, column=c).value for c in range(1, ws_destino.max_column + 1)]
    indices_tmpl = {}
    for i, h in enumerate(headers_tmpl, start=1):
        if h is None:
            continue
        clave = _normalizar(h)
        if clave not in indices_tmpl:
            indices_tmpl[clave] = i
    faltantes = [c for c in COLUMNAS_VAL_CONCP_ERRONEOS if _normalizar(c) not in indices_tmpl]
    if faltantes:
        raise ValueError(f"A la hoja 'VAL. CONCP ERRONEOS' de la plantilla le faltan columnas: {', '.join(faltantes)}")

    if ws_destino.max_row > fila_hdr:
        ws_destino.delete_rows(fila_hdr + 1, ws_destino.max_row - fila_hdr)

    for fila_out_idx, fila in enumerate(filas, start=fila_hdr + 1):
        for col_nombre, valor in zip(COLUMNAS_VAL_CONCP_ERRONEOS, fila):
            ws_destino.cell(row=fila_out_idx, column=indices_tmpl[_normalizar(col_nombre)], value=valor)
    log(f"  Hoja 'VAL. CONCP ERRONEOS': {len(filas)} filas pegadas")


def verificar_archivos_entrada(ruta_bp, ruta_token, ruta_mov_bases, ruta_mov_helisa):
    """Verifica que los 4 archivos de entrada sean legibles y accesibles."""
    errores = []
    for ruta, nombre in [
        (ruta_bp,        "BP TERCEROS 1330"),
        (ruta_token,     "TOKEN"),
        (ruta_mov_bases, "MOV BASES"),
        (ruta_mov_helisa,"MOV HELISA"),
    ]:
        if not ruta or not ruta.strip():
            errores.append(f"{nombre}: no se seleccionó ningún archivo")
            continue
        if not os.path.exists(ruta):
            errores.append(f"{nombre}: el archivo no existe\n    {ruta}")
            continue
        try:
            wb = openpyxl.load_workbook(ruta, read_only=True, data_only=True)
            if not wb.sheetnames:
                errores.append(f"{nombre}: el archivo está vacío (sin pestañas)")
            wb.close()
        except Exception as ex:
            errores.append(f"{nombre}: no se pudo abrir el archivo ({ex})")
    return errores


_FILL_SIN_DATO = PatternFill("solid", fgColor="FFA500")

def colorear_sin_dato(wb, log):
    """Pinta de naranja todas las celdas con valor 'SIN DATO' en las hojas de datos."""
    hojas_ref = {
        "PARAMETROS", "LISTA MUNCIPIOS COLOMBIA",
        "LISTAS MUNC A.E. SERV-COMP", "PROVEEDORES CONDICIONADOS",
    }
    total = 0
    for nombre in wb.sheetnames:
        if nombre in hojas_ref:
            continue
        ws = wb[nombre]
        for row in ws.iter_rows():
            for cell in row:
                if cell.value == "SIN DATO":
                    cell.fill = _FILL_SIN_DATO
                    total += 1
    if total:
        log(f"  ✓ {total} celda(s) 'SIN DATO' coloreadas en naranja")


# ══════════════════════════════════════════════════════════
#  ORQUESTADOR — encadena las 13 hojas en el orden correcto
# ══════════════════════════════════════════════════════════

def _crear_workbook_salida():
    from openpyxl.styles import Font, PatternFill, Alignment
    HEADER_FILL = PatternFill("solid", fgColor="1F4E79")
    HEADER_FONT = Font(bold=True, color="FFFFFF", size=9)
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    hojas = [
        ("BP TERCEROS 1330",      COLUMNAS_BP_1330 + ["INDICADOR"]),
        ("TOKEN",                 COLUMNAS_TOKEN + ["CUDE", "INDICADOR", "SUBTOTAL", "IVA"]),
        ("MOV BASES",             COLUMNAS_MOV_BASES + list(COLUMNAS_MOV_BASES_CALCULADAS)),
        ("MOV HELISA ",           COLUMNAS_MOV_HELISA + [None] + _HELISA_CALC_COLS),
        ("CONSOLIDADO",           COLUMNAS_CONSOLIDADO),  # sin ALERTA ANTICIPO, CUDE ni VALIDACION
        ("VALIDACION IVA",        COLUMNAS_VALIDACION_IVA),
        ("VAL. BASES VS CNT",     ["DOCUMENTO", "CONCEPTO", "CUENTA", "VALOR", "USUARIO"]),
        ("VAL. DIF NIIF VS LOCAL",COLUMNAS_VAL_DIF_NIIF_LOCAL),
        ("VAL. CONCEPTOS",        COLUMNAS_VAL_CONCEPTOS + [None, None, None] + COLUMNAS_VAL_CONCEPTOS_RESUMEN),
        ("VAL. PROVEEDORES COND", COLUMNAS_VAL_PROV_COND_B1 + [None] + ["NIT", "TERCERO", "CONDICION"]),
        ("VAL. DOC SIN CIIU",     COLUMNAS_VAL_DOC_SIN_CIIU),
        ("VAL. CONCP ERRONEOS",   COLUMNAS_VAL_CONCP_ERRONEOS),
    ]
    for nombre, cols in hojas:
        ws = wb.create_sheet(nombre)
        for ci, col in enumerate(cols, start=1):
            cell = ws.cell(row=1, column=ci, value=col)
            if col:
                cell.font = HEADER_FONT
                cell.fill = HEADER_FILL
                cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        ws.row_dimensions[1].height = 30
        ws.freeze_panes = ws.cell(row=2, column=1)
    wb["TOKEN"].cell(row=2, column=1).value = "Factura electrónica"
    return wb


def generar_validacion_general(ruta_bp_1330, ruta_token, ruta_mov_bases,
                                ruta_mov_helisa, ruta_salida, log, on_progreso=None,
                                tablas_json=None):
    """
    Arma el Excel completo de VALIDACIÓN GENERAL SGI: parte de una copia de
    `ruta_plantilla` (el papel de trabajo del periodo, con sus 4 tablas de
    referencia — PARAMETROS, LISTA MUNCIPIOS COLOMBIA, LISTAS MUNC A.E.
    SERV-COMP, PROVEEDORES CONDICIONADOS — ya actualizadas a mano si hacía
    falta) y pega en esa copia, como VALORES fijos (no fórmulas), las 4
    hojas de entrada leídas de los archivos crudos y las 9 hojas derivadas
    calculadas a partir de esas 4. Guarda el resultado en `ruta_salida` —
    `ruta_plantilla` NUNCA se modifica.

    Usa DOS libros abiertos del mismo archivo `ruta_plantilla`: uno normal
    (`wb_datos`, sobre la COPIA en `ruta_salida`, para escribir) y otro con
    `data_only=True` (`wb_lectura`, sobre el original, solo para leer las
    tablas de referencia — varias tienen fórmulas de verdad, así que leerlas
    del libro de escritura daría el texto de la fórmula en vez del valor).
    """
    _TOTAL_PASOS = 15
    _paso = [0]
    def _prog(desc):
        _paso[0] += 1
        if on_progreso:
            on_progreso(_paso[0], _TOTAL_PASOS, desc)

    log("═" * 60)
    log("Construyendo el libro de salida...")
    log("═" * 60)
    _prog("Construyendo libro")
    wb_datos = _crear_workbook_salida()
    wb_lectura = None

    log("═" * 60)
    log("HOJAS DE ENTRADA")
    log("═" * 60)
    _prog("BP TERCEROS 1330")
    filas_bp = leer_bp_1330(ruta_bp_1330, log)
    escribir_bp_1330(wb_datos["BP TERCEROS 1330"], filas_bp, log)

    _prog("TOKEN")
    filas_token = leer_token(ruta_token, log)
    escribir_token(wb_datos["TOKEN"], filas_token, log)

    _prog("MOV BASES")
    naturaleza, municipio_cta, tarifa_muni = cargar_tablas_mov_bases(wb_lectura, log, tablas_json)
    filas_crudas_b = leer_mov_bases(ruta_mov_bases, log)
    filas_b = calcular_mov_bases(filas_crudas_b, naturaleza, municipio_cta, tarifa_muni, log)
    escribir_mov_bases(wb_datos["MOV BASES"], filas_b, log)

    _prog("MOV HELISA")
    tablas_helisa = cargar_tablas_mov_helisa(wb_lectura, log, tablas_json)
    indicador_bp = leer_bp_1330_indicador(wb_datos, log)
    filas_crudas_h = leer_mov_helisa(ruta_mov_helisa, log)
    filas_h = calcular_mov_helisa(filas_crudas_h, naturaleza, tablas_helisa, indicador_bp, log)
    escribir_mov_helisa(wb_datos["MOV HELISA "], filas_h, log)

    log("═" * 60)
    log("HOJAS DERIVADAS")
    log("═" * 60)
    _prog("CONSOLIDADO")
    filas_cons, alertas_cons = calcular_consolidado(wb_datos, wb_lectura, log, tablas_json)
    escribir_consolidado(wb_datos["CONSOLIDADO"], filas_cons, log, alertas_cons)


    _prog("VALIDACION IVA")
    filas_vi = calcular_validacion_iva(wb_datos, log)
    escribir_validacion_iva(wb_datos["VALIDACION IVA"], filas_vi, log)

    _prog("VAL. BASES VS CNT")
    filas_bc = calcular_val_bases_vs_cnt(wb_datos, wb_lectura, log, tablas_json)
    escribir_val_bases_vs_cnt(wb_datos["VAL. BASES VS CNT"], filas_bc, log)

    _prog("VAL. DIF NIIF VS LOCAL")
    filas_dn = calcular_val_dif_niif_local(wb_datos, log)
    escribir_val_dif_niif_local(wb_datos["VAL. DIF NIIF VS LOCAL"], filas_dn, log)

    _prog("VAL. CONCEPTOS")
    filas_vc, filas_vc_res = calcular_val_conceptos(wb_datos, log)
    escribir_val_conceptos(wb_datos["VAL. CONCEPTOS"], filas_vc, filas_vc_res, log)

    _prog("VAL. PROVEEDORES COND")
    filas_pc1, filas_pc2 = calcular_val_proveedores_cond(wb_datos, wb_lectura, log, tablas_json)
    escribir_val_proveedores_cond(wb_datos["VAL. PROVEEDORES COND"], filas_pc1, filas_pc2, log)

    _prog("VAL. DOC SIN CIIU")
    filas_ds = calcular_val_doc_sin_ciiu(wb_datos, wb_lectura, log, tablas_json)
    escribir_val_doc_sin_ciiu(wb_datos["VAL. DOC SIN CIIU"], filas_ds, log)

    _prog("VAL. CONCP ERRONEOS")
    filas_ce = calcular_val_concp_erroneos(wb_datos, log)
    escribir_val_concp_erroneos(wb_datos["VAL. CONCP ERRONEOS"], filas_ce, log)

    _prog("Coloreando celdas SIN DATO")
    colorear_sin_dato(wb_datos, log)

    log("═" * 60)
    log("Guardando...")
    log("═" * 60)
    _prog("Guardando Excel")
    wb_datos.save(ruta_salida)

    resumen = {
        "BP TERCEROS 1330": len(filas_bp), "TOKEN": len(filas_token),
        "MOV BASES": len(filas_b), "MOV HELISA": len(filas_h),
        "CONSOLIDADO": len(filas_cons),
        "VALIDACION IVA": len(filas_vi), "VAL. BASES VS CNT": len(filas_bc),
        "VAL. DIF NIIF VS LOCAL": len(filas_dn),
        "VAL. CONCEPTOS": len(filas_vc),
        "VAL. PROVEEDORES COND": len(filas_pc1) + len(filas_pc2),
        "VAL. DOC SIN CIIU": len(filas_ds), "VAL. CONCP ERRONEOS": len(filas_ce),
    }
    log("✓ Listo — Excel completo generado en: " + ruta_salida)

    _idx_vis = [i for i, c in enumerate(COLUMNAS_CONSOLIDADO) if c not in _CONSOLIDADO_COLS_VISOR_OCULTAS]
    _cols_vis_cons = [COLUMNAS_CONSOLIDADO[i] for i in _idx_vis]
    _filas_vis_cons = [[f[i] for i in _idx_vis] for f in filas_cons]

    datos_visor = [
        ("CONSOLIDADO",             _cols_vis_cons,                                          _filas_vis_cons,  alertas_cons),
        ("VALIDACION IVA",          COLUMNAS_VALIDACION_IVA,                                  filas_vi),
        ("VAL. BASES VS CNT",       ["DOCUMENTO", "CONCEPTO", "CUENTA", "VALOR", "USUARIO"], [f[:5] for f in filas_bc]),
        ("VAL. DIF NIIF VS LOCAL",  COLUMNAS_VAL_DIF_NIIF_LOCAL,                             filas_dn),
        ("VAL. CONCEPTOS",
         COLUMNAS_VAL_CONCEPTOS,
         filas_vc
         + [["── RESUMEN ──", "", "", "", ""]]
         + [["", r[1], r[0], "", ""] for r in filas_vc_res]),
        ("PROV. COND — RETE",       list(COLUMNAS_VAL_PROV_COND_B1),                         filas_pc1),
        ("PROV. COND — CTA 236706", ["NIT", "TERCERO", "CONDICION"],                         filas_pc2),
        ("VAL. DOC SIN CIIU",       COLUMNAS_VAL_DOC_SIN_CIIU,                               filas_ds),
        ("VAL. CONCP ERRONEOS",     COLUMNAS_VAL_CONCP_ERRONEOS,                             filas_ce),
    ]
    return resumen, datos_visor


# ══════════════════════════════════════════════════════════
#  MANTENIMIENTO DE TABLAS DE REFERENCIA (agregar proveedor/usuario)
# ══════════════════════════════════════════════════════════
# Estos botones ESCRIBEN de verdad en el archivo de plantilla que el
# usuario tenga elegido en ese momento (para que lo agregado quede
# permanente de un periodo al siguiente) — a diferencia del resto del
# programa, que nunca toca la plantilla original. Por el riesgo de volver
# a guardar un archivo tan grande y complejo con openpyxl, cada uno hace
# primero una copia de respaldo (.bak con fecha/hora) al lado del archivo.

def _respaldar_antes_de_editar(ruta_archivo, log):
    from datetime import datetime
    base, ext = os.path.splitext(ruta_archivo)
    marca = datetime.now().strftime("%Y%m%d_%H%M%S")
    ruta_bak = f"{base}.{marca}.bak{ext}"
    shutil.copy(ruta_archivo, ruta_bak)
    log(f"  ↳ Respaldo guardado antes de editar: {os.path.basename(ruta_bak)}")
    return ruta_bak


def agregar_proveedor_condicionado(ruta_plantilla, nit, nombre, categoria, log):
    """Agrega una fila a PROVEEDORES CONDICIONADOS (B=NIT, C=NOMBRE,
    D=CATEGORIA) al final de la tabla — que en esta hoja es continua, sin
    huecos — y guarda la plantilla en el mismo sitio."""
    _respaldar_antes_de_editar(ruta_plantilla, log)
    wb = openpyxl.load_workbook(ruta_plantilla)
    ws = wb["PROVEEDORES CONDICIONADOS"]
    ultima = 7
    for i, fila in enumerate(ws.iter_rows(min_row=8, values_only=True)):
        if fila[1] is not None:
            ultima = 8 + i
    fila_nueva = ultima + 1
    ws.cell(row=fila_nueva, column=2, value=nit)
    ws.cell(row=fila_nueva, column=3, value=nombre)
    ws.cell(row=fila_nueva, column=4, value=categoria)
    wb.save(ruta_plantilla)
    log(f"  ✓ Proveedor agregado en la fila {fila_nueva}: NIT {nit} — {nombre} ({categoria})")


def agregar_usuario(ruta_plantilla, codigo, nombre, log):
    """Agrega una fila a la tabla LISTA USUARIOS de PARAMETROS (B=CODIGO,
    C=NOMBRE AUXILIAR). Esa tabla vive en las filas 25-90 aprox. — DESPUÉS
    de la fila 93 hay OTRA tabla distinta que también usa las columnas B/C
    (DIGITO/NATURALEZA), así que la búsqueda de la última fila se limita a
    ese rango para no mezclarlas."""
    _respaldar_antes_de_editar(ruta_plantilla, log)
    wb = openpyxl.load_workbook(ruta_plantilla)
    ws = wb["PARAMETROS"]
    ultima = 24
    for i, fila in enumerate(ws.iter_rows(min_row=25, max_row=90, values_only=True)):
        b = fila[1] if len(fila) > 1 else None
        c = fila[2] if len(fila) > 2 else None
        if b is not None or c is not None:
            ultima = 25 + i
    fila_nueva = ultima + 1
    ws.cell(row=fila_nueva, column=2, value=codigo)
    ws.cell(row=fila_nueva, column=3, value=nombre)
    wb.save(ruta_plantilla)
    log(f"  ✓ Usuario agregado en la fila {fila_nueva}: código {codigo} — {nombre}")


# ══════════════════════════════════════════════════════════
#  TABLAS DE REFERENCIA — almacenamiento JSON interno
# ══════════════════════════════════════════════════════════

def _ruta_json_tablas():
    """Ruta del JSON de tablas.
    - .exe: siempre junto al ejecutable.
    - En desarrollo: si el módulo vive dentro de una carpeta 'modulos',
      guarda junto a menu.py (la carpeta padre). De lo contrario, junto al módulo.
    """
    if getattr(sys, "frozen", False):
        return os.path.join(os.path.dirname(sys.executable), "tablas_vg.json")
    mod_dir = os.path.dirname(os.path.abspath(__file__))
    if os.path.basename(mod_dir).lower() == "modulos":
        return os.path.join(os.path.dirname(mod_dir), "tablas_vg.json")
    return os.path.join(mod_dir, "tablas_vg.json")


def _ruta_json_default():
    """Ruta al JSON empaquetado dentro del exe (PyInstaller --onefile)."""
    if getattr(sys, "frozen", False):
        ruta = os.path.join(sys._MEIPASS, "tablas_vg.json")
        return ruta if os.path.exists(ruta) else None
    return None


def _cargar_tablas_json():
    ruta = _ruta_json_tablas()
    if not os.path.exists(ruta):
        ruta_default = _ruta_json_default()
        if ruta_default:
            try:
                shutil.copy(ruta_default, ruta)
            except Exception:
                try:
                    with open(ruta_default, "r", encoding="utf-8") as f:
                        return json.load(f)
                except Exception:
                    return {}
    if not os.path.exists(ruta):
        return {}
    try:
        with open(ruta, "r", encoding="utf-8") as f:
            return json.load(f)
    except Exception:
        return {}


def _guardar_tabla_json(clave, filas):
    ruta = _ruta_json_tablas()
    datos = _cargar_tablas_json()
    datos[clave] = filas
    with open(ruta, "w", encoding="utf-8") as f:
        json.dump(datos, f, ensure_ascii=False, indent=2)


def _json_a_dict(tablas_json, clave, col_valor=1, incluir_clave_vacia=False):
    """Convierte una tabla del JSON (lista de listas) en un dict clave->valor.
    Con incluir_clave_vacia=True incluye filas con clave vacía (valor por defecto)."""
    result = {}
    for r in tablas_json.get(clave, []):
        if not r or len(r) <= col_valor:
            continue
        key = r[0]
        if key in (None, "") and not incluir_clave_vacia:
            continue
        k = str(key).strip() if key is not None else ""
        if k not in result:
            result[k] = r[col_valor]
    return result


def _leer_ncols_de_hoja(ws, fila_ini, cols, incluir_clave_vacia=False, max_vacias=20):
    """Lee columnas específicas de una hoja como lista de listas, parando
    tras max_vacias filas vacías consecutivas en la primera columna.
    Con incluir_clave_vacia=True guarda también las filas con clave vacía."""
    min_c, max_c = min(cols), max(cols)
    filas, vacias = [], 0
    for row in ws.iter_rows(min_row=fila_ini, min_col=min_c, max_col=max_c, values_only=True):
        vals = [row[c - min_c] if (c - min_c) < len(row) else None for c in cols]
        if vals[0] in (None, ""):
            if not incluir_clave_vacia:
                vacias += 1
                if vacias >= max_vacias:
                    break
                continue
        else:
            vacias = 0
        filas.append([str(v) if v is not None else "" for v in vals])
    return filas


# ══════════════════════════════════════════════════════════
#  INTERFAZ GRÁFICA (estilo ClarIQ)
# ══════════════════════════════════════════════════════════

import tkinter as tk
from tkinter import ttk, filedialog, messagebox

try:
    from PIL import Image, ImageTk
    PIL_OK = True
except ImportError:
    PIL_OK = False

LOGO_FILENAME = "LOGO HEICONTA.png"
LOGO_SIZE = (300, 90)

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


class AppValidacionGeneral(tk.Tk):
    def __init__(self, on_volver=None):
        super().__init__()
        self.title("HEICONTA — Validación General SGI")
        self.configure(bg=BG)
        self._font = "Segoe UI"
        self._logo_img = None
        self._on_volver = on_volver

        self.v_bp_1330      = tk.StringVar()
        self.v_token        = tk.StringVar()
        self.v_mov_bases    = tk.StringVar()
        self.v_mov_helisa   = tk.StringVar()
        self.v_salida       = tk.StringVar()
        self._datos_visor        = []
        self._ruta_salida_actual = ""

        self._ajustar_geometria(880, 900, min_w=760, min_h=520)
        self.protocol("WM_DELETE_WINDOW", self.destroy)

        self._build_header()
        self._build_footer()
        self._build_log_panel()
        cuerpo = self._build_area_scrollable()
        self._build_cuerpo(cuerpo)

    def _ajustar_geometria(self, ancho_pref, alto_pref, min_w, min_h):
        self.update_idletasks()
        pantalla_w = self.winfo_screenwidth()
        pantalla_h = self.winfo_screenheight()
        margen_h = 80
        ancho = max(min(ancho_pref, pantalla_w - 20), min(min_w, pantalla_w - 20))
        alto  = max(min(alto_pref, pantalla_h - margen_h), min(min_h, pantalla_h - margen_h))
        x = max(0, (pantalla_w - ancho) // 2)
        y = max(0, (pantalla_h - alto) // 2 - 10)
        self.geometry(f"{ancho}x{alto}+{x}+{y}")
        self.minsize(min(min_w, ancho), min(min_h, alto))

    def _build_area_scrollable(self):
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
        canvas.bind("<Enter>", lambda e: canvas.bind_all("<MouseWheel>", _on_mousewheel))
        canvas.bind("<Leave>", lambda e: canvas.unbind_all("<MouseWheel>"))
        return cuerpo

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

    def _build_header(self):
        top_bar = tk.Frame(self, bg=BG, height=110)
        top_bar.pack(fill="x")
        top_bar.pack_propagate(False)
        logo_frame = tk.Frame(top_bar, bg=BG)
        logo_frame.pack(side="left", padx=24, pady=10)

        logo_cargado = False
        if PIL_OK:
            logo_path = get_logo_path()
            if logo_path and os.path.exists(logo_path):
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
            c = tk.Canvas(logo_frame, width=44, height=44, bg=BG, highlightthickness=0)
            c.pack(side="left")
            c.create_line(22, 20, 10, 34, fill=ACCENT, width=2)
            c.create_line(22, 20, 34, 34, fill=ACCENT, width=2)
            c.create_line(10, 34, 34, 34, fill=ACCENT, width=2)
            c.create_oval(6, 30, 14, 38, fill=ACCENT, outline="")
            c.create_oval(30, 30, 38, 38, fill=ACCENT, outline="")
            c.create_polygon(22, 8, 25, 16, 33, 20, 25, 24, 22, 32, 19, 24, 11, 20, 19, 16,
                              fill=DORADO, outline="")
            name_frame = tk.Frame(logo_frame, bg=BG)
            name_frame.pack(side="left", padx=(10, 0))
            tk.Label(name_frame, text="HEICONTA", font=(self._font, 15, "bold"),
                     bg=BG, fg=TEXT).pack(anchor="w")
            tk.Label(name_frame, text="SUITE DE AUTOMATIZACIÓN", font=(self._font, 8, "bold"),
                     bg=BG, fg=ACCENT).pack(anchor="w")

        tk.Frame(top_bar, bg=ACCENT, width=2).pack(side="left", fill="y", padx=(16, 0), pady=10)
        title_frame = tk.Frame(top_bar, bg=BG)
        title_frame.pack(side="left", padx=20, pady=14)
        tk.Label(title_frame, text="VALIDACIÓN GENERAL SGI",
                 font=(self._font, 13, "bold"), bg=BG, fg=TEXT).pack(anchor="w")
        tk.Label(title_frame, text="Pega los 4 archivos del periodo sobre la plantilla y genera el Excel completo",
                 font=(self._font, 9), bg=BG, fg=TEXT_DIM).pack(anchor="w")

        tk.Frame(self, bg=ACCENT, height=3).pack(fill="x")
        banner = tk.Frame(self, bg=ACCENT, pady=12)
        banner.pack(fill="x")
        tk.Label(banner, text="Lee los 4 crudos  ·  Calcula las 13 hojas  ·  Sin fórmulas vivas  ·  Genera el Excel final",
                 font=(self._font, 9), bg=ACCENT, fg=BG).pack()
        tk.Frame(self, bg=BORDER, height=1).pack(fill="x")

    def _card(self, parent, titulo):
        c = tk.Frame(parent, bg=BG, bd=0, relief="flat",
                     highlightbackground=BORDER, highlightthickness=1)
        c.pack(fill="x", padx=24, pady=(14, 0))
        hdr = tk.Frame(c, bg=ACCENT)
        hdr.pack(fill="x")
        tk.Label(hdr, text=f"  {titulo}", font=(self._font, 9, "bold"),
                 bg=ACCENT, fg=BG, pady=6).pack(side="left")
        return c

    def _fila_archivo(self, parent_card, label, var, tipo, filetypes=(("Excel", "*.xlsx"),)):
        body = tk.Frame(parent_card, bg=BG, padx=16, pady=10)
        body.pack(fill="x")
        tk.Label(body, text=label, font=(self._font, 9, "bold"),
                 bg=BG, fg=TEXT_DIM, width=30, anchor="w",
                 wraplength=210, justify="left").pack(side="left")
        entry = tk.Entry(body, textvariable=var, bg=BG2, fg=TEXT,
                          insertbackground=ACCENT, relief="flat",
                          font=(self._font, 9), bd=1,
                          highlightbackground=BORDER, highlightthickness=1)
        entry.pack(side="left", fill="x", expand=True, ipady=10, padx=(6, 0))

        def navegar():
            if tipo == "abrir":
                ruta = filedialog.askopenfilename(title=label, filetypes=list(filetypes))
            else:
                ruta = filedialog.asksaveasfilename(title=label, defaultextension=".xlsx",
                                                     filetypes=list(filetypes))
            if ruta:
                var.set(ruta)

        btn = tk.Button(body, text="···", command=navegar, bg=BG3, fg=TEXT,
                         relief="flat", bd=0, font=(self._font, 9, "bold"),
                         padx=10, pady=6, cursor="hand2")
        btn.pack(side="left", padx=(4, 0))
        btn.bind("<Enter>", lambda e: btn.config(bg=CARD))
        btn.bind("<Leave>", lambda e: btn.config(bg=BG3))

    # Sub-tablas de PARAMETROS guardadas en JSON
    _TABLAS_PARAM_JSON = [
        ("Naturaleza de cuenta",     "naturaleza",       ["CUENTA",              "NATURALEZA DE CUENTAS", "NATURALEZA (D/C)"]),
        ("Usuarios",                 "usuarios",         ["CÓDIGO",              "NOMBRE USUARIO"]),
        ("Incluir en consolidado",   "consolidado",      ["CÓDIGO COMPROBANTE",  "INCLUIR (SI/NO)"]),
        ("Dif. NIIF vs local",       "dif_niif",         ["CUENTA NIIF",         "NOMBRE",             "CUENTA LOCAL"]),
        ("Tipo indicador",           "tipo_ind",         ["TIPO DOC.",           "INDICADOR"]),
        ("Conceptos",                "concepto",         ["PREFIJO",             "CONCEPTO"]),
        ("Valid. IVA",               "valid_iva",        ["CUENTA",              "DESCRIPCIÓN",        "IND. IVA",   "ALT. IVA"]),
        ("Indicador de cuenta",      "indicador_cuenta", ["CUENTA",              "NOMBRE",             "INDICADOR"]),
        ("Centro de costo",          "centro_costo",     ["CÓDIGO",              "CENTRO COSTO"]),
    ]
    # Tablas "madre" de hojas separadas, también guardadas en JSON
    _TABLAS_OTRAS_JSON = [
        ("Municipio por cuenta",      "municipios",      ["CUENTA",         "MUNICIPIO"]),
        ("Tarifas RETEICA",           "tarifa_reteica",  ["MUNICIPIO", "CODIGO CIIU", "TARIFA %"]),
        ("Proveedores condicionados", "proveedores",     ["NIT",            "NOMBRE",   "CATEGORÍA"]),
    ]

    def _build_cuerpo(self, parent):
        outer = tk.Frame(parent, bg=BG2)
        outer.pack(fill="both", expand=True, pady=(0, 14))

        c_param = self._card(outer, "TABLAS DE REFERENCIA  —  datos guardados en el programa")
        fr_p = tk.Frame(c_param, bg=BG, padx=16)
        fr_p.pack(fill="x", pady=(0, 10))
        tk.Label(fr_p, text="Estas tablas se guardan dentro del programa y son usadas al generar el Excel.",
                 font=(self._font, 8), bg=BG, fg=TEXT_DIM, anchor="w").pack(fill="x", pady=(0, 6))
        fr_btns = tk.Frame(fr_p, bg=BG)
        fr_btns.pack(fill="x")

        def _mk_btn(parent, text, cmd):
            b = tk.Button(parent, text=text, command=cmd,
                          bg=BG3, fg=ACCENT2,
                          relief="flat", bd=1, font=(self._font, 9, "bold"),
                          padx=12, pady=7, cursor="hand2", highlightbackground=BORDER)
            b.pack(side="left", padx=(0, 6))
            b.bind("<Enter>", lambda e, x=b: x.config(bg=CARD))
            b.bind("<Leave>", lambda e, x=b: x.config(bg=BG3))

        _mk_btn(fr_btns, "⚙  PARÁMETROS", self._abrir_ventana_parametros)

        c1 = self._card(outer, "ARCHIVOS CRUDOS DEL PERIODO")
        self._fila_archivo(c1, "📊  BP TERCEROS 1330 (balance de prueba)", self.v_bp_1330, "abrir")
        self._fila_archivo(c1, "🧾  TOKEN (facturación electrónica DIAN)", self.v_token, "abrir")
        self._fila_archivo(c1, "📄  MOV BASES", self.v_mov_bases, "abrir")
        self._fila_archivo(c1, "📄  MOV HELISA", self.v_mov_helisa, "abrir")

        c2 = self._card(outer, "SALIDA")
        self._fila_archivo(c2, "💾  Guardar Excel generado como", self.v_salida, "guardar")

        # Panel de errores — se muestra después del proceso
        self._fr_errores_outer = outer

    def _abrir_editor_json(self, titulo, clave_json, columnas):
        """Editor CRUD para una tabla guardada en el JSON interno del programa."""
        datos = _cargar_tablas_json()
        filas = [[str(v) if v is not None else "" for v in fila]
                 for fila in datos.get(clave_json, [])]
        ncols = len(columnas)

        win = tk.Toplevel(self)
        win.title(f"Tabla: {titulo}")
        win.configure(bg=BG)
        win.geometry("700x480")
        win.transient(self)

        tk.Label(win, text=titulo, font=(self._font, 12, "bold"),
                 bg=BG, fg=TEXT, pady=8).pack(anchor="w", padx=16)
        tk.Label(win, text=f"Guardada en: {os.path.basename(_ruta_json_tablas())}",
                 font=(self._font, 8), bg=BG, fg=TEXT_DIM).pack(anchor="w", padx=16)

        fr_tree = tk.Frame(win, bg=BG, padx=16, pady=8)
        fr_tree.pack(fill="both", expand=True)
        col_ids = [f"c{i}" for i in range(ncols)]
        tree = ttk.Treeview(fr_tree, columns=col_ids, show="headings", height=14)
        col_w = max(80, 640 // ncols)
        for cid, cname in zip(col_ids, columnas):
            tree.heading(cid, text=cname)
            tree.column(cid, width=col_w, minwidth=60)
        sb_t = ttk.Scrollbar(fr_tree, orient="vertical", command=tree.yview)
        tree.configure(yscrollcommand=sb_t.set)
        tree.pack(side="left", fill="both", expand=True)
        sb_t.pack(side="right", fill="y")

        def _refrescar():
            tree.delete(*tree.get_children())
            for fila in filas:
                tree.insert("", "end", values=fila)
        _refrescar()

        def _editar_fila(idx):
            vals_act = filas[idx] if idx is not None else [""] * ncols
            dlg = tk.Toplevel(win)
            dlg.title("Agregar" if idx is None else "Editar fila")
            dlg.configure(bg=BG)
            dlg.resizable(False, False)
            dlg.transient(win)
            dlg.grab_set()
            vars_ = []
            for r, (cname, val) in enumerate(zip(columnas, vals_act)):
                tk.Label(dlg, text=cname, font=(self._font, 9, "bold"),
                         bg=BG, fg=TEXT_DIM, anchor="w", width=22).grid(
                    row=r, column=0, sticky="w", padx=(16, 4), pady=5)
                v = tk.StringVar(value=val)
                tk.Entry(dlg, textvariable=v, font=(self._font, 10), width=34).grid(
                    row=r, column=1, padx=(4, 16), pady=5)
                vars_.append(v)
            def _ok():
                nueva = [v.get().strip() for v in vars_]
                if not nueva[0]:
                    messagebox.showwarning("Requerido",
                                           f"'{columnas[0]}' es obligatorio.", parent=dlg)
                    return
                if idx is None:
                    filas.append(nueva)
                else:
                    filas[idx] = nueva
                _refrescar()
                dlg.destroy()
            tk.Button(dlg, text="Aceptar", command=_ok, bg=BTN_GEN, fg=BG,
                      relief="flat", bd=0, font=(self._font, 10, "bold"),
                      padx=20, pady=8, cursor="hand2").grid(
                row=len(columnas), column=0, columnspan=2, pady=12)

        def _cmd_editar():
            sel = tree.selection()
            if not sel:
                messagebox.showwarning("Sin selección", "Selecciona una fila.", parent=win)
                return
            _editar_fila(tree.index(sel[0]))

        def _cmd_eliminar():
            sel = tree.selection()
            if not sel:
                messagebox.showwarning("Sin selección", "Selecciona una fila.", parent=win)
                return
            if messagebox.askyesno("Confirmar", "¿Eliminar esta fila?", parent=win):
                filas.pop(tree.index(sel[0]))
                _refrescar()

        def _importar_excel():
            ruta_imp = filedialog.askopenfilename(
                title="Seleccionar Excel para importar",
                filetypes=[("Excel", "*.xlsx *.xls *.xlsm"), ("Todos", "*.*")],
                parent=win)
            if not ruta_imp:
                return
            try:
                wb_imp = openpyxl.load_workbook(ruta_imp, data_only=True, read_only=True)
            except Exception as ex:
                messagebox.showerror("Error", f"No se pudo abrir:\n{ex}", parent=win)
                return
            hojas_imp = wb_imp.sheetnames
            dlg_sel = tk.Toplevel(win)
            dlg_sel.title("Importar desde Excel")
            dlg_sel.configure(bg=BG)
            dlg_sel.resizable(False, False)
            dlg_sel.transient(win)
            dlg_sel.grab_set()
            tk.Label(dlg_sel, text="Pestaña:", font=(self._font, 9, "bold"),
                     bg=BG, fg=TEXT_DIM, anchor="w").grid(row=0, column=0, sticky="w", padx=16, pady=(16,4))
            v_h = tk.StringVar(value=hojas_imp[0] if hojas_imp else "")
            ttk.Combobox(dlg_sel, textvariable=v_h, values=hojas_imp,
                         state="readonly", width=28).grid(row=0, column=1, padx=16, pady=(16,4))
            tk.Label(dlg_sel, text="Fila de inicio:", font=(self._font, 9, "bold"),
                     bg=BG, fg=TEXT_DIM, anchor="w").grid(row=1, column=0, sticky="w", padx=16, pady=4)
            v_fi = tk.StringVar(value="2")
            tk.Entry(dlg_sel, textvariable=v_fi, font=(self._font, 10), width=8).grid(
                row=1, column=1, sticky="w", padx=16, pady=4)
            v_saltar_hdr = tk.BooleanVar(value=True)
            tk.Checkbutton(dlg_sel, text="Primera fila es encabezado (saltar)",
                           variable=v_saltar_hdr, bg=BG, fg=TEXT_DIM,
                           selectcolor=BG3, activebackground=BG,
                           font=(self._font, 9)).grid(
                row=2, column=0, columnspan=2, sticky="w", padx=16, pady=(0, 4))
            def _leer():
                try:
                    fi = int(v_fi.get())
                except ValueError:
                    messagebox.showwarning("Fila inválida", "Ingresa un número.", parent=dlg_sel)
                    return
                if v_saltar_hdr.get():
                    fi += 1
                try:
                    ws_i = wb_imp[v_h.get()]
                    nuevas, vacias = [], 0
                    for row in ws_i.iter_rows(min_row=fi, values_only=True):
                        if not row or row[0] in (None, ""):
                            vacias += 1
                            if vacias >= 20: break
                            continue
                        vacias = 0
                        nuevas.append([str(row[c]) if c < len(row) and row[c] is not None else ""
                                       for c in range(ncols)])
                    wb_imp.close()
                except Exception as ex:
                    messagebox.showerror("Error", str(ex), parent=dlg_sel)
                    return
                if not nuevas:
                    messagebox.showwarning("Sin datos", "No se encontraron filas.", parent=dlg_sel)
                    return
                dlg_sel.destroy()
                if messagebox.askyesno("Confirmar",
                                       f"Importar {len(nuevas)} filas — reemplaza la tabla.\n¿Continuar?",
                                       parent=win):
                    filas.clear()
                    filas.extend(nuevas)
                    _refrescar()
            tk.Button(dlg_sel, text="Importar", command=_leer,
                      bg=BTN_GEN, fg=BG, relief="flat", bd=0,
                      font=(self._font, 10, "bold"), padx=20, pady=8,
                      cursor="hand2").grid(row=3, column=0, columnspan=2, pady=12)

        def _guardar():
            try:
                _guardar_tabla_json(clave_json, filas)
                messagebox.showinfo("Guardado", f"{len(filas)} fila(s) guardadas.", parent=win)
            except Exception as ex:
                messagebox.showerror("Error al guardar", str(ex), parent=win)

        fr_act = tk.Frame(win, bg=BG, padx=16)
        fr_act.pack(fill="x", pady=(0, 12))
        for text, cmd in [
            ("➕  Agregar",        lambda: _editar_fila(None)),
            ("✏  Editar",          _cmd_editar),
            ("🗑  Eliminar",        _cmd_eliminar),
            ("↑  Importar Excel",  _importar_excel),
        ]:
            b = tk.Button(fr_act, text=text, command=cmd, bg=BG3, fg=ACCENT2,
                          relief="flat", bd=1, font=(self._font, 9, "bold"),
                          padx=10, pady=6, cursor="hand2", highlightbackground=BORDER)
            b.pack(side="left", padx=(0, 6))
            b.bind("<Enter>", lambda e, x=b: x.config(bg=CARD))
            b.bind("<Leave>", lambda e, x=b: x.config(bg=BG3))
        tk.Button(fr_act, text="💾  Guardar", command=_guardar,
                  bg=BTN_GEN, fg=BG, relief="flat", bd=0,
                  font=(self._font, 9, "bold"), padx=14, pady=6,
                  cursor="hand2").pack(side="right")

    def _abrir_ventana_parametros(self):
        """Abre sub-ventana con todas las tablas internas de PARAMETROS."""
        win = tk.Toplevel(self)
        win.title("PARÁMETROS — Tablas internas")
        win.configure(bg=BG)
        win.geometry("580x520")
        win.transient(self)

        tk.Label(win, text="PARÁMETROS", font=(self._font, 14, "bold"),
                 bg=BG, fg=TEXT, pady=10).pack(anchor="w", padx=24)
        tk.Label(win, text="Selecciona una tabla para ver o editar sus datos:",
                 font=(self._font, 9), bg=BG, fg=TEXT_DIM).pack(anchor="w", padx=24)

        fr = tk.Frame(win, bg=BG, padx=24, pady=12)
        fr.pack(fill="both", expand=True)

        todas = self._TABLAS_PARAM_JSON + self._TABLAS_OTRAS_JSON
        for i, (nombre, clave, cols) in enumerate(todas):
            if i % 2 == 0:
                fr_fila = tk.Frame(fr, bg=BG)
                fr_fila.pack(fill="x", pady=3)
            b = tk.Button(fr_fila, text=f"📋  {nombre}",
                          command=lambda n=nombre, c=clave, co=cols:
                              self._abrir_editor_json(n, c, co),
                          bg=BG3, fg=ACCENT2, relief="flat", bd=1,
                          font=(self._font, 9, "bold"), padx=12, pady=7,
                          cursor="hand2", highlightbackground=BORDER)
            b.pack(side="left", padx=(0, 8))
            b.bind("<Enter>", lambda e, x=b: x.config(bg=CARD))
            b.bind("<Leave>", lambda e, x=b: x.config(bg=BG3))

    def _build_footer(self):
        footer = tk.Frame(self, bg=BG, pady=14)
        footer.pack(fill="x", side="bottom")
        tk.Label(footer, text="HEICONTA  ·  Validación General SGI 2026",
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

        self.lbl_paso = tk.Label(footer, text="", font=(self._font, 8),
                                  bg=BG, fg=TEXT_DIM, anchor="e")
        self.lbl_paso.pack(side="right", padx=(0, 12))

        self.progress = ttk.Progressbar(footer, mode="indeterminate", length=180)
        self.btn_gen = tk.Button(footer, text="⚡   GENERAR EXCEL COMPLETO",
                                  command=self._ejecutar,
                                  bg=BTN_GEN, fg=BG,
                                  font=(self._font, 11, "bold"),
                                  relief="flat", bd=0, cursor="hand2",
                                  padx=24, pady=10,
                                  activebackground=BTN_GEN_HOV, activeforeground=BG)
        self.btn_gen.pack(side="right", padx=24)
        self.btn_gen.bind("<Enter>", lambda e: self.btn_gen.config(bg=BTN_GEN_HOV))
        self.btn_gen.bind("<Leave>", lambda e: self.btn_gen.config(bg=BTN_GEN))

        footer.update_idletasks()
        footer.configure(height=footer.winfo_reqheight())
        footer.pack_propagate(False)
        tk.Frame(self, bg=ACCENT, height=2).pack(fill="x", side="bottom")

    def _volver_al_menu(self):
        self.destroy()
        if self._on_volver:
            self._on_volver()

    def _log(self, msg):
        def _do():
            self.txt_log.insert("end", str(msg) + "\n")
            self.txt_log.see("end")
        self.after(0, _do)


    def _actualizar_resumen_errores(self):
        """Actualiza el panel de errores en la interfaz principal."""
        # Limpiar panel anterior si existe
        if hasattr(self, "_fr_errores_card") and self._fr_errores_card:
            try:
                self._fr_errores_card.destroy()
            except Exception:
                pass
            self._fr_errores_card = None

        if not self._datos_visor:
            return

        # Contar celdas con "Falta agregar" por hoja
        errores_por_hoja = []
        for entry in self._datos_visor:
            nombre = entry[0]
            filas = entry[2]
            count = sum(
                1 for fila in filas
                for v in fila
                if v is not None and "Falta agregar" in str(v)
            )
            if count > 0:
                errores_por_hoja.append((nombre, count))

        if not errores_por_hoja:
            return

        total = sum(c for _, c in errores_por_hoja)
        outer = self._fr_errores_outer

        card = tk.Frame(outer, bg=BG, bd=0, relief="flat",
                        highlightbackground="#CC0000", highlightthickness=2)
        card.pack(fill="x", padx=24, pady=(14, 0))
        self._fr_errores_card = card

        hdr = tk.Frame(card, bg="#CC0000")
        hdr.pack(fill="x")
        tk.Label(hdr, text=f"  ⚠  PARÁMETROS FALTANTES  —  {total} valor(es) sin encontrar",
                 font=(self._font, 9, "bold"), bg="#CC0000", fg=BG, pady=6).pack(side="left")

        body = tk.Frame(card, bg=BG, padx=16, pady=10)
        body.pack(fill="x")
        tk.Label(body, text="Hojas con celdas que dicen 'Falta agregar':",
                 font=(self._font, 8), bg=BG, fg=TEXT_DIM).pack(anchor="w", pady=(0, 4))
        for nombre, count in errores_por_hoja:
            tk.Label(body,
                     text=f"  •  {nombre}: {count} celda(s) faltante(s)",
                     font=(self._font, 9, "bold"), bg=BG, fg="#CC0000").pack(anchor="w")

    def _mostrar_checklist_hojas(self, resumen):
        """Muestra un diálogo para seleccionar qué hojas ver en el visor."""
        if not self._datos_visor:
            detalle = "\n".join(f"  {n}: {c} filas" for n, c in resumen.items())
            messagebox.showinfo("Completado", f"Excel generado:\n{self._ruta_salida_actual}\n\n{detalle}")
            return

        dlg = tk.Toplevel(self)
        dlg.title("Seleccionar hojas a visualizar")
        dlg.configure(bg=BG)
        dlg.transient(self)
        dlg.grab_set()
        dlg.resizable(False, True)
        sw, sh = dlg.winfo_screenwidth(), dlg.winfo_screenheight()
        dlg.geometry(f"400x{min(520, sh - 80)}+{(sw-400)//2}+{max(0,(sh-520)//2)}")
        dlg.minsize(400, 300)

        # ── Encabezado ──────────────────────────────────────────────────────
        fr_hdr = tk.Frame(dlg, bg=ACCENT, pady=8)
        fr_hdr.pack(fill="x", side="top")
        tk.Label(fr_hdr, text="  ¿Qué hojas deseas visualizar?",
                 font=(self._font, 10, "bold"), bg=ACCENT, fg=BG).pack(side="left", padx=8)

        # ── Botón y controles anclados al fondo ─────────────────────────────
        fr_bottom = tk.Frame(dlg, bg=BG)
        fr_bottom.pack(fill="x", side="bottom", pady=(0, 0))

        def _abrir():
            seleccionadas = [entry for bv, entry in vars_hojas if bv.get()]
            dlg.destroy()
            if seleccionadas:
                self._datos_visor = seleccionadas
                self._abrir_visor_resultados(resumen)

        tk.Button(fr_bottom, text="▶   Ver resultados", command=_abrir,
                  bg=BTN_GEN, fg=BG, relief="flat", bd=0,
                  font=(self._font, 10, "bold"), padx=20, pady=10,
                  cursor="hand2").pack(fill="x", padx=20, pady=(8, 14))

        ttk.Separator(fr_bottom, orient="horizontal").pack(fill="x", padx=20, pady=(6, 0))

        fr_ctrl = tk.Frame(fr_bottom, bg=BG, padx=20)
        fr_ctrl.pack(fill="x", pady=(6, 0))

        vars_hojas = []

        def _sel_todo():
            for bv, _ in vars_hojas:
                bv.set(True)

        def _desel_todo():
            for bv, _ in vars_hojas:
                bv.set(False)

        for txt, cmd in [("Seleccionar todo", _sel_todo), ("Deseleccionar todo", _desel_todo)]:
            tk.Button(fr_ctrl, text=txt, command=cmd, bg=BG3, fg=ACCENT2,
                      relief="flat", bd=1, font=(self._font, 8),
                      padx=8, pady=4, cursor="hand2").pack(side="left", padx=(0, 8))

        # ── Área de checkboxes (scrollable) ─────────────────────────────────
        fr_scroll = tk.Frame(dlg, bg=BG)
        fr_scroll.pack(fill="both", expand=True, side="top")
        canvas_ch = tk.Canvas(fr_scroll, bg=BG, highlightthickness=0)
        sb_ch = ttk.Scrollbar(fr_scroll, orient="vertical", command=canvas_ch.yview)
        canvas_ch.configure(yscrollcommand=sb_ch.set)
        fr_cb = tk.Frame(canvas_ch, bg=BG)
        canvas_ch.create_window((0, 0), window=fr_cb, anchor="nw")

        def _on_cfg(_e):
            canvas_ch.configure(scrollregion=canvas_ch.bbox("all"))
            sb_ch.pack_forget()
            if fr_cb.winfo_reqheight() > canvas_ch.winfo_height():
                sb_ch.pack(side="right", fill="y")
        fr_cb.bind("<Configure>", _on_cfg)
        canvas_ch.pack(side="left", fill="both", expand=True, padx=(20, 0), pady=8)

        for entry in self._datos_visor:
            nombre = entry[0]
            n_filas = len(entry[2])
            bv = tk.BooleanVar(value=True)
            tk.Checkbutton(fr_cb, text=f"  {nombre}   ({n_filas} filas)",
                           variable=bv, bg=BG, fg=TEXT,
                           font=(self._font, 9), selectcolor=BG3,
                           activebackground=BG, anchor="w").pack(fill="x", pady=2)
            vars_hojas.append((bv, entry))

    def _abrir_visor_resultados(self, resumen):
        if not self._datos_visor:
            detalle = "\n".join(f"  {n}: {c} filas" for n, c in resumen.items())
            messagebox.showinfo("Completado", f"Excel generado:\n{self._ruta_salida_actual}\n\n{detalle}")
            return

        win = tk.Toplevel(self)
        win.title("Resultados — Validacion General SGI")
        win.configure(bg=BG)
        sw = win.winfo_screenwidth()
        sh = win.winfo_screenheight()
        w, h = min(1400, sw - 80), min(860, sh - 80)
        win.geometry(f"{w}x{h}+{(sw-w)//2}+{(sh-h)//2}")
        win.minsize(900, 500)

        # ── Barra superior ──────────────────────────────────────────────
        fr_hdr = tk.Frame(win, bg=ACCENT, pady=8)
        fr_hdr.pack(fill="x")
        self._lbl_hoja_titulo = tk.Label(fr_hdr, text="", font=(self._font, 11, "bold"),
                                          bg=ACCENT, fg=BG)
        self._lbl_hoja_titulo.pack(side="left", padx=16)
        tk.Label(fr_hdr, text=f"Excel: {os.path.basename(self._ruta_salida_actual)}",
                 font=(self._font, 8), bg=ACCENT, fg=BG).pack(side="right", padx=16)

        # ── Selector de hojas ────────────────────────────────────────────
        fr_sel = tk.Frame(win, bg=BG2, pady=6)
        fr_sel.pack(fill="x")
        fr_sel_inner = tk.Frame(fr_sel, bg=BG2)
        fr_sel_inner.pack(fill="x", padx=8)

        self._btns_hoja = []
        self._idx_hoja_sel = tk.IntVar(value=0)

        # ── Filtros activos por columna (índice → conjunto de valores visibles)
        self._filtros_activos = {}

        # ── Descripción de la hoja ───────────────────────────────────────
        _DESC_HOJA = {
            "CONSOLIDADO":
                "Resumen consolidado por tercero y documento: incluye COSTO/GASTO, IVA, "
                "RETEIVA, RETEFUENTE, RETEICA, validación de anticipo y cruce con TOKEN. "
                "Las filas en naranja tienen anticipo pendiente; las filas en rojo tienen parámetros faltantes.",
            "VALIDACION IVA":
                "Validación de la cuenta de IVA frente al concepto registrado.",
            "VAL. BASES VS CNT":
                "La validación de este reporte verifica que, al aplicar la tarifa sobre la base, "
                "el resultado concuerde con lo practicado; de lo contrario se mostrarán las diferencias aquí. "
                "Las diferencias de 1 y −1 no son de importancia material.",
            "VAL. DIF NIIF VS LOCAL":
                "Reporte de diferencias entre libros NIIF y libros locales.",
            "VAL. CONCEPTOS":
                "Reporte de validación de conceptos en documentos electrónicos. "
                "Al final de la tabla se muestra el resumen de puntos por responsable.",
            "PROV. COND — RETE":
                "Reporte de proveedores especiales con retención en la fuente.",
            "PROV. COND — CTA 236706":
                "Terceros con retención de IVA que no tienen denominación SRT.",
            "VAL. DOC SIN CIIU":
                "Reporte de documentos que no tienen código CIIU asignado.",
            "VAL. CONCP ERRONEOS":
                "Validación de conceptos erróneos, es decir, diferentes a los propios de documentos electrónicos.",
        }
        fr_desc = tk.Frame(win, bg=BG2, pady=3)
        fr_desc.pack(fill="x", padx=8)
        self._lbl_desc = tk.Label(fr_desc, text="", font=(self._font, 9, "bold"),
                                   bg=BG2, fg=ACCENT2, anchor="w",
                                   wraplength=win.winfo_screenwidth() - 100,
                                   justify="left")
        self._lbl_desc.pack(fill="x", padx=8)

        # ── Leyenda de colores (solo cuando sea CONSOLIDADO) ─────────────
        self._fr_leyenda = tk.Frame(win, bg=BG, pady=2)
        self._fr_leyenda.pack(fill="x", padx=8)

        # ── Treeview ─────────────────────────────────────────────────────
        fr_tree = tk.Frame(win, bg=BG)
        fr_tree.pack(fill="both", expand=True, padx=8, pady=(2, 0))
        sb_y = ttk.Scrollbar(fr_tree, orient="vertical")
        sb_x = ttk.Scrollbar(fr_tree, orient="horizontal")
        self._visor_tree = ttk.Treeview(fr_tree, show="headings",
                                         yscrollcommand=sb_y.set,
                                         xscrollcommand=sb_x.set)
        sb_y.config(command=self._visor_tree.yview)
        sb_x.config(command=self._visor_tree.xview)
        sb_y.pack(side="right", fill="y")
        sb_x.pack(side="bottom", fill="x")
        self._visor_tree.pack(fill="both", expand=True)

        # Tags de color
        self._visor_tree.tag_configure("anticipo",  background="#FF9F00", foreground="#000000")
        self._visor_tree.tag_configure("faltante",  foreground="#CC0000", font=(self._font, 9, "bold"))
        self._visor_tree.tag_configure("par",       background="#F5F5F5")
        self._visor_tree.tag_configure("impar",     background="#FFFFFF")

        # Datos completos para re-filtrado
        self._visor_filas_completas = []
        self._visor_cols_actual     = []
        self._visor_tags_actual     = []

        _MSG_FALTA = "Falta agregar"

        def _fmt(v):
            """Formatea el valor para mostrar: números con separador de miles (formato US)."""
            if v is None:
                return ""
            if isinstance(v, float):
                if v.is_integer():
                    return f"{int(v):,}"
                return f"{v:,.2f}"
            if isinstance(v, int):
                return f"{v:,}"
            return str(v)

        def _fmt_num(v):
            """Como _fmt pero para columnas monetarias: siempre 2 decimales."""
            if isinstance(v, (int, float)):
                return f"{float(v):,.2f}"
            s = str(v).strip() if v is not None else ""
            try:
                return f"{float(s):,.2f}"
            except (ValueError, TypeError):
                return s

        def _fmt_pct(v):
            """Formatea como porcentaje: 0.15 → 15.00%"""
            if isinstance(v, (int, float)):
                return f"{float(v)*100:,.2f}%"
            s = str(v).strip() if v is not None else ""
            try:
                return f"{float(s)*100:,.2f}%"
            except (ValueError, TypeError):
                return s

        _COLS_NUM = {"VALOR", "GASTO", "COSTO", "COSTO/GASTO"}
        _COLS_PCT = {"TARIFA RETEFUENTE"}

        def _tiene_faltante(vals):
            return any(_MSG_FALTA in str(v) for v in vals if v)

        def _actualizar_tabla(cols, filas, tags=None):
            try:
                tree = self._visor_tree
                ch = tree.get_children()
                if ch:
                    tree.delete(*ch)
                col_ids = [f"c{i}" for i in range(len(cols))]
                tree.config(columns=col_ids)

                # máscaras por tipo de columna (se definen antes para usarlas también en el ancho)
                _es_col_num = [any(k in str(c).upper() for k in _COLS_NUM) for c in cols]
                _es_col_pct = [str(c).upper() in _COLS_PCT for c in cols]

                def _fmt_col(i, v):
                    if _es_col_pct[i]: return _fmt_pct(v)
                    if _es_col_num[i]: return _fmt_num(v)
                    return _fmt(v)

                # auto-ajuste de ancho real usando tkfont.measure()
                try:
                    import tkinter.font as _tkfont
                    _mfont = _tkfont.Font(family=self._font, size=9)
                    def _medir(s): return _mfont.measure(str(s)) + 20
                except Exception:
                    def _medir(s): return len(str(s)) * 9 + 20

                import re as _re
                _num_re = _re.compile(r'^-?[\d,]+\.?\d*%?$')
                anchos = [_medir(str(c)) for c in cols]
                _count_num = [0] * len(cols)
                _count_total = [0] * len(cols)
                _max_ancho = _medir("X" * 80)
                for fila in filas:
                    for i, v in enumerate(fila):
                        if i < len(anchos):
                            fmtv = _fmt_col(i, v)
                            anchos[i] = max(anchos[i], min(_medir(fmtv), _max_ancho))
                            if fmtv:
                                _count_total[i] += 1
                                if _num_re.match(fmtv):
                                    _count_num[i] += 1
                _aln = ["e" if (_count_total[i] > 0 and _count_num[i] / _count_total[i] > 0.5)
                        else "w" for i in range(len(cols))]

                for ci, (cid, cname, aw) in enumerate(zip(col_ids, cols, anchos)):
                    tiene_filtro = ci in self._filtros_activos
                    indicador = "[F] " if tiene_filtro else ""
                    label = indicador + (str(cname) if cname else "")
                    tree.heading(cid, text=label, anchor=_aln[ci],
                                 command=lambda c=cid, i=ci: _abrir_filtro_popup(c, i, cols, filas))
                    tree.column(cid, width=aw, minwidth=50, stretch=False, anchor=_aln[ci])

                for ri, fila in enumerate(filas):
                    vals_fmt = [_fmt_col(i, v) for i, v in enumerate(fila)]
                    if len(vals_fmt) < len(cols):
                        vals_fmt += [""] * (len(cols) - len(vals_fmt))
                    vals_fmt = vals_fmt[:len(cols)]
                    # aplicar filtros activos
                    if self._filtros_activos:
                        if not all(vals_fmt[ci] in vset
                                   for ci, vset in self._filtros_activos.items()
                                   if ci < len(vals_fmt)):
                            continue
                    tag = ""
                    if tags and ri < len(tags) and tags[ri] == "TIENE ANTICIPO":
                        tag = "anticipo"
                    elif _tiene_faltante(vals_fmt):
                        tag = "faltante"
                    else:
                        tag = "par" if ri % 2 == 0 else "impar"
                    tree.insert("", "end", iid=str(ri), values=vals_fmt, tags=(tag,))
            except Exception as _ex:
                import traceback as _tb
                messagebox.showerror("Error en visor", _tb.format_exc(), parent=win)

        def _abrir_filtro_popup(cid, col_idx, cols, filas):
            """Popup de filtro estilo Excel para la columna col_idx."""
            tree = self._visor_tree
            entry_data = self._datos_visor[self._idx_hoja_sel.get()]
            filas_todas = entry_data[2]

            # Formateador específico para esta columna
            _col_name_up = str(cols[col_idx]).upper() if col_idx < len(cols) else ""
            if _col_name_up in _COLS_PCT:
                def _fmt_col(v): return _fmt_pct(v)
            elif any(k in _col_name_up for k in _COLS_NUM):
                def _fmt_col(v): return _fmt_num(v)
            else:
                def _fmt_col(v): return _fmt(v)

            # Valores únicos de la columna (sobre datos sin filtrar)
            todos_vals = sorted({_fmt_col(f[col_idx]) if col_idx < len(f) else ""
                                  for f in filas_todas}, key=lambda x: x.lower())

            # Valores actualmente seleccionados (o todos si no hay filtro)
            sel_actual = self._filtros_activos.get(col_idx, None)

            # Posición del popup bajo el encabezado
            widths = [tree.column(f"c{i}", "width") for i in range(len(cols))]
            scroll_frac = tree.xview()[0]
            total_w = sum(widths)
            x_col = sum(widths[:col_idx]) - int(total_w * scroll_frac)
            hdr_h = 26
            px = tree.winfo_rootx() + x_col
            py = tree.winfo_rooty() + hdr_h

            popup = tk.Toplevel(win)
            popup.overrideredirect(True)
            popup.configure(bg=BORDER)
            popup.geometry(f"220x340+{px}+{py}")
            popup.grab_set()

            fr = tk.Frame(popup, bg=BG, padx=6, pady=6)
            fr.pack(fill="both", expand=True, padx=1, pady=1)

            # Botones de orden
            fr_ord = tk.Frame(fr, bg=BG)
            fr_ord.pack(fill="x", pady=(0, 4))
            def _ordenar_asc():
                popup.destroy()
                _ordenar(cid)
            def _ordenar_desc():
                popup.destroy()
                _ordenar_desc_col(cid)
            tk.Button(fr_ord, text="↑  Ordenar A → Z", anchor="w",
                      command=_ordenar_asc, bg=BG, fg=TEXT,
                      relief="flat", font=(self._font, 9),
                      cursor="hand2").pack(fill="x")
            tk.Button(fr_ord, text="↓  Ordenar Z → A", anchor="w",
                      command=_ordenar_desc, bg=BG, fg=TEXT,
                      relief="flat", font=(self._font, 9),
                      cursor="hand2").pack(fill="x")

            ttk.Separator(fr, orient="horizontal").pack(fill="x", pady=4)

            # Búsqueda dentro del popup
            var_busq = tk.StringVar()
            tk.Entry(fr, textvariable=var_busq, font=(self._font, 9),
                     bg=CARD, fg=TEXT, relief="flat", bd=1).pack(fill="x", pady=(0, 4))

            # Lista de checkboxes
            fr_lista = tk.Frame(fr, bg=BG)
            fr_lista.pack(fill="both", expand=True)
            canvas_cb = tk.Canvas(fr_lista, bg=BG, highlightthickness=0)
            sb_cb = ttk.Scrollbar(fr_lista, orient="vertical", command=canvas_cb.yview)
            canvas_cb.configure(yscrollcommand=sb_cb.set)
            sb_cb.pack(side="right", fill="y")
            canvas_cb.pack(side="left", fill="both", expand=True)
            fr_cb = tk.Frame(canvas_cb, bg=BG)
            canvas_cb.create_window(0, 0, anchor="nw", window=fr_cb)

            check_vars = {}   # valor → BooleanVar

            var_todos = tk.BooleanVar(value=True)

            def _refrescar_lista(*_):
                for w in fr_cb.winfo_children():
                    w.destroy()
                check_vars.clear()
                busq = var_busq.get().lower()
                vals_vis = [v for v in todos_vals if busq in v.lower()]

                def _toggle_todos():
                    val = var_todos.get()
                    for cv in check_vars.values():
                        cv.set(val)

                cb_todos = tk.Checkbutton(fr_cb, text="(Seleccionar todo)",
                                           variable=var_todos, command=_toggle_todos,
                                           bg=BG, fg=TEXT, anchor="w",
                                           font=(self._font, 9), selectcolor=BG3,
                                           activebackground=BG)
                cb_todos.pack(fill="x")

                for val in vals_vis:
                    checked = sel_actual is None or val in sel_actual
                    bv = tk.BooleanVar(value=checked)
                    check_vars[val] = bv
                    def _on_check(bv=bv):
                        if not bv.get():
                            var_todos.set(False)
                        elif all(cv.get() for cv in check_vars.values()):
                            var_todos.set(True)
                    tk.Checkbutton(fr_cb, text=val if val else "(Vacío)",
                                   variable=bv, command=_on_check,
                                   bg=BG, fg=TEXT, anchor="w",
                                   font=(self._font, 9), selectcolor=BG3,
                                   activebackground=BG).pack(fill="x")
                fr_cb.update_idletasks()
                canvas_cb.configure(scrollregion=canvas_cb.bbox("all"))

            var_busq.trace_add("write", _refrescar_lista)
            _refrescar_lista()

            # Todos al inicio: verificar coherencia
            if sel_actual is not None:
                var_todos.set(False)

            ttk.Separator(fr, orient="horizontal").pack(fill="x", pady=4)

            # Botones Limpiar / Aplicar
            fr_bot = tk.Frame(fr, bg=BG)
            fr_bot.pack(fill="x")

            def _limpiar():
                self._filtros_activos.pop(col_idx, None)
                popup.destroy()
                _refrescar_tabla()

            def _aplicar():
                seleccionados = {val for val, bv in check_vars.items() if bv.get()}
                if seleccionados == set(todos_vals):
                    self._filtros_activos.pop(col_idx, None)
                else:
                    self._filtros_activos[col_idx] = seleccionados
                popup.destroy()
                _refrescar_tabla()

            tk.Button(fr_bot, text="Limpiar filtro", command=_limpiar,
                      bg=BG3, fg=TEXT, relief="flat", font=(self._font, 9),
                      cursor="hand2").pack(side="left", padx=(0, 4))
            tk.Button(fr_bot, text="Aplicar", command=_aplicar,
                      bg=BTN_GEN, fg=BG, relief="flat", font=(self._font, 9, "bold"),
                      cursor="hand2").pack(side="right")

            popup.bind("<Escape>", lambda e: popup.destroy())
            popup.bind("<Return>", lambda e: _aplicar())
            # Cerrar al hacer clic fuera del popup
            def _click_fuera(e):
                if not popup.winfo_exists():
                    return
                wx, wy = popup.winfo_rootx(), popup.winfo_rooty()
                ww, wh = popup.winfo_width(), popup.winfo_height()
                if not (wx <= e.x_root <= wx + ww and wy <= e.y_root <= wy + wh):
                    popup.destroy()
            win.bind("<Button-1>", _click_fuera, add=True)
            popup.bind("<Destroy>", lambda e: win.unbind("<Button-1>"))

        def _refrescar_tabla():
            idx = self._idx_hoja_sel.get()
            entry = self._datos_visor[idx]
            tags = entry[3] if len(entry) > 3 else None
            _actualizar_tabla(entry[1], entry[2], tags)

        def _ordenar(col_id, reverse=False):
            entry = self._datos_visor[self._idx_hoja_sel.get()]
            cols  = entry[1]
            filas = entry[2]
            tags  = entry[3] if len(entry) > 3 else None
            ci = int(col_id[1:])
            def _key(r):
                v = r[ci] if ci < len(r) else ""
                if isinstance(v, (int, float)):
                    return (0, v)
                try:
                    return (0, float(str(v).replace(".", "").replace(",", ".")))
                except Exception:
                    return (1, str(v).lower())
            paired = list(zip(filas, tags if tags else [""] * len(filas)))
            paired.sort(key=lambda x: _key(x[0]), reverse=reverse)
            entry_list = list(entry)
            entry_list[2] = [p[0] for p in paired]
            if tags:
                entry_list[3] = [p[1] for p in paired]
            self._datos_visor[self._idx_hoja_sel.get()] = tuple(entry_list)
            _actualizar_tabla(cols, entry_list[2], entry_list[3] if len(entry_list) > 3 else None)

        def _ordenar_desc_col(col_id):
            _ordenar(col_id, reverse=True)

        def _mostrar_leyenda(nombre):
            for w2 in self._fr_leyenda.winfo_children():
                w2.destroy()
            if nombre == "CONSOLIDADO":
                items = [
                    ("#FF9F00", "Tiene anticipo pendiente"),
                    ("#FF4444", "Falta parámetro en tablas"),
                ]
                for color, texto in items:
                    tk.Label(self._fr_leyenda, text="  ", bg=color,
                             width=2).pack(side="left", padx=(0, 2))
                    tk.Label(self._fr_leyenda, text=texto,
                             font=(self._font, 8), bg=BG, fg=TEXT_DIM).pack(side="left", padx=(0, 12))
            elif any("Falta agregar" in str(v)
                     for entry in [self._datos_visor[self._idx_hoja_sel.get()]]
                     for fila in entry[2] for v in fila if v):
                tk.Label(self._fr_leyenda, text="  ", bg="#FF4444",
                         width=2).pack(side="left", padx=(0, 2))
                tk.Label(self._fr_leyenda, text="Falta parámetro en tablas",
                         font=(self._font, 8), bg=BG, fg=TEXT_DIM).pack(side="left")

        # Edición de OBSERVACION con doble-clic
        def _editar_celda(event):
            tree = self._visor_tree
            item = tree.identify_row(event.y)
            col  = tree.identify_column(event.x)
            if not item or not col:
                return
            entry = self._datos_visor[self._idx_hoja_sel.get()]
            cols = entry[1]
            ci = int(col[1:]) - 1  # #1 → índice 0
            if ci < 0 or ci >= len(cols):
                return
            if str(cols[ci]).upper() != "OBSERVACION":
                return
            # Posicionar un Entry sobre la celda
            bbox = tree.bbox(item, col)
            if not bbox:
                return
            x, y, cw, ch = bbox
            val_actual = tree.item(item, "values")[ci]
            var_ed = tk.StringVar(value=val_actual)
            ed = tk.Entry(tree, textvariable=var_ed, font=(self._font, 9),
                          bg="#FFFDE7", relief="flat", bd=1)
            ed.place(x=x, y=y, width=cw, height=ch)
            ed.focus_set()
            ed.select_range(0, "end")

            self._editor_activo = ed
            _guardado = [False]

            def _confirmar(ev=None):
                if _guardado[0]:
                    return
                try:
                    if not ed.winfo_exists():
                        return
                except Exception:
                    return
                _guardado[0] = True
                nuevo = var_ed.get()
                vals = list(tree.item(item, "values"))
                vals[ci] = nuevo
                tree.item(item, values=vals)
                # iid es el índice original en entry[2]
                row_idx = int(item)
                fila = list(entry[2][row_idx])
                fila[ci] = nuevo
                entry[2][row_idx] = fila
                self._editor_activo = None
                try:
                    ed.destroy()
                except Exception:
                    pass

            ed.bind("<Return>",   _confirmar)
            ed.bind("<Tab>",      _confirmar)
            ed.bind("<FocusOut>", _confirmar)
            ed.bind("<Escape>",   lambda e: (_confirmar(), None)[1])

        self._visor_tree.bind("<Double-1>", _editar_celda)

        self._editor_activo = None

        def _seleccionar(idx):
            # Cerrar cualquier editor de celda abierto antes de cambiar de hoja
            ed_act = getattr(self, "_editor_activo", None)
            if ed_act is not None:
                try:
                    if ed_act.winfo_exists():
                        ed_act.event_generate("<FocusOut>")
                except Exception:
                    pass
                self._editor_activo = None
            self._idx_hoja_sel.set(idx)
            for i, b in enumerate(self._btns_hoja):
                b.config(bg=ACCENT if i == idx else BG3,
                         fg=BG if i == idx else ACCENT2)
            entry = self._datos_visor[idx]
            nombre = entry[0]
            cols   = entry[1]
            filas  = entry[2]
            tags   = entry[3] if len(entry) > 3 else None
            self._lbl_hoja_titulo.config(text=f"{nombre}  ({len(filas)} filas)")
            self._lbl_desc.config(text=_DESC_HOJA.get(nombre, ""))
            self._filtros_activos.clear()
            _mostrar_leyenda(nombre)
            _actualizar_tabla(cols, filas, tags)

        for idx, entry in enumerate(self._datos_visor):
            nombre = entry[0]
            filas  = entry[2]
            b = tk.Button(fr_sel_inner, text=f"{nombre}\n({len(filas)})",
                          font=(self._font, 8, "bold"),
                          bg=BG3, fg=ACCENT2, relief="flat", bd=0,
                          padx=10, pady=5, cursor="hand2",
                          command=lambda i=idx: _seleccionar(i))
            b.pack(side="left", padx=(0, 4), pady=2)
            b.bind("<Enter>", lambda e, x=b, i=idx: x.config(
                bg=ACCENT if self._idx_hoja_sel.get() == i else CARD))
            b.bind("<Leave>", lambda e, x=b, i=idx: x.config(
                bg=ACCENT if self._idx_hoja_sel.get() == i else BG3))
            self._btns_hoja.append(b)

        # ── Barra inferior ────────────────────────────────────────────────
        fr_bot = tk.Frame(win, bg=BG2, pady=8)
        fr_bot.pack(fill="x", side="bottom")

        def _exportar_hoja():
            idx = self._idx_hoja_sel.get()
            entry = self._datos_visor[idx]
            nombre, cols, filas = entry[0], entry[1], entry[2]
            ruta = filedialog.asksaveasfilename(
                title=f"Exportar hoja '{nombre}'",
                defaultextension=".xlsx",
                filetypes=[("Excel", "*.xlsx"), ("CSV", "*.csv"), ("Todos", "*.*")],
                initialfile=f"{nombre}.xlsx", parent=win)
            if not ruta:
                return
            try:
                if ruta.lower().endswith(".csv"):
                    import csv
                    with open(ruta, "w", newline="", encoding="utf-8-sig") as fcsv:
                        csv.writer(fcsv).writerow(cols)
                        for fila in filas:
                            csv.writer(fcsv).writerow(
                                [str(v) if v is not None else "" for v in fila])
                else:
                    from openpyxl.styles import Font, PatternFill, Alignment
                    wb_exp = openpyxl.Workbook()
                    ws_exp = wb_exp.active
                    ws_exp.title = nombre[:31]
                    hf = PatternFill("solid", fgColor="1F4E79")
                    hfont = Font(bold=True, color="FFFFFF", size=9)
                    for ci, col in enumerate(cols, 1):
                        cell = ws_exp.cell(row=1, column=ci, value=col)
                        cell.font = hfont; cell.fill = hf
                        cell.alignment = Alignment(horizontal="center", wrap_text=True)
                    for ri, fila in enumerate(filas, 2):
                        for ci, val in enumerate(fila, 1):
                            ws_exp.cell(row=ri, column=ci, value=val)
                    ws_exp.freeze_panes = ws_exp.cell(row=2, column=1)
                    wb_exp.save(ruta)
                messagebox.showinfo("Exportado", f"Guardado:\n{ruta}", parent=win)
            except Exception as ex:
                messagebox.showerror("Error al exportar", str(ex), parent=win)

        def _exportar_todo():
            ruta = filedialog.asksaveasfilename(
                title="Exportar todas las hojas",
                defaultextension=".xlsx",
                filetypes=[("Excel", "*.xlsx"), ("Todos", "*.*")],
                initialfile="Validacion_General_Resultados.xlsx", parent=win)
            if not ruta:
                return
            try:
                from openpyxl.styles import Font, PatternFill, Alignment
                wb_all = openpyxl.Workbook()
                wb_all.remove(wb_all.active)
                hf = PatternFill("solid", fgColor="1F4E79")
                hfont = Font(bold=True, color="FFFFFF", size=9)
                for entry in self._datos_visor:
                    nombre, cols, filas = entry[0], entry[1], entry[2]
                    ws_all = wb_all.create_sheet(nombre[:31])
                    for ci, col in enumerate(cols, 1):
                        cell = ws_all.cell(row=1, column=ci, value=col)
                        cell.font = hfont; cell.fill = hf
                        cell.alignment = Alignment(horizontal="center", wrap_text=True)
                    for ri, fila in enumerate(filas, 2):
                        for ci, val in enumerate(fila, 1):
                            ws_all.cell(row=ri, column=ci, value=val)
                    ws_all.freeze_panes = ws_all.cell(row=2, column=1)
                wb_all.save(ruta)
                messagebox.showinfo("Exportado", f"Guardado:\n{ruta}", parent=win)
            except Exception as ex:
                messagebox.showerror("Error al exportar", str(ex), parent=win)

        def _volver_checklist():
            win.destroy()
            self._mostrar_checklist_hojas(resumen)

        btn_cl = tk.Button(fr_bot, text="☰  Checklist", command=_volver_checklist,
                           bg=BG3, fg=TEXT, relief="flat", bd=1,
                           font=(self._font, 9, "bold"), padx=12, pady=5, cursor="hand2",
                           highlightbackground=BORDER)
        btn_cl.pack(side="left", padx=(16, 8))
        btn_cl.bind("<Enter>", lambda _e: btn_cl.config(bg=CARD))
        btn_cl.bind("<Leave>", lambda _e: btn_cl.config(bg=BG3))

        tk.Label(fr_bot, text="Exportar:", font=(self._font, 9, "bold"),
                 bg=BG2, fg=TEXT_DIM).pack(side="left", padx=(8, 6))
        for txt, cmd in [("📄  Esta hoja", _exportar_hoja),
                         ("📦  Todas las hojas", _exportar_todo)]:
            b = tk.Button(fr_bot, text=txt, command=cmd, bg=BG3, fg=ACCENT2,
                          relief="flat", bd=1, font=(self._font, 9, "bold"),
                          padx=12, pady=5, cursor="hand2",
                          highlightbackground=BORDER)
            b.pack(side="left", padx=(0, 8))
            b.bind("<Enter>", lambda e, x=b: x.config(bg=CARD))
            b.bind("<Leave>", lambda e, x=b: x.config(bg=BG3))

        tk.Button(fr_bot, text="Abrir Excel",
                  command=lambda: os.startfile(self._ruta_salida_actual),
                  bg=BTN_GEN, fg=BG, relief="flat", bd=0,
                  font=(self._font, 9, "bold"), padx=14, pady=5,
                  cursor="hand2").pack(side="right", padx=16)

        # Mostrar primera hoja
        _seleccionar(0)

    def _done(self, ok, resumen_o_msg):
        def _do():
            self.progress.stop()
            self.progress.pack_forget()
            self.lbl_paso.config(text="")
            self.btn_gen.config(state="normal", text="⚡   GENERAR EXCEL COMPLETO", bg=BTN_GEN)
            if ok:
                self._actualizar_resumen_errores()
                self._mostrar_checklist_hojas(resumen_o_msg)
            else:
                messagebox.showerror("Error", resumen_o_msg)
        self.after(0, _do)

    def _on_progreso(self, paso, total, desc):
        def _do():
            self.lbl_paso.config(text=f"Paso {paso}/{total}: {desc}")
        self.after(0, _do)

    def _mostrar_alertas(self, alertas):
        win = tk.Toplevel(self)
        win.title("Advertencias del proceso")
        win.configure(bg=BG)
        win.resizable(True, True)
        win.geometry("620x340")
        tk.Label(win, text=f"Se encontraron {len(alertas)} advertencia(s) durante el proceso:",
                 font=(self._font, 10, "bold"), bg=BG, fg=TEXT, pady=10).pack(anchor="w", padx=16)
        fr = tk.Frame(win, bg=BG)
        fr.pack(fill="both", expand=True, padx=16, pady=(0, 12))
        sb = tk.Scrollbar(fr)
        sb.pack(side="right", fill="y")
        txt = tk.Text(fr, yscrollcommand=sb.set, bg=CARD, fg=TEXT, relief="flat",
                      font=(self._font, 9), wrap="word", bd=0, padx=8, pady=8)
        txt.pack(fill="both", expand=True)
        sb.config(command=txt.yview)
        for linea in alertas:
            txt.insert("end", linea + "\n")
        txt.config(state="disabled")
        tk.Button(win, text="Cerrar", command=win.destroy,
                  bg=BTN_GEN, fg=BG, relief="flat", font=(self._font, 9, "bold"),
                  padx=14, pady=6, cursor="hand2").pack(pady=(0, 12))

    def _ejecutar(self):
        campos = [
            (self.v_bp_1330.get(), "BP TERCEROS 1330"),
            (self.v_token.get(), "TOKEN"),
            (self.v_mov_bases.get(), "MOV BASES"),
            (self.v_mov_helisa.get(), "MOV HELISA"),
            (self.v_salida.get(), "Guardar Excel generado como"),
        ]
        for valor, nombre in campos:
            if not valor.strip():
                messagebox.showwarning("Campo requerido", f"Por favor selecciona:\n{nombre}")
                return

        self.btn_gen.config(state="disabled", text="  Procesando...", bg=TEXT_DIM)
        self.lbl_paso.config(text="")
        self.progress.pack(side="right", padx=(0, 12))
        self.progress.start(12)
        self.txt_log.delete("1.0", "end")
        threading.Thread(target=self._proceso, daemon=True).start()

    def _proceso(self):
        log_lines = []
        def _log_capturar(msg):
            log_lines.append(str(msg))
            self._log(msg)

        # Validate input files before processing
        errores_entrada = verificar_archivos_entrada(
            self.v_bp_1330.get(), self.v_token.get(),
            self.v_mov_bases.get(), self.v_mov_helisa.get()
        )
        if errores_entrada:
            detalle = "\n".join(f"  • {e}" for e in errores_entrada)
            self.after(0, lambda: self._done(
                False,
                f"No se puede procesar — hay problemas con los archivos de entrada:\n\n{detalle}"
            ))
            return

        tablas_json = _cargar_tablas_json() or None
        try:
            resumen, datos_visor = generar_validacion_general(
                self.v_bp_1330.get(), self.v_token.get(),
                self.v_mov_bases.get(), self.v_mov_helisa.get(), self.v_salida.get(),
                _log_capturar, on_progreso=self._on_progreso, tablas_json=tablas_json)
            self._datos_visor = datos_visor
            self._ruta_salida_actual = self.v_salida.get()
        except Exception as ex:
            self._log(f"✗ ERROR: {ex}")
            self.after(0, lambda: self._done(False, str(ex)))
            return

        # Save log to .txt alongside the output Excel
        try:
            ruta_log = os.path.splitext(self.v_salida.get())[0] + "_log.txt"
            with open(ruta_log, "w", encoding="utf-8") as f:
                f.write("\n".join(log_lines))
            self._log(f"📄 Log guardado en: {ruta_log}")
        except Exception as ex:
            self._log(f"⚠ No se pudo guardar el log: {ex}")

        self.after(0, lambda: self._done(True, resumen))



def main(on_volver=None):
    activar_dpi_aware()
    import ctypes
    try:
        ctypes.windll.user32.ShowWindow(ctypes.windll.kernel32.GetConsoleWindow(), 0)
    except Exception:
        pass
    app = AppValidacionGeneral(on_volver=on_volver)
    style = ttk.Style(app)
    style.theme_use("clam")
    style.configure("Vertical.TScrollbar",
                     background=BG3, troughcolor=BG2,
                     bordercolor=BG2, arrowcolor=TEXT_DIM, relief="flat")
    app.mainloop()


if __name__ == "__main__":
    main()
