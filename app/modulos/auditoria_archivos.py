import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
import os
import sys
import re
import json
from datetime import datetime
import tkinter as tk
from tkinter import ttk, messagebox, filedialog
import threading

try:
    from PIL import Image, ImageTk
    PIL_OK = True
except ImportError:
    PIL_OK = False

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

ARCHIVO_ENTRADA = r""
COLUMNA_EMPRESA = "Empresa"
COLUMNA_RUTA    = "Ruta"
COLUMNA_CARPETA = "Carpeta"
COLUMNA_ARCHIVO = "Archivo"
HOJA            = "Auditoría"
CARPETA_SALIDA  = r""

TIPODOC_IGNORAR = {"FVE", "NCE", "FEVC", "NCEC"}

EMPRESA_CRYSTAL = "ARCHIVOS ELISABETHA SAS"
CRYSTAL_IGNORAR = {"FACTURA", "NOTACREDITO", "NOTAAJUSTESOPORTE"}
CRYSTAL_MAPEO   = {
    "NOTA":             "Nota",
    "EGRESO":           "Egreso",
    "RECIBO":           "Recibo",
    "COMPRA":           "Compra",
    "DSE":              "DSE",
    "DOCUMENTOSOPORTE": "DSE",
}

# Rutas RELATIVAS por empresa (la parte que es igual en todas las PCs).
# La carpeta raíz (la parte que cambia según el usuario/PC) se guarda aparte,
# en un archivo de configuración local — ver CONFIG_* y obtener_carpeta_base().
RUTAS_EMPRESA_REL = {
    "ARCHIVOS ELISABETHA SAS":                   r"KEVIN GOMEZ\ARCHIVOS ELISABETHA SAS\2026\77. REPORTE DE AUDITORIA",
    "ARCRECIFRONT":                               r"ASOCIACIONES\ARCRECIFRONT\AÑO 2026\77. REPORTE DE AUDITORIA",
    "ASESORA CONSULTORES SAS ADMON Y CNT":        r"ASESORA CONSULTORES SAS ADMON Y CNT\77. REPORTE DE AUDITORIA",
    "BIORECICLADORES OLIVERA":                    r"KEVIN GOMEZ\BIORECICLADORES OLIVERA\AÑO 2026\77. REPORTE DE AUDITORIA",
    "BIOTERRA DE CUNDINAMARCA":                   r"KEVIN GOMEZ\BIOTERRA DE CUNDINAMARCA\AÑO 2026\77. REPORTE DE AUDITORIA",
    "CESAR AUGUSTO GARZON":                       r"KEVIN GOMEZ\CESAR AUGUSTO GARZON\2026\77. REPORTE DE AUDITORIA",
    "GANADERIA CANDILEJAS":                       r"GRUPO CANDILEJAS\GANADERIA CANDILEJAS\2026\77. REPORTE DE AUDITORIA",
    "ECOAMBIENTAL":                               r"KEVIN GOMEZ\ECOAMBIENTAL\AÑO 2026\77. REPORTE DE AUDITORIA",
    "ECOMETALREC":                                r"KEVIN GOMEZ\ECOMETALREC\AÑO 2026\77.REPORTE D EAUDITORIA",
    "ECOTRIUNFO PB":                              r"KEVIN GOMEZ\ECOTRIUNFO PB\AÑO 2026\77. REPORTE DE AUDITORIA",
    "GARIBELLO PLASTICOS INDUSTRIALES GAPI SAS":  r"KEVIN GOMEZ\GARIBELLO PLASTICOS INDUSTRIALES GAPI SAS\AÑO 2026\77. REPORTE DE AUDITORIA",
    "GREENLAND RECICLAJE SAS":                    r"KEVIN GOMEZ\GREENLAND RECICLAJE SAS\AÑO 2026\77. REPORTE DE AUDITORIA",
    "OPTIMA RECYCLE":                             r"KEVIN GOMEZ\OPTIMA RECYCLE\2026\77. REPORTE DE AUDITORIA",
    "PAPELES Y METALES JB":                       r"KEVIN GOMEZ\PAPELES Y METALES JB\AÑO 2026\77. REPORTE DE AUDITORIA",
    "RECICLADOS INTEGRALES":                      r"KEVIN GOMEZ\RECICLADOS INTEGRALES\AÑO 2026\77. REPORTE DE AUDITORIA",
    "RECICLAJES EDGAR":                           r"KEVIN GOMEZ\RECICLAJES EDGAR\2026\77. REPORTE DE AUDITORIA",
    "RECINNOVA MATERIALES SAS":                   r"KEVIN GOMEZ\RECINNOVA MATERIALES SAS\AÑO 2026\77. REPORTE DE AUDITORIA",
    "RECUPERADORA AMBIENTAL":                     r"KEVIN GOMEZ\RECUPERADORA AMBIENTAL\2026\77. REPORTE DE AUDITORIA",
    "RED ECOLOGICA":                              r"KEVIN GOMEZ\RED ECOLOGICA\AÑO 2026\77. REPORTE DE AUDITORIA",
    "CRIADERO GINEBRA":                           r"GRUPO CANDILEJAS\CRIADERO GINEBRA\2026\77. REPORTE DE AUDITORIA",
}

# ── Configuración local por PC (carpeta raíz de Nextcloud) ─────────────
# Se guarda en %APPDATA%\AsesoraConsultores\config.json — NO se distribuye
# con el código, cada PC la crea la primera vez que se ejecuta la app.
def _config_path():
    base_dir = os.path.join(os.environ.get("APPDATA", os.path.expanduser("~")), "AsesoraConsultores")
    os.makedirs(base_dir, exist_ok=True)
    return os.path.join(base_dir, "config.json")

def cargar_config():
    path = _config_path()
    if os.path.exists(path):
        try:
            with open(path, "r", encoding="utf-8") as f:
                return json.load(f)
        except Exception:
            return {}
    return {}

def guardar_config(cfg):
    try:
        with open(_config_path(), "w", encoding="utf-8") as f:
            json.dump(cfg, f, ensure_ascii=False, indent=2)
    except Exception as ex:
        print(f"[CONFIG] No se pudo guardar: {ex}")

def obtener_carpeta_base(forzar_seleccion=False):
    """Devuelve la carpeta raíz de Nextcloud configurada en ESTE equipo.
    Si no existe o el usuario pide cambiarla, abre un diálogo para elegirla
    y la guarda para no volver a preguntar."""
    cfg = cargar_config()
    base = cfg.get("carpeta_base", "")
    if not forzar_seleccion and base and os.path.isdir(base):
        return base
    messagebox.showinfo(
        "Configuración de este equipo",
        "Selecciona la carpeta raíz de tu Nextcloud en este PC\n"
        "(la carpeta que contiene 'KEVIN GOMEZ', 'ASOCIACIONES', etc.).\n\n"
        "Solo se pregunta una vez por equipo.")
    carpeta = filedialog.askdirectory(title="Selecciona la carpeta raíz de Nextcloud")
    if carpeta:
        cfg["carpeta_base"] = carpeta
        guardar_config(cfg)
        return carpeta
    return ""

def ruta_empresa(empresa):
    """Ruta completa (carpeta base de este PC + ruta relativa de la empresa)."""
    rel = RUTAS_EMPRESA_REL.get(empresa)
    if not rel:
        return None
    base = obtener_carpeta_base()
    if not base:
        return None
    return os.path.join(base, rel)


MESES = [
    "01. ENERO", "02. FEBRERO", "03. MARZO", "04. ABRIL",
    "05. MAYO", "06. JUNIO", "07. JULIO", "08. AGOSTO",
    "09. SEPTIEMBRE", "10. OCTUBRE", "11. NOVIEMBRE", "12. DICIEMBRE",
]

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
BTN_IND     = PRIMARIO
BTN_IND_HOV = "#065555"
COLOR_HEADER   = "007878"
COLOR_OK       = "C6EFCE"
COLOR_FALTA    = "FFCCCC"
COLOR_MOVCONT  = "FFE5B4"
COLOR_COMPLETA = "C6EFCE"
FONT_HDR = Font(bold=True, color="FFFFFF", size=10)
THIN     = Border(left=Side(style="thin"), right=Side(style="thin"),
                  top=Side(style="thin"),  bottom=Side(style="thin"))

def normalizar(texto):
    return re.sub(r'\s+', '', str(texto).strip().upper())

def normalizar_tipo_crystal(tipo_raw):
    return re.sub(r'\s+', '', str(tipo_raw).strip().upper())

def generar_variantes(prefijo, num):
    num = str(num).strip()
    con_guion = normalizar(f"{prefijo}-{num}")
    sin_guion = normalizar(f"{prefijo}{num}")
    raw       = f"{prefijo}-{num}"
    return con_guion, sin_guion, raw

def normalizar_clave_mc(tipo, num):
    tipo = str(tipo).strip()
    num  = str(num).strip()
    return normalizar(f"{tipo}-{num}"), normalizar(f"{tipo}{num}"), f"{tipo}-{num}"

def detectar_formato(archivo, empresa):
    if normalizar(empresa) == normalizar(EMPRESA_CRYSTAL):
        return "crystal"
    return "movcont"

def autofit(ws):
    for col in ws.columns:
        max_len = 0
        ltr = get_column_letter(col[0].column)
        for cell in col:
            try:
                if cell.value: max_len = max(max_len, len(str(cell.value)))
            except: pass
        ws.column_dimensions[ltr].width = min(max_len + 4, 80)

def formato_hoja(wb, sheet_name, color_fila):
    ws = wb[sheet_name]
    ws.freeze_panes = "A2"
    for cell in ws[1]:
        cell.font = FONT_HDR
        cell.fill = PatternFill("solid", fgColor=COLOR_HEADER)
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = THIN
    for row in ws.iter_rows(min_row=2):
        for cell in row:
            cell.border = THIN
            cell.alignment = Alignment(vertical="center")
            cell.fill = PatternFill("solid", fgColor=color_fila)
    autofit(ws)

def cargar_empresas(archivo):
    try:
        df = pd.read_excel(archivo, sheet_name=HOJA, dtype=str, usecols=[COLUMNA_EMPRESA])
        return sorted(df[COLUMNA_EMPRESA].dropna().unique().tolist())
    except Exception:
        return []

def leer_crystal(archivo, anios_sel, meses_sel):
    try:
        engine = "xlrd" if archivo.lower().endswith(".xls") else None
        kwargs = {"engine": engine} if engine else {}
        df_raw = pd.read_excel(archivo, header=None, **kwargs)
    except Exception as e:
        return [], str(e)

    tipo_actual = None
    tipo_norm_actual = None
    prefijo_actual = None
    registros = []
    anios_int = [int(a) for a in anios_sel] if anios_sel else []
    meses_int = [int(m.split(". ")[0]) for m in meses_sel] if meses_sel else []

    for _, row in df_raw.iterrows():
        val0  = row.iloc[0]
        fecha = row.iloc[2] if df_raw.shape[1] > 2 else None
        if pd.isna(val0): continue
        val0_str = str(val0).strip()
        if not val0_str or val0_str.lower() == "nan": continue
        try:
            float(val0_str); es_numero = True
        except ValueError:
            es_numero = False
        if not es_numero:
            tipo_actual = val0_str
            tipo_norm_actual = normalizar_tipo_crystal(val0_str)
            prefijo_actual = CRYSTAL_MAPEO.get(tipo_norm_actual, tipo_actual.strip())
            continue
        if tipo_actual is None: continue
        if tipo_norm_actual in CRYSTAL_IGNORAR: continue
        if isinstance(fecha, datetime):
            if anios_int and fecha.year not in anios_int: continue
            if meses_int and fecha.month not in meses_int: continue
        elif isinstance(fecha, str) and fecha.strip():
            try:
                fecha_dt = pd.to_datetime(fecha)
                if anios_int and fecha_dt.year not in anios_int: continue
                if meses_int and fecha_dt.month not in meses_int: continue
            except: pass
        num_str = str(int(float(val0_str))).zfill(8)
        con_guion, sin_guion, raw = generar_variantes(prefijo_actual, num_str)
        fecha_str = str(fecha.date()) if isinstance(fecha, datetime) else str(fecha)
        registros.append({"norm_con": con_guion, "norm_sin": sin_guion, "raw": raw,
                          "tipo_orig": tipo_actual, "prefijo": prefijo_actual,
                          "num": num_str, "fecha": fecha_str})

    vistos, unicos = set(), []
    for r in registros:
        if r["norm_con"] not in vistos:
            vistos.add(r["norm_con"]); unicos.append(r)
    return unicos, None

def filtrar_movcont_por_fecha(df_mc, anios_sel, meses_sel):
    if not anios_sel and not meses_sel: return df_mc
    if "FECHA" not in df_mc.columns: return df_mc
    df = df_mc.copy()
    df["_ANIO"] = df["FECHA"].str.strip().str[:4]
    df["_MES"]  = df["FECHA"].str.strip().str[5:7]
    if anios_sel: df = df[df["_ANIO"].isin(anios_sel)].copy()
    if meses_sel:
        nums_mes = [m.split(". ")[0] for m in meses_sel]
        df = df[df["_MES"].isin(nums_mes)].copy()
    return df.drop(columns=["_ANIO", "_MES"], errors="ignore")

def nombre_archivo_reporte(empresa, anios_sel, meses_sel):
    """Genera nombre único con empresa + filtros + timestamp."""
    ts     = datetime.now().strftime("%Y%m%d_%H%M")
    emp    = re.sub(r'[\\/*?:\[\]<>|]', '', empresa)[:30].strip()
    suf_a  = "_".join(anios_sel) if anios_sel else "todos"
    suf_m  = "_".join([m.split(".")[0].strip() for m in meses_sel]) if meses_sel else "todos"
    return f"reporte_{emp}_{suf_a}_{suf_m}_{ts}.xlsx"

def procesar_empresa(empresa, df_filtrado, df_base, movcont_lista,
                     anios_sel, meses_sel, totales_empresa, log_fn):
    """Procesa una sola empresa y devuelve (faltantes_df, completas_df, mc_faltantes_df, resumen_dict)."""
    hay_filtro = bool(anios_sel or meses_sel)
    col_filtro = "Filas en el filtro" if hay_filtro else "Filas analizadas"

    df_emp = df_filtrado[df_filtrado[COLUMNA_EMPRESA] == empresa].copy()
    total_carpetas = totales_empresa.get(empresa, 0)

    faltantes_df  = None
    completas_df  = None
    mc_faltantes_list = []

    if df_emp.empty:
        resumen = {"Empresa": empresa, "Total Carpetas (empresa completa)": total_carpetas,
                   col_filtro: 0, "Carpetas con 2+ archivos (OK)": 0,
                   "Carpetas con 1 archivo (FALTA)": 0, "En MovCont sin soporte en Auditoría": "N/A"}
    else:
        conteo = df_emp[COLUMNA_CARPETA].value_counts()
        inc    = conteo[conteo == 1].index
        df_f   = df_emp[df_emp[COLUMNA_CARPETA].isin(inc)].copy()
        df_f["Estado"] = "FALTA archivo"
        comp   = conteo[conteo >= 2].index
        df_c   = df_emp[df_emp[COLUMNA_CARPETA].isin(comp)].copy()
        df_c["Estado"] = "COMPLETA"
        ok    = int((conteo >= 2).sum())
        falta = int((conteo == 1).sum())
        faltantes_df = df_f
        completas_df = df_c
        resumen = {"Empresa": empresa, "Total Carpetas (empresa completa)": total_carpetas,
                   col_filtro: len(df_emp), "Carpetas con 2+ archivos (OK)": ok,
                   "Carpetas con 1 archivo (FALTA)": falta, "En MovCont sin soporte en Auditoría": "N/A"}

    # MovCont para esta empresa
    df_aud_emp = df_base[df_base[COLUMNA_EMPRESA] == empresa].copy()
    df_aud_emp["_CARPETA_NORM"] = df_aud_emp[COLUMNA_CARPETA].apply(normalizar)
    claves_aud_norm = set(df_aud_emp["_CARPETA_NORM"].dropna())

    mc_cant = 0
    for mc_archivo, mc_empresa in movcont_lista:
        if mc_empresa != empresa: continue
        fmt = detectar_formato(mc_archivo, mc_empresa)
        try:
            if fmt == "crystal":
                registros, err = leer_crystal(mc_archivo, anios_sel, meses_sel)
                if err:
                    log_fn(f"  ✗ Error Crystal {empresa}: {err}"); continue
                faltantes_cr = []
                for r in registros:
                    if r["norm_con"] not in claves_aud_norm and r["norm_sin"] not in claves_aud_norm:
                        faltantes_cr.append({"Empresa": empresa,
                            "Carpeta esperada en auditoría": r["raw"],
                            "TIPODOC": r["tipo_orig"], "NUMDOC": r["num"],
                            "FECHA": r["fecha"], "Estado": "EN MOVCONT — FALTA EN AUDITORÍA"})
                if faltantes_cr:
                    mc_faltantes_list.append(pd.DataFrame(faltantes_cr))
                    mc_cant += len(faltantes_cr)
            else:
                engine = "xlrd" if mc_archivo.lower().endswith(".xls") else None
                kwargs = {"engine": engine} if engine else {}
                df_mc = pd.read_excel(mc_archivo, dtype=str, **kwargs)
                df_mc.columns = df_mc.columns.str.strip()
                if "TIPODOC" not in df_mc.columns or "NUMDOC" not in df_mc.columns: continue
                df_mc = df_mc[~df_mc["TIPODOC"].str.strip().str.upper().isin(TIPODOC_IGNORAR)].copy()
                df_mc = filtrar_movcont_por_fecha(df_mc, anios_sel, meses_sel)
                if df_mc.empty: continue
                def get_claves(row):
                    nc, ns, raw = normalizar_clave_mc(row["TIPODOC"], row["NUMDOC"])
                    return pd.Series({"_CLAVE_RAW": raw, "_NORM_CON": nc, "_NORM_SIN": ns})
                df_mc[["_CLAVE_RAW","_NORM_CON","_NORM_SIN"]] = df_mc.apply(get_claves, axis=1)
                mc_uniq = df_mc.drop_duplicates(subset=["_NORM_CON"]).copy()
                mc_falt = mc_uniq[~mc_uniq["_NORM_CON"].isin(claves_aud_norm) &
                                  ~mc_uniq["_NORM_SIN"].isin(claves_aud_norm)].copy()
                mc_falt = mc_falt.copy()
                mc_falt["Empresa"] = empresa
                mc_falt["Carpeta esperada en auditoría"] = mc_falt["_CLAVE_RAW"]
                mc_falt["Estado"] = "EN MOVCONT — FALTA EN AUDITORÍA"
                mc_faltantes_list.append(mc_falt)
                mc_cant += len(mc_falt)
        except Exception as ex:
            log_fn(f"  ✗ Error MovCont {empresa}: {ex}")

    resumen["En MovCont sin soporte en Auditoría"] = mc_cant if mc_cant > 0 else "N/A"
    mc_faltantes_df = pd.concat(mc_faltantes_list, ignore_index=True) if mc_faltantes_list else None
    return faltantes_df, completas_df, mc_faltantes_df, resumen

def escribir_excel(ruta_salida, faltantes_df, completas_df, mc_faltantes_df, resumen_dict):
    """Escribe el Excel con 4 pestañas."""
    with pd.ExcelWriter(ruta_salida, engine="openpyxl") as writer:
        if faltantes_df is not None and len(faltantes_df) > 0:
            faltantes_df[[COLUMNA_EMPRESA, COLUMNA_RUTA, COLUMNA_CARPETA, COLUMNA_ARCHIVO, "Estado"]].to_excel(
                writer, sheet_name="Faltantes", index=False)
        else:
            pd.DataFrame(columns=["Sin datos"]).to_excel(writer, sheet_name="Faltantes", index=False)
        if completas_df is not None and len(completas_df) > 0:
            completas_df[[COLUMNA_EMPRESA, COLUMNA_RUTA, COLUMNA_CARPETA, COLUMNA_ARCHIVO, "Estado"]].to_excel(
                writer, sheet_name="Completas", index=False)
        else:
            pd.DataFrame(columns=["Sin datos"]).to_excel(writer, sheet_name="Completas", index=False)
        if mc_faltantes_df is not None and len(mc_faltantes_df) > 0:
            cols_mc = [c for c in ["Empresa","Carpeta esperada en auditoría","TIPODOC","NUMDOC",
                       "FECHA","CONCEPTO","NOMBRETERCERO","IDENTIDAD","Estado"] if c in mc_faltantes_df.columns]
            mc_faltantes_df[cols_mc].to_excel(writer, sheet_name="MovCont Faltantes", index=False)
        else:
            pd.DataFrame(columns=["Sin datos"]).to_excel(writer, sheet_name="MovCont Faltantes", index=False)
        pd.DataFrame([resumen_dict]).to_excel(writer, sheet_name="Resumen", index=False)

    wb = load_workbook(ruta_salida)
    formato_hoja(wb, "Faltantes", COLOR_FALTA)
    formato_hoja(wb, "Completas", COLOR_COMPLETA)
    formato_hoja(wb, "MovCont Faltantes", COLOR_MOVCONT)
    ws = wb["Resumen"]
    ws.freeze_panes = "A2"
    for cell in ws[1]:
        cell.font = FONT_HDR
        cell.fill = PatternFill("solid", fgColor=COLOR_HEADER)
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = THIN
    for row in ws.iter_rows(min_row=2):
        try: falta_val = int(ws.cell(row=row[0].row, column=4).value or 0)
        except: falta_val = 0
        try:
            mv = ws.cell(row=row[0].row, column=5).value
            movcont_val = int(mv) if mv not in (None, "N/A") else 0
        except: movcont_val = 0
        color = COLOR_FALTA if (falta_val > 0 or movcont_val > 0) else COLOR_OK
        for cell in row:
            cell.border = THIN
            cell.fill = PatternFill("solid", fgColor=color)
            cell.alignment = Alignment(horizontal="center", vertical="center")
    autofit(ws)
    wb.save(ruta_salida)

def generar_reporte_general(empresas_sel, anios_sel, meses_sel, movcont_lista,
                             archivo_entrada, carpeta_salida, log_fn, done_fn):
    try:
        df, df_base, df_filtrado, totales_empresa, col_filtro = _cargar_y_filtrar(
            empresas_sel, anios_sel, meses_sel, movcont_lista, archivo_entrada, log_fn)
        if df is None:
            done_fn(False, "No se encontraron filas con los filtros seleccionados.")
            return

        faltantes_global, completas_global, resumen_global, mc_global = [], [], {}, []

        for empresa in empresas_sel:
            df_f, df_c, mc_df, resumen = procesar_empresa(
                empresa, df_filtrado, df_base, movcont_lista,
                anios_sel, meses_sel, totales_empresa, log_fn)
            log_fn(f"  ✓ {empresa[:35]}: OK={resumen.get('Carpetas con 2+ archivos (OK)',0)} | Falta={resumen.get('Carpetas con 1 archivo (FALTA)',0)}")
            if df_f is not None: faltantes_global.append(df_f)
            if df_c is not None: completas_global.append(df_c)
            if mc_df is not None: mc_global.append(mc_df)
            resumen_global[empresa] = resumen

        # Procesar empresas del MovCont que no están en empresas_sel
        for mc_archivo, mc_empresa in movcont_lista:
            if mc_empresa not in resumen_global:
                _, _, mc_df, resumen = procesar_empresa(
                    mc_empresa, df_filtrado, df_base, movcont_lista,
                    anios_sel, meses_sel, totales_empresa, log_fn)
                if mc_df is not None: mc_global.append(mc_df)
                resumen_global[mc_empresa] = resumen

        suf_a = "_".join(anios_sel) if anios_sel else "todos"
        suf_m = "_".join([m.split(".")[0].strip() for m in meses_sel]) if meses_sel else "todos"
        ts    = datetime.now().strftime("%Y%m%d_%H%M")
        nombre = f"reporte_general_{suf_a}_{suf_m}_{ts}.xlsx"
        ruta_salida = os.path.join(carpeta_salida, nombre)

        log_fn("  Escribiendo Excel general...")
        with pd.ExcelWriter(ruta_salida, engine="openpyxl") as writer:
            if faltantes_global:
                df_all = pd.concat(faltantes_global, ignore_index=True)
                df_all[[COLUMNA_EMPRESA,COLUMNA_RUTA,COLUMNA_CARPETA,COLUMNA_ARCHIVO,"Estado"]].to_excel(
                    writer, sheet_name="Faltantes", index=False)
            else:
                pd.DataFrame(columns=["Sin datos"]).to_excel(writer, sheet_name="Faltantes", index=False)
            if completas_global:
                df_comp = pd.concat(completas_global, ignore_index=True)
                df_comp[[COLUMNA_EMPRESA,COLUMNA_RUTA,COLUMNA_CARPETA,COLUMNA_ARCHIVO,"Estado"]].to_excel(
                    writer, sheet_name="Completas", index=False)
            else:
                pd.DataFrame(columns=["Sin datos"]).to_excel(writer, sheet_name="Completas", index=False)
            if mc_global:
                df_mc_all = pd.concat(mc_global, ignore_index=True).sort_values("Empresa")
                cols_mc = [c for c in ["Empresa","Carpeta esperada en auditoría","TIPODOC","NUMDOC",
                           "FECHA","CONCEPTO","NOMBRETERCERO","IDENTIDAD","Estado"] if c in df_mc_all.columns]
                df_mc_all[cols_mc].to_excel(writer, sheet_name="MovCont Faltantes", index=False)
            else:
                pd.DataFrame(columns=["Sin datos"]).to_excel(writer, sheet_name="MovCont Faltantes", index=False)
            pd.DataFrame(list(resumen_global.values())).to_excel(writer, sheet_name="Resumen", index=False)

        wb = load_workbook(ruta_salida)
        formato_hoja(wb, "Faltantes", COLOR_FALTA)
        formato_hoja(wb, "Completas", COLOR_COMPLETA)
        formato_hoja(wb, "MovCont Faltantes", COLOR_MOVCONT)
        ws = wb["Resumen"]
        ws.freeze_panes = "A2"
        for cell in ws[1]:
            cell.font = FONT_HDR
            cell.fill = PatternFill("solid", fgColor=COLOR_HEADER)
            cell.alignment = Alignment(horizontal="center", vertical="center")
            cell.border = THIN
        for row in ws.iter_rows(min_row=2):
            try: falta_val = int(ws.cell(row=row[0].row, column=4).value or 0)
            except: falta_val = 0
            try:
                mv = ws.cell(row=row[0].row, column=5).value
                movcont_val = int(mv) if mv not in (None, "N/A") else 0
            except: movcont_val = 0
            color = COLOR_FALTA if (falta_val > 0 or movcont_val > 0) else COLOR_OK
            for cell in row:
                cell.border = THIN
                cell.fill = PatternFill("solid", fgColor=color)
                cell.alignment = Alignment(horizontal="center", vertical="center")
        autofit(ws)
        wb.save(ruta_salida)
        done_fn(True, ruta_salida)
    except Exception as e:
        import traceback
        done_fn(False, f"{e}\n{traceback.format_exc()}")

def generar_reporte_individual(empresas_sel, anios_sel, meses_sel, movcont_lista,
                                archivo_entrada, log_fn, done_fn):
    try:
        df, df_base, df_filtrado, totales_empresa, col_filtro = _cargar_y_filtrar(
            empresas_sel, anios_sel, meses_sel, movcont_lista, archivo_entrada, log_fn)
        if df is None:
            done_fn(False, "No se encontraron filas con los filtros seleccionados.")
            return

        generados  = []
        omitidos   = []

        for empresa in empresas_sel:
            carpeta_empresa = ruta_empresa(empresa)
            if not carpeta_empresa:
                omitidos.append(empresa)
                log_fn(f"  ⚠ {empresa}: sin ruta configurada, se omite")
                continue

            # Crear carpeta si no existe
            os.makedirs(carpeta_empresa, exist_ok=True)

            df_f, df_c, mc_df, resumen = procesar_empresa(
                empresa, df_filtrado, df_base, movcont_lista,
                anios_sel, meses_sel, totales_empresa, log_fn)

            log_fn(f"  ✓ {empresa[:35]}: OK={resumen.get('Carpetas con 2+ archivos (OK)',0)} | Falta={resumen.get('Carpetas con 1 archivo (FALTA)',0)}")

            nombre = nombre_archivo_reporte(empresa, anios_sel, meses_sel)
            ruta_salida = os.path.join(carpeta_empresa, nombre)
            escribir_excel(ruta_salida, df_f, df_c, mc_df, resumen)
            generados.append(f"{empresa} → {ruta_salida}")
            log_fn(f"  💾 Guardado: {nombre}")

        msg = f"Reportes individuales generados: {len(generados)}\n"
        if omitidos:
            msg += f"Omitidos (sin ruta): {len(omitidos)}"
        done_fn(True, msg)

    except Exception as e:
        import traceback
        done_fn(False, f"{e}\n{traceback.format_exc()}")

def _cargar_y_filtrar(empresas_sel, anios_sel, meses_sel, movcont_lista, archivo_entrada, log_fn):
    """Carga el Excel y aplica filtros. Retorna (df, df_base, df_filtrado, totales, col_filtro)."""
    log_fn("  Leyendo archivo de auditoría...")
    df = pd.read_excel(archivo_entrada, sheet_name=HOJA, dtype=str)
    df.columns = df.columns.str.strip()
    log_fn(f"  ✓ {len(df):,} filas cargadas")
    for col in [COLUMNA_EMPRESA, COLUMNA_RUTA, COLUMNA_CARPETA, COLUMNA_ARCHIVO]:
        if col not in df.columns:
            log_fn(f"  ✗ Columna '{col}' no encontrada")
            return None, None, None, None, None
    df[COLUMNA_RUTA]    = df[COLUMNA_RUTA].fillna("").str.strip().str.replace("\\", "/", regex=False)
    df[COLUMNA_CARPETA] = df[COLUMNA_CARPETA].fillna("").str.strip()
    df[COLUMNA_ARCHIVO] = df[COLUMNA_ARCHIVO].fillna("").str.strip()
    df[COLUMNA_EMPRESA] = df[COLUMNA_EMPRESA].fillna("").str.strip()
    df = df[df[COLUMNA_CARPETA] != ""].copy()

    empresas_mc = [e for _, e in movcont_lista]
    empresas_a_filtrar = list(set(list(empresas_sel) + empresas_mc))
    df_base = df[df[COLUMNA_EMPRESA].isin(empresas_a_filtrar)].copy()
    totales = df_base.groupby(COLUMNA_EMPRESA)[COLUMNA_CARPETA].nunique().to_dict()

    df_filtrado = df_base.copy()
    if anios_sel:
        df_filtrado = df_filtrado[df_filtrado[COLUMNA_RUTA].apply(
            lambda x: any(a in x for a in anios_sel))].copy()
    if meses_sel:
        patrones_re = []
        for m in meses_sel:
            num    = m.split(". ")[0]
            nombre = m.split(". ")[1]
            patrones_re.append(re.compile(rf"/(?:19|20)\d{{2}}/{re.escape(num)}\.\s+{nombre}/", re.IGNORECASE))
            patrones_re.append(re.compile(rf"(?:19|20)\d{{2}}.*?/{re.escape(num)}\.\s+{nombre}/", re.IGNORECASE))
            patrones_re.append(re.compile(rf"/{re.escape(num)}\.\s+{nombre}\s+\d{{4}}/", re.IGNORECASE))
        df_filtrado = df_filtrado[df_filtrado[COLUMNA_RUTA].apply(
            lambda x: any(p.search(x) for p in patrones_re))].copy()
        log_fn(f"  ✓ Filtro mes — {len(df_filtrado):,} filas")

    hay_filtro = bool(anios_sel or meses_sel)
    col_filtro = "Filas en el filtro" if hay_filtro else "Filas analizadas"
    return df, df_base, df_filtrado, totales, col_filtro


def _font_available(name):
    try:
        import tkinter.font as tkfont
        return name in tkfont.families()
    except: return False


class ScrollableCheckFrame(tk.Frame):
    def __init__(self, parent, items, default_all=False, **kwargs):
        super().__init__(parent, bg=BG2, **kwargs)
        self.vars    = {}
        self._canvas = tk.Canvas(self, bg=BG2, highlightthickness=0)
        sb = ttk.Scrollbar(self, orient="vertical", command=self._canvas.yview)
        self._inner = tk.Frame(self._canvas, bg=BG2)
        self._inner.bind("<Configure>", lambda e: self._canvas.configure(scrollregion=self._canvas.bbox("all")))
        self._canvas.create_window((0, 0), window=self._inner, anchor="nw")
        self._canvas.configure(yscrollcommand=sb.set)
        self._canvas.pack(side="left", fill="both", expand=True)
        sb.pack(side="right", fill="y")
        self._build_items(items, default_all)
        def _on_scroll(e): self._canvas.yview_scroll(int(-1*(e.delta/120)), "units")
        self._canvas.bind("<Enter>", lambda e: self._canvas.bind_all("<MouseWheel>", _on_scroll))
        self._canvas.bind("<Leave>", lambda e: self._canvas.unbind_all("<MouseWheel>"))

    def _build_items(self, items, default_all):
        for item in items:
            var = tk.BooleanVar(value=default_all)
            self.vars[item] = var
            row_frame = tk.Frame(self._inner, bg=CARD if default_all else BG2, cursor="hand2")
            row_frame.pack(fill="x", padx=4, pady=1)
            cb = tk.Checkbutton(row_frame, text=item, variable=var,
                                bg=CARD if default_all else BG2, fg=ACCENT if default_all else TEXT,
                                selectcolor=BG3, activebackground=BG3, activeforeground=ACCENT,
                                font=("Segoe UI", 9), anchor="w", cursor="hand2", relief="flat", bd=0, padx=8, pady=4)
            cb.pack(fill="x")
            def make_cb(frame, checkbox, v):
                def on():
                    s = v.get()
                    frame.config(bg=CARD if s else BG2)
                    checkbox.config(bg=CARD if s else BG2, fg=ACCENT if s else TEXT)
                def enter(e):
                    if not v.get(): frame.config(bg=BG3); checkbox.config(bg=BG3)
                def leave(e):
                    bg = CARD if v.get() else BG2
                    frame.config(bg=bg); checkbox.config(bg=bg)
                return on, enter, leave
            on_fn, enter_fn, leave_fn = make_cb(row_frame, cb, var)
            cb.config(command=on_fn)
            row_frame.bind("<Enter>", enter_fn); row_frame.bind("<Leave>", leave_fn)
            cb.bind("<Enter>", enter_fn); cb.bind("<Leave>", leave_fn)

    def rebuild(self, items, default_all=False):
        for w in self._inner.winfo_children(): w.destroy()
        self.vars.clear()
        self._build_items(items, default_all)
        self._canvas.configure(scrollregion=self._canvas.bbox("all"))

    def get_selected(self): return [k for k, v in self.vars.items() if v.get()]

    def refresh_all(self, val):
        for v in self.vars.values(): v.set(val)
        for rf in self._inner.winfo_children():
            if isinstance(rf, tk.Frame):
                rf.config(bg=CARD if val else BG2)
                for cb in rf.winfo_children():
                    if isinstance(cb, tk.Checkbutton):
                        cb.config(bg=CARD if val else BG2, fg=ACCENT if val else TEXT)


class MovContRow(tk.Frame):
    def __init__(self, parent, empresas, on_remove, **kwargs):
        super().__init__(parent, bg=BG2, **kwargs)
        self.archivo_var = tk.StringVar()
        self.empresa_var = tk.StringVar()
        self.combo = ttk.Combobox(self, textvariable=self.empresa_var,
                                  values=empresas, state="readonly",
                                  font=("Segoe UI", 8), width=34)
        self.combo.pack(side="left", padx=(0,8), ipady=3)
        self.combo.set("— Selecciona empresa —")
        self.btn_file = tk.Button(self, text="📂  Buscar archivo", command=self._sel_archivo,
                                  bg=BG3, fg=TEXT, relief="flat", bd=1,
                                  font=("Segoe UI", 8, "bold"), padx=8, pady=3,
                                  cursor="hand2", highlightbackground=BORDER)
        self.btn_file.pack(side="left", padx=(0,6))
        self.btn_file.bind("<Enter>", lambda e: self.btn_file.config(bg=CARD))
        self.btn_file.bind("<Leave>", lambda e: self.btn_file.config(bg=BG3))
        self.lbl_archivo = tk.Label(self, text="Sin archivo", font=("Segoe UI", 8),
                                    bg=BG2, fg=TEXT_DIM, anchor="w", width=28)
        self.lbl_archivo.pack(side="left", padx=(0,8))
        tk.Button(self, text="✕", command=on_remove, bg="#FFCCCC", fg="#C0392B",
                  relief="flat", bd=0, font=("Segoe UI", 9, "bold"),
                  padx=6, pady=3, cursor="hand2").pack(side="left")
        self.archivo_var.trace_add("write", self._on_archivo_change)

    def _sel_archivo(self):
        if not self.empresa_var.get() or self.empresa_var.get().startswith("—"):
            messagebox.showwarning("Atención", "Primero selecciona la empresa.")
            return
        p = filedialog.askopenfilename(
            title=f"MovCont de {self.empresa_var.get()}",
            filetypes=[("Excel", "*.xlsx *.xls")])
        if p: self.archivo_var.set(p)

    def _on_archivo_change(self, *_):
        path = self.archivo_var.get()
        nombre = os.path.basename(path) if path else "Sin archivo"
        if len(nombre) > 30: nombre = nombre[:27] + "..."
        self.lbl_archivo.config(text=nombre, fg=ACCENT if path else TEXT_DIM)

    def get_data(self):
        return self.archivo_var.get().strip(), self.empresa_var.get().strip()

    def update_empresas(self, empresas):
        self.combo["values"] = empresas
        if not self.empresa_var.get() or self.empresa_var.get().startswith("—"):
            self.combo.set("— Selecciona empresa —")


class AppAuditoria(tk.Tk):
    def __init__(self, on_volver=None):
        super().__init__()
        self.title("HEICONTA — Auditoría de Archivos")
        self.configure(bg=BG)
        self._ajustar_geometria(1060, 860, min_w=860, min_h=600)
        self._font = "Segoe UI"
        self._logo_img = None
        self._empresas_cargadas = []
        self._mc_rows = []
        self._on_volver = on_volver
        self.protocol("WM_DELETE_WINDOW", self._volver_al_menu)
        self._build_header()
        self._build_paths()
        self._build_filters()
        self._build_movcont()
        self._build_footer()
        self._build_log()

    def _ajustar_geometria(self, ancho_pref, alto_pref, min_w, min_h):
        self.update_idletasks()
        pw = self.winfo_screenwidth()
        ph = self.winfo_screenheight()
        ancho = max(min(ancho_pref, pw - 20), min(min_w, pw - 20))
        alto  = max(min(alto_pref, ph - 80),  min(min_h, ph - 80))
        x = max(0, (pw - ancho) // 2)
        y = max(0, (ph - alto)  // 2 - 10)
        self.geometry(f"{ancho}x{alto}+{x}+{y}")
        self.minsize(min(min_w, ancho), min(min_h, alto))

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
                        fondo = Image.new("RGBA", img.size, (255,255,255,255))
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
            name_frame = tk.Frame(logo_frame, bg=BG)
            name_frame.pack(side="left", padx=(10,0))
            tk.Label(name_frame, text="HEICONTA", font=(self._font,17,"bold"), bg=BG, fg=TEXT, anchor="w").pack(anchor="w")
            tk.Label(name_frame, text="SUITE DE AUTOMATIZACIÓN", font=(self._font,8,"bold"), bg=BG, fg=ACCENT, anchor="w").pack(anchor="w")
        tk.Frame(top_bar, bg=ACCENT, width=2).pack(side="left", fill="y", padx=(16,0), pady=8)
        title_frame = tk.Frame(top_bar, bg=BG)
        title_frame.pack(side="left", padx=20, pady=14)
        tk.Label(title_frame, text="AUDITORÍA DE ARCHIVOS", font=(self._font,13,"bold"), bg=BG, fg=TEXT).pack(anchor="w")
        tk.Label(title_frame, text="Reporte General + Reporte Individual por Empresa", font=(self._font,9), bg=BG, fg=TEXT_DIM).pack(anchor="w")
        tk.Frame(self, bg=ACCENT, height=3).pack(fill="x")
        banner = tk.Frame(self, bg=ACCENT, pady=8)
        banner.pack(fill="x")
        tk.Label(banner, text="Detecta archivos faltantes  ·  Compara MovCont  ·  Genera reportes por empresa",
                 font=(self._font,9), bg=ACCENT, fg=BG).pack()
        tk.Frame(self, bg=BORDER, height=1).pack(fill="x")

    def _build_paths(self):
        self.archivo_var = tk.StringVar(value=ARCHIVO_ENTRADA)
        self.carpeta_var = tk.StringVar(value=CARPETA_SALIDA)
        outer = tk.Frame(self, bg=BG2)
        outer.pack(fill="x")
        f = tk.Frame(outer, bg=BG, bd=0, relief="flat", highlightbackground=BORDER, highlightthickness=1)
        f.pack(fill="x", padx=24, pady=10)
        hdr = tk.Frame(f, bg=ACCENT)
        hdr.pack(fill="x")
        tk.Label(hdr, text="  RUTAS DE TRABAJO", font=(self._font,9,"bold"), bg=ACCENT, fg=BG, pady=6).pack(side="left")
        body = tk.Frame(f, bg=BG, padx=12, pady=8)
        body.pack(fill="x")
        for label, var, cmd in [("📄  Archivo de Auditoría", self.archivo_var, self._sel_archivo),
                                  ("📁  Carpeta de salida (Reporte General)", self.carpeta_var, self._sel_carpeta)]:
            row = tk.Frame(body, bg=BG)
            row.pack(fill="x", pady=2)
            tk.Label(row, text=label, font=(self._font,9,"bold"), bg=BG, fg=TEXT_DIM, width=32, anchor="w").pack(side="left")
            tk.Entry(row, textvariable=var, bg=BG2, fg=TEXT, insertbackground=ACCENT, relief="flat",
                     font=(self._font,9), bd=1, highlightbackground=BORDER, highlightthickness=1
                     ).pack(side="left", fill="x", expand=True, ipady=5, padx=(6,0))
            btn = tk.Button(row, text="···", command=cmd, bg=BG3, fg=TEXT, relief="flat", bd=0,
                            cursor="hand2", font=(self._font,9,"bold"), padx=10, pady=5)
            btn.pack(side="left", padx=(4,0))
            btn.bind("<Enter>", lambda e, b=btn: b.config(bg=CARD))
            btn.bind("<Leave>", lambda e, b=btn: b.config(bg=BG3))

    def _build_filters(self):
        tk.Frame(self, bg=BORDER, height=1).pack(fill="x")
        outer = tk.Frame(self, bg=BG2)
        outer.pack(fill="both", expand=True, padx=24, pady=6)
        hdr_f = tk.Frame(outer, bg=ACCENT)
        hdr_f.pack(fill="x", pady=(0,6))
        tk.Label(hdr_f, text="  FILTROS DE BÚSQUEDA", font=(self._font,9,"bold"), bg=ACCENT, fg=BG, pady=6).pack(side="left")
        tk.Label(hdr_f, text="vacío = todos  ", font=(self._font,8), bg=ACCENT, fg=BG).pack(side="right")
        container = tk.Frame(outer, bg=BG2)
        container.pack(fill="both", expand=True)
        container.columnconfigure(0, weight=3)
        container.columnconfigure(1, weight=1)
        container.columnconfigure(2, weight=1)
        container.rowconfigure(1, weight=1)
        emp_hdr = tk.Frame(container, bg=BG2)
        emp_hdr.grid(row=0, column=0, sticky="ew", padx=(0,4), pady=(0,4))
        tk.Label(emp_hdr, text="EMPRESAS", font=(self._font,8,"bold"), bg=BG2, fg=ACCENT).pack(side="left")
        btn_row = tk.Frame(emp_hdr, bg=BG2)
        btn_row.pack(side="right")
        for txt, val, col in [("✓ Todas", True, ACCENT), ("✗ Ninguna", False, TEXT_DIM)]:
            b = tk.Button(btn_row, text=txt, command=lambda v=val: self._toggle_emp(v),
                          bg=col, fg=BG, relief="flat", bd=0, font=(self._font,8,"bold"), padx=10, pady=4, cursor="hand2")
            b.pack(side="left", padx=2)
            b.bind("<Enter>", lambda e, btn=b, c=col: btn.config(bg=ACCENT2 if c==ACCENT else TEXT))
            b.bind("<Leave>", lambda e, btn=b, c=col: btn.config(bg=c))
        self.emp_frame = ScrollableCheckFrame(container, [], default_all=True)
        self.emp_frame.grid(row=1, column=0, sticky="nsew", padx=(0,6))
        tk.Label(container, text="AÑO", font=(self._font,8,"bold"), bg=BG2, fg=ACCENT).grid(row=0, column=1, sticky="w", padx=(0,4))
        anios = [str(x) for x in range(2020, datetime.now().year+2)]
        self.anio_frame = ScrollableCheckFrame(container, anios, default_all=False)
        if str(datetime.now().year) in self.anio_frame.vars:
            self.anio_frame.vars[str(datetime.now().year)].set(True)
        self.anio_frame.grid(row=1, column=1, sticky="nsew", padx=(0,6))
        tk.Label(container, text="MES", font=(self._font,8,"bold"), bg=BG2, fg=ACCENT).grid(row=0, column=2, sticky="w")
        self.mes_frame = ScrollableCheckFrame(container, MESES, default_all=False)
        self.mes_frame.grid(row=1, column=2, sticky="nsew")

    def _toggle_emp(self, val):
        for v in self.emp_frame.vars.values(): v.set(val)
        self.emp_frame.refresh_all(val)

    def _build_movcont(self):
        tk.Frame(self, bg=BORDER, height=1).pack(fill="x")
        outer = tk.Frame(self, bg=BG2)
        outer.pack(fill="x", padx=24, pady=6)
        hdr = tk.Frame(outer, bg=ACCENT)
        hdr.pack(fill="x", pady=(0,6))
        tk.Label(hdr, text="  MOVIMIENTOS CONTABLES (opcional)", font=(self._font,9,"bold"), bg=ACCENT, fg=BG, pady=6).pack(side="left")
        tk.Label(hdr, text="Detecta formato automáticamente  ", font=(self._font,8), bg=ACCENT, fg=BG).pack(side="right")
        enc = tk.Frame(outer, bg=BG2)
        enc.pack(fill="x", pady=(0,2))
        tk.Label(enc, text="Empresa", font=(self._font,8,"bold"), bg=BG2, fg=TEXT_DIM, width=36, anchor="w").pack(side="left")
        tk.Label(enc, text="Archivo seleccionado", font=(self._font,8,"bold"), bg=BG2, fg=TEXT_DIM, anchor="w").pack(side="left")
        self._mc_canvas = tk.Canvas(outer, bg=BG2, highlightthickness=0, height=110)
        mc_sb = ttk.Scrollbar(outer, orient="vertical", command=self._mc_canvas.yview)
        self._mc_inner = tk.Frame(self._mc_canvas, bg=BG2)
        self._mc_inner.bind("<Configure>", lambda e: self._mc_canvas.configure(scrollregion=self._mc_canvas.bbox("all")))
        self._mc_canvas.create_window((0,0), window=self._mc_inner, anchor="nw")
        self._mc_canvas.configure(yscrollcommand=mc_sb.set)
        self._mc_canvas.pack(side="left", fill="x", expand=True)
        mc_sb.pack(side="right", fill="y")
        btn_add = tk.Button(outer, text="＋  Agregar empresa + MovCont",
                            command=self._add_mc_row, bg=BG3, fg=ACCENT, relief="flat", bd=1,
                            font=(self._font,9,"bold"), padx=12, pady=5, cursor="hand2",
                            highlightbackground=ACCENT)
        btn_add.pack(anchor="w", pady=(6,0))
        btn_add.bind("<Enter>", lambda e: btn_add.config(bg=CARD))
        btn_add.bind("<Leave>", lambda e: btn_add.config(bg=BG3))

    def _add_mc_row(self):
        idx = len(self._mc_rows)
        row = MovContRow(self._mc_inner, self._empresas_cargadas,
                         on_remove=lambda i=idx: self._remove_mc_row(i))
        row.pack(fill="x", pady=2, padx=4)
        self._mc_rows.append(row)
        self._mc_canvas.configure(scrollregion=self._mc_canvas.bbox("all"))
        self._refresh_mc_remove_buttons()

    def _remove_mc_row(self, idx):
        if 0 <= idx < len(self._mc_rows):
            self._mc_rows[idx].destroy()
            self._mc_rows.pop(idx)
            self._refresh_mc_remove_buttons()
            self._mc_canvas.configure(scrollregion=self._mc_canvas.bbox("all"))

    def _refresh_mc_remove_buttons(self):
        for i, row in enumerate(self._mc_rows):
            row.winfo_children()[-1].config(command=lambda ii=i: self._remove_mc_row(ii))

    def _build_footer(self):
        tk.Frame(self, bg=ACCENT, height=2).pack(fill="x")
        footer = tk.Frame(self, bg=BG, pady=10)
        footer.pack(fill="x", side="bottom")
        tk.Label(footer, text="HEICONTA  ·  Auditoría de Archivos 2026",
                 font=(self._font,8), bg=BG, fg=TEXT_DIM).pack(side="left", padx=24)

        if self._on_volver is not None:
            self.btn_volver = tk.Button(footer, text="←  Menú principal",
                                        command=self._volver_al_menu,
                                        bg=BG3, fg=ACCENT2, relief="flat", bd=1,
                                        font=(self._font,9,"bold"), padx=14, pady=8,
                                        cursor="hand2", highlightbackground=BORDER)
            self.btn_volver.pack(side="left", padx=(4,0))
            self.btn_volver.bind("<Enter>", lambda e: self.btn_volver.config(bg=CARD))
            self.btn_volver.bind("<Leave>", lambda e: self.btn_volver.config(bg=BG3))

        self.btn_config = tk.Button(footer, text="⚙  Configurar carpeta Nextcloud",
                                    command=self._configurar_carpeta_base,
                                    bg=BG3, fg=TEXT_DIM, relief="flat", bd=1,
                                    font=(self._font,9,"bold"), padx=14, pady=8,
                                    cursor="hand2", highlightbackground=BORDER)
        self.btn_config.pack(side="left", padx=(4,0))
        self.btn_config.bind("<Enter>", lambda e: self.btn_config.config(bg=CARD))
        self.btn_config.bind("<Leave>", lambda e: self.btn_config.config(bg=BG3))

        self.progress = ttk.Progressbar(footer, mode="indeterminate", length=180)

        # Botón Individual (verde)
        self.btn_ind = tk.Button(footer, text="📋  REPORTE INDIVIDUAL",
                                 command=self._ejecutar_individual,
                                 bg=BTN_IND, fg=BG, font=(self._font,10,"bold"),
                                 relief="flat", bd=0, cursor="hand2",
                                 padx=18, pady=10,
                                 activebackground=BTN_IND_HOV, activeforeground=BG)
        self.btn_ind.pack(side="right", padx=(0,8))
        self.btn_ind.bind("<Enter>", lambda e: self.btn_ind.config(bg=BTN_IND_HOV))
        self.btn_ind.bind("<Leave>", lambda e: self.btn_ind.config(bg=BTN_IND))

        # Botón General (azul)
        self.btn_gen = tk.Button(footer, text="⚡  REPORTE GENERAL",
                                 command=self._ejecutar_general,
                                 bg=BTN_GEN, fg=BG, font=(self._font,10,"bold"),
                                 relief="flat", bd=0, cursor="hand2",
                                 padx=18, pady=10,
                                 activebackground=BTN_GEN_HOV, activeforeground=BG)
        self.btn_gen.pack(side="right", padx=(0,8))
        self.btn_gen.bind("<Enter>", lambda e: self.btn_gen.config(bg=BTN_GEN_HOV))
        self.btn_gen.bind("<Leave>", lambda e: self.btn_gen.config(bg=BTN_GEN))

    def _build_log(self):
        tk.Frame(self, bg=BORDER, height=1).pack(fill="x")
        outer = tk.Frame(self, bg=BG2)
        outer.pack(fill="x", padx=24, pady=(4,0))
        hdr = tk.Frame(outer, bg=ACCENT)
        hdr.pack(fill="x", pady=(0,4))
        tk.Label(hdr, text="  LOG DE EJECUCIÓN", font=(self._font,9,"bold"), bg=ACCENT, fg=BG, pady=5).pack(side="left")
        log_frame = tk.Frame(outer, bg="#111111", bd=0)
        log_frame.pack(fill="x")
        self.log_text = tk.Text(log_frame, height=5, bg="#111111", fg="#00C896",
                                font=("Cascadia Code",8) if _font_available("Cascadia Code") else ("Courier New",8),
                                state="disabled", relief="flat", bd=0, padx=10, pady=8)
        sl = ttk.Scrollbar(log_frame, orient="vertical", command=self.log_text.yview)
        self.log_text.configure(yscrollcommand=sl.set)
        self.log_text.pack(side="left", fill="x", expand=True)
        sl.pack(side="right", fill="y")

    def _volver_al_menu(self):
        self.destroy()
        if self._on_volver:
            self._on_volver()

    def _configurar_carpeta_base(self):
        nueva = obtener_carpeta_base(forzar_seleccion=True)
        if nueva:
            self._log(f"✓ Carpeta raíz configurada: {nueva}")
            messagebox.showinfo("Listo", f"Carpeta raíz guardada:\n{nueva}")

    def _sel_archivo(self):
        p = filedialog.askopenfilename(filetypes=[("Excel", "*.xlsx *.xls")])
        if not p: return
        self.archivo_var.set(p)
        self._log("Cargando empresas desde el archivo...")
        threading.Thread(target=self._cargar_empresas_async, args=(p,), daemon=True).start()

    def _cargar_empresas_async(self, archivo):
        empresas = cargar_empresas(archivo)
        self.after(0, lambda: self._actualizar_empresas(empresas))

    def _actualizar_empresas(self, empresas):
        if not empresas:
            self._log("⚠ No se pudieron cargar empresas.")
            return
        self._empresas_cargadas = empresas
        self.emp_frame.rebuild(empresas, default_all=True)
        for row in self._mc_rows:
            row.update_empresas(empresas)
        self._log(f"✓ {len(empresas)} empresas cargadas.")

    def _sel_carpeta(self):
        p = filedialog.askdirectory()
        if p: self.carpeta_var.set(p)

    def _log(self, msg):
        def _do():
            ts = datetime.now().strftime("%H:%M:%S")
            self.log_text.config(state="normal")
            self.log_text.insert(tk.END, f"[{ts}]  {msg}\n")
            self.log_text.see(tk.END)
            self.log_text.config(state="disabled")
        self.after(0, _do)

    def _done(self, ok, msg):
        def _do():
            self.progress.stop()
            self.progress.pack_forget()
            self.btn_gen.config(state="normal", text="⚡  REPORTE GENERAL", bg=BTN_GEN)
            self.btn_ind.config(state="normal", text="📋  REPORTE INDIVIDUAL", bg=BTN_IND)
            if ok:
                self._log(f"✓ {msg}")
                messagebox.showinfo("¡Listo!", msg)
            else:
                self._log(f"✗ Error: {msg}")
                messagebox.showerror("Error", msg)
        self.after(0, _do)

    def _get_params(self):
        empresas_sel  = self.emp_frame.get_selected()
        anios_sel     = self.anio_frame.get_selected()
        meses_sel     = self.mes_frame.get_selected()
        movcont_lista = []
        for row in self._mc_rows:
            archivo, empresa = row.get_data()
            if empresa and empresa.startswith("—"): empresa = ""
            if empresa and not archivo:
                messagebox.showwarning("Atención", f"Falta el archivo MovCont para:\n{empresa}")
                return None
            if archivo and not empresa:
                messagebox.showwarning("Atención", "Selecciona la empresa para uno de los MovCont.")
                return None
            if archivo and empresa:
                movcont_lista.append((archivo, empresa))
        if not empresas_sel and not movcont_lista:
            messagebox.showwarning("Atención", "Marca al menos una empresa o agrega un MovCont.")
            return None
        return empresas_sel, anios_sel, meses_sel, movcont_lista

    def _bloquear_botones(self):
        self.btn_gen.config(state="disabled", text="  Procesando...", bg=TEXT_DIM)
        self.btn_ind.config(state="disabled", text="  Procesando...", bg=TEXT_DIM)
        self.progress.pack(side="right", padx=(0,12))
        self.progress.start(12)

    def _ejecutar_general(self):
        params = self._get_params()
        if params is None: return
        empresas_sel, anios_sel, meses_sel, movcont_lista = params
        self._bloquear_botones()
        self._log("Iniciando reporte general...")
        threading.Thread(target=generar_reporte_general,
                         args=(empresas_sel, anios_sel, meses_sel, movcont_lista,
                               self.archivo_var.get(), self.carpeta_var.get(),
                               self._log, self._done),
                         daemon=True).start()

    def _ejecutar_individual(self):
        params = self._get_params()
        if params is None: return
        empresas_sel, anios_sel, meses_sel, movcont_lista = params
        # Verificar cuántas tienen ruta configurada
        con_ruta = [e for e in empresas_sel if e in RUTAS_EMPRESA_REL]
        sin_ruta = [e for e in empresas_sel if e not in RUTAS_EMPRESA_REL]
        if not con_ruta:
            messagebox.showwarning("Atención",
                "Ninguna de las empresas seleccionadas tiene ruta configurada para reporte individual.")
            return
        msg = f"Se generarán {len(con_ruta)} reportes individuales."
        if sin_ruta:
            msg += f"\n\nSe omitirán {len(sin_ruta)} empresa(s) sin ruta:\n" + "\n".join(f"• {e}" for e in sin_ruta)
        if not messagebox.askokcancel("Confirmar", msg):
            return
        self._bloquear_botones()
        self._log("Iniciando reportes individuales...")
        threading.Thread(target=generar_reporte_individual,
                         args=(empresas_sel, anios_sel, meses_sel, movcont_lista,
                               self.archivo_var.get(),
                               self._log, self._done),
                         daemon=True).start()


def main(on_volver=None):
    app = AppAuditoria(on_volver=on_volver)
    if os.path.exists(ARCHIVO_ENTRADA):
        empresas_iniciales = cargar_empresas(ARCHIVO_ENTRADA)
        if empresas_iniciales:
            app._actualizar_empresas(empresas_iniciales)
    style = ttk.Style(app)
    style.theme_use("clam")
    style.configure("Vertical.TScrollbar", background=BG3, troughcolor=BG2,
                    bordercolor=BG2, arrowcolor=TEXT_DIM, relief="flat")
    app.mainloop()


if __name__ == "__main__":
    main()