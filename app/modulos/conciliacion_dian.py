# -*- coding: utf-8 -*-
"""
HEICONTA â€” ConciliaciÃ³n Contabilidad Â· DIAN
==========================================
Archivo Ãºnico. Fusiona engine, io_excel, report y desktop_app.
Ejecutar: python ClarIQ_Conciliacion_DIAN.py
"""
from __future__ import annotations

import io, json, math, os, re, sys, threading, traceback, unicodedata
import datetime as dt
_dt = dt  # alias usado en el motor

from decimal import Decimal, ROUND_HALF_UP
from pathlib import Path

import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation
import tkinter as tk
from tkinter import ttk, filedialog, messagebox

try:
    import streamlit as st
except ImportError:
    from contextlib import contextmanager
    class _NoStreamlit:
        @staticmethod
        @contextmanager
        def spinner(_message):
            yield
    st = _NoStreamlit()

# â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•
#  PALETA HEICONTA
# â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•
_BG     = "#FEFEFE"
_BG2    = "#EEF2F7"
_ACCENT = "#007878"
_PRIMO  = "#0A7674"
_TEXT   = "#2C2C2A"
_TDIM   = "#6B6B69"
_BORDER = "#D9E6E4"
_DORADO = "#DCB450"
_FONT   = "Segoe UI"

# â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•
#  MOTOR DE CONCILIACIÃ“N
# â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•

EXCEL_EPOCH = _dt.datetime(1899, 12, 30)


def is_blank(v) -> bool:
    if v is None:
        return True
    if isinstance(v, float) and math.isnan(v):
        return True
    if isinstance(v, str) and v.strip() == "":
        return True
    try:
        if pd.isna(v):
            return True
    except (TypeError, ValueError):
        pass
    return False


def xl_num(v):
    if is_blank(v):
        return 0.0
    if isinstance(v, bool):
        return 1.0 if v else 0.0
    if isinstance(v, (int, float)):
        return float(v)
    s = str(v).strip()
    if s == "":
        return 0.0
    if s.startswith("#"):
        return None
    neg = False
    if s.startswith("(") and s.endswith(")"):
        neg, s = True, s[1:-1]
    s2 = s.replace("$", "").replace(" ", "")
    if s2.startswith("-"):
        neg, s2 = True, s2[1:]
    elif s2.startswith("+"):
        s2 = s2[1:]
    if re.fullmatch(r"\d{1,3}(\.\d{3})+,\d+", s2):
        s2 = s2.replace(".", "").replace(",", ".")
    elif re.fullmatch(r"\d{1,3}(,\d{3})+(\.\d+)?", s2) or re.fullmatch(r"\d{1,3}(,\d{3})+", s2):
        s2 = s2.replace(",", "")
    elif "," in s2 and "." not in s2:
        s2 = s2.replace(",", ".")
    try:
        n = float(s2)
    except ValueError:
        return None
    return -n if neg else n


def xl_text(v) -> str:
    if is_blank(v):
        return ""
    if isinstance(v, bool):
        return "VERDADERO" if v else "FALSO"
    if isinstance(v, (int,)):
        return str(int(v))
    if isinstance(v, float):
        if math.isnan(v):
            return ""
        if float(v).is_integer() and abs(v) < 1e15:
            return str(int(v))
        return repr(round(v, 10)).rstrip("0").rstrip(".") if "." in repr(v) else repr(v)
    if isinstance(v, (_dt.datetime, _dt.date, pd.Timestamp)):
        return str(int(serial_of(v)))
    return str(v)


def serial_of(d) -> int:
    if isinstance(d, pd.Timestamp):
        d = d.to_pydatetime()
    if isinstance(d, _dt.datetime):
        base = d.date()
    elif isinstance(d, _dt.date):
        base = d
    else:
        base = d
    return (base - EXCEL_EPOCH.date()).days


def serial_to_date(n):
    try:
        return (EXCEL_EPOCH + _dt.timedelta(days=int(n))).date()
    except Exception:
        return None


def nd(dt_val):
    if is_blank(dt_val):
        return 0
    if isinstance(dt_val, (_dt.datetime, _dt.date, pd.Timestamp)):
        return serial_of(dt_val)
    n = xl_num(dt_val)
    if n is not None and not isinstance(dt_val, str):
        return int(n)
    if n is not None and re.fullmatch(r"-?\d+(\.\d+)?", str(dt_val).strip()):
        return int(n)
    s = str(dt_val).strip()
    m = re.match(r"^(\d{1,2})[/-](\d{1,2})[/-](\d{4})$", s)
    if m:
        d2, mo, y = int(m.group(1)), int(m.group(2)), int(m.group(3))
        try:
            return serial_of(_dt.date(y, mo, d2))
        except ValueError:
            return 0
    m = re.match(r"^(\d{4})[/-](\d{1,2})[/-](\d{1,2})", s)
    if m:
        y, mo, d2 = int(m.group(1)), int(m.group(2)), int(m.group(3))
        try:
            return serial_of(_dt.date(y, mo, d2))
        except ValueError:
            return 0
    n = xl_num(s)
    return int(n) if n is not None else 0


def round2(x) -> float:
    if x is None:
        return 0.0
    try:
        xf = float(x)
    except (TypeError, ValueError):
        return 0.0
    if math.isnan(xf) or math.isinf(xf):
        return 0.0
    return float(Decimal(repr(xf)).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP))


def text_before(s, delim):
    s = xl_text(s)
    i = s.find(delim)
    return s[:i] if i >= 0 else s


def text_after(s, delim):
    s = xl_text(s)
    i = s.find(delim)
    return s[i + len(delim):] if i >= 0 else s


ERR = "#N/A"


def is_err(v) -> bool:
    s = xl_text(v).strip()
    return s.startswith("#") and s != ""


def up(v) -> str:
    return xl_text(v).strip().upper()


def eq(v, target: str) -> bool:
    return up(v) == str(target).strip().upper()


CONCEPTOS_VALIDOS = ["INVENTARIO", "COSTO", "GASTO", "PASIVO", "RETE FTE", "RETE ICA",
                     "RETE IVA", "OTROS", "IVA", "ACTIVO", "INGRESOS"]


class Parametros:
    def __init__(self, cuentas: pd.DataFrame, documentos: pd.DataFrame,
                 conceptos=None, tipos_doc=None):
        self.cuentas = cuentas.copy()
        self.documentos = documentos.copy()
        self.conceptos = list(conceptos) if conceptos is not None else list(CONCEPTOS_VALIDOS)
        self.tipos_doc = list(tipos_doc) if tipos_doc is not None else ["INCLUIDO", "EXCLUIDO"]
        self._idx_cuenta = {}
        self._idx_doc = {}
        self.reindex()

    def reindex(self):
        self._idx_cuenta = {}
        for _, r in self.cuentas.iterrows():
            k = xl_text(r.get("CUENTAS CONTABLES")).strip()
            if k != "":
                self._idx_cuenta[k] = (xl_text(r.get("CONCEPTO")).strip().upper(),
                                       xl_text(r.get("INCLUCION")).strip().upper())
        self._idx_doc = {}
        for _, r in self.documentos.iterrows():
            k = xl_text(r.get("DOCUMENTOS")).strip()
            if k != "":
                self._idx_doc[k] = xl_text(r.get("CONCEPTO")).strip().upper()

    def lookup_cuenta(self, cuenta):
        t = self._idx_cuenta.get(xl_text(cuenta).strip())
        if t is None:
            return None, None
        return t

    def lookup_doc(self, fuente):
        return self._idx_doc.get(xl_text(fuente).strip())

    def concepto_de(self, cuenta):
        c, _ = self.lookup_cuenta(cuenta)
        return c

    def inclusion_de(self, cuenta):
        _, i = self.lookup_cuenta(cuenta)
        return i

    def add_cuenta(self, cuenta, concepto, inclusion):
        self.cuentas = pd.concat([self.cuentas, pd.DataFrame([{
            "CUENTAS CONTABLES": xl_text(cuenta), "CONCEPTO": concepto, "INCLUCION": inclusion}])],
            ignore_index=True)
        self.reindex()

    def remove_cuenta(self, cuenta):
        key = xl_text(cuenta).strip()
        self.cuentas = self.cuentas[self.cuentas["CUENTAS CONTABLES"].map(xl_text).str.strip() != key]
        self.cuentas = self.cuentas.reset_index(drop=True)
        self.reindex()

    def add_documento(self, cod, concepto):
        self.documentos = pd.concat([self.documentos, pd.DataFrame([{
            "DOCUMENTOS": xl_text(cod), "CONCEPTO": concepto}])], ignore_index=True)
        self.reindex()

    def remove_documento(self, cod):
        key = xl_text(cod).strip()
        self.documentos = self.documentos[self.documentos["DOCUMENTOS"].map(xl_text).str.strip() != key]
        self.documentos = self.documentos.reset_index(drop=True)
        self.reindex()

    @staticmethod
    def from_frames(cuentas, documentos, conceptos=None, tipos_doc=None):
        c = cuentas.copy()
        d = documentos.copy()
        for col in ("CUENTAS CONTABLES", "CONCEPTO", "INCLUCION"):
            if col not in c.columns:
                c[col] = ""
        for col in ("DOCUMENTOS", "CONCEPTO"):
            if col not in d.columns:
                d[col] = ""
        return Parametros(c, d, conceptos, tipos_doc)


CONT_COLS = ["Fuente", "Documento", "Fecha", "Cuenta", "DescripciÃ³n", "Valor", "Valor Moneda",
             "Cliente / Proveedor", "Nombre Cliente / Proveedor", "Tercero", "Nombre Tercero",
             "Auxiliar", "Centro Costo", "Vendedor", "Tipo Doc", "Doc/Factura", "Vencimiento",
             "Referencia", "Banco", "Plaza", "Zona", "Item", "Rubro Presupuestal",
             "Reserva Presupuestal", "Usuario", "Unidad de Negocio", "Unidad 1", "Unidad 2",
             "Unidad 3", "C. OcupaciÃ³n CIIU", "Segmento NIIF", "U. G. E.", "Reservada",
             "Propiedad 1", "Propiedad 2", "Adicional_1", "Adicional_2", "NCF"]
CONT_CALC = ["CTAS CONTABLES", "DOCUMENTOS", "DOCUMENTOS", "TIPO", "TIPO CUENTA"]

DIAN_COLS = ["Tipo de documento", "CUFE/CUDE", "Folio", "Prefijo", "Divisa", "Forma de Pago",
             "Medio de Pago", "Fecha EmisiÃ³n", "Fecha RecepciÃ³n", "NIT Emisor", "Nombre Emisor",
             "NIT Receptor", "Nombre Receptor", "IVA", "ICA", "IC", "INC", "Timbre", "INC Bolsas",
             "IN Carbono", "IN Combustibles", "IC Datos", "ICL", "INPP", "IBUA", "ICUI",
             "Rete IVA", "Rete Renta", "Rete ICA", "Total", "Estado", "Grupo"]

RC_COLS = CONT_COLS + ["CTAS CONTABLES", "DOCUMENTOS", "DOCUMENTOS CONTABLE", "TIPO",
                       "TIPO CUENTA", "LLAVE", "SUBTOTAL", "IVA", "RETE FTE", "RETE ICA",
                       "RETE IVA", "PROVEEDOR"]

RD_COLS = DIAN_COLS + ["SUBTOTAL", "TIPO", "LLAVE", "NIT", "PROVEEDOR"]

BASE_COLS = ["Proveedor", "Llave", "Contabilidad", "DIAN", "Lineas contables", "Registros DIAN",
             "Documento origen", "Fecha origen"]
BASE_PAIR = ["Llave contabilidad emparejada", "Llave DIAN emparejada"]

CONC_COLS = ["Proveedor", "Llave", "CONTABILIDAD", "VALOR DIAN", "LÃ­neas contables",
             "Registros DIAN", "Diferencia DIAN - contabilidad", "DiagnÃ³stico automÃ¡tico",
             "DecisiÃ³n manual", "Estado de gestiÃ³n", "Llave contraparte Â· otra fecha",
             "Diferencia conciliada DIAN - contabilidad", "NIT auxiliar", "Valor auxiliar",
             "Lado pendiente", "Orden por fecha", "CUFE/CUDE | DOCUMENTO CONTABLE",
             "Fecha de emision DIAN", "Fecha de contabilizacion"]

DECISIONES_POSIBLES = ["CRUCE EXACTO", "DIF EN PESOS", "DIFE POR LLAVE", "CRUCE POR TOLERANCIA",
                       "SOLO DIAN - PDTE CONTABILIDAD", "SOLO CONTABILIDAD - PDTE DIAN", "REVISAR"]

ESTADOS_CRUZADOS = ("CRUCE EXACTO", "DIFE POR LLAVE", "CRUCE POR TOLERANCIA")

BASE_CONCEPTOS = ("COSTO", "GASTO", "INVENTARIO")


def procesar_contabilidad(cont: pd.DataFrame, params: Parametros):
    df = cont.copy()
    avisos = []
    conceptos, includs, docs, tipos_cuenta = [], [], [], []
    miss_cta, miss_doc = set(), set()
    fuente = df.get("Fuente")
    cuenta = df.get("Cuenta")
    documento = df.get("Documento")
    n = len(df)
    fuente = fuente if fuente is not None else pd.Series([""] * n)
    cuenta = cuenta if cuenta is not None else pd.Series([""] * n)
    documento = documento if documento is not None else pd.Series([""] * n)
    for i in range(n):
        f, c, dcm = fuente.iloc[i], cuenta.iloc[i], documento.iloc[i]
        con, inc = params.lookup_cuenta(c)
        conceptos.append(con if con is not None else "#N/A")
        tipos_cuenta.append(inc if inc is not None else "#N/A")
        if con is None and xl_text(c).strip() != "":
            miss_cta.add(xl_text(c).strip())
        doc = params.lookup_doc(f)
        includs.append(doc if doc is not None else "#N/A")
        if doc is None and xl_text(f).strip() != "":
            miss_doc.add(xl_text(f).strip())
        docs.append("%s-%s" % (xl_text(f), xl_text(dcm)))
    df["CTAS CONTABLES"] = conceptos
    df["DOCUMENTOS"] = includs
    df["DOCUMENTOS CONTABLE"] = docs
    df["TIPO"] = ["CONTABILIDAD"] * n
    df["TIPO CUENTA"] = tipos_cuenta
    if miss_cta:
        avisos.append("Cuentas sin clasificar en PARAMETROS: %s" % ", ".join(sorted(miss_cta)[:25]))
    if miss_doc:
        avisos.append("Tipos de documento sin definir en PARAMETROS: %s" % ", ".join(sorted(miss_doc)[:25]))
    return df, avisos


def resultado_contabilidad(cont: pd.DataFrame, rd: pd.DataFrame | None = None):
    def _keep(row):
        if xl_text(row.get("Fuente")).strip() == "":
            return False
        doc, cta = row.get("DOCUMENTOS"), row.get("TIPO CUENTA")
        if is_err(doc) or is_err(cta):
            return False
        if up(doc) == "EXCLUIDO":
            return False
        if up(cta) == "NO":
            return False
        return True
    m = cont.apply(_keep, axis=1)
    df = cont.loc[m].reset_index(drop=True).copy()
    nit_dian = pd.Series(dtype=object)
    prov_dian = pd.Series(dtype=object)
    if rd is not None and len(rd):
        nit_dian = rd["NIT"].map(xl_text)
        prov_dian = rd["PROVEEDOR"]
    lookup = {}
    for k, v in zip(nit_dian, prov_dian):
        if k not in lookup:
            lookup[k] = v
    df["LLAVE"] = [f"{xl_text(a)}-{xl_text(b)}" for a, b in zip(df["Tercero"], df["Fecha"])]
    conv = ["COSTO", "ACTIVO", "INVENTARIO", "PASIVO"]
    def _sub(cls, val):
        return val if xl_text(cls).strip().upper() in conv else ""
    def _tag(cls, val, target):
        return val if xl_text(cls).strip().upper() == target else 0
    cls = df["CTAS CONTABLES"]
    val = df["Valor"]
    df["SUBTOTAL"] = [_sub(c, v) for c, v in zip(cls, val)]
    df["IVA"] = [_tag(c, v, "IVA") for c, v in zip(cls, val)]
    df["RETE FTE"] = [_tag(c, v, "RETE FTE") for c, v in zip(cls, val)]
    df["RETE ICA"] = [_tag(c, v, "RETE ICA") for c, v in zip(cls, val)]
    df["RETE IVA"] = [_tag(c, v, "RETE IVA") for c, v in zip(cls, val)]
    df["PROVEEDOR"] = [lookup.get(xl_text(j), k) for j, k in zip(df["Tercero"], df["Nombre Tercero"])]
    return df


def resultado_dian(dian: pd.DataFrame):
    df = dian.copy()
    g = df["Grupo"].map(up)
    t = df["Tipo de documento"].map(up)
    mask = ((g == "EMITIDO") & (t == "DOCUMENTO SOPORTE CON NO OBLIGADOS")) | \
           ((g == "RECIBIDO") & (t != "APPLICATION RESPONSE"))
    df = df.loc[mask].reset_index(drop=True).copy()
    total = df["Total"].map(xl_num)
    iva = df["IVA"].map(xl_num)
    inc = df["INC"].map(xl_num)
    subtotal = []
    for tipo, tt, iv, ic in zip(df["Tipo de documento"].map(up), total, iva, inc):
        tt = tt or 0.0; iv = iv or 0.0; ic = ic or 0.0
        subtotal.append((-tt - iv - ic) if tipo == "NOTA DE CRÃ‰DITO ELECTRÃ“NICA" else (tt - ic - iv))
    df["SUBTOTAL"] = subtotal
    df["TIPO"] = ["DIAN"] * len(df)
    grp = df["Grupo"].map(up)
    es_rec = (grp == "RECIBIDO").tolist()
    es_emi = (grp == "EMITIDO").tolist()
    fe_texto = df["Fecha EmisiÃ³n"].map(nd)
    llave, nit, prov = [], [], []
    for rec, emi, j, l, k, m, f in zip(es_rec, es_emi,
                                       df["NIT Emisor"], df["NIT Receptor"],
                                       df["Nombre Emisor"], df["Nombre Receptor"], fe_texto):
        if rec:
            llave.append(f"{xl_text(j)}-{f}"); nit.append(j); prov.append(k)
        elif emi:
            llave.append(f"{xl_text(l)}-{f}"); nit.append(l); prov.append(m)
        else:
            llave.append(""); nit.append(""); prov.append("")
    df["LLAVE"] = llave
    df["NIT"] = nit
    df["PROVEEDOR"] = prov
    return df


def base_cruce(rd: pd.DataFrame, rc: pd.DataFrame):
    rows = []
    for _, r in rd.iterrows():
        grupo = up(r.get("Grupo"))
        nit = r.get("NIT Emisor") if grupo == "RECIBIDO" else r.get("NIT Receptor")
        f_origen = nd(r.get("Fecha EmisiÃ³n"))
        k = f"{xl_text(nit)}-{f_origen}"
        rows.append((xl_text(r.get("PROVEEDOR")), k, 0.0, xl_num(r.get("SUBTOTAL")) or 0.0,
                     0, 1, xl_text(r.get("CUFE/CUDE")), f_origen))
    for _, r in rc.iterrows():
        cls = xl_text(r.get("CTAS CONTABLES")).strip().upper()
        if cls not in BASE_CONCEPTOS:
            continue
        k = f"{xl_text(r.get('Tercero'))}-{nd(r.get('Fecha'))}"
        rows.append((xl_text(r.get("PROVEEDOR")), k, xl_num(r.get("Valor")) or 0.0, 0.0,
                     1, 0, xl_text(r.get("DOCUMENTOS CONTABLE")), nd(r.get("Fecha"))))
    if not rows:
        return pd.DataFrame(columns=BASE_COLS), pd.DataFrame(columns=BASE_PAIR)
    b = pd.DataFrame(rows, columns=BASE_COLS)
    b["__kd"] = b["Llave"] + "|" + b["Documento origen"]
    kk = b["Llave"].tolist()
    cv = [round2(x) for x in b["Contabilidad"].tolist()]
    dv = [round2(x) for x in b["DIAN"].tolist()]
    f = b["Registros DIAN"].tolist()
    first_idx = {}
    fi = []
    for i, kd in enumerate(b["__kd"]):
        if kd in first_idx:
            fi.append(0)
        else:
            first_idx[kd] = i; fi.append(1)
    cs = [sum(cv[j] for j in range(len(b)) if b["__kd"].iat[j] == kd) for kd in b["__kd"]]
    ds = [sum(dv[j] for j in range(len(b)) if b["__kd"].iat[j] == kd) for kd in b["__kd"]]
    v = [round2(a + c) for a, c in zip(cs, ds)]
    sd = ["D" if x > 0 else "C" for x in f]
    n = len(b)
    oc = [0] * n
    for i in range(n):
        oc[i] = sum(1 for j in range(i + 1) if fi[j] and kk[j] == kk[i] and sd[j] == sd[i] and v[j] == v[i])
    ot = [sum(1 for j in range(n) if fi[j] and kk[j] == kk[i] and sd[j] != sd[i] and v[j] == v[i]) for i in range(n)]
    mf = [1 if (fi[i] and oc[i] <= ot[i]) else 0 for i in range(n)]
    m = [sum(mf[j] for j in range(n) if kk[j] == kk[i] and sd[j] == "D") for i in range(n)]
    rm = [sum(mf[j] for j in range(n) if kk[j] == kk[i] and sd[j] == sd[i] and (v[j] > v[i] or (v[j] == v[i] and oc[j] <= oc[i]))) for i in range(n)]
    ru = [sum((1 if (fi[j] and not mf[j]) else 0) for j in range(n) if kk[j] == kk[i] and sd[j] == sd[i] and (v[j] > v[i] or (v[j] == v[i] and j + 1 <= i + 1))) for i in range(n)]
    ix = [rm[i] if mf[i] == 1 else m[i] + ru[i] for i in range(n)]
    dup = [1 if ((sum(1 for j in range(n) if fi[j] and kk[j] == kk[i] and sd[j] == "D") > 1) or
                 (sum(1 for j in range(n) if fi[j] and kk[j] == kk[i] and sd[j] == "C") > 1)) else 0 for i in range(n)]
    nk = [f"{kk[i]}#{ix[i]}" if dup[i] == 1 else kk[i] for i in range(n)]
    by_kd = {}
    for kd, val in zip(b["__kd"], nk):
        by_kd.setdefault(kd, val)
    b["Llave"] = [by_kd[kd] for kd in b["__kd"]]
    return b[BASE_COLS].copy(), pd.DataFrame(columns=BASE_PAIR)


def _clave_fecha(llave: str) -> float:
    after = text_after(llave, "-")
    try:
        d = float(text_before(after, "#")) if "#" in after else float(after)
    except ValueError:
        d = 0.0
    try:
        idx = float(text_after(after, "#")) if "#" in after else 0.0
    except ValueError:
        idx = 0.0
    return d + idx / 1000.0


def _doc_base(base_by_key, llave, col_flag):
    out = []
    for r in base_by_key.get(llave, []):
        if (xl_num(r[col_flag]) or 0) > 0 and r["Documento origen"]:
            out.append(r["Documento origen"])
    return out


def _fecha_base(base_by_key, llave, col_flag):
    for r in base_by_key.get(llave, []):
        if (xl_num(r[col_flag]) or 0) > 0:
            return int(xl_num(r["Fecha origen"]) or 0)
    return ""


def _clave_de(row, flag_col, par):
    if (xl_num(row[flag_col]) or 0) == 0 and par != "":
        return par
    return row["llave"]


def conciliar(base: pd.DataFrame, decisiones: pd.DataFrame | None, tolerancia: float = 1000.0):
    decisiones = decisiones if decisiones is not None else pd.DataFrame(
        columns=["Llave", "Proveedor", "DecisiÃ³n manual", "ObservaciÃ³n"])
    keys = list(dict.fromkeys(base["Llave"].tolist())) if len(base) else []
    if keys:
        def sk(k):
            after = text_after(k, "-")
            dpart = text_before(after, "#") if "#" in after else after
            ipart = text_after(after, "#") if "#" in after else "0"
            try: dn = float(dpart)
            except ValueError: dn = 0.0
            try: inn = float(ipart)
            except ValueError: inn = 0.0
            return (text_before(k, "-"), dn, inn)
        keys = sorted(keys, key=sk)
    agg = {}
    if len(base):
        for _, r in base.iterrows():
            k = r["Llave"]
            a = agg.setdefault(k, [0.0, 0.0, 0, 0, r["Proveedor"], []])
            a[0] += xl_num(r["Contabilidad"]) or 0.0
            a[1] += xl_num(r["DIAN"]) or 0.0
            a[2] += xl_num(r["Lineas contables"]) or 0
            a[3] += xl_num(r["Registros DIAN"]) or 0
            if r["Documento origen"]:
                a[5].append((xl_num(r["Registros DIAN"]) or 0, xl_num(r["Lineas contables"]) or 0,
                             r["Documento origen"], xl_num(r["Fecha origen"]) or 0))
    dec_map = {}
    if len(decisiones):
        for _, r in decisiones.iterrows():
            kk = xl_text(r.get("Llave")).strip()
            dd = xl_text(r.get("DecisiÃ³n manual")).strip()
            if kk and dd:
                dec_map[kk] = dd
    prov_map = {}
    if len(base):
        for _, r in base.iterrows():
            prov_map.setdefault(r["Llave"], r["Proveedor"])
    rec = []
    for k in keys:
        a = agg.get(k, [0.0, 0.0, 0, 0, "", []])
        c_val, d_val, e_ln, f_rg = round2(a[0]), round2(a[1]), int(a[2]), int(a[3])
        g = round2(d_val - c_val)
        m_nit = text_before(k, "-")
        n_val = round2(c_val if e_ln > 0 else d_val)
        if n_val != 0 and e_ln > 0 and f_rg == 0: o = 1
        elif n_val != 0 and f_rg > 0 and e_ln == 0: o = 2
        else: o = 0
        rec.append(dict(proveedor=prov_map.get(k, ""), llave=k, C=c_val, D=d_val, E=e_ln, F=f_rg,
                        G=g, M=m_nit, N=n_val, O=o))
    df = pd.DataFrame(rec)
    pairs_c, pairs_d = _emparejar(df, tolerancia)
    cont_to_dian = dict(pairs_c)
    dian_to_cont = dict(pairs_d)
    if len(df):
        df["K"] = [("" if row["O"] == 0 else
                    (cont_to_dian.get(row["llave"], "") if row["O"] == 1
                     else dian_to_cont.get(row["llave"], "")))
                   for _, row in df.iterrows()]
        val_by_key_C = dict(zip(df["llave"], df["C"]))
        val_by_key_D = dict(zip(df["llave"], df["D"]))
        L = []
        for _, row in df.iterrows():
            kk = row["K"]
            if kk == "": L.append(row["G"])
            elif row["E"] > 0: L.append(round2((xl_num(val_by_key_D.get(kk, 0)) or 0.0) - row["C"]))
            else: L.append(round2(row["D"] - (xl_num(val_by_key_C.get(kk, 0)) or 0.0)))
        df["L"] = L
        H = []
        for _, row in df.iterrows():
            if row["E"] > 0 and row["F"] > 0:
                H.append("CRUCE EXACTO" if row["G"] == 0 else "DIF EN PESOS")
            elif row["K"] != "":
                H.append("DIFE POR LLAVE" if row["L"] == 0 else "CRUCE POR TOLERANCIA")
            else:
                H.append("SOLO DIAN - PDTE CONTABILIDAD" if row["F"] > 0 else "SOLO CONTABILIDAD - PDTE DIAN")
        df["H"] = H
        df["I"] = [dec_map.get(k, "") for k in df["llave"]]
        df["J"] = [row["I"] if row["I"] != "" else (row["H"] if row["H"] in ESTADOS_CRUZADOS else "REVISAR")
                   for _, row in df.iterrows()]
        fecha_key = [_clave_fecha(k) for k in df["llave"]]
        P = []
        for i, row in df.iterrows():
            if row["O"] == 0: P.append(0); continue
            cnt = 0
            for j, other in df.iterrows():
                if (other["M"] == row["M"] and other["N"] == row["N"]
                        and other["O"] == row["O"] and fecha_key[j] <= fecha_key[i]):
                    cnt += 1
            P.append(cnt)
        df["P"] = P
        base_by_key = {}
        for _, r in base.iterrows():
            base_by_key.setdefault(r["Llave"], []).append(r)
        Qs, Rs, Ss = [], [], []
        for _, row in df.iterrows():
            par = row["K"]
            kd = _clave_de(row, "F", par)
            kc = _clave_de(row, "E", par)
            jt = " | ".join(dict.fromkeys(_doc_base(base_by_key, kd, "Registros DIAN")))
            jc = " | ".join(dict.fromkeys(_doc_base(base_by_key, kc, "Lineas contables")))
            jt = jt if jt != "" else "Sin registro DIAN"
            jc = jc if jc != "" else "Sin documento contable tomado"
            Qs.append("%s | %s" % (jt, jc))
            Rs.append(_fecha_base(base_by_key, kd, "Registros DIAN"))
            Ss.append(_fecha_base(base_by_key, kc, "Lineas contables"))
        df["Q"], df["R"], df["S"] = Qs, Rs, Ss
    else:
        for c in ["K", "L", "H", "I", "J", "P", "Q", "R", "S"]:
            df[c] = pd.Series(dtype=object)
    out = pd.DataFrame({
        "Proveedor": df.get("proveedor"), "Llave": df.get("llave"),
        "CONTABILIDAD": df.get("C"), "VALOR DIAN": df.get("D"),
        "LÃ­neas contables": df.get("E"), "Registros DIAN": df.get("F"),
        "Diferencia DIAN - contabilidad": df.get("G"),
        "DiagnÃ³stico automÃ¡tico": df.get("H"), "DecisiÃ³n manual": df.get("I"),
        "Estado de gestiÃ³n": df.get("J"), "Llave contraparte Â· otra fecha": df.get("K"),
        "Diferencia conciliada DIAN - contabilidad": df.get("L"),
        "NIT auxiliar": df.get("M"), "Valor auxiliar": df.get("N"),
        "Lado pendiente": df.get("O"), "Orden por fecha": df.get("P"),
        "CUFE/CUDE | DOCUMENTO CONTABLE": df.get("Q"),
        "Fecha de emision DIAN": df.get("R"), "Fecha de contabilizacion": df.get("S"),
    })
    return out[[c for c in CONC_COLS]]


def _emparejar(df: pd.DataFrame, tolerancia: float):
    if df is None or df.empty:
        return [], []
    keys = df["llave"].tolist()
    nit = df["M"].map(xl_text).tolist()
    val = [xl_num(x) or 0.0 for x in df["N"]]
    lado = df["O"].tolist()
    ck = [keys[i] for i in range(len(keys)) if lado[i] == 1]
    dk = [keys[i] for i in range(len(keys)) if lado[i] == 2]
    dn = [nit[i] for i in range(len(keys)) if lado[i] == 2]
    dv = [val[i] for i in range(len(keys)) if lado[i] == 2]
    dd = [_clave_fecha(k) for k in dk]
    k_index = {k: i for i, k in enumerate(keys)}
    acc = []
    used_dk = set()
    def pick(cands, _):
        return sorted(cands, key=lambda t: t[1])[0][0] if cands else ""
    for k in ck:
        if k == "": continue
        i = k_index[k]; n2, v2 = nit[i], val[i]
        cands = [(dkj, dd[j]) for j, dkj in enumerate(dk)
                 if dkj and dkj not in used_dk and dn[j] == n2 and abs(round2(dv[j] - v2)) == 0]
        p = pick(cands, None)
        if p: acc.append((k, p)); used_dk.add(p)
    for k in ck:
        if k == "" or any(a[0] == k for a in acc): continue
        i = k_index[k]; n2, v2 = nit[i], val[i]
        cands = [(dkj, (abs(round2(dv[j] - v2)), dd[j])) for j, dkj in enumerate(dk)
                 if dkj and dkj not in used_dk and dn[j] == n2 and abs(round2(dv[j] - v2)) < tolerancia]
        p = pick(cands, None)
        if p: acc.append((k, p)); used_dk.add(p)
    return [(a, b) for a, b in acc], [(b, a) for a, b in acc]


def dian_por_revisar(rd: pd.DataFrame, base: pd.DataFrame, conc: pd.DataFrame):
    pendientes = set()
    if len(conc):
        msk = ((conc["DiagnÃ³stico automÃ¡tico"] == "SOLO DIAN - PDTE CONTABILIDAD")
               & (conc["Estado de gestiÃ³n"] == "REVISAR"))
        pendientes = set(conc.loc[msk, "Llave"].map(xl_text))
    sel = set()
    if len(base):
        for _, r in base.iterrows():
            if (xl_num(r["Registros DIAN"]) or 0) > 0 and r["Llave"] in pendientes and r["Documento origen"]:
                sel.add(r["Documento origen"])
    out = rd[[c for c in RD_COLS if c in rd.columns]].copy() if len(rd) else pd.DataFrame(columns=RD_COLS)
    if len(out):
        out = out.loc[out["CUFE/CUDE"].map(xl_text).isin(sel)].reset_index(drop=True)
    return out, sorted(sel)


class Calculo:
    def __init__(self, contabilidad, dian, params, decisiones, tolerancia):
        self.params = params; self.tolerancia = tolerancia
        self.cont_raw = contabilidad; self.dian_raw = dian; self.avisos = []
        self.cont, avisos = procesar_contabilidad(contabilidad, params)
        self.avisos += avisos
        self.rd = resultado_dian(dian)
        self.rc = resultado_contabilidad(self.cont, self.rd)
        self.base, _ = base_cruce(self.rd, self.rc)
        self.conc = conciliar(self.base, decisiones, tolerancia)
        self.dian_rev, self.dian_rev_keys = dian_por_revisar(self.rd, self.base, self.conc)
        self.decisiones = decisiones

    def resumen(self):
        if self.conc.empty:
            return {}
        c = self.conc
        total_cont = round2(c["CONTABILIDAD"].map(xl_num).sum())
        total_dian = round2(c["VALOR DIAN"].map(xl_num).sum())
        return {
            "Registros conciliados": len(c),
            "Cruce exacto": int((c["Estado de gestiÃ³n"] == "CRUCE EXACTO").sum()),
            "Cruce por tolerancia": int((c["Estado de gestiÃ³n"] == "CRUCE POR TOLERANCIA").sum()),
            "Diferencia por llave": int((c["Estado de gestiÃ³n"] == "DIFE POR LLAVE").sum()),
            "Solo DIAN (pend. contabilidad)": int((c["DiagnÃ³stico automÃ¡tico"] == "SOLO DIAN - PDTE CONTABILIDAD").sum()),
            "Solo contabilidad (pend. DIAN)": int((c["DiagnÃ³stico automÃ¡tico"] == "SOLO CONTABILIDAD - PDTE DIAN").sum()),
            "Por revisar": int((c["Estado de gestiÃ³n"] == "REVISAR").sum()),
            "Total contabilidad": total_cont,
            "Total DIAN": total_dian,
            "Diferencia total": round2(total_dian - total_cont),
            "Pendiente contabilidad": round2(c.loc[c["Estado de gestiÃ³n"] == "REVISAR", "CONTABILIDAD"].map(xl_num).sum()),
            "Pendiente DIAN": round2(c.loc[c["Estado de gestiÃ³n"] == "REVISAR", "VALOR DIAN"].map(xl_num).sum()),
        }


# â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•
#  LECTURA DE ARCHIVOS
# â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•

DEC_COLS_IO = ["Llave", "Proveedor", "DecisiÃ³n manual", "ObservaciÃ³n"]

BLOQUEADAS = {"CTAS CONTABLES", "TIPO DOCUMENTOS", "DOCUMENTOS", "TIPO", "TIPO CUENTA",
              "DOCUMENTOS CONTABLE", "LLAVE", "SUBTOTAL", "PROVEEDOR", "NIT"}

def norm(s) -> str:
    s = unicodedata.normalize("NFKD", str(s)).encode("ascii", "ignore").decode()
    return re.sub(r"\s+", " ", s).strip().lower()

DIAN_FIRMA = {"CUFE/CUDE", "NIT Emisor", "Grupo"}
CONT_FIRMA = {"Fuente", "Cuenta", "Tercero"}
HOJA_CONT = {"contabilidad"}
HOJA_DIAN = {"repor dian", "reporte dian"}
HOJA_PARAM = {"parametros"}
HOJA_DEC = {"decisiones cruce", "decision de cruce", "decisiones"}


def nombres_hojas(bio) -> list:
    return list(pd.ExcelFile(io.BytesIO(bio)).sheet_names)


def leer_hoja(bio, hoja, header=0) -> pd.DataFrame:
    return pd.read_excel(io.BytesIO(bio), sheet_name=hoja, header=header, dtype=object)


def detectar(df: pd.DataFrame) -> str:
    cols = {norm(c) for c in df.columns}
    dian_alias = ({"cufe/cude", "cufe", "cude"} & cols and
                  ("nit emisor" in cols or "nit del emisor" in cols) and
                  ("grupo" in cols or "tipo de operaciÃ³n" in cols or "tipo de operacion" in cols))
    cont_alias = (("fuente" in cols or "origen" in cols) and
                  ("cuenta" in cols or "cuenta contable" in cols) and
                  ("tercero" in cols or "nit tercero" in cols or
                   "identificaciÃ³n tercero" in cols or "identificacion tercero" in cols))
    if {norm(x) for x in DIAN_FIRMA} <= cols or dian_alias:
        return "dian"
    if {norm(x) for x in CONT_FIRMA} <= cols or cont_alias:
        return "contabilidad"
    return ""


def normalizar(df: pd.DataFrame, tipo: str) -> pd.DataFrame:
    wanted = DIAN_COLS if tipo == "dian" else CONT_COLS
    df = df.copy()
    df.columns = [str(c).strip() for c in df.columns]
    df = df.loc[:, ~df.columns.duplicated()]
    canon = {norm(w): w for w in wanted}
    aliases = {
        "origen": "Fuente", "cuenta contable": "Cuenta", "nit tercero": "Tercero",
        "identificaciÃ³n tercero": "Tercero", "identificacion tercero": "Tercero",
        "cufe": "CUFE/CUDE", "cude": "CUFE/CUDE", "nit del emisor": "NIT Emisor",
        "tipo de operacion": "Grupo", "tipo de operaciÃ³n": "Grupo",
    }
    out = pd.DataFrame(index=df.index)
    for c in wanted:
        out[c] = ""
    for c in df.columns:
        n2 = norm(c)
        if n2 in aliases and aliases[n2] in wanted:
            n2 = norm(aliases[n2])
        if n2 in canon:
            out[canon[n2]] = df[c].values[:len(out)] if len(df) == len(out) else df[c]
        elif tipo == "contabilidad" and n2 not in {norm(b) for b in BLOQUEADAS} and c not in wanted:
            if not str(c).lower().startswith("unnamed"):
                out[c] = df[c]
    return out


def leer_parametros_hoja(bio, hoja) -> Parametros:
    raw = pd.read_excel(io.BytesIO(bio), sheet_name=hoja, header=None, dtype=object)
    hrow = None
    for i in range(min(15, len(raw))):
        vals = [norm(v) for v in raw.iloc[i].tolist()]
        if any(v.startswith("cuentas contables") for v in vals):
            hrow = i; break
    if hrow is None:
        raise ValueError("No encontrÃ© la fila de encabezados de PARAMETROS")
    hdr = [str(v).strip() for v in raw.iloc[hrow].tolist()]
    body = raw.iloc[hrow + 1:].reset_index(drop=True)
    ocu = {}
    for i, h in enumerate(hdr):
        ocu.setdefault(norm(h), []).append(i)
    def c1(key, k=0):
        idxs = ocu.get(key, [])
        return body.iloc[:, idxs[k]] if len(idxs) > k else None
    ctas, con, inc = c1("cuentas contables"), c1("concepto", 0), c1("inclucion")
    if ctas is None or con is None or inc is None:
        raise ValueError("Faltan columnas A:C en PARAMETROS")
    cuentas = pd.DataFrame({"CUENTAS CONTABLES": ctas, "CONCEPTO": con, "INCLUCION": inc})
    cuentas = cuentas[cuentas["CUENTAS CONTABLES"].map(xl_text).str.strip() != ""]
    dcod, dcon = c1("documentos"), c1("concepto", 1)
    if dcod is not None and dcon is not None:
        docs = pd.DataFrame({"DOCUMENTOS": dcod, "CONCEPTO": dcon})
        docs = docs[docs["DOCUMENTOS"].map(xl_text).str.strip() != ""]
    else:
        docs = pd.DataFrame(columns=["DOCUMENTOS", "CONCEPTO"])
    lc = c1("lista ctas contable")
    conceptos = [v for v in (lc.map(xl_text).tolist() if lc is not None else []) if v.strip()]
    ld = c1("lista documentos")
    tipos = [v for v in (ld.map(xl_text).tolist() if ld is not None else []) if v.strip()]
    return Parametros.from_frames(
        cuentas.reset_index(drop=True).astype(str), docs.reset_index(drop=True).astype(str),
        conceptos or None, tipos or None)


def leer_decisiones_hoja(bio, hoja) -> pd.DataFrame:
    d = leer_hoja(bio, hoja)
    d.columns = [str(c).strip() for c in d.columns]
    canon = {norm(c): c for c in d.columns}
    out = pd.DataFrame(index=d.index)
    for nombre in DEC_COLS_IO:
        src = canon.get(norm(nombre))
        out[nombre] = d[src].map(xl_text) if src else ""
    out = out[out["Llave"].str.strip() != ""]
    return out.reset_index(drop=True)


def procesar_archivo(bio, nombre_archivo):
    res, notas = {}, []
    if nombre_archivo.lower().endswith(".csv"):
        df = pd.read_csv(io.BytesIO(bio), dtype=object, keep_default_na=False)
        t = detectar(df)
        if t:
            res[t] = normalizar(df, t)
            notas.append("%s â†’ %s" % (nombre_archivo, t))
        else:
            notas.append("%s: no reconocÃ­ las columnas" % nombre_archivo)
        return res, notas
    hojas = nombres_hojas(bio)
    nmap = {norm(h): h for h in hojas}
    hc = next((nmap[k] for k in HOJA_CONT if k in nmap), None)
    hd = next((nmap[k] for k in HOJA_DIAN if k in nmap), None)
    formato = bool(hc and hd)
    if formato:
        with st.spinner("Leyendo CONTABILIDAD de %sâ€¦" % nombre_archivo):
            res["contabilidad"] = normalizar(leer_hoja(bio, hc), "contabilidad")
        with st.spinner("Leyendo REPORTE DIANâ€¦"):
            res["dian"] = normalizar(leer_hoja(bio, hd), "dian")
        hp = next((nmap[k] for k in HOJA_PARAM if k in nmap), None)
        if hp:
            try:
                res["parametros"] = leer_parametros_hoja(bio, hp)
                notas.append("ParÃ¡metros leÃ­dos de %s" % hp)
            except Exception as ex:
                notas.append("No pude leer %s: %s" % (hp, ex))
        hdec = next((nmap[k] for k in HOJA_DEC if k in nmap), None)
        if hdec:
            try:
                res["decisiones"] = leer_decisiones_hoja(bio, hdec)
                notas.append("Decisiones leÃ­das de %s (%d)" % (hdec, len(res["decisiones"])))
            except Exception as ex:
                notas.append("No pude leer %s: %s" % (hdec, ex))
        notas.append("%s: formato completo" % nombre_archivo)
        return res, notas
    for h in hojas[:12]:
        for header in range(0, 8):
            try:
                df = leer_hoja(bio, h, header=header)
            except Exception:
                continue
            t = detectar(df)
            if t and t not in res:
                res[t] = normalizar(df, t)
                notas.append("%s [%s, encabezado fila %d] â†’ %s" % (nombre_archivo, h, header + 1, t))
                break
    if not res:
        notas.append("%s: no reconocÃ­ ninguna hoja" % nombre_archivo)
    return res, notas


# â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•
#  EXPORTADOR EXCEL
# â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•

AZUL = "1F3864"; AZUL_MEDIO = "2E5C8A"; GRIS = "D9D9D9"
CREMA = "FFF2CC"; VERDE = "C6EFCE"; ROJO = "FFC7CE"; AMBAR = "FFEB9C"

F_TITLE = Font(bold=True, size=14, color="FFFFFF")
F_NOTE  = Font(italic=True, size=9, color="404040")
F_HDR   = Font(bold=True, size=10, color="FFFFFF")
F_BODY  = Font(size=10)

FILL_TITLE = PatternFill("solid", fgColor=AZUL)
FILL_HDR   = PatternFill("solid", fgColor=AZUL_MEDIO)
FILL_VERDE = PatternFill("solid", fgColor=VERDE)
FILL_ROJO  = PatternFill("solid", fgColor=ROJO)
FILL_AMBAR = PatternFill("solid", fgColor=AMBAR)
FILL_CREMA = PatternFill("solid", fgColor=CREMA)

THIN = Side(style="thin", color="BFBFBF")
XL_BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)

TXT = "@"; MONEY = "#,##0.00"; MONEY0 = "#,##0"; DATE_FMT = "dd/mm/yyyy"

TEXT_COLS_XL = set("""Fuente Documento Cuenta Tercero Auxiliar Cliente / Proveedor NIT Emisor
NIT Receptor NIT NIT auxiliar Llave Folio Prefijo CUFE/CUDE Divisa Forma de Pago Medio de Pago
Tipo Doc Doc/Factura Referencia Banco Plaza Zona Item Vendedor Adicional_1 Adicional_2 NCF
Segmento NIIF Propiedad 1 Propiedad 2 Reservada C. OcupaciÃ³n CIIU U. G. E. Unidad 1 Unidad 2
Unidad 3 CTAS CONTABLES DOCUMENTOS TIPO DOCUMENTOS TIPO CUENTA TIPO DOCUMENTOS CONTABLE
DOCUMENTOS CONTABLE TIPO Estado Grupo Subtotal Lineas contables Registros DIAN Lado pendiente
Orden por fecha Fecha de emision DIAN Fecha de contabilizacion Documento origen""".split())

MONEY_COLS_XL = set(["Valor", "Valor Moneda", "SUBTOTAL", "IVA", "RETE FTE", "RETE ICA", "RETE IVA",
                     "ICA", "IC", "INC", "Timbre", "INC Bolsas", "IN Carbono", "IN Combustibles",
                     "IC Datos", "ICL", "INPP", "IBUA", "ICUI", "Rete IVA", "Rete Renta", "Rete ICA",
                     "Total", "CONTABILIDAD", "VALOR DIAN", "Diferencia DIAN - contabilidad",
                     "Diferencia conciliada DIAN - contabilidad", "Contabilidad", "DIAN", "Valor auxiliar"])

DATE_COLS_XL = {"Fecha", "Vencimiento", "Fecha EmisiÃ³n", "Fecha de emision DIAN",
                "Fecha de contabilizacion", "Fecha origen"}


def _is_date_serial(col, v):
    if col not in DATE_COLS_XL: return False
    try: f = float(v)
    except (TypeError, ValueError): return False
    return 20000 < f < 80000


def _fmt_for(col):
    if col in DATE_COLS_XL: return DATE_FMT
    if col in MONEY_COLS_XL: return MONEY
    if col in TEXT_COLS_XL: return TXT
    return None


def _write_block(ws, df, cols, start_row, header_fill=None):
    if header_fill is None: header_fill = FILL_HDR
    for j, c in enumerate(cols, start=1):
        cell = ws.cell(row=start_row, column=j, value=c)
        cell.font = F_HDR; cell.fill = header_fill
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = XL_BORDER
    fmt_map = {c: _fmt_for(c) for c in cols}
    for i, (_, row) in enumerate(df.iterrows(), start=start_row + 1):
        for j, c in enumerate(cols, start=1):
            v = row[c] if c in df.columns else ""
            if isinstance(v, float) and pd.isna(v): v = ""
            if isinstance(v, (int, float)) and not isinstance(v, bool): out = v
            elif _is_date_serial(c, v): out = serial_to_date(float(v))
            elif isinstance(v, (dt.datetime, dt.date, pd.Timestamp)): out = v
            else: out = "" if v is None else (v if isinstance(v, (int, float)) else str(v))
            cell = ws.cell(row=i, column=j, value=out)
            cell.font = F_BODY; cell.border = XL_BORDER
            f = fmt_map.get(c)
            if f: cell.number_format = f
            elif isinstance(out, (int, float)) and not isinstance(out, bool): cell.number_format = MONEY
    return start_row + len(df)


def _autosize(ws, cols, df, maxw=42, minw=9):
    for j, c in enumerate(cols, start=1):
        w = max(minw, min(maxw, len(str(c)) + 3))
        if len(df):
            lzs = []
            for v in df[c].head(300).tolist():
                if v is None: lzs.append(0)
                else:
                    try:
                        if pd.isna(v): lzs.append(0); continue
                    except (TypeError, ValueError): pass
                    lzs.append(len(str(v)))
            if lzs:
                lzs.sort()
                q = lzs[min(len(lzs) - 1, int(len(lzs) * 0.92))]
                w = max(w, min(maxw, q + 3))
        ws.column_dimensions[get_column_letter(j)].width = w


def build_reporte(calc: "Calculo", decisiones: pd.DataFrame, tolerancia: float) -> bytes:
    wb = Workbook(); wb.remove(wb.active)
    ws = wb.create_sheet("REPORTE DIAN")
    _write_block(ws, calc.dian_raw, DIAN_COLS, 1); _autosize(ws, DIAN_COLS, calc.dian_raw)
    ws.freeze_panes = "A2"
    if len(calc.dian_raw):
        ws.auto_filter.ref = "A1:%s%d" % (get_column_letter(len(DIAN_COLS)), len(calc.dian_raw) + 1)
    ws = wb.create_sheet("RESULTADO DIAN")
    _write_block(ws, calc.rd, RD_COLS, 1); _autosize(ws, RD_COLS, calc.rd)
    ws.freeze_panes = "A2"
    if len(calc.rd):
        ws.auto_filter.ref = "A1:%s%d" % (get_column_letter(len(RD_COLS)), len(calc.rd) + 1)
    ws = wb.create_sheet("CONTABILIDAD")
    cont_hdrs = CONT_COLS + ["CTAS CONTABLES", "TIPO DOCUMENTOS", "DOCUMENTOS", "TIPO", "TIPO CUENTA"]
    cont_out = calc.cont[CONT_COLS + ["CTAS CONTABLES", "DOCUMENTOS", "DOCUMENTOS CONTABLE",
                                      "TIPO", "TIPO CUENTA"]].copy()
    cont_out.columns = cont_hdrs
    _write_block(ws, cont_out, cont_hdrs, 1); _autosize(ws, cont_hdrs, cont_out)
    ws.freeze_panes = "C2"
    if len(cont_out):
        ws.auto_filter.ref = "A1:%s%d" % (get_column_letter(len(cont_hdrs)), len(cont_out) + 1)
    ws = wb.create_sheet("RESULTADO CONTABILIDAD")
    _write_block(ws, calc.rc, RC_COLS, 1); _autosize(ws, RC_COLS, calc.rc)
    ws.freeze_panes = "C2"
    if len(calc.rc):
        ws.auto_filter.ref = "A1:%s%d" % (get_column_letter(len(RC_COLS)), len(calc.rc) + 1)
    ws = wb.create_sheet("ConciliaciÃ³n automÃ¡tica")
    ncols = len(CONC_COLS)
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=max(10, ncols))
    c = ws.cell(row=1, column=1, value="CONCILIACIÃ“N AUTOMÃTICA Â· CONTABILIDAD Y DIAN")
    c.font = F_TITLE; c.fill = FILL_TITLE
    c.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[1].height = 26
    notas = [
        "Se recalcula al cambiar los resultados de origen. No requiere actualizar una tabla dinÃ¡mica.",
        "Cobertura automatica: todos los registros de ambos resultados. Base contable: COSTO, GASTO e INVENTARIO.",
        "Decisiones manuales: registra o agrega la llave en Â«Decisiones cruceÂ».",
        "Cruce alterno por NIT, uno a uno: primero valor exacto; luego diferencia menor a U2.",
    ]
    for k, txt in enumerate(notas, start=2):
        ws.cell(row=k, column=1, value=txt).font = F_NOTE
    ws.cell(row=1, column=21, value="Tolerancia cruce alterno (menor a)").font = F_HDR
    tv = ws.cell(row=2, column=21, value=float(tolerancia))
    tv.number_format = MONEY0; tv.fill = FILL_CREMA; tv.border = XL_BORDER
    conc_out = calc.conc.copy()
    if decisiones is not None and len(decisiones):
        obs = dict(zip(decisiones["Llave"].astype(str), decisiones["ObservaciÃ³n"].astype(str)))
        conc_out["ObservaciÃ³n"] = [obs.get(str(k), "") for k in conc_out["Llave"]]
    else:
        conc_out["ObservaciÃ³n"] = ""
    conc_cols = list(CONC_COLS)
    pos = conc_cols.index("DecisiÃ³n manual") + 1
    conc_cols.insert(pos, "ObservaciÃ³n")
    conc_out = conc_out[conc_cols]
    last = _write_block(ws, conc_out, conc_cols, 7)
    _autosize(ws, conc_cols, conc_out); ws.freeze_panes = "C8"
    if len(calc.conc):
        ws.auto_filter.ref = "A7:%s%d" % (get_column_letter(len(conc_cols)), last)
    if "Estado de gestiÃ³n" in conc_cols and len(conc_out):
        jcol = conc_cols.index("Estado de gestiÃ³n") + 1
        for i, v in enumerate(conc_out["Estado de gestiÃ³n"].tolist(), start=8):
            cell = ws.cell(row=i, column=jcol)
            s = str(v)
            if s in ESTADOS_CRUZADOS: cell.fill = FILL_VERDE
            elif s == "REVISAR": cell.fill = FILL_AMBAR
            elif s: cell.fill = FILL_ROJO
    ws = wb.create_sheet("DIAN por revisar")
    _write_block(ws, calc.dian_rev, RD_COLS, 1); _autosize(ws, RD_COLS, calc.dian_rev)
    ws.freeze_panes = "A2"
    if len(calc.dian_rev):
        ws.auto_filter.ref = "A1:%s%d" % (get_column_letter(len(RD_COLS)), len(calc.dian_rev) + 1)
    ws = wb.create_sheet("Decisiones cruce")
    dec_cols = ["Llave", "Proveedor", "DecisiÃ³n manual", "ObservaciÃ³n"]
    dec = decisiones.reindex(columns=dec_cols).fillna("") if len(decisiones) else pd.DataFrame(columns=dec_cols)
    _write_block(ws, dec, dec_cols, 1); _autosize(ws, dec_cols, dec); ws.freeze_panes = "A2"
    dv = DataValidation(type="list", formula1='"%s"' % ",".join(DECISIONES_POSIBLES),
                        allow_blank=True, showDropDown=False)
    ws.add_data_validation(dv); dv.add("C2:C%d" % max(500, len(dec) + 200))
    if len(dec):
        ws.auto_filter.ref = "A1:D%d" % (len(dec) + 1)
    ws = wb.create_sheet("PARAMETROS")
    cuentas_p = calc.params.cuentas.reindex(columns=["CUENTAS CONTABLES", "CONCEPTO", "INCLUCION"]).fillna("")
    docs_p = calc.params.documentos.reindex(columns=["DOCUMENTOS", "CONCEPTO"]).fillna("")
    _write_block(ws, cuentas_p, ["CUENTAS CONTABLES", "CONCEPTO", "INCLUCION"], 2)
    cc = ws.cell(row=2, column=5, value="LISTA CTAS CONTABLE")
    cc.font = F_HDR; cc.fill = FILL_HDR; cc.alignment = Alignment(horizontal="center"); cc.border = XL_BORDER
    for i, v in enumerate(calc.params.conceptos, start=3):
        ws.cell(row=i, column=5, value=v).font = F_BODY
        ws.cell(row=i, column=6, value="SI" if i == 3 else "NO").font = F_BODY
    for col_idx, lbl in [(8, "DOCUMENTOS"), (9, "CONCEPTO")]:
        cc = ws.cell(row=2, column=col_idx, value=lbl)
        cc.font = F_HDR; cc.fill = FILL_HDR; cc.alignment = Alignment(horizontal="center"); cc.border = XL_BORDER
    for i, (_, r) in enumerate(docs_p.iterrows(), start=3):
        ws.cell(row=i, column=8, value=str(r["DOCUMENTOS"])).font = F_BODY
        ws.cell(row=i, column=9, value=str(r["CONCEPTO"])).font = F_BODY
    cc = ws.cell(row=2, column=11, value="LISTA DOCUMENTOS")
    cc.font = F_HDR; cc.fill = FILL_HDR; cc.alignment = Alignment(horizontal="center"); cc.border = XL_BORDER
    for i, v in enumerate(calc.params.tipos_doc, start=3):
        ws.cell(row=i, column=11, value=v).font = F_BODY
    for col, w in zip("ABCDEFGHIJK", (18, 20, 12, 3, 20, 8, 3, 14, 14, 3, 18)):
        ws.column_dimensions[col].width = w
    ws.freeze_panes = "A3"
    ws = wb.create_sheet("Base dinÃ¡mica cruce")
    _write_block(ws, calc.base, BASE_COLS, 1); _autosize(ws, BASE_COLS, calc.base)
    ws.freeze_panes = "A2"; ws.sheet_state = "hidden"
    bio2 = io.BytesIO(); wb.save(bio2); return bio2.getvalue()


# â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•
#  DATOS PERSISTENTES
# â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•

BASE = Path(__file__).resolve().parent
DATA = BASE / 'data'
DEC_COLS = ['Llave', 'Proveedor', 'DecisiÃ³n manual', 'ObservaciÃ³n']


def load_params():
    try:
        d = json.loads((DATA / 'parametros.json').read_text(encoding='utf-8'))
        return Parametros.from_frames(pd.DataFrame(d['cuentas']), pd.DataFrame(d['documentos']),
                                      d.get('conceptos'), d.get('tipos_doc'))
    except Exception:
        return Parametros.from_frames(
            pd.DataFrame(columns=['CUENTAS CONTABLES', 'CONCEPTO', 'INCLUCION']),
            pd.DataFrame(columns=['DOCUMENTOS', 'CONCEPTO']))


def load_decisions():
    try:
        return pd.read_csv(DATA / 'decisiones.csv', dtype=str,
                           keep_default_na=False).reindex(columns=DEC_COLS).fillna('')
    except Exception:
        return pd.DataFrame(columns=DEC_COLS)


def save_decisions(d):
    DATA.mkdir(exist_ok=True)
    d.reindex(columns=DEC_COLS).fillna('').to_csv(DATA / 'decisiones.csv', index=False)


def save_params(p):
    DATA.mkdir(exist_ok=True)
    (DATA / 'parametros.json').write_text(
        json.dumps({'cuentas': p.cuentas.astype(str).to_dict('records'),
                    'documentos': p.documentos.astype(str).to_dict('records'),
                    'conceptos': p.conceptos, 'tipos_doc': p.tipos_doc}, ensure_ascii=False),
        encoding='utf-8')


def money(v):
    try:
        return f'{float(v):,.2f}'
    except Exception:
        return str(v or '')


# â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•
#  INTERFAZ GRÃFICA
# â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•

class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title('HEICONTA â€” ConciliaciÃ³n DIAN')
        self.geometry('1450x850'); self.minsize(1000, 650)
        self.configure(bg=_BG2)
        self.cont = None; self.dian = None; self.calc = None
        self.cont_path = None; self.dian_path = None
        self.params = load_params(); self.decisions = load_decisions(); self.tol = 1000.0
        self.protocol("WM_DELETE_WINDOW", self.destroy)
        self._style(); self._build()

    def _style(self):
        s = ttk.Style(self); s.theme_use('clam')
        s.configure('TButton', padding=(10, 6), font=(_FONT, 10), background=_BG2,
                    foreground=_TEXT, bordercolor=_BORDER, relief='flat')
        s.map('TButton', background=[('active', _BORDER), ('pressed', _BORDER)])
        s.configure('Primary.TButton', background=_DORADO, foreground=_TEXT,
                    padding=(12, 7), font=(_FONT, 10, 'bold'), bordercolor=_DORADO, relief='flat')
        s.map('Primary.TButton', background=[('active', '#B08030'), ('pressed', '#8B6820')])
        s.configure('TNotebook', background=_BG2, bordercolor=_BORDER, tabmargins=[2, 2, 2, 0])
        s.configure('TNotebook.Tab', padding=(14, 7), font=(_FONT, 10),
                    background=_BG2, foreground=_TDIM)
        s.map('TNotebook.Tab', background=[('selected', _BG)], foreground=[('selected', _PRIMO)],
              font=[('selected', (_FONT, 10, 'bold'))])
        s.configure('Treeview', rowheight=24, font=(_FONT, 9),
                    background=_BG, foreground=_TEXT, fieldbackground=_BG)
        s.configure('Treeview.Heading', font=(_FONT, 9, 'bold'),
                    background=_PRIMO, foreground='white', relief='flat')
        s.map('Treeview', background=[('selected', _ACCENT)], foreground=[('selected', _BG)])

    def _build(self):
        # â”€â”€ Header HEICONTA â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€
        top_bar = tk.Frame(self, bg=_BG, height=110)
        top_bar.pack(fill='x'); top_bar.pack_propagate(False)
        logo_frame = tk.Frame(top_bar, bg=_BG); logo_frame.pack(side='left', padx=20, pady=10)
        c = tk.Canvas(logo_frame, width=40, height=40, bg=_BG, highlightthickness=0); c.pack(side='left')
        c.create_line(20, 18, 10, 30, fill=_ACCENT, width=2)
        c.create_line(20, 18, 30, 30, fill=_ACCENT, width=2)
        c.create_line(10, 30, 30, 30, fill=_ACCENT, width=2)
        c.create_oval(6, 26, 14, 34, fill=_ACCENT, outline='')
        c.create_oval(26, 26, 34, 34, fill=_ACCENT, outline='')
        c.create_polygon(20, 6, 23, 14, 31, 18, 23, 22, 20, 30, 17, 22, 9, 18, 17, 14,
                         fill=_DORADO, outline='')
        nf = tk.Frame(logo_frame, bg=_BG); nf.pack(side='left', padx=(8, 0))
        tk.Label(nf, text='HEICONTA', font=(_FONT, 13, 'bold'), bg=_BG, fg=_TEXT).pack(anchor='w')
        tk.Label(nf, text='SUITE DE AUTOMATIZACIÃ“N', font=(_FONT, 7, 'bold'),
                 bg=_BG, fg=_ACCENT).pack(anchor='w')
        tk.Frame(top_bar, bg=_ACCENT, width=2).pack(side='left', fill='y', padx=(14, 0), pady=10)
        tf = tk.Frame(top_bar, bg=_BG); tf.pack(side='left', padx=18, pady=10)
        tk.Label(tf, text='CONCILIACIÃ“N CONTABILIDAD Â· DIAN',
                 font=(_FONT, 13, 'bold'), bg=_BG, fg=_TEXT).pack(anchor='w')
        tk.Label(tf, text='Cruce automÃ¡tico de movimientos contables contra facturas electrÃ³nicas DIAN',
                 font=(_FONT, 9), bg=_BG, fg=_TDIM).pack(anchor='w')
        tk.Frame(self, bg=_ACCENT, height=3).pack(fill='x')
        banner = tk.Frame(self, bg=_ACCENT, pady=10); banner.pack(fill='x')
        tk.Label(banner, text='Contabilidad (Excel)  Â·  Movimiento DIAN  Â·  ConciliaciÃ³n automÃ¡tica  Â·  Decisiones de cruce',
                 font=(_FONT, 9), bg=_ACCENT, fg=_BG).pack()
        tk.Frame(self, bg=_BORDER, height=1).pack(fill='x')
        # â”€â”€ Toolbar â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€
        bar = ttk.Frame(self, padding=(12, 8, 12, 8)); bar.pack(fill='x')
        ttk.Button(bar, text='Cargar ambos archivos', style='Primary.TButton',
                   command=self.load_both).pack(side='left', padx=(0, 8))
        ttk.Button(bar, text='Cargar formato completo',
                   command=self.load_full).pack(side='left', padx=6)
        ttk.Label(bar, text='Tolerancia:').pack(side='left', padx=(25, 4))
        self.tolvar = tk.DoubleVar(value=1000)
        ttk.Spinbox(bar, from_=0, to=1e9, increment=50, width=12,
                    textvariable=self.tolvar).pack(side='left')
        ttk.Button(bar, text='Calcular', style='Primary.TButton',
                   command=self.calculate).pack(side='left', padx=12)
        ttk.Button(bar, text='Descargar reporte Excel',
                   command=self.download_report).pack(side='left')
        # â”€â”€ Indicadores de archivo â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€
        files = ttk.Frame(self, padding=(12, 0, 12, 6)); files.pack(fill='x')
        self.cont_file = tk.StringVar(value='âœ— Contabilidad: archivo pendiente')
        self.dian_file = tk.StringVar(value='âœ— DIAN: archivo pendiente')
        ttk.Label(files, textvariable=self.cont_file,
                  foreground='#c0392b').pack(side='left', padx=(0, 28))
        ttk.Label(files, textvariable=self.dian_file,
                  foreground='#c0392b').pack(side='left')
        self.status = tk.StringVar(value='Carga los dos movimientos para comenzar.')
        ttk.Label(self, textvariable=self.status, relief='groove',
                  anchor='w', padding=7).pack(fill='x', padx=12, pady=(0, 8))
        # â”€â”€ Notebook â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€
        self.nb = ttk.Notebook(self)
        self.nb.pack(fill='both', expand=True, padx=12, pady=(0, 12))
        self.pages = {}
        for name in ['Resumen', 'Contabilidad', 'Resultado contabilidad', 'DIAN',
                     'Resultado DIAN', 'ConciliaciÃ³n automÃ¡tica',
                     'Decisiones de cruce', 'ParÃ¡metros', 'DIAN por revisar']:
            f = ttk.Frame(self.nb); self.nb.add(f, text=name); self.pages[name] = f
        self._summary(); self._message_all('Carga archivos y pulsa Calcular.')

    def _message_all(self, msg):
        for f in self.pages.values():
            for w in f.winfo_children(): w.destroy()
            ttk.Label(f, text=msg, padding=20).pack(anchor='nw')

    def _choose(self, title):
        return filedialog.askopenfilename(
            title=title, filetypes=[('Excel', '*.xlsx *.xls'), ('CSV', '*.csv'), ('Todos', '*.*')])

    def _read(self, path):
        res, notes = procesar_archivo(Path(path).read_bytes(), Path(path).name)
        return res, notes

    def load_both(self):
        paths = filedialog.askopenfilenames(
            title='Selecciona los dos archivos: contabilidad y DIAN',
            filetypes=[('Excel', '*.xlsx *.xls'), ('CSV', '*.csv'), ('Todos', '*.*')])
        if not paths: return
        if len(paths) != 2:
            messagebox.showwarning('Selecciona dos archivos',
                                   'Selecciona exactamente dos archivos: uno contable y uno DIAN.'); return
        found = []; errors = []
        for p in paths:
            try:
                res, notes = self._read(p)
                for key in ('contabilidad', 'dian'):
                    if key in res:
                        setattr(self, key, res[key])
                        if key == 'contabilidad':
                            self.cont_path = p
                            self.cont_file.set(f'âœ“ Contabilidad: {Path(p).name} ({len(res[key]):,} filas)')
                        else:
                            self.dian_path = p
                            self.dian_file.set(f'âœ“ DIAN: {Path(p).name} ({len(res[key]):,} filas)')
                        found.append(key)
            except Exception as ex:
                errors.append(f'{Path(p).name}: {ex}')
        missing = [k for k in ('contabilidad', 'dian') if k not in found]
        if missing or errors:
            self.status.set('No se pudieron identificar los dos archivos.')
            msg = '\n'.join(errors) if errors else 'No se reconociÃ³: ' + ', '.join(missing)
            messagebox.showerror('Revisa los archivos',
                                 msg + '\n\nLa aplicaciÃ³n necesita un movimiento contable y uno DIAN.')
        else:
            self.status.set('âœ“ Los dos archivos fueron cargados. Pulsa Calcular.')

    def _load_one(self, key, title):
        p = self._choose(title)
        if not p: return
        try:
            res, notes = self._read(p)
            if key not in res:
                detalle = '\n'.join(notes) if notes else 'No se reconocieron las columnas.'
                raise ValueError('No reconocÃ­ este archivo como movimiento %s.\n\n%s' % (key, detalle))
            setattr(self, key, res[key])
            if key == 'contabilidad': self.cont_path = p
            else: self.dian_path = p
            label = f'âœ“ {"Contabilidad" if key == "contabilidad" else "DIAN"}: {Path(p).name} ({len(res[key]):,} filas)'
            (self.cont_file if key == 'contabilidad' else self.dian_file).set(label)
            self.status.set(label)
        except Exception as ex:
            label = f'âœ— {"Contabilidad" if key == "contabilidad" else "DIAN"}: no cargado'
            (self.cont_file if key == 'contabilidad' else self.dian_file).set(label)
            self.status.set(f'No se cargÃ³. Revisa el mensaje.')
            messagebox.showerror('No se pudo cargar', str(ex))

    def load_full(self):
        p = self._choose('Selecciona el formato completo')
        if not p: return
        try:
            res, notes = self._read(p)
            self.cont = res.get('contabilidad', self.cont)
            self.dian = res.get('dian', self.dian)
            if self.cont is not None: self.cont_path = p
            if self.dian is not None: self.dian_path = p
            if self.cont is not None:
                self.cont_file.set(f'âœ“ Contabilidad: {Path(p).name} ({len(self.cont):,} filas)')
            if self.dian is not None:
                self.dian_file.set(f'âœ“ DIAN: {Path(p).name} ({len(self.dian):,} filas)')
            if 'parametros' in res: self.params = res['parametros']; save_params(self.params)
            if 'decisiones' in res: self.decisions = res['decisiones']; save_decisions(self.decisions)
            self.status.set(f'Formato completo cargado: '
                            f'{len(self.cont) if self.cont is not None else 0:,} contables y '
                            f'{len(self.dian) if self.dian is not None else 0:,} DIAN.')
        except Exception as ex:
            messagebox.showerror('No se pudo cargar', str(ex))

    def calculate(self):
        try:
            if self.cont_path:
                rr, _ = self._read(self.cont_path)
                if 'contabilidad' in rr: self.cont = rr['contabilidad']
            if self.dian_path:
                rr, _ = self._read(self.dian_path)
                if 'dian' in rr: self.dian = rr['dian']
        except Exception as ex:
            messagebox.showerror('No se pudieron releer los archivos', str(ex)); return
        if self.cont is None or self.dian is None:
            faltan = []
            if self.cont is None: faltan.append('movimiento contable')
            if self.dian is None: faltan.append('movimiento DIAN')
            messagebox.showwarning('Faltan archivos', 'TodavÃ­a falta cargar: ' + ', '.join(faltan) + '.'); return
        try:
            self.tol = float(self.tolvar.get())
            self.calc = Calculo(self.cont, self.dian, self.params, self.decisions, self.tol)
            self.status.set(f'Calculado: {len(self.calc.conc):,} llaves Â· {len(self.calc.dian_rev):,} DIAN por revisar.')
            self.render_all()
        except Exception as ex:
            messagebox.showerror('Error al calcular', str(ex)); traceback.print_exc()

    def _summary(self):
        f = self.pages['Resumen']
        ttk.Label(f, text='Resumen de conciliaciÃ³n',
                  font=(_FONT, 16, 'bold'), foreground=_PRIMO).pack(anchor='w', padx=12, pady=12)
        self.summary_text = tk.StringVar(value='Carga los movimientos y pulsa Calcular.')
        ttk.Label(f, textvariable=self.summary_text, font=(_FONT, 13),
                  justify='left').pack(anchor='w', padx=12)

    def _table(self, parent, df, height=22):
        for w in parent.winfo_children(): w.destroy()
        if df is None or not len(df):
            ttk.Label(parent, text='Sin datos para mostrar.', padding=12).pack(anchor='nw')
            return None
        frame = ttk.Frame(parent); frame.pack(fill='both', expand=True, padx=8, pady=8)
        cols = [str(c) for c in df.columns]
        tree = ttk.Treeview(frame, columns=cols, show='headings', height=height)
        ys = ttk.Scrollbar(frame, orient='vertical', command=tree.yview)
        xs = ttk.Scrollbar(frame, orient='horizontal', command=tree.xview)
        tree.configure(yscrollcommand=ys.set, xscrollcommand=xs.set)
        for c in cols:
            tree.heading(c, text=c)
            tree.column(c, width=max(95, min(240, len(c) * 9 + 30)), anchor='w')
        for row in df.itertuples(index=False, name=None):
            tree.insert('', 'end', values=[str('' if is_blank(v) else v)[:300] for v in row])
        tree.grid(row=0, column=0, sticky='nsew')
        ys.grid(row=0, column=1, sticky='ns')
        xs.grid(row=1, column=0, sticky='ew')
        frame.rowconfigure(0, weight=1); frame.columnconfigure(0, weight=1)
        return tree

    def _editable_table(self, parent, df, height=12, editable_cols=None):
        editable_cols = set(editable_cols or df.columns)
        tree = self._table(parent, df, height)
        if tree is None: return None
        cols = list(df.columns)
        def edit(event):
            row = tree.identify_row(event.y); col = tree.identify_column(event.x)
            if not row or not col: return
            idx = int(col[1:]) - 1
            if idx < 0 or idx >= len(cols) or cols[idx] not in editable_cols: return
            x, y, w, h = tree.bbox(row, col)
            old = str(tree.item(row, 'values')[idx])
            entry = tk.Entry(tree); entry.insert(0, old); entry.select_range(0, 'end')
            entry.place(x=x, y=y, width=max(w, 140), height=h); entry.focus_set()
            def finish(_event=None):
                vals = list(tree.item(row, 'values')); vals[idx] = entry.get()
                tree.item(row, values=vals); entry.destroy()
            entry.bind('<Return>', finish)
            entry.bind('<Escape>', lambda _e: entry.destroy())
            entry.bind('<FocusOut>', finish)
        tree.bind('<Double-1>', edit)
        return tree

    def render_all(self):
        c = self.calc; r = c.resumen()
        txt = (f"Total contabilidad: {money(r.get('Total contabilidad'))}\n"
               f"Total DIAN: {money(r.get('Total DIAN'))}\n"
               f"Diferencia: {money(r.get('Diferencia total'))}\n\n"
               f"Llaves conciliadas: {r.get('Registros conciliados', 0):,}\n"
               f"Por revisar: {r.get('Por revisar', 0):,}\n"
               f"Solo DIAN: {r.get('Solo DIAN (pend. contabilidad)', 0):,}\n"
               f"Solo contabilidad: {r.get('Solo contabilidad (pend. DIAN)', 0):,}\n"
               f"DIAN por revisar: {len(c.dian_rev):,}")
        self.summary_text.set(txt)
        self._table(self.pages['Contabilidad'], self.cont)
        self._table(self.pages['Resultado contabilidad'], c.rc)
        self._table(self.pages['DIAN'], c.dian_raw[DIAN_COLS])
        self._table(self.pages['Resultado DIAN'], c.rd)
        self._table(self.pages['ConciliaciÃ³n automÃ¡tica'], self._conc_view())
        self._decisions_page(); self._params_page()
        self._table(self.pages['DIAN por revisar'], c.dian_rev)

    def _conc_view(self):
        out = self.calc.conc.copy()
        obs = dict(zip(self.decisions['Llave'].astype(str), self.decisions['ObservaciÃ³n'].astype(str))) if len(self.decisions) else {}
        out['ObservaciÃ³n'] = [obs.get(str(k), '') for k in out['Llave']]
        cols = list(out.columns)
        if 'DecisiÃ³n manual' in cols:
            cols.remove('ObservaciÃ³n'); pos = cols.index('DecisiÃ³n manual') + 1
            cols.insert(pos, 'ObservaciÃ³n')
        return out[cols]

    def _decisions_page(self):
        f = self.pages['Decisiones de cruce']
        for w in f.winfo_children(): w.destroy()
        ttk.Label(f, text='Escribe directamente en las columnas Â«DecisiÃ³n manualÂ» y Â«ObservaciÃ³nÂ»',
                  font=(_FONT, 12, 'bold'), foreground=_PRIMO).pack(anchor='w', padx=8, pady=8)
        allc = self._conc_view()
        view = allc[['Llave', 'Proveedor', 'DiagnÃ³stico automÃ¡tico',
                     'DecisiÃ³n manual', 'ObservaciÃ³n', 'Estado de gestiÃ³n']].copy()
        tree = self._editable_table(f, view, 14, editable_cols=['DecisiÃ³n manual', 'ObservaciÃ³n'])
        ttk.Label(f, text='Doble clic sobre una celda para editarla. Ejemplos: CRUCE EXACTO, DIF EN PESOS, REVISAR.',
                  foreground=_TDIM).pack(anchor='w', padx=8, pady=(0, 6))
        def save():
            records = []
            for iid in tree.get_children():
                vals = tree.item(iid, 'values')
                rec = dict(zip(view.columns, vals))
                if str(rec['DecisiÃ³n manual']).strip() or str(rec['ObservaciÃ³n']).strip():
                    records.append({'Llave': str(rec['Llave']), 'Proveedor': str(rec['Proveedor']),
                                    'DecisiÃ³n manual': str(rec['DecisiÃ³n manual']),
                                    'ObservaciÃ³n': str(rec['ObservaciÃ³n'])})
            keep = self.decisions[~self.decisions['Llave'].astype(str).isin([r['Llave'] for r in records])].copy()
            self.decisions = pd.concat([keep, pd.DataFrame(records, columns=DEC_COLS)], ignore_index=True)
            save_decisions(self.decisions); self.calculate()
        ttk.Button(f, text='Guardar decisiones y recalcular',
                   style='Primary.TButton', command=save).pack(anchor='w', padx=8, pady=5)

    def _params_page(self):
        f = self.pages['ParÃ¡metros']
        for w in f.winfo_children(): w.destroy()
        ttk.Label(f, text=f'ParÃ¡metros: {len(self.params.cuentas):,} cuentas Â· {len(self.params.documentos):,} tipos de documento',
                  font=(_FONT, 12, 'bold'), foreground=_PRIMO).pack(anchor='w', padx=8, pady=8)
        toolbar = ttk.Frame(f); toolbar.pack(fill='x', padx=8, pady=(0, 6))
        ttk.Button(toolbar, text='+ Agregar cuenta',
                   command=lambda: self._param_dialog('cuenta')).pack(side='left', padx=(0, 6))
        ttk.Button(toolbar, text='Editar cuenta',
                   command=lambda: self._param_dialog('cuenta', True)).pack(side='left', padx=(0, 18))
        ttk.Button(toolbar, text='+ Agregar documento',
                   command=lambda: self._param_dialog('documento')).pack(side='left', padx=(0, 6))
        ttk.Button(toolbar, text='Editar documento',
                   command=lambda: self._param_dialog('documento', True)).pack(side='left')
        ttk.Label(f, text='Selecciona una fila y pulsa Editar, o pulsa + Agregar.',
                  foreground=_TDIM).pack(anchor='w', padx=8, pady=(0, 5))
        pan = ttk.PanedWindow(f, orient='vertical'); pan.pack(fill='both', expand=True)
        a = ttk.Frame(pan); b = ttk.Frame(pan); pan.add(a, weight=3); pan.add(b, weight=2)
        self.ctree = self._table(a, self.params.cuentas.reindex(
            columns=['CUENTAS CONTABLES', 'CONCEPTO', 'INCLUCION']).fillna(''), height=10)
        self.dtree = self._table(b, self.params.documentos.reindex(
            columns=['DOCUMENTOS', 'CONCEPTO']).fillna(''), height=8)
        def savep():
            crows = [dict(zip(['CUENTAS CONTABLES', 'CONCEPTO', 'INCLUCION'],
                              self.ctree.item(i, 'values'))) for i in self.ctree.get_children()]
            drows = [dict(zip(['DOCUMENTOS', 'CONCEPTO'],
                              self.dtree.item(i, 'values'))) for i in self.dtree.get_children()]
            cdf = pd.DataFrame(crows, columns=['CUENTAS CONTABLES', 'CONCEPTO', 'INCLUCION'])
            ddf = pd.DataFrame(drows, columns=['DOCUMENTOS', 'CONCEPTO'])
            cdf = cdf[cdf['CUENTAS CONTABLES'].astype(str).str.strip() != '']
            ddf = ddf[ddf['DOCUMENTOS'].astype(str).str.strip() != '']
            self.params = Parametros.from_frames(cdf.reset_index(drop=True),
                                                 ddf.reset_index(drop=True),
                                                 self.params.conceptos, self.params.tipos_doc)
            save_params(self.params)
            self.status.set('ParÃ¡metros guardados. Pulsa Calcular para aplicarlos.')
            self.calculate()
        ttk.Button(f, text='Guardar parÃ¡metros y recalcular',
                   style='Primary.TButton', command=savep).pack(anchor='w', padx=8, pady=5)

    def _param_dialog(self, kind, edit=False):
        tree = self.ctree if kind == 'cuenta' else self.dtree
        cols = (['CUENTAS CONTABLES', 'CONCEPTO', 'INCLUCION'] if kind == 'cuenta'
                else ['DOCUMENTOS', 'CONCEPTO'])
        iid = tree.selection()[0] if tree.selection() else None
        if edit and not iid:
            messagebox.showwarning('Selecciona una fila',
                                   'Selecciona primero la fila que quieres modificar.'); return
        vals = list(tree.item(iid, 'values')) if iid else [''] * len(cols)
        win = tk.Toplevel(self)
        win.title(('Modificar ' if edit else 'Agregar ') + ('cuenta' if kind == 'cuenta' else 'documento'))
        win.transient(self); win.grab_set()
        entries = []
        for i, col in enumerate(cols):
            ttk.Label(win, text=col).grid(row=i, column=0, sticky='w', padx=12, pady=7)
            ent = ttk.Entry(win, width=42); ent.insert(0, vals[i] if i < len(vals) else '')
            ent.grid(row=i, column=1, padx=12, pady=7); entries.append(ent)
        def accept():
            new = [e.get().strip() for e in entries]
            if not new[0]:
                messagebox.showwarning('Dato requerido', 'Escribe el cÃ³digo o documento.', parent=win); return
            if iid: tree.item(iid, values=new)
            else: tree.insert('', 'end', values=new)
            win.destroy()
        ttk.Button(win, text='Guardar', style='Primary.TButton',
                   command=accept).grid(row=len(cols), column=0, columnspan=2, pady=12)
        entries[0].focus_set()

    def download_report(self):
        if self.calc is None:
            messagebox.showwarning('Primero calcula', 'Carga los movimientos y pulsa Calcular.'); return
        p = filedialog.asksaveasfilename(title='Guardar reporte', initialfile='CONCILIACION_DIAN.xlsx',
                                        defaultextension='.xlsx', filetypes=[('Excel', '*.xlsx')])
        if not p: return
        try:
            Path(p).write_bytes(build_reporte(self.calc, self.decisions, self.tol))
            messagebox.showinfo('Reporte guardado', f'Se guardÃ³ el reporte en:\n{p}')
        except Exception as ex:
            messagebox.showerror('No se pudo guardar', str(ex))


def main(on_volver=None):
    App().mainloop()


if __name__ == '__main__':
    main()
