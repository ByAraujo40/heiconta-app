"""
db.py — Conexión a Supabase y operaciones de datos para HEICONTA.

La clave anon ES pública por diseño de Supabase:
la seguridad real la proveen las Row Level Security (RLS) policies en el servidor.
Cada usuario solo puede leer/escribir sus propios registros.
"""
from __future__ import annotations

import json
import os
from datetime import datetime
from typing import Optional

import pandas as pd

# ── Credenciales de Supabase ───────────────────────────────────────────────────
# 1. Entra a https://supabase.com → tu proyecto → Settings → API
# 2. Copia "Project URL" y "anon public" key y pégalos aquí.
_SUPABASE_URL = "https://oeplcbkjncztehhuuyph.supabase.co"
_SUPABASE_KEY = "sb_publishable_zGSD9S3kyWxODyPHCFuU8A_P4Tl9R4R"

# ── Fallback: carpeta local para cuando no hay internet ───────────────────────
_DIR_MOD = os.path.dirname(os.path.abspath(__file__))
_DIR_LOCAL_FALLBACK = os.path.join(_DIR_MOD, "pendientes_guardados")

# ── Estado de sesión ──────────────────────────────────────────────────────────
_client = None
_usuario_activo: Optional[dict] = None   # {"id", "email", "nombre"}


def _get_client():
    global _client
    if _client is None:
        from supabase import create_client
        _client = create_client(_SUPABASE_URL, _SUPABASE_KEY)
    return _client


# ══════════════════════════════════════════════════════════════════════════════
# AUTENTICACIÓN
# ══════════════════════════════════════════════════════════════════════════════

def login(email: str, password: str) -> dict:
    """
    Intenta iniciar sesión contra Supabase Auth.
    Retorna {"ok": True, "user": {...}} o {"ok": False, "error": "mensaje"}.
    """
    global _usuario_activo
    try:
        client = _get_client()
        response = client.auth.sign_in_with_password({"email": email, "password": password})
        user = response.user
        nombre = (user.user_metadata or {}).get("nombre", email.split("@")[0])
        _usuario_activo = {"id": str(user.id), "email": user.email, "nombre": nombre}
        # Registrar/actualizar perfil en la tabla perfiles
        try:
            _get_client().table("perfiles").upsert(
                {"user_id": str(user.id), "email": user.email}
            ).execute()
        except Exception:
            pass
        return {"ok": True, "user": _usuario_activo}
    except Exception as exc:
        msg = str(exc)
        if "Invalid login credentials" in msg or "invalid_credentials" in msg:
            return {"ok": False, "error": "Correo o contraseña incorrectos."}
        if "Email not confirmed" in msg:
            return {"ok": False, "error": "Cuenta pendiente de activación.\nContacta al administrador."}
        if any(k in msg.lower() for k in ("network", "connection", "timeout", "resolve", "unreachable")):
            return {"ok": False, "error": "Sin conexión al servidor.\nVerifica tu conexión a internet."}
        return {"ok": False, "error": f"Error al conectar:\n{msg[:160]}"}


def logout():
    global _usuario_activo
    try:
        _get_client().auth.sign_out()
    except Exception:
        pass
    _usuario_activo = None


def get_usuario() -> Optional[dict]:
    """Retorna el usuario actualmente logueado, o None."""
    return _usuario_activo


# ══════════════════════════════════════════════════════════════════════════════
# PENDIENTES GUARDADOS  (Conciliación Bancaria 2.1)
# ══════════════════════════════════════════════════════════════════════════════

def listar_pendientes() -> list[dict]:
    """
    Lista los pendientes guardados del usuario activo, más reciente primero.
    Retorna lista de dicts con claves: archivo, nombre, fecha_guardado,
    n_contabilidad, n_extracto. 'archivo' contiene el UUID del registro.
    """
    try:
        r = (_get_client()
             .table("pendientes_guardados")
             .select("id, nombre, fecha_guardado, n_contabilidad, n_extracto")
             .order("fecha_guardado", desc=True)
             .execute())
        return [
            {
                "archivo": row["id"],          # UUID — usado como handle
                "nombre": row["nombre"],
                "fecha_guardado": row["fecha_guardado"][:19].replace("T", " "),
                "n_contabilidad": row["n_contabilidad"],
                "n_extracto": row["n_extracto"],
            }
            for row in (r.data or [])
        ]
    except Exception:
        return _listar_pendientes_local()


def guardar_pendientes(nombre: str, df_cont: pd.DataFrame, df_ext: pd.DataFrame) -> str:
    """
    Guarda los pendientes en Supabase. Retorna el ID (UUID) del registro.
    Si falla la DB, guarda localmente y retorna la ruta del archivo.
    """
    def _serializar(df: pd.DataFrame) -> list:
        registros = []
        for _, row in df.iterrows():
            d = {}
            for col, val in row.items():
                if hasattr(val, "isoformat"):
                    d[col] = val.isoformat()
                else:
                    d[col] = val
            registros.append(d)
        return registros

    try:
        payload = {
            "nombre": nombre,
            "contabilidad": _serializar(df_cont),
            "extracto": _serializar(df_ext),
            "n_contabilidad": len(df_cont),
            "n_extracto": len(df_ext),
        }
        r = _get_client().table("pendientes_guardados").insert(payload).execute()
        return r.data[0]["id"]
    except Exception:
        # Fallback: guardar en archivo local
        return _guardar_pendientes_local(nombre, df_cont, df_ext)


def cargar_pendientes(id_o_ruta: str) -> tuple[pd.DataFrame, pd.DataFrame]:
    """
    Carga un juego de pendientes por UUID (DB) o ruta de archivo (fallback local).
    Retorna (df_contabilidad, df_extracto).
    """
    # Si parece una ruta de archivo (fallback legacy)
    if os.sep in id_o_ruta or "/" in id_o_ruta or id_o_ruta.endswith(".json"):
        return _cargar_pendientes_local(id_o_ruta)

    try:
        r = (_get_client()
             .table("pendientes_guardados")
             .select("contabilidad, extracto")
             .eq("id", id_o_ruta)
             .single()
             .execute())
        return _dicts_a_dfs(r.data["contabilidad"], r.data["extracto"])
    except Exception as exc:
        raise RuntimeError(f"No se pudo cargar el guardado: {exc}")


def eliminar_pendientes(id_o_ruta: str):
    """Elimina un registro de pendientes por UUID o ruta de archivo."""
    if os.sep in id_o_ruta or "/" in id_o_ruta or id_o_ruta.endswith(".json"):
        try:
            os.remove(id_o_ruta)
        except Exception:
            pass
        return

    try:
        (_get_client()
         .table("pendientes_guardados")
         .delete()
         .eq("id", id_o_ruta)
         .execute())
    except Exception:
        pass


# ══════════════════════════════════════════════════════════════════════════════
# HISTORIAL DE CUENTAS  (Conciliación Bancaria 2.1)
# ══════════════════════════════════════════════════════════════════════════════

def cargar_historial_cuentas() -> list:
    """Carga el historial de cuentas de banco consultadas del usuario."""
    try:
        r = (_get_client()
             .table("cuentas_consulta")
             .select("cuentas")
             .limit(1)
             .execute())
        if r.data:
            return r.data[0].get("cuentas") or []
        return []
    except Exception:
        return _cargar_historial_local()


def guardar_historial_cuentas(historial: list):
    """Guarda (upsert) el historial de cuentas del usuario activo."""
    try:
        client = _get_client()
        existing = client.table("cuentas_consulta").select("id").limit(1).execute()
        if existing.data:
            (client.table("cuentas_consulta")
             .update({"cuentas": historial, "actualizado_en": datetime.utcnow().isoformat()})
             .eq("id", existing.data[0]["id"])
             .execute())
        else:
            client.table("cuentas_consulta").insert({"cuentas": historial}).execute()
    except Exception:
        _guardar_historial_local(historial)


# ══════════════════════════════════════════════════════════════════════════════
# CONFIG IA  (Conciliación Bancaria 2.1)
# ══════════════════════════════════════════════════════════════════════════════

def cargar_api_key() -> str:
    """Carga la clave de API de Anthropic del usuario activo."""
    try:
        r = (_get_client()
             .table("config_usuario")
             .select("clave_ia")
             .limit(1)
             .execute())
        if r.data:
            return r.data[0].get("clave_ia") or ""
        return ""
    except Exception:
        return _cargar_api_key_local()


def guardar_api_key(key: str):
    """Guarda (upsert) la clave de API de Anthropic del usuario activo."""
    try:
        client = _get_client()
        existing = client.table("config_usuario").select("id").limit(1).execute()
        if existing.data:
            (client.table("config_usuario")
             .update({"clave_ia": key, "actualizado_en": datetime.utcnow().isoformat()})
             .eq("id", existing.data[0]["id"])
             .execute())
        else:
            client.table("config_usuario").insert({"clave_ia": key}).execute()
    except Exception:
        _guardar_api_key_local(key)


# ══════════════════════════════════════════════════════════════════════════════
# HELPERS INTERNOS
# ══════════════════════════════════════════════════════════════════════════════

def _dicts_a_dfs(cont_list: list, ext_list: list) -> tuple[pd.DataFrame, pd.DataFrame]:
    """Convierte las listas JSON a DataFrames con tipos correctos."""
    def _a_fecha(s):
        if not s:
            return None
        try:
            return datetime.fromisoformat(str(s)).date()
        except Exception:
            return None

    df_cont = pd.DataFrame([{
        "fecha": _a_fecha(r.get("fecha")),
        "documento": str(r.get("documento", "")),
        "concepto": str(r.get("concepto", "")),
        "concepto_norm": str(r.get("concepto", "")).upper(),
        "valor": float(r.get("valor", 0)),
    } for r in (cont_list or [])])

    df_ext = pd.DataFrame([{
        "fecha": _a_fecha(r.get("fecha")),
        "concepto": str(r.get("concepto", "")),
        "concepto_norm": str(r.get("concepto", "")).upper(),
        "valor": float(r.get("valor", 0)),
    } for r in (ext_list or [])])

    return df_cont, df_ext


# ══════════════════════════════════════════════════════════════════════════════
# PERFILES, ADMINS Y PERMISOS
# ══════════════════════════════════════════════════════════════════════════════

# Lista canónica de módulos del sistema
_LISTA_MODULOS = [
    "auditoria", "archivo_digital", "xml_excel", "conciliacion",
    "consolidado_impuestos", "participacion_consorcial",
    "consulta_dian", "conciliacion_dian", "validacion_general",
]


def _registrar_perfil():
    """Crea o actualiza el perfil del usuario activo en la tabla perfiles."""
    u = _usuario_activo
    if not u:
        return
    try:
        (_get_client()
         .table("perfiles")
         .upsert({"user_id": u["id"], "email": u["email"]})
         .execute())
    except Exception:
        pass


def es_admin() -> bool:
    """Retorna True si el usuario activo es administrador."""
    u = _usuario_activo
    if not u:
        return False
    try:
        r = (_get_client()
             .table("admins")
             .select("user_id")
             .eq("user_id", u["id"])
             .limit(1)
             .execute())
        return bool(r.data)
    except Exception:
        return False


def listar_perfiles() -> list[dict]:
    """Retorna todos los perfiles de usuario (solo para admins)."""
    try:
        r = (_get_client()
             .table("perfiles")
             .select("user_id, email, nombre")
             .order("email")
             .execute())
        return r.data or []
    except Exception:
        return []


def cargar_permisos(user_id: Optional[str] = None) -> dict[str, bool]:
    """
    Retorna {modulo: bool} para el usuario dado (o el activo si None).
    Sin entradas en DB → todos los módulos activos (acceso total por defecto).
    """
    uid = user_id or (_usuario_activo or {}).get("id")
    if not uid:
        return {m: True for m in _LISTA_MODULOS}
    try:
        r = (_get_client()
             .table("permisos_usuario")
             .select("modulo, activo")
             .eq("user_id", uid)
             .execute())
        if not r.data:
            return {m: True for m in _LISTA_MODULOS}
        # Partir de todos activos y aplicar lo que esté guardado
        permisos = {m: True for m in _LISTA_MODULOS}
        for row in r.data:
            if row["modulo"] in permisos:
                permisos[row["modulo"]] = bool(row["activo"])
        return permisos
    except Exception:
        return {m: True for m in _LISTA_MODULOS}


def guardar_permisos(user_id: str, permisos: dict[str, bool]):
    """Reemplaza todos los permisos del usuario dado (solo admins)."""
    try:
        client = _get_client()
        # Borrar los existentes y volver a insertar
        client.table("permisos_usuario").delete().eq("user_id", user_id).execute()
        filas = [{"user_id": user_id, "modulo": m, "activo": v}
                 for m, v in permisos.items() if m in _LISTA_MODULOS]
        if filas:
            client.table("permisos_usuario").insert(filas).execute()
    except Exception as exc:
        raise RuntimeError(f"Error al guardar permisos: {exc}")


# ── Fallbacks locales (cuando no hay conexión) ────────────────────────────────

def _listar_pendientes_local() -> list[dict]:
    if not os.path.isdir(_DIR_LOCAL_FALLBACK):
        return []
    resultado = []
    for nombre_archivo in os.listdir(_DIR_LOCAL_FALLBACK):
        if not nombre_archivo.lower().endswith(".json"):
            continue
        ruta = os.path.join(_DIR_LOCAL_FALLBACK, nombre_archivo)
        try:
            with open(ruta, "r", encoding="utf-8") as f:
                datos = json.load(f)
            resultado.append({
                "archivo": ruta,
                "nombre": datos.get("nombre", nombre_archivo),
                "fecha_guardado": datos.get("fecha_guardado", ""),
                "n_contabilidad": len(datos.get("contabilidad", [])),
                "n_extracto": len(datos.get("extracto", [])),
            })
        except Exception:
            continue
    resultado.sort(key=lambda g: g["fecha_guardado"], reverse=True)
    return resultado


def _guardar_pendientes_local(nombre: str, df_cont: pd.DataFrame, df_ext: pd.DataFrame) -> str:
    import re
    os.makedirs(_DIR_LOCAL_FALLBACK, exist_ok=True)
    nombre_seguro = re.sub(r'[\\/:*?"<>|]', " ", nombre).strip()[:80] or "guardado"
    datos = {
        "nombre": nombre,
        "fecha_guardado": datetime.now().isoformat(timespec="seconds"),
        "contabilidad": [
            {"fecha": r.get("fecha").isoformat() if r.get("fecha") else None,
             "documento": str(r.get("documento", "")),
             "concepto": str(r.get("concepto", "")),
             "valor": float(r.get("valor", 0))}
            for _, r in df_cont.iterrows()
        ],
        "extracto": [
            {"fecha": r.get("fecha").isoformat() if r.get("fecha") else None,
             "concepto": str(r.get("concepto", "")),
             "valor": float(r.get("valor", 0))}
            for _, r in df_ext.iterrows()
        ],
    }
    ruta = os.path.join(_DIR_LOCAL_FALLBACK, nombre_seguro + ".json")
    with open(ruta, "w", encoding="utf-8") as f:
        json.dump(datos, f, ensure_ascii=False, indent=2)
    return ruta


def _cargar_pendientes_local(ruta: str) -> tuple[pd.DataFrame, pd.DataFrame]:
    with open(ruta, "r", encoding="utf-8") as f:
        datos = json.load(f)
    return _dicts_a_dfs(datos.get("contabilidad", []), datos.get("extracto", []))


def _cargar_historial_local() -> list:
    ruta = os.path.join(_DIR_MOD, "cuentas_consulta.json")
    if not os.path.exists(ruta):
        return []
    try:
        with open(ruta, "r", encoding="utf-8") as f:
            return json.load(f)
    except Exception:
        return []


def _guardar_historial_local(historial: list):
    ruta = os.path.join(_DIR_MOD, "cuentas_consulta.json")
    try:
        with open(ruta, "w", encoding="utf-8") as f:
            json.dump(historial, f, ensure_ascii=False, indent=2)
    except Exception:
        pass


def _cargar_api_key_local() -> str:
    ruta = os.path.join(_DIR_MOD, "config_ia.json")
    if not os.path.exists(ruta):
        return os.environ.get("ANTHROPIC_API_KEY", "")
    try:
        with open(ruta, "r", encoding="utf-8") as f:
            return json.load(f).get("anthropic_api_key", "")
    except Exception:
        return ""


def _guardar_api_key_local(key: str):
    ruta = os.path.join(_DIR_MOD, "config_ia.json")
    try:
        with open(ruta, "w", encoding="utf-8") as f:
            json.dump({"anthropic_api_key": key}, f, ensure_ascii=False, indent=2)
    except Exception:
        pass
