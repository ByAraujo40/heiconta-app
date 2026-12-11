"""
db.py — Conexión a Supabase y operaciones de datos para HEICONTA.

La clave anon ES pública por diseño de Supabase:
la seguridad real la proveen las Row Level Security (RLS) policies en el servidor.
Cada usuario solo puede leer/escribir sus propios registros.
"""
from __future__ import annotations

import json
import os
import socket
import uuid
from datetime import datetime, timezone, timedelta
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

# ── Versión del cliente ───────────────────────────────────────────────────────
APP_VERSION = "1.0.0"

# ── Estado de sesión ──────────────────────────────────────────────────────────
_client = None
_usuario_activo: Optional[dict] = None   # {"id", "email", "nombre"}
_session_token: str = str(uuid.uuid4())  # token único por ejecución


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
    "helisa_vs_nube",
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


def cargar_todos_los_permisos() -> dict[str, dict[str, bool]]:
    """Una sola query para todos los usuarios: retorna {user_id: {modulo: bool}}."""
    try:
        r = (_get_client()
             .table("permisos_usuario")
             .select("user_id, modulo, activo")
             .execute())
        resultado: dict[str, dict[str, bool]] = {}
        for row in (r.data or []):
            uid = row["user_id"]
            if uid not in resultado:
                resultado[uid] = {m: True for m in _LISTA_MODULOS}
            if row["modulo"] in resultado[uid]:
                resultado[uid][row["modulo"]] = bool(row["activo"])
        return resultado
    except Exception:
        return {}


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


# ══════════════════════════════════════════════════════════════════════════════
# ERRORES Y ACTIVIDAD
# ══════════════════════════════════════════════════════════════════════════════

def registrar_error(modulo: str, error_tipo: str, error_msg: str, tb: str = ""):
    """Guarda un error en Supabase para diagnóstico remoto."""
    u = _usuario_activo
    if not u:
        return
    try:
        _get_client().table("error_log").insert({
            "user_id": u["id"],
            "modulo": modulo,
            "error_tipo": error_tipo,
            "error_msg": str(error_msg)[:2000],
            "traceback": tb[:5000],
            "version_app": APP_VERSION,
        }).execute()
    except Exception:
        pass


def registrar_actividad(modulo: str, accion: str = "abrir"):
    """Registra cuando un usuario abre un módulo."""
    u = _usuario_activo
    if not u:
        return
    try:
        _get_client().table("actividad_log").insert({
            "user_id": u["id"],
            "modulo": modulo,
            "accion": accion,
        }).execute()
    except Exception:
        pass


def listar_actividad(limit: int = 100) -> list[dict]:
    """Retorna los últimos registros de actividad (solo admins)."""
    try:
        r = (_get_client()
             .table("actividad_log")
             .select("modulo, accion, created_at, perfiles(email, nombre)")
             .order("created_at", desc=True)
             .limit(limit)
             .execute())
        return r.data or []
    except Exception:
        return []


def listar_errores(limit: int = 50) -> list[dict]:
    """Retorna los últimos errores registrados (solo admins)."""
    try:
        r = (_get_client()
             .table("error_log")
             .select("modulo, error_tipo, error_msg, version_app, created_at, perfiles(email)")
             .order("created_at", desc=True)
             .limit(limit)
             .execute())
        return r.data or []
    except Exception:
        return []


# ══════════════════════════════════════════════════════════════════════════════
# INTENTOS DE LOGIN
# ══════════════════════════════════════════════════════════════════════════════

def verificar_intentos_login(email: str) -> tuple[bool, int]:
    """Retorna (bloqueado, segundos_restantes)."""
    try:
        r = (_get_client()
             .table("login_intentos")
             .select("intentos, bloqueado_hasta")
             .eq("email", email)
             .limit(1)
             .execute())
        if not r.data:
            return False, 0
        row = r.data[0]
        if row.get("bloqueado_hasta"):
            hasta = datetime.fromisoformat(row["bloqueado_hasta"].replace("Z", "+00:00"))
            ahora = datetime.now(timezone.utc)
            if hasta > ahora:
                return True, int((hasta - ahora).total_seconds())
        return False, 0
    except Exception:
        return False, 0


def registrar_intento_fallido(email: str):
    """Incrementa el contador de intentos. Bloquea 15 min al llegar a 5."""
    try:
        client = _get_client()
        r = client.table("login_intentos").select("intentos").eq("email", email).limit(1).execute()
        intentos = (r.data[0]["intentos"] if r.data else 0) + 1
        bloqueado_hasta = None
        if intentos >= 5:
            bloqueado_hasta = (datetime.now(timezone.utc) + timedelta(minutes=15)).isoformat()
            intentos = 0
        datos = {"email": email, "intentos": intentos,
                 "bloqueado_hasta": bloqueado_hasta,
                 "updated_at": datetime.utcnow().isoformat()}
        client.table("login_intentos").upsert(datos).execute()
    except Exception:
        pass


def resetear_intentos(email: str):
    """Limpia los intentos fallidos después de un login exitoso."""
    try:
        _get_client().table("login_intentos").update({
            "intentos": 0, "bloqueado_hasta": None,
        }).eq("email", email).execute()
    except Exception:
        pass


# ══════════════════════════════════════════════════════════════════════════════
# SESIONES ACTIVAS
# ══════════════════════════════════════════════════════════════════════════════

def verificar_sesion_activa() -> Optional[dict]:
    """
    Detecta si hay otra sesión activa (últimos 30 min) desde otra máquina.
    Retorna dict con {maquina, ultima_actividad} o None.
    """
    u = _usuario_activo
    if not u:
        return None
    try:
        cutoff = (datetime.now(timezone.utc) - timedelta(minutes=30)).isoformat()
        r = (_get_client()
             .table("sesiones_activas")
             .select("maquina, ultima_actividad, session_token")
             .eq("user_id", u["id"])
             .gt("ultima_actividad", cutoff)
             .execute())
        if r.data:
            mi_maquina = socket.gethostname()
            otras = [s for s in r.data
                     if s.get("session_token") != _session_token
                     and s.get("maquina", "").upper() != mi_maquina.upper()]
            return otras[0] if otras else None
        return None
    except Exception:
        return None


def registrar_sesion():
    """Registra la sesión actual en Supabase."""
    u = _usuario_activo
    if not u:
        return
    try:
        _get_client().table("sesiones_activas").upsert({
            "user_id": u["id"],
            "session_token": _session_token,
            "maquina": socket.gethostname(),
            "ultima_actividad": datetime.utcnow().isoformat(),
        }).execute()
    except Exception:
        pass


def actualizar_sesion():
    """Refresca el timestamp de actividad de la sesión actual."""
    u = _usuario_activo
    if not u:
        return
    try:
        _get_client().table("sesiones_activas").update({
            "ultima_actividad": datetime.utcnow().isoformat(),
        }).eq("user_id", u["id"]).eq("session_token", _session_token).execute()
    except Exception:
        pass


def cerrar_sesion_db():
    """Elimina la sesión activa de Supabase al cerrar la app."""
    u = _usuario_activo
    if not u:
        return
    try:
        _get_client().table("sesiones_activas").delete().eq(
            "user_id", u["id"]).eq("session_token", _session_token).execute()
    except Exception:
        pass


# ══════════════════════════════════════════════════════════════════════════════
# VERSIÓN Y CONFIGURACIÓN
# ══════════════════════════════════════════════════════════════════════════════

def verificar_conexion() -> bool:
    """Retorna True si hay conexión activa a Supabase."""
    try:
        _get_client().table("app_config").select("clave").limit(1).execute()
        return True
    except Exception:
        return False


def obtener_config_app() -> dict:
    """Retorna {version_actual, version_notas} de Supabase."""
    try:
        r = _get_client().table("app_config").select("clave, valor").execute()
        return {row["clave"]: row["valor"] for row in (r.data or [])}
    except Exception:
        return {}


def guardar_config_app(clave: str, valor: str):
    """Admin: actualiza un valor de configuración."""
    try:
        _get_client().table("app_config").upsert({
            "clave": clave, "valor": valor,
            "updated_at": datetime.utcnow().isoformat(),
        }).execute()
    except Exception as exc:
        raise RuntimeError(f"Error al guardar configuración: {exc}")


def obtener_modo_mantenimiento() -> dict:
    """Retorna {"activo": bool, "mensaje": str} desde app_config."""
    try:
        r = (_get_client()
             .table("app_config")
             .select("clave, valor")
             .in_("clave", ["mantenimiento_activo", "mantenimiento_mensaje"])
             .execute())
        cfg = {row["clave"]: row["valor"] for row in (r.data or [])}
        return {
            "activo": cfg.get("mantenimiento_activo", "false").lower() == "true",
            "mensaje": cfg.get("mantenimiento_mensaje",
                               "La aplicación está en mantenimiento.\nIntenta más tarde."),
        }
    except Exception:
        return {"activo": False, "mensaje": ""}


def enviar_reset_password(email: str) -> dict:
    """Envía email de restablecimiento de contraseña al usuario."""
    try:
        _get_client().auth.reset_password_for_email(email)
        return {"ok": True}
    except Exception as exc:
        return {"ok": False, "error": str(exc)}


# ══════════════════════════════════════════════════════════════════════════════
# WHITELIST DE MÁQUINAS
# ══════════════════════════════════════════════════════════════════════════════

def verificar_maquina_permitida() -> bool:
    """True si el equipo actual está autorizado (o si la lista está vacía = todos pasan)."""
    try:
        r = _get_client().table("maquinas_permitidas").select("hostname").eq("activa", True).execute()
        if not r.data:
            return True  # lista vacía → acceso libre
        hostname = socket.gethostname().upper()
        return any(m["hostname"].upper() == hostname for m in r.data)
    except Exception:
        return True  # error de red → no bloquear


def listar_maquinas_permitidas() -> list[dict]:
    try:
        r = (_get_client().table("maquinas_permitidas")
             .select("id, hostname, descripcion, activa, created_at")
             .order("hostname").execute())
        return r.data or []
    except Exception:
        return []


def agregar_maquina(hostname: str, descripcion: str = "") -> dict:
    try:
        r = _get_client().table("maquinas_permitidas").insert({
            "hostname": hostname.strip().upper(),
            "descripcion": descripcion.strip(),
        }).execute()
        return {"ok": True}
    except Exception as exc:
        return {"ok": False, "error": str(exc)}


def eliminar_maquina(id_maquina: str):
    try:
        _get_client().table("maquinas_permitidas").delete().eq("id", id_maquina).execute()
    except Exception:
        pass


def toggle_maquina(id_maquina: str, activa: bool):
    try:
        _get_client().table("maquinas_permitidas").update({"activa": activa}).eq("id", id_maquina).execute()
    except Exception:
        pass


# ══════════════════════════════════════════════════════════════════════════════
# MÓDULOS RECIENTES + NUEVA VERSIÓN
# ══════════════════════════════════════════════════════════════════════════════

def obtener_modulos_recientes(limit: int = 3) -> list[str]:
    """Lista los últimos módulos usados por el usuario activo (sin repetir)."""
    u = _usuario_activo
    if not u:
        return []
    try:
        r = (_get_client().table("actividad_log")
             .select("modulo")
             .eq("user_id", u["id"])
             .order("created_at", desc=True)
             .limit(30)
             .execute())
        seen: list[str] = []
        for row in (r.data or []):
            m = row["modulo"]
            if m not in seen:
                seen.append(m)
            if len(seen) >= limit:
                break
        return seen
    except Exception:
        return []


def verificar_nueva_version() -> Optional[str]:
    """Consulta GitHub y retorna la versión remota si es diferente a la local, o None."""
    try:
        import urllib.request
        url = ("https://raw.githubusercontent.com/ByAraujo40/heiconta-app/"
               "main/app/manifest.json")
        req = urllib.request.Request(url, headers={"Cache-Control": "no-cache"})
        with urllib.request.urlopen(req, timeout=5) as resp:
            data = json.loads(resp.read())
        config = obtener_config_app()
        version_local = config.get("version_actual", APP_VERSION)
        version_remota = data.get("version", "")
        if version_remota and version_remota != version_local:
            return version_remota
        return None
    except Exception:
        return None


# ══════════════════════════════════════════════════════════════════════════════
# TOKENS DE SESIÓN (para aislamiento en subproceso)
# ══════════════════════════════════════════════════════════════════════════════

def get_session_tokens() -> dict:
    """Serializa los tokens JWT actuales para pasar a un subproceso hijo."""
    try:
        session = _get_client().auth.get_session()
        return {
            "access": session.access_token if session else "",
            "refresh": session.refresh_token if session else "",
            "usuario": _usuario_activo or {},
        }
    except Exception:
        return {"access": "", "refresh": "", "usuario": _usuario_activo or {}}


def restaurar_sesion(tokens: dict):
    """Restaura la sesión en un subproceso hijo a partir de los tokens del padre."""
    global _usuario_activo
    _usuario_activo = tokens.get("usuario") or {}
    try:
        client = _get_client()
        acc = tokens.get("access", "")
        ref = tokens.get("refresh", "")
        if acc:
            client.auth.set_session(acc, ref)
    except Exception:
        pass
