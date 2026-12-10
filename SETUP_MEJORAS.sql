-- ══════════════════════════════════════════════════════════════════════════════
-- HEICONTA — Tablas de mejoras (errores, actividad, sesiones, intentos)
-- Ejecutar en Supabase SQL Editor
-- ══════════════════════════════════════════════════════════════════════════════

-- ── 1. Registro de errores remotos ───────────────────────────────────────────
CREATE TABLE IF NOT EXISTS error_log (
    id           UUID        DEFAULT gen_random_uuid() PRIMARY KEY,
    user_id      UUID        REFERENCES auth.users(id) ON DELETE SET NULL,
    modulo       TEXT,
    error_tipo   TEXT,
    error_msg    TEXT,
    traceback    TEXT,
    version_app  TEXT,
    created_at   TIMESTAMPTZ DEFAULT NOW()
);
ALTER TABLE error_log ENABLE ROW LEVEL SECURITY;
CREATE POLICY "error_log_insert" ON error_log
    FOR INSERT TO authenticated WITH CHECK (auth.uid() = user_id);
CREATE POLICY "error_log_admin_read" ON error_log
    FOR SELECT USING (EXISTS (SELECT 1 FROM admins WHERE user_id = auth.uid()));
GRANT INSERT, SELECT ON public.error_log TO authenticated;

-- ── 2. Registro de actividad ──────────────────────────────────────────────────
CREATE TABLE IF NOT EXISTS actividad_log (
    id         UUID        DEFAULT gen_random_uuid() PRIMARY KEY,
    user_id    UUID        REFERENCES auth.users(id) ON DELETE SET NULL,
    modulo     TEXT,
    accion     TEXT        DEFAULT 'abrir',
    created_at TIMESTAMPTZ DEFAULT NOW()
);
ALTER TABLE actividad_log ENABLE ROW LEVEL SECURITY;
CREATE POLICY "actividad_insert" ON actividad_log
    FOR INSERT TO authenticated WITH CHECK (auth.uid() = user_id);
CREATE POLICY "actividad_admin_read" ON actividad_log
    FOR SELECT USING (EXISTS (SELECT 1 FROM admins WHERE user_id = auth.uid()));
GRANT INSERT, SELECT ON public.actividad_log TO authenticated;

-- ── 3. Sesiones activas ───────────────────────────────────────────────────────
CREATE TABLE IF NOT EXISTS sesiones_activas (
    user_id           UUID        REFERENCES auth.users(id) ON DELETE CASCADE PRIMARY KEY,
    session_token     TEXT,
    maquina           TEXT,
    ultima_actividad  TIMESTAMPTZ DEFAULT NOW()
);
ALTER TABLE sesiones_activas ENABLE ROW LEVEL SECURITY;
CREATE POLICY "sesiones_own" ON sesiones_activas
    FOR ALL USING (auth.uid() = user_id) WITH CHECK (auth.uid() = user_id);
CREATE POLICY "sesiones_admin_read" ON sesiones_activas
    FOR SELECT USING (EXISTS (SELECT 1 FROM admins WHERE user_id = auth.uid()));
GRANT SELECT, INSERT, UPDATE, DELETE ON public.sesiones_activas TO authenticated;

-- ── 4. Intentos de login (accesible antes de autenticarse) ───────────────────
CREATE TABLE IF NOT EXISTS login_intentos (
    email          TEXT        PRIMARY KEY,
    intentos       INTEGER     DEFAULT 0,
    bloqueado_hasta TIMESTAMPTZ,
    updated_at     TIMESTAMPTZ DEFAULT NOW()
);
ALTER TABLE login_intentos ENABLE ROW LEVEL SECURITY;
CREATE POLICY "intentos_anon" ON login_intentos
    FOR ALL TO anon, authenticated USING (true) WITH CHECK (true);
GRANT SELECT, INSERT, UPDATE ON public.login_intentos TO anon;
GRANT SELECT, INSERT, UPDATE ON public.login_intentos TO authenticated;

-- ── 5. Configuración de la app (versión, notas) ───────────────────────────────
CREATE TABLE IF NOT EXISTS app_config (
    clave      TEXT PRIMARY KEY,
    valor      TEXT,
    updated_at TIMESTAMPTZ DEFAULT NOW()
);
ALTER TABLE app_config ENABLE ROW LEVEL SECURITY;
CREATE POLICY "app_config_read" ON app_config
    FOR SELECT TO authenticated USING (true);
CREATE POLICY "app_config_admin_write" ON app_config
    FOR ALL USING (EXISTS (SELECT 1 FROM admins WHERE user_id = auth.uid()))
    WITH CHECK (EXISTS (SELECT 1 FROM admins WHERE user_id = auth.uid()));
GRANT SELECT, INSERT, UPDATE ON public.app_config TO authenticated;

INSERT INTO app_config (clave, valor) VALUES
    ('version_actual', '1.0.0'),
    ('version_notas',  'Primera versión oficial')
ON CONFLICT (clave) DO NOTHING;
