-- ══════════════════════════════════════════════════════════════════════════════
-- HEICONTA — Script de configuración de base de datos en Supabase
-- Ejecutar en: Supabase → SQL Editor → New query → pegar y ejecutar
-- ══════════════════════════════════════════════════════════════════════════════


-- ── 1. Tabla de pendientes guardados (Conciliación Bancaria 2.1) ──────────────
CREATE TABLE IF NOT EXISTS pendientes_guardados (
    id              UUID         DEFAULT gen_random_uuid() PRIMARY KEY,
    user_id         UUID         REFERENCES auth.users(id) ON DELETE CASCADE NOT NULL,
    nombre          TEXT         NOT NULL,
    fecha_guardado  TIMESTAMPTZ  DEFAULT NOW(),
    n_contabilidad  INT          DEFAULT 0,
    n_extracto      INT          DEFAULT 0,
    contabilidad    JSONB        NOT NULL DEFAULT '[]',
    extracto        JSONB        NOT NULL DEFAULT '[]'
);

-- Solo el dueño del registro puede verlo / modificarlo / borrarlo
ALTER TABLE pendientes_guardados ENABLE ROW LEVEL SECURITY;
CREATE POLICY "own pendientes" ON pendientes_guardados
    FOR ALL
    USING  (auth.uid() = user_id)
    WITH CHECK (auth.uid() = user_id);


-- ── 2. Historial de cuentas de banco (Conciliación Bancaria 2.1) ──────────────
CREATE TABLE IF NOT EXISTS cuentas_consulta (
    id              UUID         DEFAULT gen_random_uuid() PRIMARY KEY,
    user_id         UUID         REFERENCES auth.users(id) ON DELETE CASCADE NOT NULL UNIQUE,
    cuentas         JSONB        NOT NULL DEFAULT '[]',
    actualizado_en  TIMESTAMPTZ  DEFAULT NOW()
);

ALTER TABLE cuentas_consulta ENABLE ROW LEVEL SECURITY;
CREATE POLICY "own cuentas" ON cuentas_consulta
    FOR ALL
    USING  (auth.uid() = user_id)
    WITH CHECK (auth.uid() = user_id);


-- ── 3. Config por usuario (clave de IA, etc.) ─────────────────────────────────
CREATE TABLE IF NOT EXISTS config_usuario (
    id              UUID         DEFAULT gen_random_uuid() PRIMARY KEY,
    user_id         UUID         REFERENCES auth.users(id) ON DELETE CASCADE NOT NULL UNIQUE,
    clave_ia        TEXT         DEFAULT '',
    actualizado_en  TIMESTAMPTZ  DEFAULT NOW()
);

ALTER TABLE config_usuario ENABLE ROW LEVEL SECURITY;
CREATE POLICY "own config" ON config_usuario
    FOR ALL
    USING  (auth.uid() = user_id)
    WITH CHECK (auth.uid() = user_id);


-- ══════════════════════════════════════════════════════════════════════════════
-- LISTO. Ahora ve a Authentication → Users → Add user para crear los usuarios.
-- ══════════════════════════════════════════════════════════════════════════════
