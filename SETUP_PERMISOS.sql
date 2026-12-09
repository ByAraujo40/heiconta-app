-- ══════════════════════════════════════════════════════════════════════════════
-- HEICONTA — Sistema de permisos por usuario
-- ══════════════════════════════════════════════════════════════════════════════

-- ── 1. Admins (va primero porque las otras tablas lo referencian) ─────────────
CREATE TABLE IF NOT EXISTS admins (
    user_id  UUID  REFERENCES auth.users(id) ON DELETE CASCADE PRIMARY KEY
);

ALTER TABLE admins ENABLE ROW LEVEL SECURITY;

CREATE POLICY "admins_read_all" ON admins
    FOR SELECT TO authenticated USING (true);

CREATE POLICY "admins_write" ON admins
    FOR ALL USING (
        EXISTS (SELECT 1 FROM admins WHERE user_id = auth.uid())
    );


-- ── 2. Perfiles de usuario ────────────────────────────────────────────────────
CREATE TABLE IF NOT EXISTS perfiles (
    user_id    UUID  REFERENCES auth.users(id) ON DELETE CASCADE PRIMARY KEY,
    email      TEXT  NOT NULL,
    nombre     TEXT  DEFAULT '',
    creado_en  TIMESTAMPTZ DEFAULT NOW()
);

ALTER TABLE perfiles ENABLE ROW LEVEL SECURITY;

CREATE POLICY "perfiles_own" ON perfiles
    FOR ALL USING (auth.uid() = user_id) WITH CHECK (auth.uid() = user_id);

CREATE POLICY "perfiles_admin_read" ON perfiles
    FOR SELECT USING (
        EXISTS (SELECT 1 FROM admins WHERE user_id = auth.uid())
    );


-- ── 3. Permisos por modulo ────────────────────────────────────────────────────
CREATE TABLE IF NOT EXISTS permisos_usuario (
    user_id  UUID  REFERENCES auth.users(id) ON DELETE CASCADE NOT NULL,
    modulo   TEXT  NOT NULL,
    activo   BOOLEAN DEFAULT TRUE,
    PRIMARY KEY (user_id, modulo)
);

ALTER TABLE permisos_usuario ENABLE ROW LEVEL SECURITY;

CREATE POLICY "permisos_read" ON permisos_usuario
    FOR SELECT USING (
        auth.uid() = user_id
        OR EXISTS (SELECT 1 FROM admins WHERE user_id = auth.uid())
    );

CREATE POLICY "permisos_insert" ON permisos_usuario
    FOR INSERT WITH CHECK (
        EXISTS (SELECT 1 FROM admins WHERE user_id = auth.uid())
    );

CREATE POLICY "permisos_update" ON permisos_usuario
    FOR UPDATE USING (
        EXISTS (SELECT 1 FROM admins WHERE user_id = auth.uid())
    );

CREATE POLICY "permisos_delete" ON permisos_usuario
    FOR DELETE USING (
        EXISTS (SELECT 1 FROM admins WHERE user_id = auth.uid())
    );


-- ── 4. Primer administrador ───────────────────────────────────────────────────
INSERT INTO admins (user_id) VALUES ('54e26ac5-0a52-4c4d-abc0-98aadd7582a4');
