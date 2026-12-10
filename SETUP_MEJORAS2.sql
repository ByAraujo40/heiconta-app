-- ══════════════════════════════════════════════════════════════════════
-- SETUP_MEJORAS2.sql — Whitelist de máquinas para HEICONTA
-- Ejecutar en: Supabase → SQL Editor
-- ══════════════════════════════════════════════════════════════════════

-- Tabla de máquinas permitidas
CREATE TABLE IF NOT EXISTS public.maquinas_permitidas (
  id          UUID PRIMARY KEY DEFAULT gen_random_uuid(),
  hostname    TEXT NOT NULL,
  descripcion TEXT,
  activa      BOOLEAN DEFAULT true,
  created_at  TIMESTAMPTZ DEFAULT NOW()
);

ALTER TABLE public.maquinas_permitidas ENABLE ROW LEVEL SECURITY;

-- Solo autenticados pueden leer (login verifica antes de autenticarse con esta tabla)
-- pero la lectura de whitelist es necesaria PRE-auth → usamos anon también
CREATE POLICY "lectura_maquinas" ON public.maquinas_permitidas
  FOR SELECT TO anon, authenticated USING (true);

CREATE POLICY "admin_maquinas" ON public.maquinas_permitidas
  FOR ALL TO authenticated USING (true);

GRANT SELECT ON public.maquinas_permitidas TO anon;
GRANT SELECT, INSERT, UPDATE, DELETE ON public.maquinas_permitidas TO authenticated;
