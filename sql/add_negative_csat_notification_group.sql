-- Ejecutar una sola vez en Supabase SQL Editor.
-- Destino independiente y fecha de activación para evitar alertas retroactivas.
ALTER TABLE public.config_notificaciones
ADD COLUMN IF NOT EXISTS jid_csat_negativo_whatsapp text;

ALTER TABLE public.config_notificaciones
ADD COLUMN IF NOT EXISTS csat_negativo_desde timestamptz NOT NULL DEFAULT now();
