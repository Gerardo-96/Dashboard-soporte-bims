-- Ejecutar una sola vez en Supabase SQL Editor.
-- Agrega el destino independiente para las alertas de evaluaciones negativas.
ALTER TABLE public.config_notificaciones
ADD COLUMN IF NOT EXISTS jid_csat_negativo_whatsapp text;
