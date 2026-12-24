-- Seguimiento de evaluaciones CSAT negativas y clasificación de origen.
-- Ejecutar una sola vez en Supabase SQL Editor.

ALTER TABLE public.conversaciones
ADD COLUMN IF NOT EXISTS tipo_evaluacion text;

CREATE TABLE IF NOT EXISTS public.seguimientos_csat (
    id bigserial PRIMARY KEY,
    conversation_id text NOT NULL UNIQUE,
    agente_responsable text,
    fecha_calificacion timestamptz,
    fecha_reapertura timestamptz,
    fecha_respuesta timestamptz,
    autor_respuesta text,
    resultado text,
    observaciones text,
    aprobado_supervisor boolean NOT NULL DEFAULT false,
    supervisor_email text,
    fecha_cierre_supervisor timestamptz,
    created_at timestamptz NOT NULL DEFAULT now(),
    updated_at timestamptz NOT NULL DEFAULT now()
);

CREATE INDEX IF NOT EXISTS idx_seguimientos_csat_responsable
ON public.seguimientos_csat (agente_responsable);

CREATE INDEX IF NOT EXISTS idx_seguimientos_csat_fecha
ON public.seguimientos_csat (fecha_calificacion DESC);

-- Semilla de los casos negativos ya sincronizados. No pisa registros existentes.
INSERT INTO public.seguimientos_csat (conversation_id, agente_responsable, fecha_calificacion)
SELECT
    c.id::text,
    NULLIF(c.agente_asignado, ''),
    c.fecha_calificacion
FROM public.conversaciones c
WHERE c.rating IN (1, 2)
  AND c.fecha_calificacion IS NOT NULL
ON CONFLICT (conversation_id) DO NOTHING;

