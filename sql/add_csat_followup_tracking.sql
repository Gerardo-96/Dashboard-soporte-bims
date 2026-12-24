-- Seguimiento de evaluaciones CSAT negativas y clasificación de origen.
-- Ejecutar una sola vez en Supabase SQL Editor.

ALTER TABLE public.conversaciones
ADD COLUMN IF NOT EXISTS tipo_evaluacion text;

ALTER TABLE public.conversaciones
ADD COLUMN IF NOT EXISTS fecha_reapertura_csat timestamptz;

ALTER TABLE public.conversaciones
ADD COLUMN IF NOT EXISTS fecha_respuesta_csat timestamptz;

ALTER TABLE public.conversaciones
ADD COLUMN IF NOT EXISTS autor_respuesta_csat text;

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

-- El Dashboard utiliza la clave de servicio en el servidor; no exponer esta tabla
-- mediante la clave pública/anon.
ALTER TABLE public.seguimientos_csat ENABLE ROW LEVEL SECURITY;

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


-- Crear/actualizar automáticamente el seguimiento al sincronizar un CSAT 1 o 2.
-- En conflictos solo se actualiza la evidencia automática; nunca se pisan
-- el resultado, las observaciones ni la aprobación del supervisor.
CREATE OR REPLACE FUNCTION public.registrar_seguimiento_csat_negativo()
RETURNS trigger
LANGUAGE plpgsql
AS $$
BEGIN
    IF NEW.rating IN (1, 2) AND NEW.fecha_calificacion IS NOT NULL THEN
        INSERT INTO public.seguimientos_csat (
            conversation_id,
            agente_responsable,
            fecha_calificacion,
            fecha_reapertura,
            fecha_respuesta,
            autor_respuesta
        )
        VALUES (
            NEW.id::text,
            NULLIF(NEW.agente_asignado, ''),
            NEW.fecha_calificacion,
            NEW.fecha_reapertura_csat,
            NEW.fecha_respuesta_csat,
            NEW.autor_respuesta_csat
        )
        ON CONFLICT (conversation_id) DO UPDATE SET
            fecha_calificacion = EXCLUDED.fecha_calificacion,
            fecha_reapertura = COALESCE(EXCLUDED.fecha_reapertura, seguimientos_csat.fecha_reapertura),
            fecha_respuesta = COALESCE(EXCLUDED.fecha_respuesta, seguimientos_csat.fecha_respuesta),
            autor_respuesta = COALESCE(EXCLUDED.autor_respuesta, seguimientos_csat.autor_respuesta),
            updated_at = now();
    END IF;
    RETURN NEW;
END;
$$;

DROP TRIGGER IF EXISTS trg_registrar_seguimiento_csat_negativo ON public.conversaciones;
CREATE TRIGGER trg_registrar_seguimiento_csat_negativo
AFTER INSERT OR UPDATE OF rating, fecha_calificacion, agente_asignado,
    fecha_reapertura_csat, fecha_respuesta_csat, autor_respuesta_csat
ON public.conversaciones
FOR EACH ROW
EXECUTE FUNCTION public.registrar_seguimiento_csat_negativo();

