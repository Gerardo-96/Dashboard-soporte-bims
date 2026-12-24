-- Fuente primaria de cierre administrativo CSAT en conversaciones.
-- Ejecutar una sola vez en Supabase SQL Editor.
-- Cierra evaluaciones negativas recibidas antes del 23/12/2026 00:00
-- hora Paraguay (UTC-03). No altera evidencias de reapertura ni respuesta.

ALTER TABLE public.conversaciones
    ADD COLUMN IF NOT EXISTS cierre_administrativo_csat boolean NOT NULL DEFAULT false,
    ADD COLUMN IF NOT EXISTS fecha_cierre_administrativo_csat timestamptz,
    ADD COLUMN IF NOT EXISTS cierre_administrativo_csat_por text;

ALTER TABLE public.seguimientos_csat
    ADD COLUMN IF NOT EXISTS cierre_administrativo boolean NOT NULL DEFAULT false,
    ADD COLUMN IF NOT EXISTS fecha_cierre_administrativo timestamptz,
    ADD COLUMN IF NOT EXISTS cierre_administrativo_por text;

-- Aplicar el cierre en la fila que el panel CSAT ya consulta directamente.
UPDATE public.conversaciones
SET cierre_administrativo_csat = true,
    fecha_cierre_administrativo_csat = COALESCE(fecha_cierre_administrativo_csat, now()),
    cierre_administrativo_csat_por = COALESCE(cierre_administrativo_csat_por, 'Cierre administrativo CSAT 24/12/2026'),
    updated_at = now()
WHERE rating IN (1, 2)
  AND fecha_calificacion IS NOT NULL
  AND fecha_calificacion < TIMESTAMPTZ '2026-12-23 00:00:00-03'
  AND cierre_administrativo_csat = false;

-- Mantener sincronizada la tabla de seguimientos (sin cambiar resultados ni evidencias).
UPDATE public.seguimientos_csat s
SET cierre_administrativo = true,
    fecha_cierre_administrativo = COALESCE(s.fecha_cierre_administrativo, c.fecha_cierre_administrativo_csat, now()),
    cierre_administrativo_por = COALESCE(s.cierre_administrativo_por, c.cierre_administrativo_csat_por, 'Cierre administrativo CSAT 24/12/2026'),
    updated_at = now()
FROM public.conversaciones c
WHERE c.id::text = btrim(s.conversation_id)
  AND c.cierre_administrativo_csat = true
  AND s.cierre_administrativo = false;

-- Verificación: debe mostrar 507 (o el total correspondiente a ese corte).
SELECT
    count(*) FILTER (WHERE cierre_administrativo_csat) AS cerradas_en_conversaciones,
    count(*) FILTER (
        WHERE rating IN (1, 2)
          AND fecha_calificacion < TIMESTAMPTZ '2026-12-23 00:00:00-03'
    ) AS evaluaciones_negativas_anteriores_al_corte,
    count(*) FILTER (
        WHERE rating IN (1, 2)
          AND fecha_calificacion < TIMESTAMPTZ '2026-12-23 00:00:00-03'
          AND cierre_administrativo_csat = false
    ) AS pendientes_de_marca
FROM public.conversaciones
WHERE rating IN (1, 2);
