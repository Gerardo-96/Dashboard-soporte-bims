-- Cierre administrativo masivo de seguimientos CSAT antiguos.
-- Ejecutar después de publicar el cambio de app.py.
-- Criterio: evaluaciones negativas recibidas antes del 23/12/2026
-- (hora local Paraguay, UTC-03). No modifica evidencias ni resultados.

ALTER TABLE public.seguimientos_csat
    ADD COLUMN IF NOT EXISTS cierre_administrativo boolean NOT NULL DEFAULT false,
    ADD COLUMN IF NOT EXISTS fecha_cierre_administrativo timestamptz,
    ADD COLUMN IF NOT EXISTS cierre_administrativo_por text;

-- Verificar cuántos registros serán afectados antes del UPDATE:
-- SELECT count(*)
-- FROM public.seguimientos_csat s
-- JOIN public.conversaciones c ON c.id::text = s.conversation_id
-- WHERE c.rating IN (1, 2)
--   AND c.fecha_calificacion < TIMESTAMPTZ '2026-12-23 00:00:00-03'
--   AND s.cierre_administrativo = false;

UPDATE public.seguimientos_csat s
SET cierre_administrativo = true,
    fecha_cierre_administrativo = now(),
    cierre_administrativo_por = 'Cierre administrativo masivo 24/12/2026',
    updated_at = now()
FROM public.conversaciones c
WHERE c.id::text = s.conversation_id
  AND c.rating IN (1, 2)
  AND c.fecha_calificacion IS NOT NULL
  AND c.fecha_calificacion < TIMESTAMPTZ '2026-12-23 00:00:00-03'
  AND s.cierre_administrativo = false;

-- Resumen posterior:
-- SELECT count(*) AS cerrados_administrativamente
-- FROM public.seguimientos_csat
-- WHERE cierre_administrativo = true;
