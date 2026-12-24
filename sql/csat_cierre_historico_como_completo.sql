-- Cierre administrativo histórico de seguimientos CSAT.
-- Ejecutar después de que Streamlit publique el cambio de app.py.
-- Completa los seguimientos de evaluaciones negativas recibidas antes del
-- 23/12/2026 00:00 (hora Paraguay, UTC-03).
--
-- IMPORTANTE:
-- No se rellenan fecha_reapertura ni fecha_respuesta porque no afirmamos
-- que esas acciones hayan ocurrido. Se registra un resultado explícito,
-- aprobación y fecha de cierre de supervisor con trazabilidad.

BEGIN;

UPDATE public.seguimientos_csat s
SET
    resultado = 'Cierre administrativo histórico',
    aprobado_supervisor = true,
    fecha_cierre_supervisor = COALESCE(s.fecha_cierre_supervisor, now()),
    cierre_administrativo = true,
    fecha_cierre_administrativo = COALESCE(s.fecha_cierre_administrativo, now()),
    cierre_administrativo_por = COALESCE(
        NULLIF(s.cierre_administrativo_por, ''),
        'Cierre administrativo histórico 24/12/2026'
    ),
    observaciones = CASE
        WHEN COALESCE(s.observaciones, '') ILIKE '%Cierre administrativo histórico%'
            THEN s.observaciones
        WHEN COALESCE(s.observaciones, '') = ''
            THEN 'Cierre administrativo histórico: se aprueba el cierre sin afirmar reapertura ni respuesta posterior.'
        ELSE s.observaciones || E'\n\nCierre administrativo histórico: se aprueba el cierre sin afirmar reapertura ni respuesta posterior.'
    END,
    updated_at = now()
FROM public.conversaciones c
WHERE c.id::text = btrim(s.conversation_id)
  AND c.rating IN (1, 2)
  AND c.fecha_calificacion IS NOT NULL
  AND c.fecha_calificacion < TIMESTAMPTZ '2026-12-23 00:00:00-03'
  AND (
      s.resultado IS DISTINCT FROM 'Cierre administrativo histórico'
      OR s.aprobado_supervisor IS DISTINCT FROM true
      OR s.fecha_cierre_supervisor IS NULL
  );

COMMIT;

-- Verificación: debe devolver 0 en pendientes_sin_cierre_historico.
SELECT
    count(*) AS seguimientos_cerrados_historicamente,
    count(*) FILTER (
        WHERE resultado = 'Cierre administrativo histórico'
          AND aprobado_supervisor = true
          AND fecha_cierre_supervisor IS NOT NULL
    ) AS correctamente_completados,
    count(*) FILTER (
        WHERE resultado = 'Cierre administrativo histórico'
          AND aprobado_supervisor = true
          AND fecha_cierre_supervisor IS NOT NULL
          AND (fecha_reapertura IS NOT NULL OR fecha_respuesta IS NOT NULL)
    ) AS con_evidencias_reales_conservadas
FROM public.seguimientos_csat s
JOIN public.conversaciones c ON c.id::text = btrim(s.conversation_id)
WHERE c.rating IN (1, 2)
  AND c.fecha_calificacion < TIMESTAMPTZ '2026-12-23 00:00:00-03';

