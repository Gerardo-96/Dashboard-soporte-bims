-- Corrige el trigger CSAT para que pueda mantener seguimientos_csat
-- aunque la sincronización use la clave anon de Supabase.
-- Ejecutar una sola vez en Supabase SQL Editor.
--
-- SECURITY DEFINER hace que la función se ejecute con los permisos de su
-- propietario (normalmente el propietario de la tabla), evitando que RLS
-- bloquee el INSERT/UPDATE interno. No se habilita acceso directo a la tabla.

CREATE OR REPLACE FUNCTION public.registrar_seguimiento_csat_negativo()
RETURNS trigger
LANGUAGE plpgsql
SECURITY DEFINER
SET search_path = ''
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
            agente_responsable = COALESCE(EXCLUDED.agente_responsable, public.seguimientos_csat.agente_responsable),
            fecha_reapertura = COALESCE(EXCLUDED.fecha_reapertura, public.seguimientos_csat.fecha_reapertura),
            fecha_respuesta = COALESCE(EXCLUDED.fecha_respuesta, public.seguimientos_csat.fecha_respuesta),
            autor_respuesta = COALESCE(EXCLUDED.autor_respuesta, public.seguimientos_csat.autor_respuesta),
            updated_at = pg_catalog.now();
    END IF;
    RETURN NEW;
END;
$$;

-- Mantener la ejecución restringida al trigger; no dar EXECUTE a anon/authenticated.
REVOKE ALL ON FUNCTION public.registrar_seguimiento_csat_negativo() FROM PUBLIC;
REVOKE ALL ON FUNCTION public.registrar_seguimiento_csat_negativo() FROM anon, authenticated;
