-- Generador de Tickets BIMS
-- Ejecutar una sola vez en Supabase SQL Editor.
-- El acceso se realiza desde el servidor Streamlit con una clave de servicio.
-- No se habilita acceso directo para anon/authenticated.

create table if not exists public.tickets_generados (
    id uuid primary key default gen_random_uuid(),
    usuario_email text not null,
    usuario_nombre text,
    fecha_creacion timestamptz not null default now(),
    descripcion_original text not null,
    titulo text not null,
    prioridad text not null,
    tipo_incidencia text not null,
    ticket_generado text not null,
    modelo_ia text not null,
    tokens_entrada bigint,
    tokens_salida bigint,
    constraint tickets_generados_prioridad_valida
        check (prioridad in ('Baja', 'Media', 'Alta', 'Crítica', 'Por definir'))
);

create index if not exists idx_tickets_generados_fecha
    on public.tickets_generados (fecha_creacion desc);

create index if not exists idx_tickets_generados_usuario_fecha
    on public.tickets_generados (usuario_email, fecha_creacion desc);

create index if not exists idx_tickets_generados_prioridad_fecha
    on public.tickets_generados (prioridad, fecha_creacion desc);

grant usage on schema public to service_role;

alter table public.tickets_generados enable row level security;

revoke all on table public.tickets_generados from public, anon, authenticated;
grant all on table public.tickets_generados to service_role;
