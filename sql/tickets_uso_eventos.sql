-- Métricas permanentes de uso del Generador de Tickets BIMS.
-- Ejecutar una vez en Supabase SQL Editor. Es idempotente.
-- No almacena descripciones, títulos ni contenido de tickets.

create table if not exists public.tickets_uso_eventos (
    id uuid primary key default gen_random_uuid(),
    fecha_generacion timestamptz not null default now(),
    usuario_email text not null,
    prioridad text not null,
    tipo_incidencia text not null,
    modelo_ia text not null,
    tokens_entrada bigint,
    tokens_salida bigint,
    constraint tickets_uso_eventos_prioridad_valida
        check (prioridad in ('Baja', 'Media', 'Alta', 'Crítica', 'Por definir'))
);

create index if not exists idx_tickets_uso_eventos_fecha
    on public.tickets_uso_eventos (fecha_generacion desc);

create index if not exists idx_tickets_uso_eventos_usuario_fecha
    on public.tickets_uso_eventos (usuario_email, fecha_generacion desc);

create index if not exists idx_tickets_uso_eventos_tipo_fecha
    on public.tickets_uso_eventos (tipo_incidencia, fecha_generacion desc);

alter table public.tickets_uso_eventos enable row level security;

revoke all on table public.tickets_uso_eventos from public, anon, authenticated;
grant all on table public.tickets_uso_eventos to service_role;
