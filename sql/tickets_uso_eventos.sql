-- Métricas permanentes de uso del Generador de Tickets BIMS.
-- Ejecutar después de sql/tickets_generados.sql en Supabase SQL Editor.
-- No almacena descripciones, títulos ni contenido de tickets.
-- También migra las métricas disponibles de los tickets ya generados.

create table if not exists public.tickets_uso_eventos (
    id uuid primary key default gen_random_uuid(),
    ticket_origen_id uuid unique,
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

-- Permite aplicar la migración también si la tabla ya existía.
alter table public.tickets_uso_eventos
    add column if not exists ticket_origen_id uuid;

create unique index if not exists idx_tickets_uso_eventos_ticket_origen
    on public.tickets_uso_eventos (ticket_origen_id);

create index if not exists idx_tickets_uso_eventos_fecha
    on public.tickets_uso_eventos (fecha_generacion desc);

create index if not exists idx_tickets_uso_eventos_usuario_fecha
    on public.tickets_uso_eventos (usuario_email, fecha_generacion desc);

create index if not exists idx_tickets_uso_eventos_tipo_fecha
    on public.tickets_uso_eventos (tipo_incidencia, fecha_generacion desc);

-- Recupera las estadísticas de tickets que ya están en el historial.
-- ticket_origen_id evita duplicados si se vuelve a ejecutar este script.
insert into public.tickets_uso_eventos (
    ticket_origen_id,
    fecha_generacion,
    usuario_email,
    prioridad,
    tipo_incidencia,
    modelo_ia,
    tokens_entrada,
    tokens_salida
)
select
    id,
    fecha_creacion,
    usuario_email,
    prioridad,
    tipo_incidencia,
    modelo_ia,
    tokens_entrada,
    tokens_salida
from public.tickets_generados
on conflict (ticket_origen_id) do nothing;

grant usage on schema public to service_role;

alter table public.tickets_uso_eventos enable row level security;

revoke all on table public.tickets_uso_eventos from public, anon, authenticated;
grant all on table public.tickets_uso_eventos to service_role;
