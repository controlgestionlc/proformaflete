-- Tablas propias del bot (proyecto Supabase ContabilidadME). Ya creadas; se dejan como referencia.
create table if not exists public.fletes_bot_sesion (
  chat_id         bigint primary key,
  informe         jsonb,
  informe_file_id text,
  supervisores    jsonb not null default '[]'::jsonb,
  carguios        jsonb,
  actualizado     timestamptz not null default now()
);
alter table public.fletes_bot_sesion enable row level security;
revoke all on public.fletes_bot_sesion from anon, authenticated;

create table if not exists public.fletes_bot_archivos (
  chat_id  bigint not null,
  nombre   text not null,
  tipo     text not null check (tipo in ('informe', 'supervisor')),
  file_id  text,
  datos    jsonb,
  creado   timestamptz not null default now(),
  primary key (chat_id, nombre)
);
alter table public.fletes_bot_archivos enable row level security;
revoke all on public.fletes_bot_archivos from anon, authenticated;
