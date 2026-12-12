-- Base de datos para "Finanzas en pareja"
-- Pega todo esto en Supabase > SQL Editor > New query y presiona Run.
-- Antes, cambia los dos correos de abajo por los de Diego y Ali.

create table if not exists public.miembros (email text primary key);
insert into public.miembros (email) values
  ('CORREO_DE_DIEGO@ejemplo.com'),
  ('CORREO_DE_ALI@ejemplo.com')
on conflict do nothing;

create table if not exists public.movs (
  id text primary key,
  data jsonb not null,
  updated_at timestamptz not null default now()
);

create table if not exists public.config (
  id int primary key,
  data jsonb not null
);

-- Solo los correos de la tabla "miembros" pueden leer y escribir.
create or replace function public.es_miembro() returns boolean
language sql stable security definer set search_path = public as $$
  select exists (select 1 from public.miembros where lower(email) = lower(auth.jwt() ->> 'email'));
$$;

alter table public.miembros enable row level security;
alter table public.movs enable row level security;
alter table public.config enable row level security;

drop policy if exists "solo la pareja" on public.movs;
create policy "solo la pareja" on public.movs for all to authenticated
  using (public.es_miembro()) with check (public.es_miembro());

drop policy if exists "solo la pareja" on public.config;
create policy "solo la pareja" on public.config for all to authenticated
  using (public.es_miembro()) with check (public.es_miembro());

-- Para que lo que registra uno le aparezca al otro al instante.
alter publication supabase_realtime add table public.movs, public.config;
