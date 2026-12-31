-- Módulo independente do histórico relatorios_mensais. Execução idempotente.
begin;
create table if not exists public.custo_meses (
  mes text primary key check (mes ~ '^[0-9]{4}-(0[1-9]|1[012])$'),
  rev integer not null check(rev>0),
  aprovado boolean not null default false,
  corpo text not null
);
alter table public.custo_meses enable row level security;
revoke all on public.custo_meses from public, anon, authenticated, service_role;
grant select, insert, update on public.custo_meses to service_role;
notify pgrst, 'reload schema';
commit;
