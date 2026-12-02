begin;

create table public.libro_sige (
  id integer primary key check (id = 1),
  version bigint not null default 1 check (version > 0),
  contenido_base64 text not null
);

alter table public.libro_sige enable row level security;
revoke all on public.libro_sige from public, anon, authenticated;
grant select, insert on public.libro_sige to service_role;
grant update (version, contenido_base64) on public.libro_sige to service_role;

commit;
