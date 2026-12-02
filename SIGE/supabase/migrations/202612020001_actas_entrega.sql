begin;

insert into storage.buckets (id, name, public, file_size_limit, allowed_mime_types)
values ('actas-entrega', 'actas-entrega', false, 4000000, array['application/pdf'])
on conflict (id) do update
set public = false, file_size_limit = excluded.file_size_limit,
    allowed_mime_types = excluded.allowed_mime_types;

create policy actas_entrega_solo_servidor on storage.objects
as restrictive for all to anon, authenticated
using (bucket_id <> 'actas-entrega')
with check (bucket_id <> 'actas-entrega');

create table public.actas_entrega (
  id uuid primary key,
  created_at timestamptz not null default now(),
  fecha text not null,
  usuario text not null,
  nombre text not null,
  dni text not null,
  fecha_entrega text not null,
  filename text not null,
  source text not null check (source in ('nueva', 'historica')),
  snapshot jsonb
);

alter table public.actas_entrega enable row level security;
revoke all on public.actas_entrega from public, anon, authenticated;
grant select, insert on public.actas_entrega to service_role;
grant update (snapshot) on public.actas_entrega to service_role;

create view public.actas_entrega_catalogo with (security_invoker = true) as
select a.id, a.created_at, a.fecha, a.usuario, a.nombre, a.dni,
       coalesce(nullif(a.fecha_entrega, ''), a.snapshot->>'fecha_entrega', '') as fecha_entrega,
       a.filename, a.source, a.snapshot is not null as can_regenerate,
       case
         when exists (
           select 1 from storage.objects o where o.bucket_id = 'actas-entrega'
           and o.name = a.id::text || '/original.pdf'
         ) then 'Original'
         when exists (
           select 1 from storage.objects o where o.bucket_id = 'actas-entrega'
           and o.name = a.id::text || '/regenerada.pdf'
         ) then 'Regenerada'
         when a.source = 'historica' and a.snapshot is null then 'Requiere revisión'
         else 'PDF pendiente'
       end as status
from public.actas_entrega a;

revoke all on public.actas_entrega_catalogo from public, anon, authenticated;
grant select on public.actas_entrega_catalogo to service_role;

commit;
