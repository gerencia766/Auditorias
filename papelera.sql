-- =====================================================================
--  PAPELERA Y REGISTRO DE BORRADOS · Auditorías Saber Laboral
--  Correr UNA vez en Supabase (SQL Editor). Se puede volver a correr sin daño.
--
--  · Las auditorías ya no se borran de verdad desde la app: van a la papelera.
--  · Solo los administradores (Carlos y Aleja) ven la papelera, restauran y
--    eliminan definitivamente.
--  · Cada envío a la papelera, restauración o eliminación queda registrado
--    con quién lo hizo y cuándo. Si algo se elimina definitivamente, el
--    registro guarda una copia completa de la auditoría.
-- =====================================================================

-- 1) Marcas de papelera en cada auditoría
alter table public.auditorias add column if not exists eliminada_en  timestamptz;
alter table public.auditorias add column if not exists eliminada_por uuid;

-- 2) Administradores del equipo
alter table public.equipo add column if not exists admin boolean not null default false;
update public.equipo set admin = true
 where lower(email) in ('direccion@saberlaboral.com', 'gerencia@saberlaboral.com');

create or replace function public.es_admin() returns boolean
language sql stable security definer set search_path = public as $$
  select exists (
    select 1 from public.equipo
     where lower(email) = lower(coalesce(auth.jwt() ->> 'email', ''))
       and activo and admin);
$$;
revoke all on function public.es_admin() from public;
grant execute on function public.es_admin() to authenticated;

-- 3) Registro (bitácora): solo lo leen los administradores; lo escriben los disparadores
create table if not exists public.auditorias_bitacora (
  id              bigint generated always as identity primary key,
  auditoria_id    text        not null,
  accion          text        not null,   -- papelera | restaurada | eliminada_definitiva
  empresa         text,
  owner           uuid,
  hecho_por       uuid,
  hecho_por_email text,
  en              timestamptz not null default now(),
  copia           jsonb                    -- copia completa solo al eliminar definitivamente
);
alter table public.auditorias_bitacora enable row level security;
grant select on public.auditorias_bitacora to authenticated;
revoke insert, update, delete on public.auditorias_bitacora from authenticated, anon;
drop policy if exists "bitacora: ver administradores" on public.auditorias_bitacora;
create policy "bitacora: ver administradores" on public.auditorias_bitacora
  for select to authenticated using (public.es_admin());

create or replace function public.auditorias_registrar() returns trigger
language plpgsql security definer set search_path = public as $$
begin
  if tg_op = 'DELETE' then
    insert into public.auditorias_bitacora (auditoria_id, accion, empresa, owner, hecho_por, hecho_por_email, copia)
    values (old.id, 'eliminada_definitiva', old.datos ->> 'razon', old.owner, auth.uid(), auth.jwt() ->> 'email',
            jsonb_build_object('id', old.id, 'owner', old.owner, 'editores', old.editores, 'datos', old.datos));
    return old;
  end if;
  if old.eliminada_en is null and new.eliminada_en is not null then
    insert into public.auditorias_bitacora (auditoria_id, accion, empresa, owner, hecho_por, hecho_por_email)
    values (new.id, 'papelera', new.datos ->> 'razon', new.owner, auth.uid(), auth.jwt() ->> 'email');
  elsif old.eliminada_en is not null and new.eliminada_en is null then
    insert into public.auditorias_bitacora (auditoria_id, accion, empresa, owner, hecho_por, hecho_por_email)
    values (new.id, 'restaurada', new.datos ->> 'razon', new.owner, auth.uid(), auth.jwt() ->> 'email');
  end if;
  return new;
end $$;
drop trigger if exists auditorias_registrar on public.auditorias;
create trigger auditorias_registrar after update or delete on public.auditorias
  for each row execute function public.auditorias_registrar();

-- 4) La app ya no puede borrar filas directamente (ni versiones viejas abiertas en otro equipo)
drop policy if exists auditorias_eliminar on public.auditorias;

-- 5) Acciones de la papelera
create or replace function public.auditoria_a_papelera(p_id text) returns void
language plpgsql security definer set search_path = public as $$
begin
  update public.auditorias
     set eliminada_en = now(), eliminada_por = auth.uid(), version = version + 1
   where id = p_id and owner = auth.uid() and eliminada_en is null;
  if not found and not exists (select 1 from public.auditorias where id = p_id and eliminada_en is not null) then
    raise exception 'Solo quien creó la auditoría puede enviarla a la papelera';
  end if;
end $$;

create or replace function public.auditoria_restaurar(p_id text) returns void
language plpgsql security definer set search_path = public as $$
begin
  if not public.es_admin() then raise exception 'Solo los administradores pueden restaurar'; end if;
  update public.auditorias set eliminada_en = null, eliminada_por = null, version = version + 1
   where id = p_id and eliminada_en is not null;
end $$;

create or replace function public.auditoria_eliminar_definitiva(p_id text) returns void
language plpgsql security definer set search_path = public as $$
begin
  if not public.es_admin() then raise exception 'Solo los administradores pueden eliminar definitivamente'; end if;
  delete from public.auditorias where id = p_id and eliminada_en is not null;
end $$;

revoke all on function public.auditoria_a_papelera(text), public.auditoria_restaurar(text),
                       public.auditoria_eliminar_definitiva(text) from public;
grant execute on function public.auditoria_a_papelera(text), public.auditoria_restaurar(text),
                          public.auditoria_eliminar_definitiva(text) to authenticated;

-- Comprobación: debe mostrar a Carlos y Aleja como administradores
select email, nombre, admin from public.equipo order by admin desc, nombre;
