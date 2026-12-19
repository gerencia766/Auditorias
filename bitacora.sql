-- =====================================================================
--  BITÁCORA DE CAMBIOS IMPORTANTES · Auditorías Saber Laboral
--  Correr UNA vez en Supabase (SQL Editor), DESPUÉS de papelera.sql.
--  Se puede volver a correr sin daño.
--
--  Registra automáticamente, con quién y cuándo:
--   · auditoría creada · cambio de estado (plan, en curso, finalizada, reabierta)
--   · cambio de quién puede editarla · cambio de nombre o NIT de la empresa
--   · papelera, restauración, eliminación definitiva (con copia)
--   · auditoría anterior que sale de la lista de un usuario (con copia)
--   · recuperación automática hecha por la app
--  Solo los administradores la leen. Nadie la puede modificar desde la app.
-- =====================================================================

alter table public.auditorias_bitacora add column if not exists detalle text;
create index if not exists auditorias_bitacora_en on public.auditorias_bitacora (en desc);

create or replace function public.estado_txt(e text) returns text language sql immutable as $$
  select case e when 'plan' then 'plan' when 'cerrada' then 'finalizada' when 'ejecucion' then 'en curso'
                when null then 'sin estado' else coalesce(e, 'sin estado') end;
$$;

-- 1) Cambios en las auditorías (tabla nueva)
create or replace function public.auditorias_registrar() returns trigger
language plpgsql security definer set search_path = public as $$
declare
  quien uuid := auth.uid(); correo text := auth.jwt() ->> 'email';
  ins  text := 'insert into public.auditorias_bitacora (auditoria_id, accion, empresa, owner, hecho_por, hecho_por_email, detalle, copia) values ($1,$2,$3,$4,$5,$6,$7,$8)';
begin
  if tg_op = 'INSERT' then
    execute ins using new.id, 'creada', new.datos ->> 'razon', new.owner, quien, correo,
      'Estado: ' || estado_txt(new.datos ->> 'estado'), null::jsonb;
    return new;
  end if;
  if tg_op = 'DELETE' then
    execute ins using old.id, 'eliminada_definitiva', old.datos ->> 'razon', old.owner, quien, correo, null::text,
      jsonb_build_object('id', old.id, 'owner', old.owner, 'editores', old.editores, 'datos', old.datos);
    return old;
  end if;
  -- UPDATE
  if old.eliminada_en is null and new.eliminada_en is not null then
    execute ins using new.id, 'papelera', new.datos ->> 'razon', new.owner, quien, correo, null::text, null::jsonb;
  elsif old.eliminada_en is not null and new.eliminada_en is null then
    execute ins using new.id, 'restaurada', new.datos ->> 'razon', new.owner, quien, correo, null::text, null::jsonb;
  end if;
  if coalesce(old.datos ->> 'estado', '') is distinct from coalesce(new.datos ->> 'estado', '') then
    execute ins using new.id,
      case when old.datos ->> 'estado' = 'cerrada' then 'reabierta' when new.datos ->> 'estado' = 'cerrada' then 'finalizada' else 'estado' end,
      new.datos ->> 'razon', new.owner, quien, correo,
      estado_txt(old.datos ->> 'estado') || ' → ' || estado_txt(new.datos ->> 'estado'), null::jsonb;
  end if;
  if coalesce(old.editores, '{}') is distinct from coalesce(new.editores, '{}') then
    execute ins using new.id, 'editores', new.datos ->> 'razon', new.owner, quien, correo,
      (select coalesce(string_agg(coalesce(e.nombre, u.email), ', '), 'nadie más')
         from unnest(new.editores) x(uid) left join auth.users u on u.id = x.uid
         left join public.equipo e on lower(e.email) = lower(u.email)), null::jsonb;
  end if;
  if coalesce(old.datos ->> 'razon', '') is distinct from coalesce(new.datos ->> 'razon', '')
     or coalesce(old.datos ->> 'nit', '') is distinct from coalesce(new.datos ->> 'nit', '') then
    execute ins using new.id, 'empresa', new.datos ->> 'razon', new.owner, quien, correo,
      coalesce(old.datos ->> 'razon', '—') || ' (NIT ' || coalesce(nullif(old.datos ->> 'nit', ''), '—') || ') → ' ||
      coalesce(new.datos ->> 'razon', '—') || ' (NIT ' || coalesce(nullif(new.datos ->> 'nit', ''), '—') || ')', null::jsonb;
  end if;
  return new;
end $$;
drop trigger if exists auditorias_registrar on public.auditorias;
create trigger auditorias_registrar after insert or update or delete on public.auditorias
  for each row execute function public.auditorias_registrar();

-- 2) Auditorías anteriores (fila personal): si alguna sale de la lista, se guarda copia
create or replace function public.estado_registrar() returns trigger
language plpgsql security definer set search_path = public as $$
declare v jsonb;
begin
  for v in
    select o from jsonb_array_elements(coalesce(old.datos -> 'empresas', '[]'::jsonb)) o
     where not exists (select 1 from jsonb_array_elements(coalesce(new.datos -> 'empresas', '[]'::jsonb)) n
                        where n ->> 'id' = o ->> 'id')
  loop
    insert into public.auditorias_bitacora (auditoria_id, accion, empresa, owner, hecho_por, hecho_por_email, detalle, copia)
    values (v ->> 'id', 'anterior_quitada', v ->> 'razon', new.user_id, auth.uid(), auth.jwt() ->> 'email',
            'Salió de la lista de auditorías anteriores',
            jsonb_build_object('id', v ->> 'id', 'owner', new.user_id, 'editores', '[]'::jsonb, 'datos', v));
  end loop;
  return new;
end $$;
drop trigger if exists estado_registrar on public.auditor_estado;
create trigger estado_registrar after update on public.auditor_estado
  for each row execute function public.estado_registrar();

-- 3) Eventos que reporta la propia app (por ahora: recuperación automática)
create or replace function public.registrar_evento(p_id text, p_accion text, p_detalle text default null) returns void
language plpgsql security definer set search_path = public as $$
begin
  if p_accion not in ('recuperada_auto') then raise exception 'Evento no permitido'; end if;
  if not exists (select 1 from public.equipo where lower(email) = lower(coalesce(auth.jwt() ->> 'email', '')) and activo) then
    raise exception 'Solo usuarios del equipo';
  end if;
  insert into public.auditorias_bitacora (auditoria_id, accion, empresa, owner, hecho_por, hecho_por_email, detalle)
  select p_id, p_accion, a.datos ->> 'razon', a.owner, auth.uid(), auth.jwt() ->> 'email', left(p_detalle, 300)
    from (select 1) x left join public.auditorias a on a.id = p_id;
end $$;

-- 4) Recuperar desde la bitácora (solo administradores): vuelve a crear la auditoría con la copia guardada
create or replace function public.recuperar_desde_bitacora(p_evento bigint) returns text
language plpgsql security definer set search_path = public as $$
declare c jsonb; nuevo_id text;
begin
  if not public.es_admin() then raise exception 'Solo los administradores pueden recuperar'; end if;
  select copia into c from public.auditorias_bitacora where id = p_evento;
  if c is null then raise exception 'Este registro no tiene copia'; end if;
  nuevo_id := c ->> 'id';
  if exists (select 1 from public.auditorias where id = nuevo_id) then
    raise exception 'Esa auditoría ya existe (revisa la papelera)';
  end if;
  insert into public.auditorias (id, owner, editores, datos, version)
  values (nuevo_id, (c ->> 'owner')::uuid,
          coalesce((select array_agg(x::uuid) from jsonb_array_elements_text(coalesce(c -> 'editores', '[]'::jsonb)) x), '{}'),
          c -> 'datos', 1);
  return nuevo_id;
end $$;

revoke all on function public.registrar_evento(text, text, text), public.recuperar_desde_bitacora(bigint) from public;
grant execute on function public.registrar_evento(text, text, text), public.recuperar_desde_bitacora(bigint) to authenticated;

select 'Bitácora lista' as resultado, count(*) as eventos_registrados from public.auditorias_bitacora;
