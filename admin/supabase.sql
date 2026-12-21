-- BESKO ადმინ პანელი: ვანის ხიდების მოდული.
-- გაუშვით ერთხელ Supabase-ში: SQL Editor → New query → Run.
-- ცხრილებს აქვს პრეფიქსი vani_ და ERP-ის არსებულ ცხრილებს არ ეხება.

create table if not exists public.vani_roles (
  user_id uuid primary key references auth.users(id) on delete cascade,
  role text not null check (role in ('admin', 'manager', 'viewer'))
);

create table if not exists public.vani_docs (
  col text not null check (col in ('days', 'pays', 'dels', 'settings')),
  id text not null,
  data jsonb not null,
  updated_at timestamptz not null default now(),
  updated_by uuid default auth.uid(),
  primary key (col, id)
);

alter table public.vani_roles enable row level security;
alter table public.vani_docs enable row level security;

create or replace function public.vani_role() returns text
language sql stable security definer set search_path = public as
$$ select role from public.vani_roles where user_id = auth.uid() $$;

drop policy if exists vani_roles_own on public.vani_roles;
create policy vani_roles_own on public.vani_roles for select to authenticated using (user_id = auth.uid());

drop policy if exists vani_docs_read on public.vani_docs;
create policy vani_docs_read on public.vani_docs for select to authenticated using (public.vani_role() is not null);

-- admin: ყველაფერი. manager (სამუშაოთა მწარმოებელი): დღის ჩანაწერები და ბეტონის მიწოდება.
-- გადახდებსა და პარამეტრებს ცვლის მხოლოდ admin.
drop policy if exists vani_docs_insert on public.vani_docs;
create policy vani_docs_insert on public.vani_docs for insert to authenticated
  with check (public.vani_role() = 'admin' or (public.vani_role() = 'manager' and col in ('days', 'dels')));

drop policy if exists vani_docs_update on public.vani_docs;
create policy vani_docs_update on public.vani_docs for update to authenticated
  using (public.vani_role() = 'admin' or (public.vani_role() = 'manager' and col in ('days', 'dels')))
  with check (public.vani_role() = 'admin' or (public.vani_role() = 'manager' and col in ('days', 'dels')));

drop policy if exists vani_docs_delete on public.vani_docs;
create policy vani_docs_delete on public.vani_docs for delete to authenticated
  using (public.vani_role() = 'admin' or (public.vani_role() = 'manager' and col in ('days', 'dels')));

-- როლების მინიჭება. მომხმარებელი ჯერ უნდა არსებობდეს (Authentication → Users).
-- შეცვალეთ ელექტრონული ფოსტა და გაუშვით:
-- insert into public.vani_roles (user_id, role)
--   select id, 'admin' from auth.users where email = 'director@example.com'
--   on conflict (user_id) do update set role = excluded.role;
-- insert into public.vani_roles (user_id, role)
--   select id, 'manager' from auth.users where email = 'site-manager@example.com'
--   on conflict (user_id) do update set role = excluded.role;

-- 21.12.2026: ზემოთ მოცემული ცხრილები და წესები უკვე გაშვებულია პროექტში "besko" (ropttgutockewzekjoyc).
-- დამატებით შეიქმნა ცხრილი public.vani_allowed (email, role): ამ სიაში ჩაწერილ ფოსტაზე
-- შექმნილ მომხმარებელს როლი ავტომატურად ენიჭება. ახალი პირის დასამატებლად:
-- insert into public.vani_allowed (email, role) values ('site-manager@example.com', 'manager');
