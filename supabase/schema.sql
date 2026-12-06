-- Run this SQL in your Supabase Project -> SQL Editor
-- Creates persistent storage for the Website ON/OFF Maintenance Control

create table if not exists public.site_settings (
  id integer primary key default 1 check (id = 1),
  is_online boolean not null default true,
  updated_at timestamptz not null default now(),
  updated_by text not null default 'system'
);

insert into public.site_settings (id, is_online, updated_by)
values (1, true, 'system')
on conflict (id) do nothing;

-- Enable Row Level Security and do not grant public/anon policies.
-- All reads and writes are performed server-side using SUPABASE_SERVICE_ROLE_KEY.
alter table public.site_settings enable row level security;

grant usage on schema public to service_role;
grant select, insert, update on table public.site_settings to service_role;
