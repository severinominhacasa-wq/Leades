-- Controle remoto seguro do agente local de captura WhatsApp.
-- As tabelas são acessíveis somente pela Edge Function com service_role.
create table if not exists public.whatsapp_agent_devices (
  id uuid primary key default gen_random_uuid(),
  owner_id uuid not null references auth.users(id) on delete cascade,
  device_name text not null default 'Computador Ubuntu',
  token_hash text not null unique,
  desired_state text not null default 'stopped'
    check (desired_state in ('running', 'stopped')),
  reported_state text not null default 'stopped'
    check (reported_state in ('offline', 'stopped', 'starting', 'running', 'error', 'needs_pairing')),
  last_seen_at timestamptz,
  last_error text,
  created_at timestamptz not null default now(),
  updated_at timestamptz not null default now(),
  revoked_at timestamptz
);

create unique index if not exists whatsapp_agent_one_active_device_per_owner
  on public.whatsapp_agent_devices(owner_id)
  where revoked_at is null;

create index if not exists whatsapp_agent_devices_owner_seen_idx
  on public.whatsapp_agent_devices(owner_id, last_seen_at desc);

create table if not exists public.whatsapp_agent_pairing_codes (
  id uuid primary key default gen_random_uuid(),
  owner_id uuid not null references auth.users(id) on delete cascade,
  code_hash text not null unique,
  expires_at timestamptz not null,
  used_at timestamptz,
  created_at timestamptz not null default now()
);

create index if not exists whatsapp_agent_pairing_owner_created_idx
  on public.whatsapp_agent_pairing_codes(owner_id, created_at desc);

alter table public.whatsapp_agent_devices enable row level security;
alter table public.whatsapp_agent_pairing_codes enable row level security;

revoke all on public.whatsapp_agent_devices from anon, authenticated;
revoke all on public.whatsapp_agent_pairing_codes from anon, authenticated;
grant all on public.whatsapp_agent_devices to service_role;
grant all on public.whatsapp_agent_pairing_codes to service_role;
