create table if not exists public.pdf_excel_licenses (
  id uuid primary key default gen_random_uuid(),
  license_key text unique not null,
  customer_email text,
  plan text not null default '1 Year',
  is_active boolean not null default true,
  machine_id text,
  activated_at timestamptz,
  expires_at timestamptz,
  created_at timestamptz not null default now()
);

alter table public.pdf_excel_licenses enable row level security;
