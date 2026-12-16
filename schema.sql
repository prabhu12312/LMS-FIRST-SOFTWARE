-- Sabrimala Fintech LMS — run this once in Supabase: SQL Editor > New query > Run

-- 1) Staff profiles (one row per login user; id = auth user id)
create table if not exists public.profiles (
  id        uuid primary key references auth.users(id) on delete cascade,
  full_name text not null,
  role      text not null check (role in ('Super Admin','Loan Officer','Credit Analyst','Customer Support')),
  status    text not null default 'Active' check (status in ('Active','Pending','Inactive')),
  created_at timestamptz default now()
);

-- 2) Customers
create sequence if not exists public.customer_seq start 10043;

create table if not exists public.customers (
  id              uuid primary key default gen_random_uuid(),
  customer_code   text unique not null default ('CUS-' || nextval('public.customer_seq')),
  first_name      text not null,
  last_name       text,
  mobile          text not null,
  email           text,
  dob             date,
  gender          text,
  pan             text,
  aadhaar_last4   text,            -- only last 4 digits are stored, never the full number
  kyc_status      text not null default 'Pending' check (kyc_status in ('Pending','Verified','Rejected')),
  cibil           int check (cibil between 300 and 900),
  address         text,
  city            text,
  state           text,
  pin             text,
  employment_type text,
  monthly_income  numeric,
  employer        text,
  created_by      uuid default auth.uid() references auth.users(id),
  created_at      timestamptz default now()
);

-- 3) Helper: role of the logged-in user (only if Active)
create or replace function public.my_role() returns text
language sql stable security definer set search_path = public as $$
  select role from public.profiles where id = auth.uid() and status = 'Active'
$$;

-- 4) Row Level Security — nobody can read or write without a policy
alter table public.profiles  enable row level security;
alter table public.customers enable row level security;

create policy "read own profile"      on public.profiles for select using (id = auth.uid());
create policy "admin reads profiles"  on public.profiles for select using (public.my_role() = 'Super Admin');
create policy "admin manages profiles" on public.profiles for all
  using (public.my_role() = 'Super Admin') with check (public.my_role() = 'Super Admin');

create policy "staff read customers" on public.customers for select
  using (public.my_role() in ('Super Admin','Loan Officer','Credit Analyst','Customer Support'));
create policy "officers add customers" on public.customers for insert
  with check (public.my_role() in ('Super Admin','Loan Officer'));
create policy "officers edit customers" on public.customers for update
  using (public.my_role() in ('Super Admin','Loan Officer'));
create policy "admin deletes customers" on public.customers for delete
  using (public.my_role() = 'Super Admin');

-- 5) FIRST ADMIN: create the user in Authentication > Users (Add user, tick "Auto confirm"),
--    then run this with that user's email:
-- insert into public.profiles (id, full_name, role)
-- select id, 'Prabhat Yadav', 'Super Admin' from auth.users where email = 'YOUR_EMAIL_HERE';
