# Sabrimala Fintech — Loan Management System

Single-page LMS (`public/index.html`) deployed on Vercel. Works in two modes:

- **Demo mode** (default): no database; data lives only in the browser. Login `admin` (see source for demo hash).
- **Live mode**: real login + saved customers using Supabase.

## Deployment structure

- `public/` — deployable static website.
- `supabase/schema.sql` — database setup and row-level security policies.
- `vercel.json` — Vercel output configuration.

## Go live in 5 steps

1. Create a free project at https://supabase.com (region: Mumbai).
2. **SQL Editor** → paste all of `supabase/schema.sql` → **Run**.
3. **Authentication → Users → Add user** (tick *Auto confirm*). Then run the last `insert into public.profiles ...` block from `supabase/schema.sql` with that email to make yourself Super Admin.
4. **Project Settings → API**: copy *Project URL* and *anon public key* into `window.LMS_CONFIG` near the top of `public/index.html`.
5. Commit and push to `main`. Vercel deploys the `public/` folder automatically.

Add more staff the same way (Authentication → Add user, then insert a `profiles` row with their role).

## Security notes
- Never put the `service_role` key in this file. Only the `anon` key is allowed (it is public by design; Row Level Security protects data).
- Aadhaar is saved as last 4 digits only; bank account numbers are not saved.
- Still static/demo for now: dashboard KPIs, loans, disbursements, repayments, reports.
