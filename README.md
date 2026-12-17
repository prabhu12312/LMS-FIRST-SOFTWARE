# Sabrimala Fintech — Loan Management System

Single-page LMS (`public/index.html`) served by a Next.js app and deployed on Vercel. Works in two modes:

- **Demo mode** (default): no database; data lives only in the browser. Login `admin` (see source for demo hash).
- **Live mode**: real login + saved customers using Supabase.

## Deployment structure

- `app/` — Next.js App Router entry point.
- `public/` — existing LMS frontend, retained at `/index.html`.
- `utils/supabase/` — Supabase browser, server, and session-refresh clients.
- `supabase/schema.sql` — database setup and row-level security policies.
- `proxy.ts` — refreshes Supabase sessions on requests.

## Go live in 5 steps

1. Install dependencies with `npm install`.
2. Create a free project at https://supabase.com (region: Mumbai).
3. **SQL Editor** → paste all of `supabase/schema.sql` → **Run**.
4. **Authentication → Users → Add user** (tick *Auto confirm*). Then run the last `insert into public.profiles ...` block from `supabase/schema.sql` with that email to make yourself Super Admin.
5. Root `.env.local` contains the Supabase project URL and publishable key for local Next.js development. Set the same `NEXT_PUBLIC_SUPABASE_URL` and `NEXT_PUBLIC_SUPABASE_PUBLISHABLE_KEY` values in Vercel’s project environment variables for deployment. Vercel now builds the Next.js app from the repository root.

Run locally with `npm run dev`. The home route opens the existing LMS at `/index.html`.
The environment variables configure the Next.js Supabase helpers. The existing LMS page still uses its browser-based Supabase configuration; the proxy refreshes cookie-based sessions for Next.js routes.

Add more staff the same way (Authentication → Add user, then insert a `profiles` row with their role).

## Security notes
- Never put a `service_role` or secret key in this file. The publishable/anon key is intended for browser use; Row Level Security protects database data.
- The current live database integration stores staff profiles and customers. Loans, disbursements, repayments, reports, and dashboard figures remain demo data.
- Aadhaar is saved as last 4 digits only; bank account numbers are not saved.
- Still static/demo for now: dashboard KPIs, loans, disbursements, repayments, reports.
