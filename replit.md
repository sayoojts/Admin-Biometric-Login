# Admin Portal

A standalone admin portal for viewing biometric attendance reports from eTimeOffice and managing the admin account.

## Run & Operate

- `pnpm --filter @workspace/api-server run dev` — run the API server (port 8080)
- `pnpm --filter @workspace/admin-app run dev` — run the frontend (port assigned via workflow)
- `pnpm run typecheck` — full typecheck across all packages
- `pnpm run build` — typecheck + build all packages
- `pnpm --filter @workspace/api-spec run codegen` — regenerate API hooks and Zod schemas from the OpenAPI spec
- `pnpm --filter @workspace/db run push` — push DB schema changes (dev only)

## Stack

- pnpm workspaces, Node.js 24, TypeScript 5.9
- Frontend: React + Vite, Wouter routing, TanStack Query, Tailwind CSS, shadcn/ui
- API: Express 5 with express-session + connect-pg-simple
- DB: PostgreSQL + Drizzle ORM
- Auth: scrypt password hashing, session-based auth
- Validation: Zod (`zod/v4`), `drizzle-zod`
- API codegen: Orval (from OpenAPI spec)
- Build: esbuild (CJS bundle)

## Where things live

- `lib/api-spec/openapi.yaml` — OpenAPI spec (source of truth for all API contracts)
- `lib/db/src/schema/users.ts` — users table definition
- `artifacts/api-server/src/routes/` — Express route handlers
- `artifacts/api-server/src/lib/auth.ts` — scrypt hash/verify helpers
- `artifacts/admin-app/src/` — React frontend

## Architecture decisions

- Single admin user only — no multi-user auth system
- Session-based auth via express-session + connect-pg-simple (sessions stored in Postgres)
- Biometric data is fetched live from eTimeOffice API (no caching/storing)
- Basic Auth for eTimeOffice: base64(`CORP_ID:USERNAME:PASSWORD:true`)
- Frontend routing: single auth guard in `AppRoutes` — no nested ProtectedRoute pattern

## Product

- Login page with username/password authentication
- Biometric report viewer: filter by employee code + date range, view summary cards and data table, export CSV
- Account page: update display name and password
- Sidebar navigation with logout

## User preferences

_Populate as you build — explicit user instructions worth remembering across sessions._

## Gotchas

- After changing `lib/db/src/schema/`, always run `pnpm run typecheck:libs` before building the api-server (the libs are composite and must be rebuilt)
- The eTimeOffice API response shape varies — see `artifacts/api-server/src/routes/biometric.ts` for the field normalization logic
- `customFetch` in api-client-react does NOT add `credentials: 'include'` — session cookies work because frontend and API share the same proxy domain (same origin)
- Do NOT use nested `ProtectedRoute` patterns with `useGetCurrentUser` in child components — call the hook once at the top-level `AppRoutes` to avoid render loops
- Default admin: username `admin`, password `Welcome@001`

## Pointers

- See the `pnpm-workspace` skill for workspace structure, TypeScript setup, and package details
