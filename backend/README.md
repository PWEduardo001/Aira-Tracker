# WISER Goals — Backend

A complete REST backend + persistence layer for the **WISER Goals** app: an
identity-driven goal tracker built on the **W·I·S·E·R** chain.

| Stage | Meaning | Entities |
|-------|---------|----------|
| **W** | Who (identity) | identities, gratitudes, gifts, passions |
| **I** | Inspiration (goals) | goals (with affirmation + fear breakthrough) |
| **S** | Strategy | strategies, challenges |
| **E** | Execution | habits (+ daily logs), key actions, tasks |
| **R** | Review | victories, daily logs, weekly reviews |

Everything is scoped to a **user** and organised inside **cycles** (90-day arcs).

---

## Why zero dependencies

The whole backend runs on the **Node.js standard library** — no `npm install`
required:

- **`node:http`** — HTTP server + a tiny pattern router
- **`node:sqlite`** — real SQLite persistence (`DatabaseSync`, Node ≥ 22.5)
- **`node:crypto`** — id + token generation

It starts with a single command and runs anywhere Node 22 is available.

---

## Quick start

```bash
cd backend

# 1. (optional) configure — defaults work out of the box
cp .env.example .env

# 2. create the schema + demo user, then load the sample data
npm run seed

# 3. run it
npm start
```

Then open:

- **App** — http://localhost:4000/  (the WISER frontend, served live from the API)
- **API health** — http://localhost:4000/api/health
- **Full app state** — http://localhost:4000/api/bootstrap

Other scripts:

| Command | Description |
|---------|-------------|
| `npm start` | Start the server (auto-applies migrations + ensures the demo user) |
| `npm run dev` | Start with `--watch` (restarts on file changes) |
| `npm run migrate` | Apply `schema.sql` (idempotent) |
| `npm run seed` | Wipe + reload the demo user's sample data |
| `npm run reset` | Delete the database file and re-create the schema |
| `npm test` | Run the integration test suite (in-memory DB) |

---

## Architecture

```
backend/
├── public/                 # the WISER frontend (served statically)
│   ├── api.js              #   → window.WiserAPI fetch client
│   └── data.jsx            #   → hydrates window globals from /api/bootstrap
├── src/
│   ├── server.js           # entry point (migrate + ensure demo user + listen)
│   ├── app.js              # request pipeline: CORS, auth, routing, static
│   ├── router.js           # tiny method+path router ("/x/:id")
│   ├── static.js           # safe static file server
│   ├── config.js           # env config + minimal .env loader
│   ├── db/
│   │   ├── schema.sql      # full DDL
│   │   ├── index.js        # connection + query helpers (get/all/run/tx)
│   │   ├── migrate.js      # applies schema.sql
│   │   ├── seed.js         # sample data (Justin / Spring 2026 cycle)
│   │   └── reset.js        # drop + recreate
│   ├── lib/                # errors, ids, time, validation, http helpers
│   ├── middleware/auth.js  # token → user resolution
│   ├── repositories/
│   │   ├── resource.js     # declarative CRUD factory (validation/scoping)
│   │   ├── resources.js    # one definition per entity
│   │   └── users.js        # accounts + tokens
│   ├── services/appState.js# aggregates: today / overview / stats / bootstrap
│   └── routes/             # route registration (resources + aggregates + meta)
└── tests/run.js            # zero-dep integration tests
```

Each entity is declared once (table + typed fields) and the **resource factory**
generates a fully validated, user-scoped CRUD repository — timestamps, type
coercion (bool/date/json), enum + range checks, referential-integrity checks,
and ordering all handled consistently.

---

## Authentication

Token-based, kept deliberately simple for a single-user planning app.

Send the token any of these ways:

```
Authorization: Bearer <token>
X-API-Key: <token>
?token=<token>
```

- The seeder creates a **demo user** (`justin@wiser.app`) with the token
  `wiser-demo-token` (override via `DEMO_TOKEN`).
- With `REQUIRE_AUTH=false` (default), requests **without** a token resolve to
  the demo user, so the bundled frontend works with no auth wiring.
- A **wrong** token is always rejected with `401`, regardless of the setting.
- Set `REQUIRE_AUTH=true` to require a valid token on every `/api` request.

---

## API reference

All responses are JSON. Collection/item endpoints wrap payloads in `{ "data": … }`.
Errors use `{ "error": { "code", "message", "details? } }`.

### Meta

| Method | Path | Description |
|--------|------|-------------|
| GET | `/api/health` | Liveness + version (no auth) |
| GET | `/api/version` | Service name + version (no auth) |
| GET | `/api/me` | The current (or demo) user |

### Aggregates (read-only, compose whole screens)

| Method | Path | Description |
|--------|------|-------------|
| GET | `/api/today` | Today dashboard (identity of the day, affirmation, habits, actions, tasks) |
| GET | `/api/cycle-overview` | Active cycle: W·I·S·E·R stage progress + stats |
| GET | `/api/cycles/:id/overview` | Same, for a specific cycle |
| GET | `/api/stats/victories` | Victory archive stats (totals, streaks, strongest identity) |
| GET | `/api/profile` | Grouped gratitudes / gifts / passions (+ top picks) |
| GET | `/api/bootstrap` | Entire app state in the legacy `data.jsx` shape |

### Resource collections (full CRUD)

Each supports: `GET` (list, with `?field=` filters), `POST` (create),
`GET /:id`, `PATCH /:id` (and `PUT`), `DELETE /:id`.

| Resource | Path | Filters |
|----------|------|---------|
| Cycles | `/api/cycles` | `status` |
| Identities | `/api/identities` | `cycleId` |
| Profile items | `/api/profile-items` | `kind`, `cycleId` |
| Goals | `/api/goals` | `cycleId`, `identityId`, `status` |
| Strategies | `/api/strategies` | `goalId`, `status` |
| Challenges | `/api/challenges` | `goalId`, `type` |
| Habits | `/api/habits` | `goalId`, `active` |
| Habit logs | `/api/habit-logs` | `habitId`, `date` |
| Actions | `/api/actions` | `goalId`, `status`, `scheduledDate` |
| Tasks | `/api/tasks` | `goalId`, `done` |
| Victories | `/api/victories` | `cycleId`, `identityId`, `type`, `favorite` |
| Daily logs | `/api/daily-logs` | `cycleId`, `date` |
| Weekly reviews | `/api/weekly-reviews` | `cycleId`, `complete` |

### Nested + helper routes

| Method | Path | Description |
|--------|------|-------------|
| GET / POST | `/api/goals/:goalId/strategies` | Strategies for a goal |
| GET / POST | `/api/goals/:goalId/challenges` | Challenges for a goal |
| GET / POST | `/api/habits/:habitId/logs` | A habit's completion log |
| POST | `/api/habits/:habitId/toggle` | Toggle today's completion (updates streak) |

### Examples

```bash
# List active goals tied to an identity
curl "http://localhost:4000/api/goals?identityId=id-2&status=Active"

# Create a goal
curl -X POST http://localhost:4000/api/goals \
  -H 'Content-Type: application/json' \
  -d '{"title":"Read 12 books","identityId":"id-1","cycleId":"cy-spring-2026","deadline":"2026-12-31"}'

# Update progress
curl -X PATCH http://localhost:4000/api/goals/g-1 -H 'Content-Type: application/json' -d '{"progress":45}'

# Mark today's habit done
curl -X POST http://localhost:4000/api/habits/h-1/toggle -d '{}'

# Claim a victory
curl -X POST http://localhost:4000/api/victories \
  -H 'Content-Type: application/json' \
  -d '{"text":"Said no to the late meeting","identityId":"id-2","type":"Breakthrough"}'
```

---

## Validation & errors

| Status | Meaning |
|--------|---------|
| `400 bad_request` | Malformed body / bad reference id |
| `401 unauthorized` | Missing/invalid token (when required) |
| `404 not_found` | Unknown route or resource |
| `405 method_not_allowed` | Path exists, method doesn't |
| `422 validation_failed` | Field errors (see `error.details[]`) |

Validation example:

```json
{
  "error": {
    "code": "validation_failed",
    "message": "One or more fields are invalid",
    "details": [
      { "field": "title", "message": "is required" },
      { "field": "progress", "message": "must be <= 100" }
    ]
  }
}
```

---

## Frontend integration

The original prototype hard-coded its data in `public/data.jsx`. It now:

1. Loads `public/api.js`, exposing **`window.WiserAPI`** (a full fetch client).
2. Calls **`window.bootstrapData()`** which fetches `GET /api/bootstrap` and
   populates the `window` globals (`GOALS`, `IDENTITIES`, …) the pages already
   use — then mounts the React app.
3. Falls back to the bundled offline sample if the API is unreachable, so the
   prototype still renders from disk.

The seed deliberately reuses the prototype's original ids (`id-1`, `g-1`, …) so
every hard-coded reference in the UI keeps working against live data.

To point the frontend at a remote API, set before load (e.g. in `index.html`):

```html
<script>
  window.WISER_API_BASE  = "https://api.example.com";
  window.WISER_API_TOKEN = "wiser-demo-token";
</script>
```

---

## Data model

```
users ──< cycles ──< identities ──< goals ──< strategies
                  │             │         ├──< challenges
                  │             │         ├──< habits ──< habit_logs
                  │             │         ├──< actions
                  │             │         └──< tasks
                  ├──< profile_items (gratitude | gift | passion)
                  ├──< victories         (→ identity)
                  ├──< daily_logs
                  └──< weekly_reviews
```

See `src/db/schema.sql` for the authoritative definitions.

---

## Testing

```bash
npm test
```

Boots the real request handler against an in-memory database and exercises the
API over HTTP — meta, seeded data, cycle-progress math, the bootstrap shape, the
Today dashboard, victory stats, the full CRUD lifecycle, validation/integrity,
habit-streak toggling, auth, and routing edge cases.
