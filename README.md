# orca-planner

Your Microsoft Planner tasks in the [Orca](https://orca.dev) sidebar, powered by Microsoft Graph.

> **Status: Work in Progress — Phase 1 (Read-Only)**
> The Phase 1 codebase is implemented and verified with zero-network automated tests (`10/10` passing) and Orca visual scenario checks (`fresh` and `cached`). End-to-end live validation against a Microsoft Entra app registration and Microsoft Graph tenant is the next milestone.

---

## Problem & Scope

Microsoft Planner is not a native task source in Orca, and reimplementing the entire Planner web client inside a sidebar plugin is expensive to maintain.

`orca-planner` takes a deliberately focused approach:

- **"My Tasks" view:** lists tasks assigned to the signed-in user (`/me/planner/tasks`), grouped by plan with bucket, status, priority, and due date.
- **Focused filtering:** shows open tasks by default, lets you toggle individual plans on/off, and surfaces `roster` plans (Loop / meeting action items) cleanly.
- **Fast jump to source:** clicking any task opens its plan directly in Planner web.
- **Strict read-only Phase 1:** requests only `Tasks.Read` and sends only `GET` requests — nothing modifies your Planner data yet.

---

## Architecture & Security Model

```text
Panel (src/panel.tsx — zero network)
   │  typed RPC (src/protocol.ts): plugin.request / planner.changed
   ▼
Trusted Worker (src/worker.ts — Node.js)
   ├── src/auth.ts   ──►  login.microsoftonline.com  (OAuth 2.0 + PKCE S256, local loopback)
   ├── src/graph.ts  ──►  graph.microsoft.com/v1.0   (/me/planner/plans, /me/planner/tasks, /buckets)
   ├── secrets:own   ──►  encrypted OAuth tokens (OS keyring, in-memory fallback)
   └── storage:own   ──►  local snapshot cache + hidden plan preferences
```

### Key Design Decisions

- **Zero-network UI isolation:** `src/panel.tsx` never touches the network. All Entra and Graph communication runs inside the Node `trusted-worker` behind a single typed contract in `src/protocol.ts` (`declare module 'orca'`).
- **Zero runtime dependencies:** OAuth 2.0 Authorization Code + PKCE (`S256`) is implemented natively in `src/auth.ts` with `node:crypto` and `node:http` — dual-stack loopback (`127.0.0.1` + optional `::1`) with auto-shutdown, strict GUID validation for client/tenant IDs, HTML-escaped callback responses, refresh token rotation, and deduplicated concurrent token refreshes.
- **Least privilege (enforced by tests):** Phase 1 requests only delegated `Tasks.Read` + `offline_access` (never `*.All`, never application permissions, never tenant-wide admin consent). An automated test in `src/worker.test.ts` asserts that only `GET` requests are issued.
- **Safe Graph pagination:** `src/graph.ts` validates that every `@odata.nextLink` URL resolves strictly to the `https://graph.microsoft.com` origin before requesting a token or attaching the `Authorization: Bearer` header.
- **Offline-first resilience:** uses a *stale-while-revalidate* cache in `storage:own` so the panel opens immediately with the last good snapshot. On network failures or `429`/`503` throttling, the cached snapshot stays visible with a warning banner while respecting `Retry-After`. Buckets are fetched sequentially to avoid Graph rate limits, and `Prefer: include-unknown-enum-members` ensures `roster` plans are classified accurately.
- **Agent-safe trust boundary:** task titles, notes, and comments are untrusted third-party input. The panel only displays them — card content is never passed to agents with access to infrastructure or privileged tools, mitigating prompt injection by design.

---

## Prerequisites: Microsoft Entra App Registration

Create a single-tenant public client app registration once in the Microsoft Entra admin center (`entra.microsoft.com`):

1. **App registrations → New registration**
   - **Name:** `Orca Planner`
   - **Supported account types:** *Accounts in this organizational directory only* (single tenant)
   - **Redirect URI:** platform **Public client/native (mobile & desktop)**, value `http://localhost:43120/callback`
2. **API permissions**
   - Keep only **Microsoft Graph → Delegated → `Tasks.Read`** (the default `User.Read` permission can be removed).
   - **Do not click "Grant admin consent"** — consent is granted individually by the signed-in user on first login.
3. **Authentication**
   - Keep **Allow public client flows** set to **No** (this plugin uses Authorization Code + PKCE, not device code flow).
4. **Enterprise applications → Orca Planner → Properties**
   - Set **Assignment required = Yes** and assign only the users who should be allowed to sign in.
5. Copy the **Application (client) ID** and **Directory (tenant) ID** from the **Overview** page and paste them into the plugin's *Connect* screen.

> For Phase 2 (editing), `Tasks.Read` will be upgraded to `Tasks.ReadWrite` with an explicit re-consent.

---

## Development & Testing

### Prerequisites

- Node.js 22+
- [Orca](https://orca.dev) CLI (`orca`) installed locally

> **Note on `typecheck`:** `tsconfig.json` extends `./.orca/types/tsconfig.json`, which is generated locally by running `orca plugin types` (from the Orca CLI) and is intentionally excluded from Git (`.orca/` is gitignored). Run `orca plugin types` before running `npm run typecheck`.

> **Note on `trusted-worker` plugins:** Because this plugin runs a Node.js worker process to talk to Microsoft Entra and Microsoft Graph, you must enable **full-access plugins** in Orca settings (disabled by default) and explicitly approve the requested capabilities (`storage:own`, `secrets:own`, `settings:own`) when loading it.

### Commands

```sh
npm install                       # installs only typescript and @types/node
orca plugin validate . --json     # validates orca-plugin.json against the Orca v2 schema
npm run typecheck                 # TypeScript strict check (requires .orca/types via `orca plugin types`)
orca plugin test . --json         # runs panel and worker tests with mocked fetch (zero network)
orca plugin check . --json        # validates manifest and renders panel scenarios (src/panel.check.ts)
orca plugin dev load . --json     # loads the plugin in Orca (prompts for trusted-worker approval)
orca plugin open local.planner --panel planner
```

---

## Plugin Capabilities & Data Access

| Capability / Host | Purpose |
|---|---|
| `secrets:own` | Encrypted OAuth tokens (OS keyring; falls back to worker memory if unavailable) |
| `storage:own` | Last good task snapshot for offline fallback and hidden plan preferences |
| `settings:own` | `clientId`, `tenantId`, `refreshMinutes` (5–120), `redirectPort` (default `43120`) |
| `login.microsoftonline.com` | OAuth 2.0 PKCE authorization and token refresh (worker only) |
| `graph.microsoft.com` | Read-only Planner API queries (worker only) |

**Privacy:** This plugin collects zero telemetry or analytics. OAuth tokens remain encrypted locally (`secrets:own`) and network traffic is sent exclusively to `login.microsoftonline.com` and `graph.microsoft.com`.

---

## Roadmap

| Phase | Scope | Status |
|---|---|---|
| **1. Read-Only** | Delegated Entra PKCE login, `Tasks.Read` + `GET`-only Graph client, "My Tasks" sidebar panel, plan toggles, `roster` plan support, local cache & offline/429 fallback, offline unit/visual tests | **In progress (WIP)** — core built & mock-tested; live Entra validation next |
| **2. Editing** | Upgrade to `Tasks.ReadWrite`; update progress, bucket, title, due date, and checklist using ETag (`If-Match`) optimistic concurrency with explicit `409 Conflict` and `412 Precondition Failed` recovery | Planned |
| **3. Agents & CLI** | Agnostic local CLI (`planner list`, `planner show`); strict isolation from privileged agents; mandatory human-in-the-loop approval before any write action | Planned |

---

## License

[MIT](./LICENSE)

---

*Note: While the documentation, architecture guidelines, and repository metadata are in English, some internal UI labels, error messages, and code comments are still being standardized from `pt-BR` to English in upcoming commits.*

*Microsoft Planner, Microsoft Graph, and Microsoft Entra are trademarks of Microsoft Corporation. This project is an independent open-source plugin and is not affiliated with or endorsed by Microsoft or Orca.*
