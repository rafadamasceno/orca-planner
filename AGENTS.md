# AGENTS.md

Guidelines for coding agents working in this repository.

## Project overview

`orca-planner` is a `trusted-worker` plugin for Orca that displays and edits Microsoft Planner tasks in both the Orca sidebar panel and a fullscreen interactive dashboard (`Quadro do Planner`) via Microsoft Graph.

- **Architecture and setup:** see `README.md`.
- **Panel ↔ Worker contract:** defined once in `src/protocol.ts` via `declare module 'orca'`.

## Roadmap & phases

| Phase | Scope | Status |
|---|---|---|
| **1. Read-Only** | Delegated Entra sign-in (PKCE), `Tasks.Read` + `offline_access`, `GET`-only Graph client, "My Tasks" sidebar panel, search/filters & on-demand read-only details, local cache, offline/429 fallback, `roster` plan support | Live-validated & published (v0.1.1) |
| **2. Editing** | Upgrade scope to `Tasks.ReadWrite`; move buckets, update progress, priority, title, due date, description, and checklist using ETag (`If-Match`) optimistic concurrency with explicit `409 Conflict` and `412 Precondition Failed` handling | Live-validated & published (v0.2.0) |
| **2.5. Interactive Dashboard** | Fullscreen `Quadro do Planner` (`Quadro` + `Lista`), Planner-style edit modal & drawer, in-memory member names & 48×48 photos (`User.ReadBasic.All`), drag-and-drop synced via `bucketTaskBoardFormat` & bucket ETag, persisted preferences, send-to-sidebar, and Playwright E2E suite | Live-validated & published (v0.3.0) |
| **3. Agents & CLI** | Agnostic local CLI (`planner list/show`); human-in-the-loop approval for any write operation; strict isolation from privileged agents | Planned |

## Architecture & security rules

- **Zero-network UI:** `src/panel.tsx`, `src/board.ts`, and `src/board-model.ts` must never make network calls. All Microsoft Entra and Microsoft Graph requests belong exclusively in the Node worker (`src/worker.ts`, `src/auth.ts`, `src/graph.ts`) behind the typed RPC contract in `src/protocol.ts`.
- **Least privilege (Phase 2 + v0.3.0 interactive dashboard):** Only delegated `Tasks.ReadWrite`, `User.ReadBasic.All` (basic profile names and 48×48 photos in worker memory with graceful `403`/`404` fallback), and `offline_access` are allowed. HTTP mutations are strictly allowlisted to `GET` and `PATCH` on `/planner/tasks/{id}`, `/planner/tasks/{id}/details`, `/planner/tasks/{id}/bucketTaskBoardFormat`, and `/planner/buckets/{id}` (all guarded by `If-Match` ETag; `POST`, `PUT`, and `DELETE` remain forbidden). Automated tests in `src/worker.test.ts` enforce the scope and HTTP allowlist.
- **No broad or application permissions:** Never request broad `*.All` scopes (such as `Tasks.ReadWrite.All`, `Group.Read.All`, `Group.ReadWrite.All`, `User.Read.All`, or `Directory.Read.All`) or application permissions. Only `User.ReadBasic.All` (delegated, basic profile fields, no tenant-wide admin consent) is approved alongside `Tasks.ReadWrite`. Authentication is strictly delegated user sign-in (public client, Authorization Code + PKCE `S256`, no client secret).
- **Untrusted third-party content:** Task titles, descriptions, checklists, and comments are third-party content. Both the sidebar panel and the fullscreen dashboard (`src/board.ts`, using `textContent` / `.value` only — never `innerHTML`) only render them as plain text and send explicit user-initiated field edits; never pass card content to agents that have access to infrastructure or privileged tools.
- **Token & profile hygiene:** Store OAuth tokens exclusively in `secrets:own` (OS keyring), falling back to worker memory only if the keyring is unavailable. Never write tokens to files, logs, or `storage:own`. Keep resolved colleague display names and 48×48 photos (`User.ReadBasic.All`) strictly in worker memory — strip them before persisting snapshots to `storage:own`.
- **Safe Graph pagination:** Always validate that `@odata.nextLink` URLs belong strictly to the `https://graph.microsoft.com` origin before attaching the `Authorization: Bearer` header.

## Validation before finishing

Run all checks below before considering any task complete:

```sh
orca plugin validate . --json
npm run typecheck
orca plugin test . --json
orca plugin check . --json
npm run test:e2e
```

Do not pass `--approve` to Orca plugin loading commands unless explicitly requested by the user.

## Git & commit rules

- Commits must be cryptographically signed. Never use `--no-gpg-sign` or `--no-verify`.
- Never add `Co-authored-by:` lines or any tool/agent attribution (e.g., "Generated with ...", "Co-authored-by: Claude/Codex/Antigravity") to commit messages, PR descriptions, or tags.
- Commit messages must contain only a clear, concise description of the change.
