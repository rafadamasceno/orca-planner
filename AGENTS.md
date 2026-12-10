# AGENTS.md

Guidelines for coding agents working in this repository.

## Project overview

`orca-planner` is a `trusted-worker` plugin for Orca that displays Microsoft Planner tasks assigned to the signed-in user in the Orca sidebar via Microsoft Graph.

- **Architecture and setup:** see `README.md`.
- **Panel ↔ Worker contract:** defined once in `src/protocol.ts` via `declare module 'orca'`.

## Roadmap & phases

| Phase | Scope | Status |
|---|---|---|
| **1. Read-Only** | Delegated Entra sign-in (PKCE), `Tasks.Read` + `offline_access`, `GET`-only Graph client, "My Tasks" sidebar panel, search/filters & on-demand read-only details, local cache, offline/429 fallback, `roster` plan support | Live-validated & published (v0.1.1) |
| **2. Editing** | Upgrade scope to `Tasks.ReadWrite`; move buckets, update progress, priority, title, due date, description, and checklist using ETag (`If-Match`) optimistic concurrency with explicit `409 Conflict` and `412 Precondition Failed` handling | Live-validated (`feat/phase2-editing`) |
| **3. Agents & CLI** | Agnostic local CLI (`planner list/show`); human-in-the-loop approval for any write operation; strict isolation from privileged agents | Planned |

## Architecture & security rules

- **Zero-network panel:** `src/panel.tsx` must never make network calls. All Microsoft Entra and Microsoft Graph requests belong exclusively in the Node worker (`src/worker.ts`, `src/auth.ts`, `src/graph.ts`) behind the typed RPC contract in `src/protocol.ts`.
- **Least privilege (Phase 2):** Only `Tasks.ReadWrite` + `offline_access` and `GET`/`PATCH` (strictly `/planner/tasks/{id}` and `/planner/tasks/{id}/details` with `If-Match` ETag) are allowed in Phase 2. Automated tests in `src/worker.test.ts` enforce the scope and HTTP allowlist. Do not request broad `*.All` task scopes or delete tasks without explicit approval.
- **No broad or application permissions:** Never request `*.All` scopes (e.g., `Tasks.ReadWrite.All`, `Group.Read.All`) or application permissions. Authentication is strictly delegated user sign-in (public client, Authorization Code + PKCE `S256`, no client secret).
- **Untrusted third-party content:** Task titles, descriptions, and comments are third-party content. The panel only renders and sends explicit user-initiated field edits; never pass card content to agents that have access to infrastructure or privileged tools.
- **Token hygiene:** Store OAuth tokens exclusively in `secrets:own` (OS keyring), falling back to worker memory only if the keyring is unavailable. Never write tokens to files, logs, or `storage:own`.
- **Safe Graph pagination:** Always validate that `@odata.nextLink` URLs belong strictly to the `https://graph.microsoft.com` origin before attaching the `Authorization: Bearer` header.

## Validation before finishing

Run all checks below before considering any task complete:

```sh
npm run typecheck
orca plugin test . --json
orca plugin check . --json
```

Do not pass `--approve` to Orca plugin loading commands unless explicitly requested by the user.

## Git & commit rules

- Commits must be cryptographically signed. Never use `--no-gpg-sign` or `--no-verify`.
- Never add `Co-authored-by:` lines or any tool/agent attribution (e.g., "Generated with ...", "Co-authored-by: Claude/Codex/Antigravity") to commit messages, PR descriptions, or tags.
- Commit messages must contain only a clear, concise description of the change.
