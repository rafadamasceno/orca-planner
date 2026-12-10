# orca-planner

[English (en-US)](#en-us) · [Português (pt-BR)](#pt-br)

![Orca Planner — Microsoft Planner tasks in the Orca sidebar](./images/cover.png)

<a id="en-us"></a>

Your Microsoft Planner tasks in the [Orca](https://orca.dev) sidebar, powered by Microsoft Graph.

> **Status: Active Development — Phase 1 Live-Validated (`v0.1.1`) · Phase 2 Editing Live-Validated (`feat/phase2-editing`)**
> Phase 1 (`v0.1.1`) is published and verified end-to-end against Microsoft Entra and Graph. Phase 2 upgrades the delegated scope to `Tasks.ReadWrite` + `offline_access` and adds incremental task editing (status, bucket, priority, title, due date, description, and interactive checklist) with `If-Match` ETag concurrency and `409`/`412` conflict recovery, alongside zero-network automated tests (`41/41` passing) and Orca visual checks (`fresh` and `cached`).

---

## Problem & Scope

Microsoft Planner is not a native task source in Orca, and reimplementing the entire Planner web client inside a sidebar plugin is expensive to maintain.

`orca-planner` takes a deliberately focused approach:

- **"My Tasks" view:** loads tasks from visible plans (`/planner/plans/{id}/tasks`) alongside `/me/planner/tasks`, grouped by plan with bucket, status, priority, due date, and checklist progress.
- **Focused filtering:** shows your assigned and unassigned tasks (such as personal plans and team backlog) by default, lets you switch to team tasks, search by title/bucket/plan, filter by status or priority, toggle individual plans on/off, and surface `roster` plans (Loop / meeting action items) cleanly.
- **On-demand details, editing & fast jump:** inspect and edit task status, bucket, priority, title, due date, description, and checklist (`/planner/tasks/{id}` and `/details`) directly inside Orca or jump straight to its plan in Planner web.
- **Optimistic-concurrency Phase 2 writes:** requests delegated `Tasks.ReadWrite` + `offline_access` (never `*.All`) and restricts mutations to `PATCH` with `If-Match` ETag headers and automatic `409 Conflict` / `412 Precondition Failed` server reload recovery.

---

## Architecture & Security Model

```text
Panel (src/panel.tsx — zero network)
   │  typed RPC (src/protocol.ts): plugin.request / planner.changed
   ▼
Trusted Worker (src/worker.ts — Node.js)
   ├── src/auth.ts   ──►  login.microsoftonline.com  (OAuth 2.0 + PKCE S256, local loopback)
   ├── src/graph.ts  ──►  graph.microsoft.com/v1.0   (/me/planner/plans, /me/planner/tasks, /plans/{id}/tasks, /buckets, /details)
   ├── secrets:own   ──►  encrypted OAuth tokens (OS keyring, in-memory fallback)
   └── storage:own   ──►  local snapshot cache + hidden plan preferences
```

### Key Design Decisions

- **Zero-network UI isolation:** `src/panel.tsx` never touches the network. All Entra and Graph communication runs inside the Node `trusted-worker` behind a single typed contract in `src/protocol.ts` (`declare module 'orca'`).
- **Zero runtime dependencies:** OAuth 2.0 Authorization Code + PKCE (`S256`) is implemented natively in `src/auth.ts` with `node:crypto` and `node:http` — dual-stack loopback (`127.0.0.1` + optional `::1`) with auto-shutdown, strict GUID validation for client/tenant IDs, HTML-escaped callback responses, refresh token rotation, and deduplicated concurrent token refreshes.
- **Least privilege (enforced by tests):** Phase 2 requests only delegated `Tasks.ReadWrite` + `offline_access` (never `*.All`, never application permissions, never tenant-wide admin consent). Automated tests in `src/worker.test.ts` assert that only `GET` and ETag-guarded `PATCH` (`/planner/tasks/{id}` and `/details`) requests are issued.
- **Optimistic concurrency safety:** Every `PATCH` sends the resource's latest `@odata.etag` in `If-Match`, automatically re-fetches `/planner/tasks/{id}` or `/details` after edits and on `409`/`412` conflicts, and surfaces a recovery notice instead of silently overwriting newer Planner changes.
- **Safe Graph pagination:** `src/graph.ts` validates that every `@odata.nextLink` URL resolves strictly to the `https://graph.microsoft.com` origin before requesting a token or attaching the `Authorization: Bearer` header.
- **Offline-first resilience:** uses a *stale-while-revalidate* cache in `storage:own` so the panel opens immediately with the last good snapshot. On network failures or `429`/`503` throttling, the cached snapshot stays visible with a warning banner while respecting `Retry-After`. Buckets are fetched sequentially to avoid Graph rate limits, and `Prefer: include-unknown-enum-members` ensures `roster` plans are classified accurately.
- **Agent-safe trust boundary:** task titles, notes, and comments are untrusted third-party input. The panel only displays them and sends explicit user-triggered edits — card content is never passed to agents with access to infrastructure or privileged tools, mitigating prompt injection by design.

---

## Prerequisites: Microsoft Entra App Registration

Create a single-tenant public client app registration once in the Microsoft Entra admin center (`entra.microsoft.com`):

1. **App registrations → New registration**
   - **Name:** `Orca Planner`
   - **Supported account types:** *Accounts in this organizational directory only* (single tenant)
   - **Redirect URI:** platform **Public client/native (mobile & desktop)**, value `http://localhost:43120/callback`
2. **API permissions**
   - Keep **Microsoft Graph → Delegated → `Tasks.ReadWrite`** (with `offline_access`; the default `User.Read` permission can be removed).
   - **Do not click "Grant admin consent"** — consent is granted individually by the signed-in user on first login (and users upgrading from Phase 1 should disconnect and sign in again to consent `Tasks.ReadWrite`).
3. **Authentication**
   - Keep **Allow public client flows** set to **No** (this plugin uses Authorization Code + PKCE, not device code flow).
4. **Enterprise applications → Orca Planner**
   - Under **Properties**, set **Assignment required = Yes** and save.
   - Under **Users and groups**, assign only the users who should be allowed to sign in (including your own account, otherwise Entra blocks sign-in with `AADSTS50105`).
5. Copy the **Application (client) ID** and **Directory (tenant) ID** from the **Overview** page and paste them into the plugin's *Connect* screen.

> Existing Phase 1 installs with cached `Tasks.Read` tokens will display a reconnect warning inside card details until disconnected and re-consented with `Tasks.ReadWrite`.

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
| `graph.microsoft.com` | Planner API reads (`GET`) and ETag-guarded edits (`PATCH` with `If-Match`) (worker only) |

**Privacy:** This plugin collects zero telemetry or analytics. OAuth tokens remain encrypted locally (`secrets:own`) and network traffic is sent exclusively to `login.microsoftonline.com` and `graph.microsoft.com`.

---

## Roadmap

| Phase | Scope | Status |
|---|---|---|
| **1. Read-Only** | Delegated Entra PKCE login, `Tasks.Read` + `GET`-only Graph client, "My Tasks" sidebar panel, search/filters & on-demand read-only details, plan toggles, `roster` plan support, local cache & offline/429 fallback, offline unit/visual tests | **Live-validated & published (`v0.1.1`)** — verified end-to-end against Entra & Graph |
| **2. Editing** | Upgrade to `Tasks.ReadWrite`; update progress, priority, bucket, title, due date, description, and checklist using ETag (`If-Match`) optimistic concurrency with explicit `409 Conflict` and `412 Precondition Failed` recovery | **Live-validated (`feat/phase2-editing`)** — verified end-to-end against Entra & Graph |
| **3. Agents & CLI** | Agnostic local CLI (`planner list`, `planner show`); strict isolation from privileged agents; mandatory human-in-the-loop approval before any write action | Planned |

---

## License

[MIT](./LICENSE)

*Note: Internal UI labels, error messages, settings descriptions, and code comments are currently in Brazilian Portuguese (pt-BR); full English localization is planned for a future update.*

*Microsoft Planner, Microsoft Graph, and Microsoft Entra are trademarks of Microsoft Corporation. This project is an independent open-source plugin and is not affiliated with or endorsed by Microsoft or Orca.*

---

<a id="pt-br"></a>

## Português (Brasil)

[Voltar para English (en-US)](#en-us)

Suas tarefas do Microsoft Planner na barra lateral do [Orca](https://orca.dev), via Microsoft Graph.

> **Status: Desenvolvimento ativo — Fase 1 validada ao vivo (`v0.1.1`) · Fase 2 de edição validada ao vivo (`feat/phase2-editing`)**
> A Fase 1 (`v0.1.1`) está publicada e validada ponta a ponta no Entra e no Graph. A Fase 2 evolui o escopo delegado para `Tasks.ReadWrite` + `offline_access` e adiciona edição incremental dos cards (status, bucket, prioridade, título, prazo, descrição e checklist interativo) com concorrência otimista via ETag (`If-Match`) e recuperação explícita em `409`/`412`, além de testes automatizados sem rede (`41/41` passando) e checagens visuais no Orca (`fresh` e `cached`).

### Problema e escopo

O Microsoft Planner não é uma fonte nativa de tarefas no Orca, e reimplementar todo o cliente web do Planner dentro de um plugin de barra lateral tem alto custo de manutenção.

O `orca-planner` adota um recorte intencionalmente enxuto:

- **Visão "Meus cards":** lê as tarefas dos planos visíveis (`/planner/plans/{id}/tasks`) junto com `/me/planner/tasks`, agrupadas por plano com bucket, status, prioridade, prazo e progresso do checklist.
- **Filtros objetivos:** exibe por padrão seus cards e os cards sem responsável (como planos pessoais e backlog), permite alternar para os cards da equipe, buscar por título/bucket/plano, filtrar por status ou prioridade, ativar/ocultar planos individualmente e trata planos `roster` (itens de ação de reuniões / Loop) de forma limpa.
- **Detalhes sob demanda, edição e acesso rápido:** inspecione e edite status, bucket, prioridade, título, prazo, descrição e checklist (`/planner/tasks/{id}` e `/details`) diretamente no Orca ou abra o respectivo plano no Planner web.
- **Fase 2 segura com concorrência otimista:** solicita apenas `Tasks.ReadWrite` + `offline_access` delegados (nunca `*.All`) e restringe alterações a `PATCH` com cabeçalho `If-Match` (ETag) e recarregamento automático em `409 Conflict` / `412 Precondition Failed`.

### Arquitetura e modelo de segurança

```text
Painel (src/panel.tsx — zero rede)
   │  RPC tipado (src/protocol.ts): plugin.request / planner.changed
   ▼
Trusted Worker (src/worker.ts — Node.js)
   ├── src/auth.ts   ──►  login.microsoftonline.com  (OAuth 2.0 + PKCE S256, loopback local)
   ├── src/graph.ts  ──►  graph.microsoft.com/v1.0   (/me/planner/plans, /me/planner/tasks, /plans/{id}/tasks, /buckets, /details)
   ├── secrets:own   ──►  tokens OAuth cifrados (chaveiro do SO, fallback em memória)
   └── storage:own   ──►  cache local do último snapshot + preferências de planos ocultos
```

#### Principais decisões de design

- **Isolamento de UI sem rede:** `src/panel.tsx` nunca acessa a rede. Toda comunicação com Microsoft Entra e Microsoft Graph acontece dentro do `trusted-worker` em Node por trás de um contrato único e tipado em `src/protocol.ts` (`declare module 'orca'`).
- **Zero dependências de runtime:** o fluxo OAuth 2.0 Authorization Code + PKCE (`S256`) é implementado nativamente em `src/auth.ts` com `node:crypto` e `node:http` — loopback dual-stack (`127.0.0.1` + `::1` opcional) com desligamento automático, validação estrita de GUID para client/tenant ID, respostas HTML escapadas no callback, rotação de refresh token e deduplicação de renovações concorrentes.
- **Menor privilégio (garantido por testes):** a Fase 2 solicita apenas `Tasks.ReadWrite` + `offline_access` delegados (nunca `*.All`, nunca permissões de aplicação, nunca admin consent para o tenant inteiro). Testes automatizados em `src/worker.test.ts` garantem que apenas `GET` e `PATCH` protegidos por ETag (`/planner/tasks/{id}` e `/details`) são emitidos.
- **Concorrência otimista com ETag:** todo `PATCH` envia o `@odata.etag` mais recente em `If-Match`, relê o recurso após salvar ou em conflitos `409`/`412` e exibe aviso para evitar sobrescrever alterações feitas no Planner web.
- **Paginação segura no Graph:** `src/graph.ts` valida que toda URL `@odata.nextLink` resolve estritamente para a origem `https://graph.microsoft.com` antes de solicitar token ou anexar o cabeçalho `Authorization: Bearer`.
- **Resiliência offline-first:** usa cache *stale-while-revalidate* em `storage:own` para que o painel abra imediatamente com o último snapshot válido. Em falhas de rede ou throttling `429`/`503`, o snapshot em cache permanece visível com um banner de aviso respeitando `Retry-After`. Os buckets são buscados em sequência para evitar limites de taxa do Graph, e `Prefer: include-unknown-enum-members` garante a classificação correta de planos `roster`.
- **Fronteira de confiança segura para agentes:** títulos, notas e comentários das tarefas são entrada de terceiros não confiável. O painel apenas os exibe e envia edições explícitas do usuário — o conteúdo dos cards nunca é enviado a agentes com acesso a infraestrutura ou ferramentas privilegiadas, mitigando prompt injection por design.

### Pré-requisitos: Registro de App no Microsoft Entra

Crie um registro de aplicativo cliente público de locatário único (*single-tenant*) no centro de administração do Microsoft Entra (`entra.microsoft.com`):

1. **App registrations (Registros de aplicativo) → New registration (Novo registro)**
   - **Nome:** `Orca Planner`
   - **Tipos de conta com suporte:** *Somente contas neste diretório organizacional* (single tenant)
   - **Redirect URI:** plataforma **Cliente público/nativo (móvel e área de trabalho)**, valor `http://localhost:43120/callback`
2. **API permissions (Permissões de API)**
   - Mantenha **Microsoft Graph → Delegadas → `Tasks.ReadWrite`** (com `offline_access`; a permissão padrão `User.Read` pode ser removida).
   - **Não clique em "Grant admin consent"** — o consentimento é concedido individualmente pelo usuário autenticado no primeiro login (quem migrar da Fase 1 deve desconectar e entrar novamente para consentir `Tasks.ReadWrite`).
3. **Authentication (Autenticação)**
   - Mantenha **Allow public client flows** (*Permitir fluxos de cliente público*) como **No** (este plugin usa Authorization Code + PKCE, não device code flow).
4. **Enterprise applications (Aplicativos empresariais) → Orca Planner**
   - Em **Properties (Propriedades)**, defina **Assignment required? (Atribuição obrigatória?) = Yes** e salve.
   - Em **Users and groups (Usuários e grupos)**, atribua apenas os usuários autorizados a entrar (incluindo sua própria conta; caso contrário, o Entra bloqueia o login com `AADSTS50105`).
5. Copie **Application (client) ID** e **Directory (tenant) ID** da página **Overview (Visão geral)** e cole na tela *Conectar ao Planner* do plugin.

> Instalações da Fase 1 que ainda possuam token em cache com apenas `Tasks.Read` exibem um aviso nos detalhes do card pedindo para desconectar e entrar novamente com `Tasks.ReadWrite`.

### Desenvolvimento e testes

#### Pré-requisitos

- Node.js 22+
- CLI do [Orca](https://orca.dev) (`orca`) instalada localmente

> **Nota sobre o `typecheck`:** `tsconfig.json` estende `./.orca/types/tsconfig.json`, gerado localmente ao rodar `orca plugin types` (da CLI do Orca) e intencionalmente excluído do Git (`.orca/` está no `.gitignore`). Execute `orca plugin types` antes de rodar `npm run typecheck`.

> **Nota sobre plugins `trusted-worker`:** como este plugin executa um processo worker em Node.js para falar com Microsoft Entra e Microsoft Graph, é necessário habilitar **full-access plugins** nas configurações do Orca (desligado por padrão) e aprovar explicitamente as capacidades solicitadas (`storage:own`, `secrets:own`, `settings:own`) ao carregá-lo.

#### Comandos

```sh
npm install                       # instala apenas typescript e @types/node
orca plugin validate . --json     # valida o orca-plugin.json contra o schema v2 do Orca
npm run typecheck                 # checagem estrita TypeScript (requer .orca/types via `orca plugin types`)
orca plugin test . --json         # executa testes de painel e worker com fetch simulado (zero rede)
orca plugin check . --json        # valida o manifesto e renderiza os cenários do painel (src/panel.check.ts)
orca plugin dev load . --json     # carrega o plugin no Orca (solicita aprovação de trusted-worker)
orca plugin open local.planner --panel planner
```

### Capacidades do plugin e acesso a dados

| Capacidade / Host | Finalidade |
|---|---|
| `secrets:own` | Tokens OAuth cifrados (chaveiro do SO; fallback em memória do worker se indisponível) |
| `storage:own` | Último snapshot válido de tarefas para fallback offline e preferências de planos ocultos |
| `settings:own` | `clientId`, `tenantId`, `refreshMinutes` (5–120), `redirectPort` (padrão `43120`) |
| `login.microsoftonline.com` | Autorização OAuth 2.0 PKCE e renovação de token (apenas worker) |
| `graph.microsoft.com` | Leituras (`GET`) e edições com ETag (`PATCH` + `If-Match`) na API do Planner (apenas worker) |

**Privacidade:** este plugin coleta zero telemetria ou analytics. Os tokens OAuth permanecem cifrados localmente (`secrets:own`) e o tráfego de rede é enviado exclusivamente para `login.microsoftonline.com` e `graph.microsoft.com`.

### Roadmap

| Fase | Escopo | Status |
|---|---|---|
| **1. Somente leitura** | Login delegado no Entra com PKCE, cliente Graph `Tasks.Read` + apenas `GET`, painel lateral "Meus cards", busca/filtros e detalhes sob demanda, alternância de planos, suporte a planos `roster`, cache local e fallback offline/429, testes unitários e visuais sem rede | **Validada ao vivo e publicada (`v0.1.1`)** — verificada ponta a ponta no Entra e no Graph |
| **2. Edição** | Evolução para `Tasks.ReadWrite`; atualizar progresso, prioridade, bucket, título, prazo, descrição e checklist usando concorrência otimista via ETag (`If-Match`) com tratamento explícito de `409 Conflict` e `412 Precondition Failed` | **Validada ao vivo (`feat/phase2-editing`)** — verificada ponta a ponta no Entra e no Graph |
| **3. Agentes e CLI** | CLI local agnóstica (`planner list`, `planner show`); isolamento estrito de agentes privilegiados; aprovação humana obrigatória antes de qualquer ação de escrita | Planejada |

### Licença

[MIT](./LICENSE)

*Nota: Os rótulos internos da interface, mensagens de erro, descrições das configurações e comentários no código são mantidos em português brasileiro (pt-BR) por enquanto; a tradução completa para inglês está prevista para uma atualização futura.*

*Microsoft Planner, Microsoft Graph e Microsoft Entra são marcas registradas da Microsoft Corporation. Este projeto é um plugin open-source independente e não possui afiliação ou endosso da Microsoft ou do Orca.*
