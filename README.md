# orca-planner

[English (en-US)](#en-us) · [Português (pt-BR)](#pt-br)

![Orca Planner — Microsoft Planner tasks in the Orca sidebar](./images/cover.png)

<a id="en-us"></a>

Your Microsoft Planner tasks in the [Orca](https://orca.dev) sidebar, powered by Microsoft Graph.

> **Status: Active Development — Phase 1 (Read-Only) Live-Validated & Published (`v0.1.1`)**
> Phase 1 is verified end-to-end against a live Microsoft Entra app registration and Microsoft Graph tenant (delegated `Tasks.Read`, PKCE `S256`, OS keyring token storage, `group` and `roster` plans, buckets, and Planner web links), alongside zero-network automated tests (`31/31` passing) and Orca visual checks (`fresh` and `cached`).

---

## Problem & Scope

Microsoft Planner is not a native task source in Orca, and reimplementing the entire Planner web client inside a sidebar plugin is expensive to maintain.

`orca-planner` takes a deliberately focused approach:

- **"My Tasks" view:** loads tasks from visible plans (`/planner/plans/{id}/tasks`) alongside `/me/planner/tasks`, grouped by plan with bucket, status, priority, due date, and checklist progress.
- **Focused filtering:** shows your assigned and unassigned tasks (such as personal plans and team backlog) by default, lets you switch to team tasks, search by title/bucket/plan, filter by status or priority, toggle individual plans on/off, and surface `roster` plans (Loop / meeting action items) cleanly.
- **On-demand details & fast jump:** inspect a card's read-only description and checklist (`/planner/tasks/{id}/details`) inside Orca or jump straight to its plan in Planner web.
- **Fullscreen read-only dashboard (`Quadro do Planner`):** open a full-screen tab via the Orca `+` menu or Command Palette (`customEditors` + `newFiles`, `frame: "isolated"`, zero extra capabilities) to switch between **Quadro** (Kanban) and **Lista** (sortable table), group by **Bucket** (ordered by `orderHint`, including empty buckets), **Atribuído a** (resolving real display names via delegated `User.ReadBasic.All` with in-memory cache and graceful `403` fallback), or **Status**, filter by plan/bucket/status/priority/due range/labels/search, and inspect card details in a read-only side drawer.
- **Strict read-only:** requests only delegated `Tasks.Read` + `User.ReadBasic.All` + `offline_access` and sends only `GET` requests — nothing modifies your Planner data.

---

## Architecture & Security Model

```text
Sidebar Panel (src/panel.tsx) & Fullscreen Dashboard (src/board.ts) — zero network
   │  typed RPC (src/protocol.ts): plugin.request / planner.changed
   ▼
Trusted Worker (src/worker.ts — Node.js)
   ├── src/auth.ts   ──►  login.microsoftonline.com  (OAuth 2.0 + PKCE S256, local loopback)
   ├── src/graph.ts  ──►  graph.microsoft.com/v1.0   (/me/planner/plans, /tasks, /buckets, /details, /me, /users/{id})
   ├── secrets:own   ──►  encrypted OAuth tokens (OS keyring, in-memory fallback)
   └── storage:own   ──►  local snapshot cache (without colleague names) + hidden plan preferences
```

### Key Design Decisions

- **Zero-network UI isolation:** `src/panel.tsx` never touches the network. All Entra and Graph communication runs inside the Node `trusted-worker` behind a single typed contract in `src/protocol.ts` (`declare module 'orca'`).
- **Zero runtime dependencies:** OAuth 2.0 Authorization Code + PKCE (`S256`) is implemented natively in `src/auth.ts` with `node:crypto` and `node:http` — dual-stack loopback (`127.0.0.1` + optional `::1`) with auto-shutdown, strict GUID validation for client/tenant IDs, HTML-escaped callback responses, refresh token rotation, and deduplicated concurrent token refreshes.
- **Least privilege (enforced by tests):** requests only delegated `Tasks.Read`, `User.ReadBasic.All` (basic profile names for *Assigned to* columns, in-memory cache only, graceful fallback on `403`), and `offline_access` — never broad scopes (`Tasks.ReadWrite.All`, `Group.Read.All`, `User.Read.All`), never application permissions, never tenant-wide admin consent. An automated test in `src/worker.test.ts` asserts that only `GET` requests are issued.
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
   - Add **Microsoft Graph → Delegated → `Tasks.Read`** and **`User.ReadBasic.All`** (the default `User.Read` permission can be removed; `User.ReadBasic.All` requires no admin consent and enables real member names in the fullscreen dashboard).
   - **Do not click "Grant admin consent"** — consent is granted individually by the signed-in user on first login.
3. **Authentication**
   - Keep **Allow public client flows** set to **No** (this plugin uses Authorization Code + PKCE, not device code flow).
4. **Enterprise applications → Orca Planner**
   - Under **Properties**, set **Assignment required = Yes** and save.
   - Under **Users and groups**, assign only the users who should be allowed to sign in (including your own account, otherwise Entra blocks sign-in with `AADSTS50105`).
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
| **1. Read-Only** | Delegated Entra PKCE login, `Tasks.Read` + `GET`-only Graph client, "My Tasks" sidebar panel, search/filters & on-demand read-only details, plan toggles, `roster` plan support, local cache & offline/429 fallback, offline unit/visual tests | **Live-validated & published (`v0.1.1`)** — verified end-to-end against Entra & Graph |
| **2. Editing** | Upgrade to `Tasks.ReadWrite`; update progress, bucket, title, due date, and checklist using ETag (`If-Match`) optimistic concurrency with explicit `409 Conflict` and `412 Precondition Failed` recovery | Planned |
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

> **Status: Desenvolvimento ativo — Fase 1 (Somente leitura) validada ao vivo e publicada (`v0.1.1`)**
> A Fase 1 está validada ponta a ponta com um registro de app real no Microsoft Entra e no Microsoft Graph (`Tasks.Read` delegado, PKCE `S256`, tokens cifrados no chaveiro do SO, planos `group` e `roster`, buckets e abertura no Planner web), além de testes automatizados sem rede (`31/31` passando) e checagens visuais no Orca (`fresh` e `cached`).

### Problema e escopo

O Microsoft Planner não é uma fonte nativa de tarefas no Orca, e reimplementar todo o cliente web do Planner dentro de um plugin de barra lateral tem alto custo de manutenção.

O `orca-planner` adota um recorte intencionalmente enxuto:

- **Visão "Meus cards":** lê as tarefas dos planos visíveis (`/planner/plans/{id}/tasks`) junto com `/me/planner/tasks`, agrupadas por plano com bucket, status, prioridade, prazo e progresso do checklist.
- **Filtros objetivos:** exibe por padrão seus cards e os cards sem responsável (como planos pessoais e backlog), permite alternar para os cards da equipe, buscar por título/bucket/plano, filtrar por status ou prioridade, ativar/ocultar planos individualmente e trata planos `roster` (itens de ação de reuniões / Loop) de forma limpa.
- **Detalhes sob demanda e acesso rápido:** inspecione descrição e checklist somente leitura (`/planner/tasks/{id}/details`) dentro do Orca ou abra o respectivo plano diretamente no Planner web.
- **Dashboard em tela cheia somente leitura (`Quadro do Planner`):** abra uma aba em tela cheia pelo menu `+` do Orca ou pela Command Palette (`customEditors` + `newFiles`, `frame: "isolated"`, sem capabilities adicionais) para alternar entre **Quadro** e **Lista** (tabela ordenável), agrupar por **Bucket** (ordenado por `orderHint`, incluindo buckets vazios), **Atribuído a** (resolvendo nomes reais via `User.ReadBasic.All` delegado com cache em memória e fallback gracioso em `403`) ou **Status**, filtrar por plano/bucket/status/prioridade/prazo/rótulo/busca e abrir detalhes somente leitura no painel lateral direito.
- **Estritamente somente leitura:** solicita apenas `Tasks.Read`, `User.ReadBasic.All` e `offline_access` delegados e envia apenas requisições `GET` — nada altera seus dados no Planner.

### Arquitetura e modelo de segurança

```text
Painel lateral (src/panel.tsx) e Dashboard em tela cheia (src/board.ts) — zero rede
   │  RPC tipado (src/protocol.ts): plugin.request / planner.changed
   ▼
Trusted Worker (src/worker.ts — Node.js)
   ├── src/auth.ts   ──►  login.microsoftonline.com  (OAuth 2.0 + PKCE S256, loopback local)
   ├── src/graph.ts  ──►  graph.microsoft.com/v1.0   (/me/planner/plans, /tasks, /buckets, /details, /me, /users/{id})
   ├── secrets:own   ──►  tokens OAuth cifrados (chaveiro do SO, fallback em memória)
   └── storage:own   ──►  cache local do último snapshot (sem nomes de colegas) + planos ocultos
```

#### Principais decisões de design

- **Isolamento de UI sem rede:** `src/panel.tsx` nunca acessa a rede. Toda comunicação com Microsoft Entra e Microsoft Graph acontece dentro do `trusted-worker` em Node por trás de um contrato único e tipado em `src/protocol.ts` (`declare module 'orca'`).
- **Zero dependências de runtime:** o fluxo OAuth 2.0 Authorization Code + PKCE (`S256`) é implementado nativamente em `src/auth.ts` com `node:crypto` e `node:http` — loopback dual-stack (`127.0.0.1` + `::1` opcional) com desligamento automático, validação estrita de GUID para client/tenant ID, respostas HTML escapadas no callback, rotação de refresh token e deduplicação de renovações concorrentes.
- **Menor privilégio (garantido por testes):** solicita apenas `Tasks.Read`, `User.ReadBasic.All` (nomes básicos para colunas de *Atribuído a*, somente em memória e com fallback gracioso em `403`) e `offline_access` delegados — nunca escopos amplos (`Tasks.ReadWrite.All`, `Group.Read.All`, `User.Read.All`), nunca permissões de aplicação, nunca admin consent para o tenant inteiro. Um teste automatizado em `src/worker.test.ts` garante que apenas requisições `GET` são emitidas.
- **Paginação segura no Graph:** `src/graph.ts` valida que toda URL `@odata.nextLink` resolve estritamente para a origem `https://graph.microsoft.com` antes de solicitar token ou anexar o cabeçalho `Authorization: Bearer`.
- **Resiliência offline-first:** usa cache *stale-while-revalidate* em `storage:own` para que o painel abra imediatamente com o último snapshot válido. Em falhas de rede ou throttling `429`/`503`, o snapshot em cache permanece visível com um banner de aviso respeitando `Retry-After`. Os buckets são buscados em sequência para evitar limites de taxa do Graph, e `Prefer: include-unknown-enum-members` garante a classificação correta de planos `roster`.
- **Fronteira de confiança segura para agentes:** títulos, notas e comentários das tarefas são entrada de terceiros não confiável. O painel apenas os exibe — o conteúdo dos cards nunca é enviado a agentes com acesso a infraestrutura ou ferramentas privilegiadas, mitigando prompt injection por design.

### Pré-requisitos: Registro de App no Microsoft Entra

Crie um registro de aplicativo cliente público de locatário único (*single-tenant*) no centro de administração do Microsoft Entra (`entra.microsoft.com`):

1. **App registrations (Registros de aplicativo) → New registration (Novo registro)**
   - **Nome:** `Orca Planner`
   - **Tipos de conta com suporte:** *Somente contas neste diretório organizacional* (single tenant)
   - **Redirect URI:** plataforma **Cliente público/nativo (móvel e área de trabalho)**, valor `http://localhost:43120/callback`
2. **API permissions (Permissões de API)**
   - Adicione **Microsoft Graph → Delegadas → `Tasks.Read`** e **`User.ReadBasic.All`** (a permissão padrão `User.Read` pode ser removida; `User.ReadBasic.All` não exige admin consent e permite exibir os nomes reais em *Atribuído a* no dashboard).
   - **Não clique em "Grant admin consent"** — o consentimento é concedido individualmente pelo usuário autenticado no primeiro login.
3. **Authentication (Autenticação)**
   - Mantenha **Allow public client flows** (*Permitir fluxos de cliente público*) como **No** (este plugin usa Authorization Code + PKCE, não device code flow).
4. **Enterprise applications (Aplicativos empresariais) → Orca Planner**
   - Em **Properties (Propriedades)**, defina **Assignment required? (Atribuição obrigatória?) = Yes** e salve.
   - Em **Users and groups (Usuários e grupos)**, atribua apenas os usuários autorizados a entrar (incluindo sua própria conta; caso contrário, o Entra bloqueia o login com `AADSTS50105`).
5. Copie **Application (client) ID** e **Directory (tenant) ID** da página **Overview (Visão geral)** e cole na tela *Conectar ao Planner* do plugin.

> Na Fase 2 (edição), `Tasks.Read` evoluirá para `Tasks.ReadWrite` com novo consentimento explícito.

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
| `graph.microsoft.com` | Consultas somente leitura na API do Planner (apenas worker) |

**Privacidade:** este plugin coleta zero telemetria ou analytics. Os tokens OAuth permanecem cifrados localmente (`secrets:own`) e o tráfego de rede é enviado exclusivamente para `login.microsoftonline.com` e `graph.microsoft.com`.

### Roadmap

| Fase | Escopo | Status |
|---|---|---|
| **1. Somente leitura** | Login delegado no Entra com PKCE, cliente Graph `Tasks.Read` + apenas `GET`, painel lateral "Meus cards", busca/filtros e detalhes sob demanda, alternância de planos, suporte a planos `roster`, cache local e fallback offline/429, testes unitários e visuais sem rede | **Validada ao vivo e publicada (`v0.1.1`)** — verificada ponta a ponta no Entra e no Graph |
| **2. Edição** | Evolução para `Tasks.ReadWrite`; atualizar progresso, bucket, título, prazo e checklist usando concorrência otimista via ETag (`If-Match`) com tratamento explícito de `409 Conflict` e `412 Precondition Failed` | Planejada |
| **3. Agentes e CLI** | CLI local agnóstica (`planner list`, `planner show`); isolamento estrito de agentes privilegiados; aprovação humana obrigatória antes de qualquer ação de escrita | Planejada |

### Licença

[MIT](./LICENSE)

*Nota: Os rótulos internos da interface, mensagens de erro, descrições das configurações e comentários no código são mantidos em português brasileiro (pt-BR) por enquanto; a tradução completa para inglês está prevista para uma atualização futura.*

*Microsoft Planner, Microsoft Graph e Microsoft Entra são marcas registradas da Microsoft Corporation. Este projeto é um plugin open-source independente e não possui afiliação ou endosso da Microsoft ou do Orca.*
