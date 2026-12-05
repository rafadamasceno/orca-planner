// Painel do Planner (fase 1: só leitura). Sem build: o Orca compila o TSX ao carregar.
// O painel não acessa a rede; tudo passa pelo worker (src/worker.ts).
import {
  atom,
  Badge,
  Button,
  Callout,
  Code,
  Collapsible,
  EmptyState,
  Heading,
  IconButton,
  Input,
  List,
  ListItem,
  plugin,
  read,
  RelativeTime,
  Row,
  Select,
  set,
  shell,
  Spinner,
  Stack,
  Switch,
  Text,
  type PanelContext
} from 'orca'
import type { AuthInfo, PlanInfo, Snapshot, TaskInfo } from './protocol'

const snap = atom<Snapshot | null>(null)
const info = atom<AuthInfo | null>(null)
const busy = atom(false)
const problem = atom<string | null>(null)
const loginMsg = atom<string | null>(null)
const pendingUrl = atom<string | null>(null)
const clientIdDraft = atom('clientIdDraft', '', { persist: 'plugin' })
const tenantDraft = atom('tenantDraft', '', { persist: 'plugin' })
const filter = atom('filter', 'open', { persist: 'plugin' })

const PLANNER_WEB = 'https://planner.cloud.microsoft/webui/plan'

export function planUrl(planId: string, tenantId: string | null): string {
  return `${PLANNER_WEB}/${encodeURIComponent(planId)}/view/board${tenantId ? `?tid=${encodeURIComponent(tenantId)}` : ''}`
}

export function statusLabel(pct: number): string {
  return pct >= 100 ? 'Concluída' : pct > 0 ? 'Em andamento' : 'Não iniciada'
}

const PRIORITY: Record<number, string> = { 1: 'Urgente', 3: 'Importante' }

export function dueLabel(iso: string | null, now = Date.now()): { text: string; overdue: boolean } | null {
  if (!iso) return null
  const d = new Date(iso)
  if (Number.isNaN(d.getTime())) return null
  const text = d.toLocaleDateString('pt-BR', { day: '2-digit', month: '2-digit', year: '2-digit', timeZone: 'UTC' })
  return { text, overdue: d.getTime() < now - 24 * 3600_000 }
}

/** Ordem dentro de um plano: em andamento, depois não iniciadas, por prazo; concluídas no fim. */
export function sortTasks(tasks: TaskInfo[]): TaskInfo[] {
  const rank = (t: TaskInfo) => (t.percentComplete >= 100 ? 2 : t.percentComplete > 0 ? 0 : 1)
  const due = (t: TaskInfo) => (t.dueDateTime ? Date.parse(t.dueDateTime) : Number.MAX_SAFE_INTEGER)
  return [...tasks].sort((a, b) => rank(a) - rank(b) || due(a) - due(b) || a.title.localeCompare(b.title, 'pt-BR'))
}

async function refreshInfo(): Promise<void> {
  try {
    set(info, await plugin.request('auth.info'))
  } catch (e: any) {
    set(problem, e.message)
  }
}

async function loadSnapshot(refresh = false): Promise<void> {
  set(busy, true)
  try {
    set(snap, await plugin.request('planner.get', { refresh }, { timeoutMs: 120_000 }))
    set(problem, null)
  } catch (e: any) {
    set(problem, e.message)
  } finally {
    set(busy, false)
  }
}

async function connect(): Promise<void> {
  set(loginMsg, null)
  try {
    const { url } = await plugin.request('auth.start', { clientId: read(clientIdDraft), tenantId: read(tenantDraft) })
    set(pendingUrl, url)
    const opened: any = await shell.openExternal(url)
    set(loginMsg, opened?.opened === false ? 'O navegador não abriu. Use o botão "Abrir login".' : 'Termine o login no navegador. O painel atualiza sozinho.')
  } catch (e: any) {
    set(loginMsg, e.message)
  }
}

async function openPending(): Promise<void> {
  const url = read(pendingUrl)
  if (url) await shell.openExternal(url)
}

async function checkLogin(): Promise<void> {
  const s = await plugin.request('auth.status')
  set(loginMsg, s.status === 'failed' ? s.message ?? 'Login falhou.' : s.status === 'connected' ? 'Conectado.' : s.status === 'pending' ? 'Ainda esperando o login no navegador.' : null)
  if (s.status === 'connected') {
    await refreshInfo()
    await loadSnapshot()
  }
}

async function disconnect(): Promise<void> {
  set(snap, await plugin.request('auth.disconnect'))
  set(pendingUrl, null)
  set(loginMsg, null)
  await refreshInfo()
}

async function togglePlan(id: string, shown: boolean): Promise<void> {
  set(snap, await plugin.request('plans.set', { id, shown }))
}

export function setup(ctx: PanelContext): void {
  ctx.subscriptions.push(
    plugin.on('planner.changed', () => {
      void plugin.request('planner.get', {}).then((s) => set(snap, s))
      void refreshInfo()
    })
  )
  void (async () => {
    const i = await plugin.request('auth.info').catch(() => null)
    if (i) {
      set(info, i)
      if (i.clientId && !read(clientIdDraft)) set(clientIdDraft, i.clientId)
      if (i.tenantId && !read(tenantDraft)) set(tenantDraft, i.tenantId)
    }
    await loadSnapshot()
  })()
}

function Setup({ s }: { s: Snapshot | null }) {
  const i = read(info)
  const msg = read(loginMsg)
  return (
    <Stack gap="md">
      <Heading>Conectar ao Planner</Heading>
      {s?.status === 'unauthenticated' ? <Callout tone="warning">{s.message ?? 'Conecte de novo.'}</Callout> : null}
      <Text size="sm">
        Use um registro de app no Entra do tipo cliente público, com permissão delegada Tasks.Read. Cadastre este endereço de retorno em
        "Mobile and desktop applications":
      </Text>
      <Code>{i?.redirectUri ?? 'http://localhost:43120/callback'}</Code>
      <Input label="Application (client) ID" value={read(clientIdDraft)} placeholder="00000000-0000-0000-0000-000000000000" onChange={(v) => set(clientIdDraft, v)} />
      <Input label="Directory (tenant) ID" value={read(tenantDraft)} placeholder="00000000-0000-0000-0000-000000000000" onChange={(v) => set(tenantDraft, v)} />
      <Row gap="xs">
        <Button icon="link" onPress={connect} disabled={!read(clientIdDraft) || !read(tenantDraft)}>
          Conectar
        </Button>
        {read(pendingUrl) ? (
          <Button variant="outline" icon="open-external" onPress={openPending}>
            Abrir login
          </Button>
        ) : null}
        {read(pendingUrl) ? (
          <Button variant="ghost" icon="refresh" onPress={checkLogin}>
            Verificar
          </Button>
        ) : null}
      </Row>
      {msg ? <Text size="sm" muted>{msg}</Text> : null}
      <Text size="xs" muted>
        Só leitura: o plugin não altera nenhum card. O token fica cifrado no armazenamento do plugin (Keychain).
      </Text>
    </Stack>
  )
}

function TaskItem({ t, tenantId }: { t: TaskInfo; tenantId: string | null }) {
  const due = dueLabel(t.dueDateTime)
  const parts = [t.bucketName, statusLabel(t.percentComplete), PRIORITY[t.priority], due ? `prazo ${due.text}` : null].filter(Boolean)
  const icon = t.percentComplete >= 100 ? 'check' : due?.overdue ? 'warning' : t.percentComplete > 0 ? 'play' : 'flag'
  return <ListItem title={t.title} description={parts.join(' · ')} icon={icon} onPress={() => void shell.openExternal(planUrl(t.planId, tenantId))} />
}

function PlanGroup({ p, tasks, tenantId }: { p: PlanInfo; tasks: TaskInfo[]; tenantId: string | null }) {
  const late = tasks.filter((t) => t.percentComplete < 100 && dueLabel(t.dueDateTime)?.overdue).length
  return (
    <Collapsible title={`${p.title} (${tasks.length})`} description={late ? `${late} atrasado(s)` : undefined} defaultOpen>
      <List label={p.title}>
        {sortTasks(tasks).map((t) => (
          <TaskItem t={t} tenantId={tenantId} />
        ))}
      </List>
    </Collapsible>
  )
}

function Board({ s }: { s: Snapshot }) {
  const f = read(filter)
  const shownPlans = s.plans.filter((p) => p.shown)
  const visible = s.tasks.filter((t) => (f === 'open' ? t.percentComplete < 100 : true))
  const groups = shownPlans.map((p) => ({ p, tasks: visible.filter((t) => t.planId === p.id) })).filter((g) => g.tasks.length > 0)
  const total = groups.reduce((n, g) => n + g.tasks.length, 0)
  return (
    <Stack gap="md">
      <Row justify="between">
        <Heading>Meus cards</Heading>
        <Row gap="xs">
          <Badge tone="accent">{String(total)}</Badge>
          <IconButton icon="refresh" label="Atualizar agora" disabled={read(busy)} onPress={() => loadSnapshot(true)} />
        </Row>
      </Row>
      {s.status !== 'ready' ? <Callout tone="warning">{`Mostrando a cópia local. ${s.message ?? ''}`}</Callout> : null}
      <Row justify="between">
        <Select
          label="Filtro"
          labelHidden
          value={f}
          options={[
            { value: 'open', label: 'Abertos' },
            { value: 'all', label: 'Todos, com concluídos' }
          ]}
          onChange={(v) => set(filter, v)}
        />
        {s.fetchedAt ? (
          <Text size="xs" muted>
            lido <RelativeTime at={s.fetchedAt} />
          </Text>
        ) : null}
      </Row>
      {groups.length === 0 ? <EmptyState title="Nenhum card aqui" description="Nenhum card atribuído a você nos planos visíveis." icon="check" /> : null}
      {groups.map((g) => (
        <PlanGroup p={g.p} tasks={g.tasks} tenantId={s.tenantId} />
      ))}
      <Collapsible title="Planos" description="Quais planos aparecem no painel">
        <Stack gap="xs">
          {s.plans.map((p) => (
            <Switch
              label={`${p.title} · ${p.mine} seu(s)${p.container === 'roster' ? ' · roster' : ''}`}
              checked={p.shown}
              onChange={(v) => togglePlan(p.id, v)}
            />
          ))}
        </Stack>
      </Collapsible>
      <Row justify="end">
        <Button variant="ghost" size="sm" icon="close" onPress={disconnect}>
          Desconectar
        </Button>
      </Row>
    </Stack>
  )
}

export default function Panel() {
  const s = read(snap)
  const err = read(problem)
  if (!s) return <Spinner label="Lendo o Planner" />
  return (
    <Stack gap="md">
      {err ? <Callout tone="danger">{err}</Callout> : null}
      {s.status === 'needs-setup' || s.status === 'unauthenticated' ? (
        <Setup s={s} />
      ) : s.fetchedAt === null ? (
        <Stack gap="sm">
          <Callout tone="danger" title="Não deu para ler o Planner">
            {s.message ?? 'Erro desconhecido.'}
          </Callout>
          <Button icon="refresh" onPress={() => loadSnapshot(true)}>
            Tentar de novo
          </Button>
        </Stack>
      ) : (
        <Board s={s} />
      )}
    </Stack>
  )
}
