// Painel do Planner (fase 2: leitura e edição via Tasks.ReadWrite + If-Match).
// Sem build: o Orca compila o TSX ao carregar.
// O painel não acessa a rede; tudo passa pelo worker (src/worker.ts).
import {
  atom,
  Badge,
  Button,
  Callout,
  Checkbox,
  Code,
  Collapsible,
  EmptyState,
  Heading,
  IconButton,
  Input,
  KeyValue,
  List,
  ListItem,
  plugin,
  read,
  RelativeTime,
  Row,
  Select,
  Separator,
  set,
  shell,
  Skeleton,
  Spinner,
  Stack,
  Switch,
  Text,
  Textarea,
  update,
  type PanelContext
} from 'orca'
import type { AuthInfo, PlanBucket, PlanInfo, Snapshot, TaskDetails, TaskDetailsPatch, TaskInfo, TaskPatch } from './protocol'

const snap = atom<Snapshot | null>(null)
const info = atom<AuthInfo | null>(null)
const busy = atom(false)
const problem = atom<string | null>(null)
const loginMsg = atom<string | null>(null)
const pendingUrl = atom<string | null>(null)
const clientIdDraft = atom('clientIdDraft', '', { persist: 'plugin' })
const tenantDraft = atom('tenantDraft', '', { persist: 'plugin' })
const filter = atom('filter', 'open', { persist: 'plugin' })
const priorityFilter = atom('priorityFilter', 'all', { persist: 'plugin' })
const assigneeFilter = atom('assigneeFilter', 'mine-or-unassigned', { persist: 'plugin' })
const query = atom('')
const selectedTaskId = atom<string | null>(null)
const detailsById = atom<Record<string, { loading: boolean; data?: TaskDetails; error?: string }>>({})
const savingTask = atom(false)
const savingDetails = atom(false)
const loadingBuckets = atom(false)
const editNotice = atom<{ tone: 'neutral' | 'success' | 'warning' | 'danger'; text: string } | null>(null)
const titleDraft = atom('')
const dueDraft = atom('')
const descDraft = atom('')
const newChecklistDraft = atom('')

const PLANNER_WEB = 'https://planner.cloud.microsoft/webui/plan'

export function planUrl(planId: string, tenantId: string | null): string {
  return `${PLANNER_WEB}/${encodeURIComponent(planId)}/view/board${tenantId ? `?tid=${encodeURIComponent(tenantId)}` : ''}`
}

export function statusLabel(pct: number): string {
  return pct >= 100 ? 'Concluída' : pct > 0 ? 'Em andamento' : 'Não iniciada'
}

const PRIORITY: Record<number, string> = { 1: 'Urgente', 3: 'Importante' }

export function priorityLabel(priority: number): string {
  if (priority === 1) return 'Urgente'
  if (priority === 3) return 'Importante'
  if (priority === 9) return 'Baixa'
  return 'Média'
}

export function checklistProgress(task: TaskInfo): { done: number; total: number } | null {
  const total = Number(task.checklistItemCount ?? 0)
  if (!Number.isFinite(total) || total <= 0) return null
  const active = Math.max(0, Number(task.activeChecklistItemCount ?? 0) || 0)
  const done = Math.max(0, Math.min(total, total - active))
  return { done, total }
}

export function normalizeSearch(text: string): string {
  return text
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '')
    .toLowerCase()
    .trim()
}

export function isAssignedToMe(task: TaskInfo): boolean {
  return task.assignedToMe !== false
}

export function isUnassigned(task: TaskInfo): boolean {
  return task.assigneeCount === 0
}

export function assigneeLabel(task: TaskInfo): string {
  if (isAssignedToMe(task)) {
    return (task.assigneeCount ?? 1) > 1 ? `Você e +${(task.assigneeCount ?? 1) - 1}` : 'Você'
  }
  if (isUnassigned(task)) return 'Sem responsável'
  return (task.assigneeCount ?? 1) > 1 ? `Equipe (${task.assigneeCount} pessoas)` : 'Outro membro'
}

export function filterTasks(
  tasks: TaskInfo[],
  plansById: Map<string, PlanInfo>,
  opts: { filter: string; priority: string; assignee?: string; query: string; now?: number }
): TaskInfo[] {
  const q = normalizeSearch(opts.query)
  const assignee = opts.assignee ?? 'all'
  return tasks.filter((t) => {
    if (opts.filter === 'open' && t.percentComplete >= 100) return false
    if (opts.filter === 'in-progress' && !(t.percentComplete > 0 && t.percentComplete < 100)) return false
    if (opts.filter === 'overdue' && !(t.percentComplete < 100 && Boolean(dueLabel(t.dueDateTime, opts.now)?.overdue))) return false
    if (opts.priority === 'urgent' && t.priority !== 1) return false
    if (opts.priority === 'important' && t.priority > 3) return false
    if (assignee === 'mine' && !isAssignedToMe(t)) return false
    if (assignee === 'unassigned' && !isUnassigned(t)) return false
    if (assignee === 'mine-or-unassigned' && !isAssignedToMe(t) && !isUnassigned(t)) return false
    if (q) {
      const planTitle = plansById.get(t.planId)?.title ?? ''
      if (
        !normalizeSearch(t.title).includes(q) &&
        !normalizeSearch(t.bucketName).includes(q) &&
        !normalizeSearch(planTitle).includes(q)
      ) {
        return false
      }
    }
    return true
  })
}

export function dueLabel(iso: string | null, now = Date.now()): { text: string; overdue: boolean } | null {
  if (!iso) return null
  const d = new Date(iso)
  if (Number.isNaN(d.getTime())) return null
  const text = d.toLocaleDateString('pt-BR', { day: '2-digit', month: '2-digit', year: '2-digit', timeZone: 'UTC' })
  return { text, overdue: d.getTime() < now - 24 * 3600_000 }
}

/** Verifica se o token conectado já possui Tasks.ReadWrite (Fase 2). */
export function hasWriteScope(authInfo: AuthInfo | null): boolean {
  if (!authInfo?.connected) return true
  return authInfo.scopes
    .split(/\s+/)
    .some((s) => s === 'Tasks.ReadWrite' || s.endsWith('/Tasks.ReadWrite'))
}

/** Formata data ISO para campo AAAA-MM-DD na edição. */
export function formatDueInput(iso: string | null): string {
  if (!iso) return ''
  const match = /^(\d{4}-\d{2}-\d{2})/.exec(iso.trim())
  if (match) return match[1]
  const d = new Date(iso)
  return Number.isNaN(d.getTime()) ? '' : d.toISOString().slice(0, 10)
}

/** Valida entrada AAAA-MM-DD (ou vazio para remover o prazo). */
export function parseDueInput(raw: string): { ok: true; iso: string | null } | { ok: false; error: string } {
  const trimmed = raw.trim()
  if (!trimmed) return { ok: true, iso: null }
  const match = /^(\d{4})-(\d{2})-(\d{2})$/.exec(trimmed)
  if (!match) return { ok: false, error: 'Use o formato AAAA-MM-DD (ex.: 2026-12-31) ou deixe vazio.' }
  const y = Number(match[1])
  const m = Number(match[2])
  const d = Number(match[3])
  const dt = new Date(Date.UTC(y, m - 1, d))
  if (dt.getUTCFullYear() !== y || dt.getUTCMonth() !== m - 1 || dt.getUTCDate() !== d) {
    return { ok: false, error: 'Data de vencimento inválida.' }
  }
  return { ok: true, iso: `${trimmed}T00:00:00Z` }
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
    if (refresh) set(detailsById, {})
    set(problem, null)
  } catch (e: any) {
    set(problem, e.message)
  } finally {
    set(busy, false)
  }
}

async function loadTaskDetails(id: string, refresh = false): Promise<void> {
  update(detailsById, (cur) => ({
    ...cur,
    [id]: { loading: true, ...(cur[id]?.data ? { data: cur[id].data } : {}) }
  }))
  try {
    const data = await plugin.request('task.details', { id, refresh }, { timeoutMs: 30_000 })
    update(detailsById, (cur) => ({
      ...cur,
      [id]: { loading: false, data }
    }))
    if (read(selectedTaskId) === id) set(descDraft, data.description)
  } catch (e: any) {
    update(detailsById, (cur) => ({
      ...cur,
      [id]: {
        loading: false,
        ...(cur[id]?.data ? { data: cur[id].data } : {}),
        error: e?.message ?? 'Erro ao ler detalhes.'
      }
    }))
  }
}

function clearEditState(): void {
  set(savingTask, false)
  set(savingDetails, false)
  set(loadingBuckets, false)
  set(editNotice, null)
  set(titleDraft, '')
  set(dueDraft, '')
  set(descDraft, '')
  set(newChecklistDraft, '')
}

async function refreshPlanBuckets(planId: string, opts?: { showError?: boolean }): Promise<void> {
  if (!planId || read(loadingBuckets)) return
  set(loadingBuckets, true)
  try {
    const planBuckets = await plugin.request('plan.buckets', { planId }, { timeoutMs: 30_000 })
    const bucketName = new Map(planBuckets.map((b) => [b.id, b.name]))
    update(snap, (cur) => {
      if (!cur) return cur
      const buckets = [...(cur.buckets ?? []).filter((b) => b.planId !== planId), ...planBuckets]
      const tasks = cur.tasks.map((t) =>
        t.planId === planId && t.bucketId ? { ...t, bucketName: bucketName.get(t.bucketId) ?? t.bucketName } : t
      )
      return { ...cur, buckets, tasks }
    })
  } catch (e: any) {
    if (opts?.showError) {
      set(editNotice, { tone: 'warning', text: e?.message ?? 'Não deu para atualizar os buckets do plano.' })
    }
  } finally {
    set(loadingBuckets, false)
  }
}

async function refreshTaskView(task: TaskInfo): Promise<void> {
  set(editNotice, null)
  await Promise.all([loadTaskDetails(task.id, true), refreshPlanBuckets(task.planId, { showError: true })])
}

function openTask(id: string): void {
  const currentSnap = read(snap)
  const task = currentSnap?.tasks.find((t) => t.id === id)
  const entry = read(detailsById)[id]
  set(selectedTaskId, id)
  set(editNotice, null)
  set(titleDraft, task?.title ?? '')
  set(dueDraft, formatDueInput(task?.dueDateTime ?? null))
  set(descDraft, entry?.data?.description ?? '')
  set(newChecklistDraft, '')
  if (task && (currentSnap?.buckets ?? []).every((b) => b.planId !== task.planId)) {
    void refreshPlanBuckets(task.planId)
  }
  if (!entry?.data && !entry?.loading) {
    void loadTaskDetails(id)
  }
}

function closeTask(): void {
  set(selectedTaskId, null)
  clearEditState()
}

async function saveTaskPatch(taskId: string, patch: TaskPatch, etag?: string): Promise<void> {
  if (read(savingTask)) return
  set(savingTask, true)
  set(editNotice, null)
  try {
    const res = await plugin.request(
      'task.update',
      { id: taskId, ...(etag ? { etag } : {}), patch },
      { timeoutMs: 30_000 }
    )
    update(snap, (cur) => (cur ? { ...cur, tasks: cur.tasks.map((t) => (t.id === taskId ? res.task : t)) } : cur))
    if (patch.title !== undefined || res.conflict) set(titleDraft, res.task.title)
    if (patch.dueDateTime !== undefined || res.conflict) set(dueDraft, formatDueInput(res.task.dueDateTime))
    set(
      editNotice,
      res.conflict
        ? { tone: 'warning', text: res.message ?? 'O card foi alterado no Planner. Dados mais recentes carregados.' }
        : { tone: 'success', text: 'Card salvo no Planner.' }
    )
  } catch (e: any) {
    set(editNotice, { tone: 'danger', text: e?.message ?? 'Erro ao salvar alterações do card.' })
  } finally {
    set(savingTask, false)
  }
}

async function saveDetailsPatch(
  taskId: string,
  patch: TaskDetailsPatch,
  opts?: { clearNewItem?: boolean }
): Promise<void> {
  if (read(savingDetails)) return
  set(savingDetails, true)
  set(editNotice, null)
  try {
    const res = await plugin.request('task.details.update', { id: taskId, patch }, { timeoutMs: 30_000 })
    update(detailsById, (cur) => ({ ...cur, [taskId]: { loading: false, data: res.details } }))
    update(snap, (cur) => {
      if (!cur) return cur
      const checklistItemCount = res.details.checklist.length
      const activeChecklistItemCount = res.details.checklist.filter((c) => !c.isChecked).length
      const hasDescription = res.details.description.length > 0
      return {
        ...cur,
        tasks: cur.tasks.map((t) =>
          t.id === taskId ? { ...t, hasDescription, checklistItemCount, activeChecklistItemCount } : t
        )
      }
    })
    if (patch.description !== undefined || res.conflict) set(descDraft, res.details.description)
    if (opts?.clearNewItem && !res.conflict) set(newChecklistDraft, '')
    set(
      editNotice,
      res.conflict
        ? { tone: 'warning', text: res.message ?? 'Detalhes alterados no Planner. Dados mais recentes carregados.' }
        : { tone: 'success', text: 'Detalhes salvos no Planner.' }
    )
  } catch (e: any) {
    set(editNotice, { tone: 'danger', text: e?.message ?? 'Erro ao salvar detalhes do card.' })
  } finally {
    set(savingDetails, false)
  }
}

async function submitCardForm(task: TaskInfo): Promise<void> {
  const title = read(titleDraft).trim()
  if (!title) {
    set(editNotice, { tone: 'danger', text: 'O título do card não pode ficar em branco.' })
    return
  }
  const due = parseDueInput(read(dueDraft))
  if (!due.ok) {
    set(editNotice, { tone: 'danger', text: due.error })
    return
  }
  const patch: TaskPatch = {}
  if (title !== task.title) patch.title = title
  if (formatDueInput(due.iso) !== formatDueInput(task.dueDateTime)) patch.dueDateTime = due.iso
  if (Object.keys(patch).length === 0) {
    set(editNotice, { tone: 'neutral', text: 'Nenhuma alteração pendente no card.' })
    return
  }
  await saveTaskPatch(task.id, patch, task.etag)
}

function resetFilters(): void {
  set(query, '')
  set(filter, 'open')
  set(priorityFilter, 'all')
  set(assigneeFilter, 'mine-or-unassigned')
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
  set(selectedTaskId, null)
  set(detailsById, {})
  set(query, '')
  clearEditState()
  await refreshInfo()
}

async function togglePlan(id: string, shown: boolean): Promise<void> {
  set(snap, await plugin.request('plans.set', { id, shown }))
}

async function focusTaskFromBoard(taskId: string, clearPending = false): Promise<void> {
  const id = String(taskId ?? '').trim()
  if (!id) return
  if (clearPending) {
    void plugin.request('panel.consumeFocusTask').catch(() => null)
  }
  let currentSnap = read(snap)
  if (!currentSnap?.tasks.some((t) => t.id === id)) {
    await loadSnapshot(false)
    currentSnap = read(snap)
  }
  if (currentSnap?.tasks.some((t) => t.id === id)) {
    openTask(id)
  }
}

export function setup(ctx: PanelContext): void {
  ctx.subscriptions.push(
    plugin.on('planner.changed', () => {
      void plugin.request('planner.get', {}).then((s) => set(snap, s))
      void refreshInfo()
    }),
    plugin.on('planner.focusTask', ({ taskId }) => {
      void focusTaskFromBoard(taskId, true)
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
    const pending = await plugin.request('panel.consumeFocusTask').catch(() => null)
    if (pending?.taskId) {
      await focusTaskFromBoard(pending.taskId, false)
    }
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
        Use um registro de app no Entra do tipo cliente público, com permissões delegadas Tasks.ReadWrite e User.ReadBasic.All. Cadastre este endereço de retorno em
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
        O token delegado (Tasks.ReadWrite + User.ReadBasic.All) fica cifrado no armazenamento do plugin (Keychain). As edições usam ETag (If-Match).
      </Text>
    </Stack>
  )
}

function TaskItem({ t }: { t: TaskInfo }) {
  const due = dueLabel(t.dueDateTime)
  const checklist = checklistProgress(t)
  const parts = [
    t.bucketName,
    statusLabel(t.percentComplete),
    isUnassigned(t) ? 'sem responsável' : !isAssignedToMe(t) ? 'equipe' : null,
    PRIORITY[t.priority],
    due ? `prazo ${due.text}` : null,
    checklist ? `checklist ${checklist.done}/${checklist.total}` : null
  ].filter(Boolean)
  const icon = t.percentComplete >= 100 ? 'check' : due?.overdue ? 'warning' : t.percentComplete > 0 ? 'play' : 'flag'
  return <ListItem title={t.title} description={parts.join(' · ')} icon={icon} onPress={() => openTask(t.id)} />
}

function PlanGroup({ p, tasks }: { p: PlanInfo; tasks: TaskInfo[] }) {
  const late = tasks.filter((t) => t.percentComplete < 100 && dueLabel(t.dueDateTime)?.overdue).length
  return (
    <Collapsible title={`${p.title} (${tasks.length})`} description={late ? `${late} atrasado(s)` : undefined} defaultOpen>
      <List label={p.title}>
        {sortTasks(tasks).map((t) => (
          <TaskItem key={t.id} t={t} />
        ))}
      </List>
    </Collapsible>
  )
}

function TaskDetail({
  task,
  plan,
  buckets,
  snapshotStatus,
  tenantId
}: {
  task: TaskInfo
  plan: PlanInfo | undefined
  buckets: PlanBucket[]
  snapshotStatus: Snapshot['status']
  tenantId: string | null
}) {
  const detailState = read(detailsById)[task.id]
  const data = detailState?.data
  const isSavingTask = read(savingTask)
  const isSavingDetails = read(savingDetails)
  const notice = read(editNotice)
  const writeAllowed = hasWriteScope(read(info))
  const canEdit = snapshotStatus === 'ready' && writeAllowed
  const taskDisabled = !canEdit || isSavingTask
  const detailsDisabled = !canEdit || isSavingDetails
  const due = dueLabel(task.dueDateTime)
  const statusTone = task.percentComplete >= 100 ? 'success' : task.percentComplete > 0 ? 'accent' : 'neutral'
  const priorityTone = task.priority === 1 ? 'danger' : task.priority === 3 ? 'warning' : 'neutral'

  const kvItems: { label: string; value: string; tone?: 'neutral' | 'accent' | 'success' | 'warning' | 'danger' }[] = [
    { label: 'Plano', value: plan?.title ?? '(plano não listado)' },
    { label: 'Bucket', value: task.bucketName || '(sem bucket)' },
    { label: 'Responsável', value: assigneeLabel(task) },
    { label: 'Status', value: statusLabel(task.percentComplete), tone: statusTone },
    { label: 'Prioridade', value: priorityLabel(task.priority), tone: priorityTone }
  ]
  if (due) {
    kvItems.push({
      label: 'Prazo',
      value: due.overdue && task.percentComplete < 100 ? `${due.text} (atrasada)` : due.text,
      tone: due.overdue && task.percentComplete < 100 ? 'danger' : 'neutral'
    })
  }

  const normalizedStatus = String(task.percentComplete >= 100 ? 100 : task.percentComplete > 0 ? 50 : 0)
  const normalizedPriority = String(task.priority === 1 || task.priority === 3 || task.priority === 9 ? task.priority : 5)
  const bucketOptions: { value: string; label: string; disabled?: boolean }[] = buckets.map((b) => ({
    value: b.id,
    label: b.name || '(sem nome)'
  }))
  if (task.bucketId && !bucketOptions.some((b) => b.value === task.bucketId)) {
    bucketOptions.unshift({ value: task.bucketId, label: task.bucketName || task.bucketId })
  }
  const hasBuckets = bucketOptions.length > 0
  if (!task.bucketId && hasBuckets) {
    bucketOptions.unshift({ value: '', label: '(sem bucket)', disabled: true })
  }
  const bucketValue = task.bucketId ?? ''

  const totalChecklist = data ? data.checklist.length : task.checklistItemCount ?? 0
  const doneChecklist = data ? data.checklist.filter((c) => c.isChecked).length : checklistProgress(task)?.done ?? 0

  return (
    <Stack gap="md">
      <Row justify="between" align="center" gap="xs">
        <Button variant="ghost" size="sm" onPress={closeTask}>
          ← Voltar
        </Button>
        <Row gap="xs">
          <IconButton
            icon="refresh"
            label="Atualizar detalhes e buckets"
            disabled={Boolean(detailState?.loading) || read(loadingBuckets)}
            onPress={() => void refreshTaskView(task)}
          />
          <Button
            variant="outline"
            size="sm"
            icon="open-external"
            onPress={() => void shell.openExternal(planUrl(task.planId, tenantId))}
          >
            Abrir no Planner
          </Button>
        </Row>
      </Row>
      {!writeAllowed ? (
        <Callout tone="warning" title="Reconecte para editar">
          Sua sessão atual tem apenas permissão de leitura (Tasks.Read). Desconecte e conecte novamente para liberar Tasks.ReadWrite.
        </Callout>
      ) : null}
      {snapshotStatus !== 'ready' ? (
        <Callout tone="warning" title="Modo offline">
          Edições bloqueadas enquanto a conexão com o Planner não voltar.
        </Callout>
      ) : null}
      {notice ? <Callout tone={notice.tone}>{notice.text}</Callout> : null}
      <Heading level={2}>{task.title}</Heading>
      <KeyValue label="Resumo do card" items={kvItems} />
      <Separator />
      <Stack gap="sm">
        <Heading level={3}>Editar card</Heading>
        <Row gap="xs" wrap>
          <Select
            label="Status"
            value={normalizedStatus}
            disabled={taskDisabled}
            options={[
              { value: '0', label: 'Não iniciada' },
              { value: '50', label: 'Em andamento' },
              { value: '100', label: 'Concluída' }
            ]}
            onChange={(v) => {
              const pct = Number(v) as 0 | 50 | 100
              if (String(pct) !== normalizedStatus) void saveTaskPatch(task.id, { percentComplete: pct }, task.etag)
            }}
          />
          <Select
            label="Bucket"
            value={bucketValue}
            disabled={taskDisabled || !hasBuckets}
            options={hasBuckets ? bucketOptions : [{ value: '', label: task.bucketName || '(sem bucket)' }]}
            onChange={(v) => {
              if (v && v !== task.bucketId) void saveTaskPatch(task.id, { bucketId: v }, task.etag)
            }}
          />
          <Select
            label="Prioridade"
            value={normalizedPriority}
            disabled={taskDisabled}
            options={[
              { value: '1', label: 'Urgente' },
              { value: '3', label: 'Importante' },
              { value: '5', label: 'Média' },
              { value: '9', label: 'Baixa' }
            ]}
            onChange={(v) => {
              const p = Number(v)
              if (String(p) !== normalizedPriority) void saveTaskPatch(task.id, { priority: p }, task.etag)
            }}
          />
        </Row>
        <Input
          label="Título"
          value={read(titleDraft)}
          disabled={taskDisabled}
          onChange={(v) => set(titleDraft, v)}
        />
        <Row gap="xs" align="end">
          <Input
            label="Prazo (AAAA-MM-DD)"
            value={read(dueDraft)}
            placeholder="2026-12-31 ou vazio"
            disabled={taskDisabled}
            onChange={(v) => set(dueDraft, v)}
          />
          <Button
            size="sm"
            variant="outline"
            disabled={taskDisabled || !read(dueDraft)}
            onPress={() => set(dueDraft, '')}
          >
            Limpar prazo
          </Button>
        </Row>
        <Row gap="xs" align="center">
          <Button size="sm" icon="check" disabled={taskDisabled} onPress={() => void submitCardForm(task)}>
            {isSavingTask ? 'Salvando...' : 'Salvar card'}
          </Button>
        </Row>
      </Stack>
      <Separator />
      {detailState?.loading && !data ? <Skeleton shape="text" lines={3} label="Carregando detalhes do card" /> : null}
      {detailState?.error ? (
        <Stack gap="sm">
          <Callout tone="warning" title="Não deu para carregar os detalhes">
            {detailState.error}
          </Callout>
          <Row>
            <Button size="sm" variant="outline" icon="refresh" onPress={() => void loadTaskDetails(task.id, true)}>
              Tentar de novo
            </Button>
          </Row>
        </Stack>
      ) : null}
      {data ? (
        <Stack gap="md">
          <Stack gap="xs">
            <Heading level={3}>Descrição</Heading>
            <Textarea
              label="Descrição"
              labelHidden
              value={read(descDraft)}
              rows={4}
              placeholder="Adicione notas ou descrição do card..."
              disabled={detailsDisabled}
              onChange={(v) => set(descDraft, v)}
            />
            <Row justify="between" align="center">
              <Button
                size="sm"
                icon="check"
                disabled={detailsDisabled}
                onPress={() => void saveDetailsPatch(task.id, { description: read(descDraft) })}
              >
                {isSavingDetails ? 'Salvando...' : 'Salvar descrição'}
              </Button>
              <Button
                size="xs"
                variant="ghost"
                disabled={detailsDisabled}
                onPress={() => set(descDraft, data.description)}
              >
                Descartar
              </Button>
            </Row>
          </Stack>
          <Stack gap="xs">
            <Row justify="between" align="center">
              <Heading level={3}>Checklist</Heading>
              {totalChecklist > 0 ? (
                <Badge tone={doneChecklist === totalChecklist ? 'success' : 'neutral'}>{`${doneChecklist}/${totalChecklist}`}</Badge>
              ) : null}
            </Row>
            {data.checklist.length > 0 ? (
              <Stack gap="xs">
                {data.checklist.map((item) => (
                  <Row key={item.id} justify="between" align="center" gap="xs">
                    <Checkbox
                      label={item.title}
                      checked={item.isChecked}
                      disabled={detailsDisabled}
                      onChange={(checked) =>
                        void saveDetailsPatch(task.id, { checklistItems: [{ id: item.id, isChecked: checked }] })
                      }
                    />
                    <IconButton
                      icon="delete"
                      label={`Remover ${item.title}`}
                      disabled={detailsDisabled}
                      onPress={() =>
                        void saveDetailsPatch(task.id, { checklistItems: [{ id: item.id, delete: true }] })
                      }
                    />
                  </Row>
                ))}
              </Stack>
            ) : (
              <Text size="sm" muted>
                Nenhum item de checklist.
              </Text>
            )}
            <Row gap="xs" align="end">
              <Input
                label="Novo item do checklist"
                labelHidden
                placeholder="Novo item do checklist..."
                value={read(newChecklistDraft)}
                disabled={detailsDisabled}
                onChange={(v) => set(newChecklistDraft, v)}
              />
              <Button
                size="sm"
                icon="add"
                disabled={detailsDisabled || !read(newChecklistDraft).trim()}
                onPress={() =>
                  void saveDetailsPatch(
                    task.id,
                    { addChecklistItem: { title: read(newChecklistDraft).trim(), isChecked: false } },
                    { clearNewItem: true }
                  )
                }
              >
                Adicionar
              </Button>
            </Row>
          </Stack>
        </Stack>
      ) : null}
      <Text size="xs" muted>
        Edições protegidas por ETag (If-Match): conflitos recarregam os dados mais recentes do Planner.
      </Text>
    </Stack>
  )
}

function Board({ s }: { s: Snapshot }) {
  const f = read(filter)
  const pf = read(priorityFilter)
  const af = read(assigneeFilter)
  const q = read(query)
  const hasFilters = q.trim() !== '' || f !== 'open' || pf !== 'all' || af !== 'mine-or-unassigned'
  const plansById = new Map(s.plans.map((p) => [p.id, p]))
  const shownPlans = s.plans.filter((p) => p.shown)
  const visible = filterTasks(s.tasks, plansById, { filter: f, priority: pf, assignee: af, query: q })
  const groups = shownPlans.map((p) => ({ p, tasks: visible.filter((t) => t.planId === p.id) })).filter((g) => g.tasks.length > 0)
  const total = groups.reduce((n, g) => n + g.tasks.length, 0)
  const headingTitle = af === 'all' ? 'Todos os cards' : af === 'unassigned' ? 'Sem responsável' : 'Meus cards'
  return (
    <Stack gap="md">
      <Row justify="between">
        <Heading>{headingTitle}</Heading>
        <Row gap="xs">
          <Badge tone="accent">{String(total)}</Badge>
          <IconButton icon="refresh" label="Atualizar agora" disabled={read(busy)} onPress={() => loadSnapshot(true)} />
        </Row>
      </Row>
      {s.status !== 'ready' ? <Callout tone="warning">{`Mostrando a cópia local. ${s.message ?? ''}`}</Callout> : null}
      <Input
        label="Buscar cards"
        labelHidden
        type="search"
        placeholder="Buscar por título, bucket ou plano..."
        value={q}
        onChange={(v) => set(query, v)}
      />
      <Row gap="xs" wrap>
        <Select
          label="Responsável"
          labelHidden
          value={af}
          options={[
            { value: 'mine-or-unassigned', label: 'Meus e sem responsável' },
            { value: 'mine', label: 'Só meus' },
            { value: 'unassigned', label: 'Sem responsável' },
            { value: 'all', label: 'Todos do plano' }
          ]}
          onChange={(v) => set(assigneeFilter, v)}
        />
        <Select
          label="Status"
          labelHidden
          value={f}
          options={[
            { value: 'open', label: 'Abertos' },
            { value: 'in-progress', label: 'Em andamento' },
            { value: 'overdue', label: 'Atrasados' },
            { value: 'all', label: 'Todos, com concluídos' }
          ]}
          onChange={(v) => set(filter, v)}
        />
        <Select
          label="Prioridade"
          labelHidden
          value={pf}
          options={[
            { value: 'all', label: 'Qualquer prioridade' },
            { value: 'important', label: 'Urgente e importante' },
            { value: 'urgent', label: 'Só urgente' }
          ]}
          onChange={(v) => set(priorityFilter, v)}
        />
      </Row>
      {hasFilters || s.fetchedAt ? (
        <Row justify={hasFilters ? 'between' : 'end'} align="center">
          {hasFilters ? (
            <Button variant="ghost" size="xs" icon="close" onPress={resetFilters}>
              Limpar filtros
            </Button>
          ) : null}
          {s.fetchedAt ? (
            <Text size="xs" muted>
              lido <RelativeTime at={s.fetchedAt} />
            </Text>
          ) : null}
        </Row>
      ) : null}
      {groups.length === 0 ? (
        hasFilters ? (
          <EmptyState title="Nenhum card encontrado" description="Nenhum card corresponde aos filtros atuais." icon="search">
            <Button variant="outline" size="sm" onPress={resetFilters}>
              Limpar filtros
            </Button>
          </EmptyState>
        ) : (
          <EmptyState title="Nenhum card aqui" description="Nenhum card nos planos visíveis." icon="check" />
        )
      ) : null}
      {groups.map((g) => (
        <PlanGroup key={g.p.id} p={g.p} tasks={g.tasks} />
      ))}
      <Collapsible title="Planos" description="Quais planos aparecem no painel">
        <Stack gap="xs">
          {s.plans.map((p) => {
            const countLabel = p.total !== undefined && p.total !== p.mine ? `${p.mine} seu(s) / ${p.total} total` : `${p.mine} seu(s)`
            return (
              <Switch
                key={p.id}
                label={`${p.title} · ${countLabel}${p.container === 'roster' ? ' · roster' : ''}`}
                checked={p.shown}
                onChange={(v) => togglePlan(p.id, v)}
              />
            )
          })}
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
  const selectedId = read(selectedTaskId)
  if (!s) return <Spinner label="Lendo o Planner" />
  const selectedTask = selectedId ? s.tasks.find((t) => t.id === selectedId) : undefined
  const selectedPlan = selectedTask ? s.plans.find((p) => p.id === selectedTask.planId) : undefined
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
      ) : selectedTask ? (
        <TaskDetail
          task={selectedTask}
          plan={selectedPlan}
          buckets={(s.buckets ?? []).filter((b) => b.planId === selectedTask.planId)}
          snapshotStatus={s.status}
          tenantId={s.tenantId}
        />
      ) : (
        <Board s={s} />
      )}
    </Stack>
  )
}
