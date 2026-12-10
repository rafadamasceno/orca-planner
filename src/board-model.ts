// Lógica pura do Dashboard em tela cheia (v0.3.0 — interativo com ETag, fotos e drag-and-drop).
// Sem acesso a DOM, rede ou Node — compartilhada entre src/board.ts e os testes em Node.
import type { AssigneeInfo, BoardPrefs, PlanBucket, PlanInfo, Snapshot, TaskAssignmentPatchValue, TaskInfo, TaskPatch } from './protocol'

export type ViewMode = 'board' | 'list'
export type GroupBy = 'bucket' | 'assignee' | 'status'
export type StatusFilter = 'open' | 'not-started' | 'in-progress' | 'overdue' | 'completed' | 'all'
export type PriorityFilter = 'all' | 'urgent' | 'important' | 'medium' | 'low'
export type AssigneeFilter = 'all' | 'mine-or-unassigned' | 'mine' | 'unassigned' | `user:${string}`
export type DueFilter = 'all' | 'overdue' | 'today' | 'tomorrow' | 'this-week' | 'next-week' | 'future' | 'no-date'
export type SortColumn = 'title' | 'plan' | 'bucket' | 'assignee' | 'status' | 'priority' | 'due' | 'checklist'
export type SortDirection = 'asc' | 'desc'

export interface BoardFilters {
  planId: string
  query: string
  assignee: AssigneeFilter
  status: StatusFilter
  priority: PriorityFilter
  bucket: string
  due: DueFilter
  category: string
}

export const DEFAULT_FILTERS: BoardFilters = {
  planId: 'all',
  query: '',
  assignee: 'all',
  status: 'all',
  priority: 'all',
  bucket: 'all',
  due: 'all',
  category: 'all'
}

export interface BoardColumn {
  id: string
  title: string
  subtitle?: string
  badge?: string
  kind: GroupBy
  isMe?: boolean
  isUnassigned?: boolean
  userId?: string
  photoDataUrl?: string
  planId?: string
  bucketId?: string
  bucketEtag?: string
  bucketOrderHint?: string
  openTasks: TaskInfo[]
  completedTasks: TaskInfo[]
  totalCount: number
}

export interface BucketOption {
  value: string
  label: string
}

export interface CategoryOption {
  key: string
  label: string
  color: string
}

const PLANNER_WEB = 'https://planner.cloud.microsoft/webui/plan'
const DAY_MS = 24 * 3600_000

const VALID_STATUS_FILTERS = new Set<StatusFilter>(['open', 'not-started', 'in-progress', 'overdue', 'completed', 'all'])
const VALID_PRIORITY_FILTERS = new Set<PriorityFilter>(['all', 'urgent', 'important', 'medium', 'low'])
const VALID_DUE_FILTERS = new Set<DueFilter>(['all', 'overdue', 'today', 'tomorrow', 'this-week', 'next-week', 'future', 'no-date'])
const VALID_SORT_COLS = new Set<SortColumn>(['title', 'plan', 'bucket', 'assignee', 'status', 'priority', 'due', 'checklist'])

/** Paleta inspirada nos rótulos do Microsoft Planner (`category1`..`category25`). */
const CATEGORY_PALETTE = [
  '#e11d48',
  '#dc2626',
  '#ea580c',
  '#d97706',
  '#16a34a',
  '#0d9488',
  '#0284c7',
  '#4f46e5',
  '#7c3aed',
  '#9333ea',
  '#c026d3',
  '#65a30d',
  '#059669',
  '#0891b2',
  '#2563eb',
  '#b45309',
  '#9f1239',
  '#475569',
  '#52525b',
  '#57534e',
  '#be123c',
  '#15803d',
  '#0369a1',
  '#6d28d9',
  '#a16207'
]

export function planUrl(planId: string, tenantId: string | null): string {
  return `${PLANNER_WEB}/${encodeURIComponent(planId)}/view/board${tenantId ? `?tid=${encodeURIComponent(tenantId)}` : ''}`
}

export function hasWriteScope(scopes: string | undefined | null): boolean {
  return /\bTasks\.ReadWrite\b/i.test(scopes ?? '')
}

export function normalizeSearch(text: string): string {
  return text
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '')
    .toLowerCase()
    .trim()
}

/** Comparação ordinal CRESCENTE de `orderHint` para cards no quadro de buckets (`bucketTaskBoardFormat.orderHint` / `task.orderHint`). */
export function compareOrderHint(a: string, b: string): number {
  if (!a && !b) return 0
  if (!a) return 1
  if (!b) return -1
  return a < b ? -1 : a > b ? 1 : 0
}

/** Comparação ordinal DECRESCENTE de `orderHint` para buckets (`plannerBucket.orderHint`, paridade com o Microsoft Planner Web). */
export function compareBucketOrderHint(a: string, b: string): number {
  if (!a && !b) return 0
  if (!a) return 1
  if (!b) return -1
  return a > b ? -1 : a < b ? 1 : 0
}

/**
 * Calcula o `orderHint` oficial do Microsoft Planner para posicionar um card em ordem CRESCENTE
 * (topo -> fundo dentro de um bucket via `bucketTaskBoardFormat.orderHint`).
 * O Graph interpreta `"<A> <B>!"` gerando `R` tal que `A < R < B` em ASCII crescente:
 * - Topo (`!prevTop`): `" <nextBottom>!"` gera `R < nextBottom`
 * - Fundo (`!nextBottom`): `"<prevTop> !"` gera `R > prevTop`
 * - Meio: `"<prevTop> <nextBottom>!"` gera `prevTop < R < nextBottom`
 */
export function computeOrderHint(prevTopHint?: string | null, nextBottomHint?: string | null): string {
  const prev = typeof prevTopHint === 'string' ? prevTopHint : ''
  const next = typeof nextBottomHint === 'string' ? nextBottomHint : ''
  if (!prev && !next) return ' !'
  if (!prev) return ` ${next}!`
  if (!next) return `${prev} !`
  return `${prev} ${next}!`
}

/**
 * Calcula o `orderHint` oficial do Microsoft Planner para posicionar um bucket em ordem DECRESCENTE
 * (esquerda -> direita). O Graph interpreta `"<A> <B>!"` gerando `R` tal que `A < R < B`:
 * - Esquerda (`!prevLeft`): `"<nextRight> !"` gera `R > nextRight`
 * - Direita (`!nextRight`): `" <prevLeft>!"` gera `R < prevLeft`
 * - Meio: `"<nextRight> <prevLeft>!"` gera `nextRight < R < prevLeft`
 */
export function computeBucketOrderHint(prevLeftHint?: string | null, nextRightHint?: string | null): string {
  const prevLeft = typeof prevLeftHint === 'string' ? prevLeftHint : ''
  const nextRight = typeof nextRightHint === 'string' ? nextRightHint : ''
  if (!prevLeft && !nextRight) return ' !'
  if (!prevLeft) return `${nextRight} !`
  if (!nextRight) return ` ${prevLeft}!`
  return `${nextRight} ${prevLeft}!`
}

export function statusLabel(pct: number): string {
  return pct >= 100 ? 'Concluída' : pct > 0 ? 'Em andamento' : 'Não iniciada'
}

export function priorityLabel(priority: number): string {
  if (priority === 1) return 'Urgente'
  if (priority === 3) return 'Importante'
  if (priority === 9) return 'Baixa'
  return 'Média'
}

export function priorityWeight(priority: number): number {
  if (priority === 1) return 0
  if (priority === 3) return 1
  if (priority === 9) return 3
  return 2
}

export function checklistProgress(task: TaskInfo): { done: number; total: number } | null {
  const total = Number(task.checklistItemCount ?? 0)
  if (!Number.isFinite(total) || total <= 0) return null
  const active = Math.max(0, Number(task.activeChecklistItemCount ?? 0) || 0)
  const done = Math.max(0, Math.min(total, total - active))
  return { done, total }
}

export function dueLabel(iso: string | null | undefined, now = Date.now()): { text: string; overdue: boolean } | null {
  if (!iso) return null
  const d = new Date(iso)
  if (Number.isNaN(d.getTime())) return null
  const text = d.toLocaleDateString('pt-BR', { day: '2-digit', month: '2-digit', year: '2-digit', timeZone: 'UTC' })
  return { text, overdue: classifyDueRange(iso, now) === 'overdue' }
}

export function formatDateBr(iso: string | null | undefined): string | null {
  if (!iso) return null
  const d = new Date(iso)
  if (Number.isNaN(d.getTime())) return null
  return d.toLocaleDateString('pt-BR', { day: '2-digit', month: '2-digit', year: 'numeric', timeZone: 'UTC' })
}

export function formatDateInput(iso: string | null | undefined): string {
  if (!iso) return ''
  const d = new Date(iso)
  if (Number.isNaN(d.getTime())) return ''
  return d.toISOString().slice(0, 10)
}

export function dateInputToIso(value: string): string | null {
  const clean = value.trim()
  if (!clean) return null
  if (!/^\d{4}-\d{2}-\d{2}$/.test(clean)) return null
  const iso = `${clean}T00:00:00Z`
  return Number.isNaN(Date.parse(iso)) ? null : iso
}

export function formatRelativePtBr(at: number | null, now = Date.now()): string {
  if (!at) return ''
  const diffSec = Math.max(0, Math.floor((now - at) / 1000))
  if (diffSec < 45) return 'agora'
  const diffMin = Math.floor(diffSec / 60)
  if (diffMin < 60) return `há ${diffMin} min`
  const diffH = Math.floor(diffMin / 60)
  if (diffH < 24) return `há ${diffH} h`
  const diffD = Math.floor(diffH / 24)
  return `há ${diffD} d`
}

/** Classifica o prazo nas faixas padrão do Microsoft Planner (base UTC de calendário). */
export function classifyDueRange(iso: string | null | undefined, now = Date.now()): Exclude<DueFilter, 'all'> {
  if (!iso) return 'no-date'
  const d = new Date(iso)
  if (Number.isNaN(d.getTime())) return 'no-date'
  const nowDate = new Date(now)
  const todayUtc = Date.UTC(nowDate.getUTCFullYear(), nowDate.getUTCMonth(), nowDate.getUTCDate())
  const dueUtc = Date.UTC(d.getUTCFullYear(), d.getUTCMonth(), d.getUTCDate())
  const diffDays = Math.round((dueUtc - todayUtc) / DAY_MS)
  if (diffDays < 0) return 'overdue'
  if (diffDays === 0) return 'today'
  if (diffDays === 1) return 'tomorrow'
  // Semana segunda..domingo (getUTCDay: 0=dom, 1=seg ... 6=sáb).
  const dayOfWeek = nowDate.getUTCDay()
  const daysUntilSunday = dayOfWeek === 0 ? 0 : 7 - dayOfWeek
  if (diffDays <= daysUntilSunday) return 'this-week'
  if (diffDays <= daysUntilSunday + 7) return 'next-week'
  return 'future'
}

export function categoryColor(key: string): string {
  const num = Number(key.replace(/^category/, ''))
  if (!Number.isInteger(num) || num < 1) return CATEGORY_PALETTE[0]
  return CATEGORY_PALETTE[(num - 1) % CATEGORY_PALETTE.length]
}

export function categoryLabel(key: string, plan?: PlanInfo): string {
  const custom = plan?.categories?.[key]?.trim()
  if (custom) return custom
  const num = Number(key.replace(/^category/, ''))
  return Number.isInteger(num) && num >= 1 ? `Rótulo ${num}` : key
}

export function shortFallbackName(userId: string): string {
  const clean = userId.trim()
  if (!clean) return 'Outro membro'
  return `Usuário ${clean.length > 8 ? clean.slice(0, 8) : clean}`
}

export function isAssignedToMe(task: TaskInfo): boolean {
  return task.assignedToMe !== false
}

export function isUnassigned(task: TaskInfo): boolean {
  if (Array.isArray(task.assigneeIds)) return task.assigneeIds.length === 0 && task.assignedToMe !== true
  return task.assigneeCount === 0
}

/** Resolve lista de responsáveis de um card usando nomes e fotos em memória ou fallback seguro. */
export function resolveTaskAssignees(
  task: TaskInfo,
  snapshot: Pick<Snapshot, 'meId' | 'meDisplayName' | 'mePhotoDataUrl'>
): AssigneeInfo[] {
  if (Array.isArray(task.assignees) && task.assignees.length > 0) {
    return task.assignees.map((a) => {
      const photoDataUrl = a.photoDataUrl ?? (a.isMe ? snapshot.mePhotoDataUrl ?? undefined : undefined)
      return {
        id: a.id,
        displayName: a.isMe ? a.displayName || snapshot.meDisplayName || 'Você' : a.displayName || shortFallbackName(a.id),
        ...(a.isMe ? { isMe: true } : {}),
        ...(photoDataUrl ? { photoDataUrl } : {})
      }
    })
  }
  if (Array.isArray(task.assigneeIds) && task.assigneeIds.length > 0) {
    return task.assigneeIds.map((uid) => {
      const isMe = Boolean(snapshot.meId && uid === snapshot.meId)
      const photoDataUrl = isMe ? snapshot.mePhotoDataUrl ?? undefined : undefined
      return {
        id: uid,
        displayName: isMe ? snapshot.meDisplayName || 'Você' : shortFallbackName(uid),
        ...(isMe ? { isMe: true } : {}),
        ...(photoDataUrl ? { photoDataUrl } : {})
      }
    })
  }
  if (task.assignedToMe === true) {
    return [
      {
        id: snapshot.meId || '__me__',
        displayName: snapshot.meDisplayName || 'Você',
        isMe: true,
        ...(snapshot.mePhotoDataUrl ? { photoDataUrl: snapshot.mePhotoDataUrl } : {})
      }
    ]
  }
  if ((task.assigneeCount ?? 0) > 0) {
    return [{ id: '__other__', displayName: (task.assigneeCount ?? 1) > 1 ? `Equipe (${task.assigneeCount})` : 'Outro membro' }]
  }
  return []
}

export function formatAssigneesSummary(assignees: AssigneeInfo[]): string {
  if (assignees.length === 0) return 'Sem responsável'
  return assignees.map((a) => a.displayName).join(', ')
}

/** Iniciais a partir do nome real (ex.: "Rafa Damasceno" -> "RD"). Nunca retorna "VC". */
export function initialsOf(name: string): string {
  const clean = name.trim()
  if (!clean) return '?'
  const parts = clean.split(/\s+/).filter(Boolean)
  if (parts.length >= 2) return (parts[0][0] + parts[parts.length - 1][0]).toUpperCase()
  return clean.slice(0, 2).toUpperCase()
}

export function hydrateBoardPrefs(prefs: BoardPrefs | null | undefined): {
  viewMode: ViewMode
  groupBy: GroupBy
  filters: BoardFilters
  sortColumn: SortColumn
  sortDirection: SortDirection
  assigneeColumnOrder: string[]
} {
  const viewMode: ViewMode = prefs?.viewMode === 'list' ? 'list' : 'board'
  const groupBy: GroupBy =
    prefs?.groupBy === 'assignee' || prefs?.groupBy === 'status' || prefs?.groupBy === 'bucket' ? prefs.groupBy : 'bucket'
  const rawF = prefs?.filters ?? {}
  const assigneeRaw = typeof rawF.assignee === 'string' ? rawF.assignee : 'all'
  const assignee: AssigneeFilter =
    assigneeRaw === 'all' ||
    assigneeRaw === 'mine-or-unassigned' ||
    assigneeRaw === 'mine' ||
    assigneeRaw === 'unassigned' ||
    assigneeRaw.startsWith('user:')
      ? (assigneeRaw as AssigneeFilter)
      : 'all'
  const filters: BoardFilters = {
    planId: typeof rawF.planId === 'string' && rawF.planId ? rawF.planId : DEFAULT_FILTERS.planId,
    query: '',
    assignee,
    status: VALID_STATUS_FILTERS.has(rawF.status as StatusFilter) ? (rawF.status as StatusFilter) : DEFAULT_FILTERS.status,
    priority: VALID_PRIORITY_FILTERS.has(rawF.priority as PriorityFilter)
      ? (rawF.priority as PriorityFilter)
      : DEFAULT_FILTERS.priority,
    bucket: typeof rawF.bucket === 'string' && rawF.bucket ? rawF.bucket : DEFAULT_FILTERS.bucket,
    due: VALID_DUE_FILTERS.has(rawF.due as DueFilter) ? (rawF.due as DueFilter) : DEFAULT_FILTERS.due,
    category: typeof rawF.category === 'string' && rawF.category ? rawF.category : DEFAULT_FILTERS.category
  }
  const sortColumn: SortColumn = VALID_SORT_COLS.has(prefs?.sortColumn as SortColumn) ? (prefs!.sortColumn as SortColumn) : 'due'
  const sortDirection: SortDirection = prefs?.sortDirection === 'desc' ? 'desc' : 'asc'
  const assigneeColumnOrder = Array.isArray(prefs?.assigneeColumnOrder)
    ? [...new Set(prefs.assigneeColumnOrder.filter((v): v is string => typeof v === 'string' && v.length > 0))]
    : []
  return { viewMode, groupBy, filters, sortColumn, sortDirection, assigneeColumnOrder }
}

export function serializeBoardPrefs(state: {
  viewMode: ViewMode
  groupBy: GroupBy
  filters: BoardFilters
  sortColumn: SortColumn
  sortDirection: SortDirection
  assigneeColumnOrder: string[]
}): BoardPrefs {
  return {
    viewMode: state.viewMode,
    groupBy: state.groupBy,
    filters: {
      planId: state.filters.planId,
      assignee: state.filters.assignee,
      status: state.filters.status,
      priority: state.filters.priority,
      bucket: state.filters.bucket,
      due: state.filters.due,
      category: state.filters.category
    },
    sortColumn: state.sortColumn,
    sortDirection: state.sortDirection,
    ...(state.assigneeColumnOrder.length > 0 ? { assigneeColumnOrder: state.assigneeColumnOrder } : {})
  }
}

export function hasActiveFilters(filters: BoardFilters): boolean {
  return (
    filters.query.trim() !== '' ||
    filters.assignee !== DEFAULT_FILTERS.assignee ||
    filters.status !== DEFAULT_FILTERS.status ||
    filters.priority !== DEFAULT_FILTERS.priority ||
    filters.bucket !== DEFAULT_FILTERS.bucket ||
    filters.due !== DEFAULT_FILTERS.due ||
    filters.category !== DEFAULT_FILTERS.category
  )
}

export function getActivePlans(snapshot: Snapshot, planId: string): PlanInfo[] {
  const shown = snapshot.plans.filter((p) => p.shown)
  if (planId === 'all') return shown
  return shown.filter((p) => p.id === planId)
}

/** Valor estável para identificar um bucket no filtro (por ID quando existir, ou por nome). */
export function taskBucketKey(task: TaskInfo): string {
  if (task.bucketId) return `id:${task.bucketId}`
  if (task.bucketName.trim()) return `name:${task.planId}:${task.bucketName.trim()}`
  return 'none'
}

export function listBucketOptions(snapshot: Snapshot, planId: string): BucketOption[] {
  const activePlans = getActivePlans(snapshot, planId)
  const activeIds = new Set(activePlans.map((p) => p.id))
  const plansById = new Map(activePlans.map((p) => [p.id, p]))
  const multiplePlans = activePlans.length > 1
  const options: BucketOption[] = []
  const seen = new Set<string>()

  const sortedBuckets = [...(snapshot.buckets ?? [])]
    .filter((b) => activeIds.has(b.planId))
    .sort((a, b) => {
      const pa = activePlans.findIndex((p) => p.id === a.planId)
      const pb = activePlans.findIndex((p) => p.id === b.planId)
      if (pa !== pb) return pa - pb
      return compareBucketOrderHint(a.orderHint, b.orderHint) || a.name.localeCompare(b.name, 'pt-BR') || a.id.localeCompare(b.id)
    })

  for (const b of sortedBuckets) {
    const value = `id:${b.id}`
    if (seen.has(value)) continue
    seen.add(value)
    const planName = plansById.get(b.planId)?.title
    const label = multiplePlans && planName ? `${b.name || '(sem nome)'} — ${planName}` : b.name || '(sem nome)'
    options.push({ value, label })
  }

  let hasUnbucketed = false
  for (const t of snapshot.tasks) {
    if (!activeIds.has(t.planId)) continue
    const key = taskBucketKey(t)
    if (key === 'none') {
      hasUnbucketed = true
      continue
    }
    if (!seen.has(key)) {
      seen.add(key)
      const planName = plansById.get(t.planId)?.title
      const label = multiplePlans && planName ? `${t.bucketName || '(sem bucket)'} — ${planName}` : t.bucketName || '(sem bucket)'
      options.push({ value: key, label })
    }
  }
  if (hasUnbucketed) options.push({ value: 'none', label: 'Sem bucket' })
  return options
}

/** Lista todos os usuários presentes nos cards dos planos ativos (próprio usuário primeiro, depois colegas A-Z). */
export function listAssigneeUsers(snapshot: Snapshot, planId: string): AssigneeInfo[] {
  const activePlans = getActivePlans(snapshot, planId)
  const activeIds = new Set(activePlans.map((p) => p.id))
  const byId = new Map<string, AssigneeInfo>()

  if (snapshot.meId) {
    byId.set(snapshot.meId, {
      id: snapshot.meId,
      displayName: snapshot.meDisplayName?.trim() || 'Você',
      isMe: true,
      ...(snapshot.mePhotoDataUrl ? { photoDataUrl: snapshot.mePhotoDataUrl } : {})
    })
  }

  for (const t of snapshot.tasks) {
    if (!activeIds.has(t.planId)) continue
    for (const a of resolveTaskAssignees(t, snapshot)) {
      if (a.id === '__other__') continue
      const existing = byId.get(a.id)
      if (!existing) {
        byId.set(a.id, a)
      } else {
        if (!existing.photoDataUrl && a.photoDataUrl) existing.photoDataUrl = a.photoDataUrl
        if (a.isMe) existing.isMe = true
      }
    }
  }

  return [...byId.values()].sort((a, b) => {
    if (a.isMe && !b.isMe) return -1
    if (!a.isMe && b.isMe) return 1
    return a.displayName.localeCompare(b.displayName, 'pt-BR')
  })
}

export function listCategoryOptions(snapshot: Snapshot, planId: string): CategoryOption[] {
  const activePlans = getActivePlans(snapshot, planId)
  const activeIds = new Set(activePlans.map((p) => p.id))
  const byKey = new Map<string, Set<string>>()

  for (const p of activePlans) {
    for (const [k, label] of Object.entries(p.categories ?? {})) {
      if (!byKey.has(k)) byKey.set(k, new Set())
      if (label.trim()) byKey.get(k)!.add(label.trim())
    }
  }
  for (const t of snapshot.tasks) {
    if (!activeIds.has(t.planId)) continue
    const plan = activePlans.find((p) => p.id === t.planId)
    for (const k of t.appliedCategories ?? []) {
      if (!byKey.has(k)) byKey.set(k, new Set())
      const lbl = plan?.categories?.[k]?.trim()
      if (lbl) byKey.get(k)!.add(lbl)
    }
  }

  return [...byKey.entries()]
    .sort(([a], [b]) => Number(a.replace(/^category/, '')) - Number(b.replace(/^category/, '')))
    .map(([key, labels]) => ({
      key,
      label: labels.size > 0 ? [...labels].join(' / ') : categoryLabel(key),
      color: categoryColor(key)
    }))
}

export function filterBoardTasks(snapshot: Snapshot, filters: BoardFilters, now = Date.now()): TaskInfo[] {
  const activePlans = getActivePlans(snapshot, filters.planId)
  const activeIds = new Set(activePlans.map((p) => p.id))
  const plansById = new Map(activePlans.map((p) => [p.id, p]))
  const q = normalizeSearch(filters.query)

  return snapshot.tasks.filter((t) => {
    if (!activeIds.has(t.planId)) return false

    if (filters.status === 'open' && t.percentComplete >= 100) return false
    if (filters.status === 'not-started' && t.percentComplete !== 0) return false
    if (filters.status === 'in-progress' && !(t.percentComplete > 0 && t.percentComplete < 100)) return false
    if (filters.status === 'overdue' && !(t.percentComplete < 100 && classifyDueRange(t.dueDateTime, now) === 'overdue')) return false
    if (filters.status === 'completed' && t.percentComplete < 100) return false

    if (filters.priority === 'urgent' && t.priority !== 1) return false
    if (filters.priority === 'important' && t.priority > 3) return false
    if (filters.priority === 'medium' && (t.priority === 1 || t.priority === 3 || t.priority === 9)) return false
    if (filters.priority === 'low' && t.priority !== 9) return false

    if (filters.assignee === 'mine' && !isAssignedToMe(t)) return false
    if (filters.assignee === 'unassigned' && !isUnassigned(t)) return false
    if (filters.assignee === 'mine-or-unassigned' && !isAssignedToMe(t) && !isUnassigned(t)) return false
    if (filters.assignee.startsWith('user:')) {
      const targetUid = filters.assignee.slice(5)
      const assignees = resolveTaskAssignees(t, snapshot)
      const match =
        assignees.some((a) => a.id === targetUid) ||
        (Boolean(snapshot.meId) && targetUid === snapshot.meId && t.assignedToMe === true)
      if (!match) return false
    }

    if (filters.bucket !== 'all' && taskBucketKey(t) !== filters.bucket) return false

    if (filters.due !== 'all') {
      const range = classifyDueRange(t.dueDateTime, now)
      if (filters.due === 'overdue') {
        if (t.percentComplete >= 100 || range !== 'overdue') return false
      } else if (range !== filters.due) {
        return false
      }
    }

    if (filters.category !== 'all' && !(t.appliedCategories ?? []).includes(filters.category)) return false

    if (q) {
      const plan = plansById.get(t.planId)
      const assignees = resolveTaskAssignees(t, snapshot)
      const assigneeText = assignees.map((a) => `${a.displayName} ${a.isMe ? 'voce' : ''}`).join(' ')
      const catText = (t.appliedCategories ?? []).map((k) => categoryLabel(k, plan)).join(' ')
      const haystack = [t.title, t.bucketName, plan?.title ?? '', assigneeText, catText].map(normalizeSearch)
      if (!haystack.some((h) => h.includes(q))) return false
    }

    return true
  })
}

/** Ordenação dentro de uma coluna do Quadro: respeita `bucketOrderHint || orderHint` CRESCENTE em Bucket. */
export function sortColumnTasks(tasks: TaskInfo[], respectOrderHint = false): TaskInfo[] {
  const rank = (t: TaskInfo) => (t.percentComplete >= 100 ? 2 : t.percentComplete > 0 ? 0 : 1)
  const due = (t: TaskInfo) => (t.dueDateTime ? Date.parse(t.dueDateTime) : Number.MAX_SAFE_INTEGER)
  return [...tasks].sort((a, b) => {
    if (respectOrderHint) {
      const ah = a.bucketOrderHint || a.orderHint || ''
      const bh = b.bucketOrderHint || b.orderHint || ''
      if (ah || bh) {
        const oh = compareOrderHint(ah, bh)
        if (oh !== 0) return oh
      }
    }
    const r = rank(a) - rank(b)
    if (r !== 0) return r
    const d = due(a) - due(b)
    if (d !== 0) return d
    const p = priorityWeight(a.priority) - priorityWeight(b.priority)
    if (p !== 0) return p
    return a.title.localeCompare(b.title, 'pt-BR')
  })
}

export function sortBoardTasksForList(
  tasks: TaskInfo[],
  snapshot: Snapshot,
  column: SortColumn,
  direction: SortDirection
): TaskInfo[] {
  const plansById = new Map(snapshot.plans.map((p) => [p.id, p]))
  const mult = direction === 'asc' ? 1 : -1

  return [...tasks].sort((a, b) => {
    let cmp = 0
    switch (column) {
      case 'title':
        cmp = a.title.localeCompare(b.title, 'pt-BR')
        break
      case 'plan':
        cmp = (plansById.get(a.planId)?.title ?? '').localeCompare(plansById.get(b.planId)?.title ?? '', 'pt-BR')
        break
      case 'bucket':
        cmp = (a.bucketName || '').localeCompare(b.bucketName || '', 'pt-BR')
        break
      case 'assignee': {
        const aName = formatAssigneesSummary(resolveTaskAssignees(a, snapshot))
        const bName = formatAssigneesSummary(resolveTaskAssignees(b, snapshot))
        cmp = aName.localeCompare(bName, 'pt-BR')
        break
      }
      case 'status': {
        const sRank = (t: TaskInfo) => (t.percentComplete >= 100 ? 2 : t.percentComplete > 0 ? 1 : 0)
        cmp = sRank(a) - sRank(b)
        break
      }
      case 'priority':
        cmp = priorityWeight(a.priority) - priorityWeight(b.priority)
        break
      case 'due': {
        const aDue = a.dueDateTime ? Date.parse(a.dueDateTime) : Number.MAX_SAFE_INTEGER
        const bDue = b.dueDateTime ? Date.parse(b.dueDateTime) : Number.MAX_SAFE_INTEGER
        cmp = aDue - bDue
        break
      }
      case 'checklist': {
        const aP = checklistProgress(a)
        const bP = checklistProgress(b)
        const aRatio = aP ? aP.done / aP.total : -1
        const bRatio = bP ? bP.done / bP.total : -1
        cmp = aRatio - bRatio || (aP?.total ?? 0) - (bP?.total ?? 0)
        break
      }
    }
    if (cmp !== 0) return cmp * mult
    return a.title.localeCompare(b.title, 'pt-BR')
  })
}

function splitOpenCompleted(tasks: TaskInfo[], respectOrderHint = false): { openTasks: TaskInfo[]; completedTasks: TaskInfo[] } {
  const openTasks: TaskInfo[] = []
  const completedTasks: TaskInfo[] = []
  for (const t of tasks) {
    if (t.percentComplete >= 100) completedTasks.push(t)
    else openTasks.push(t)
  }
  return {
    openTasks: sortColumnTasks(openTasks, respectOrderHint),
    completedTasks: sortColumnTasks(completedTasks, false)
  }
}

/** Reordena uma lista de IDs movendo `draggedId` antes ou depois de `targetId`. */
export function reorderIdList(ids: string[], draggedId: string, targetId: string, placeAfter = false): string[] | null {
  if (draggedId === targetId) return null
  const fromIdx = ids.indexOf(draggedId)
  const targetIdx = ids.indexOf(targetId)
  if (fromIdx < 0 || targetIdx < 0) return null
  const without = ids.filter((id) => id !== draggedId)
  const insertAt = without.indexOf(targetId) + (placeAfter ? 1 : 0)
  const next = [...without.slice(0, insertAt), draggedId, ...without.slice(insertAt)]
  if (next.every((id, i) => id === ids[i])) return null
  return next
}

/** Calcula o novo `orderHint` de um bucket ao arrastá-lo para antes/depois de outro bucket do mesmo plano (ordem decrescente). */
export function computeBucketColumnOrderHint(
  planBuckets: PlanBucket[],
  draggedBucketId: string,
  targetBucketId: string,
  placeAfter = false
): string | null {
  const sorted = [...planBuckets].sort(
    (a, b) => compareBucketOrderHint(a.orderHint, b.orderHint) || a.name.localeCompare(b.name, 'pt-BR') || a.id.localeCompare(b.id)
  )
  const ids = sorted.map((b) => b.id)
  const reordered = reorderIdList(ids, draggedBucketId, targetBucketId, placeAfter)
  if (!reordered) return null
  const byId = new Map(sorted.map((b) => [b.id, b]))
  const idx = reordered.indexOf(draggedBucketId)
  const prevLeft = idx > 0 ? byId.get(reordered[idx - 1])?.orderHint : ''
  const nextRight = idx < reordered.length - 1 ? byId.get(reordered[idx + 1])?.orderHint : ''
  return computeBucketOrderHint(prevLeft, nextRight)
}

/** Monta o `TaskPatch` correspondente ao soltar um card em uma coluna/posição no Quadro. */
export function buildCardDropPatch(opts: {
  task: TaskInfo
  targetColumn: BoardColumn
  sourceColumnId?: string | null
  targetIndex?: number
  snapshot: Snapshot
}): { patch: TaskPatch } | { error: string } | null {
  const { task, targetColumn, sourceColumnId, targetIndex, snapshot } = opts

  if (targetColumn.kind === 'bucket') {
    if (targetColumn.planId && targetColumn.planId !== task.planId) {
      return { error: 'O Microsoft Planner não permite mover cards entre planos diferentes.' }
    }
    if (!targetColumn.bucketId) {
      return { error: 'Esta coluna não corresponde a um bucket válido do Planner.' }
    }
    const siblings = targetColumn.openTasks.filter((t) => t.id !== task.id)
    const clampedIdx =
      targetIndex === undefined ? siblings.length : Math.max(0, Math.min(siblings.length, targetIndex))
    const sameBucket = task.bucketId === targetColumn.bucketId
    if (sameBucket) {
      const currentIdx = targetColumn.openTasks.findIndex((t) => t.id === task.id)
      if (currentIdx === clampedIdx) return null
    }
    const prevTopHint = clampedIdx > 0 ? siblings[clampedIdx - 1]?.bucketOrderHint || siblings[clampedIdx - 1]?.orderHint || '' : ''
    const nextBottomHint = clampedIdx < siblings.length ? siblings[clampedIdx]?.bucketOrderHint || siblings[clampedIdx]?.orderHint || '' : ''
    const bucketOrderHint = computeOrderHint(prevTopHint, nextBottomHint)
    return {
      patch: sameBucket ? { bucketOrderHint } : { bucketId: targetColumn.bucketId, bucketOrderHint }
    }
  }

  if (targetColumn.kind === 'status') {
    const nextPct: 0 | 50 | 100 =
      targetColumn.id === 'status:completed' ? 100 : targetColumn.id === 'status:in-progress' ? 50 : 0
    const curNorm = task.percentComplete >= 100 ? 100 : task.percentComplete > 0 ? 50 : 0
    if (curNorm === nextPct) return null
    return { patch: { percentComplete: nextPct } }
  }

  // targetColumn.kind === 'assignee'
  const currentIds = new Set(resolveTaskAssignees(task, snapshot).map((a) => a.id).filter((id) => id !== '__me__' && id !== '__other__'))
  const sourceUid =
    sourceColumnId === 'assignee:me'
      ? snapshot.meId ?? null
      : sourceColumnId && sourceColumnId.startsWith('assignee:') && sourceColumnId !== 'assignee:unassigned'
        ? sourceColumnId.slice('assignee:'.length)
        : null

  if (targetColumn.isUnassigned) {
    const assignments: Record<string, TaskAssignmentPatchValue> = {}
    if (sourceUid && currentIds.has(sourceUid)) {
      assignments[sourceUid] = null
    } else {
      for (const uid of currentIds) assignments[uid] = null
    }
    if (Object.keys(assignments).length === 0) return null
    return { patch: { assignments } }
  }

  const targetUid = targetColumn.isMe ? snapshot.meId ?? null : targetColumn.userId ?? null
  if (!targetUid) {
    return { error: 'Não foi possível identificar o ID do responsável de destino.' }
  }
  if (sourceUid === targetUid) return null

  const assignments: Record<string, TaskAssignmentPatchValue> = {}
  if (!currentIds.has(targetUid)) {
    assignments[targetUid] = { '@odata.type': '#microsoft.graph.plannerAssignment', orderHint: ' !' }
  }
  if (sourceUid && sourceUid !== targetUid && currentIds.has(sourceUid)) {
    assignments[sourceUid] = null
  }
  if (Object.keys(assignments).length === 0) return null
  return { patch: { assignments } }
}

/** Constrói as colunas do Quadro para os 3 modos de agrupamento: Bucket, Atribuído a e Status. */
export function buildBoardColumns(
  snapshot: Snapshot,
  filteredTasks: TaskInfo[],
  groupBy: GroupBy,
  filters: BoardFilters,
  assigneeColumnOrder: string[] = []
): BoardColumn[] {
  const activePlans = getActivePlans(snapshot, filters.planId)
  const activeIds = new Set(activePlans.map((p) => p.id))
  const plansById = new Map(activePlans.map((p) => [p.id, p]))
  const multiplePlans = activePlans.length > 1

  if (groupBy === 'status') {
    const notStarted = sortColumnTasks(filteredTasks.filter((t) => t.percentComplete === 0))
    const inProgress = sortColumnTasks(filteredTasks.filter((t) => t.percentComplete > 0 && t.percentComplete < 100))
    const completed = sortColumnTasks(filteredTasks.filter((t) => t.percentComplete >= 100))
    return [
      { id: 'status:not-started', title: 'Não iniciada', kind: 'status', openTasks: notStarted, completedTasks: [], totalCount: notStarted.length },
      { id: 'status:in-progress', title: 'Em andamento', kind: 'status', openTasks: inProgress, completedTasks: [], totalCount: inProgress.length },
      { id: 'status:completed', title: 'Concluída', kind: 'status', openTasks: completed, completedTasks: [], totalCount: completed.length }
    ]
  }

  if (groupBy === 'assignee') {
    const unassigned: TaskInfo[] = []
    const mine: TaskInfo[] = []
    const others = new Map<string, { displayName: string; photoDataUrl?: string; tasks: TaskInfo[] }>()

    for (const t of filteredTasks) {
      const assignees = resolveTaskAssignees(t, snapshot)
      if (assignees.length === 0) {
        unassigned.push(t)
        continue
      }
      let addedMe = false
      const seenColIds = new Set<string>()
      for (const a of assignees) {
        if (a.isMe) {
          if (!addedMe) {
            mine.push(t)
            addedMe = true
          }
          continue
        }
        if (seenColIds.has(a.id)) continue
        seenColIds.add(a.id)
        const entry = others.get(a.id) ?? { displayName: a.displayName, photoDataUrl: a.photoDataUrl, tasks: [] }
        if (!entry.photoDataUrl && a.photoDataUrl) entry.photoDataUrl = a.photoDataUrl
        entry.tasks.push(t)
        others.set(a.id, entry)
      }
      if (!addedMe && t.assignedToMe === true) {
        mine.push(t)
      }
    }

    const columns: BoardColumn[] = []
    const filterUserId = filters.assignee.startsWith('user:') ? filters.assignee.slice(5) : null
    const showUnassigned =
      filters.assignee !== 'mine' && !filterUserId && (unassigned.length > 0 || filters.assignee === 'unassigned')
    if (showUnassigned) {
      const split = splitOpenCompleted(unassigned)
      columns.push({
        id: 'assignee:unassigned',
        title: 'Não atribuídas',
        kind: 'assignee',
        isUnassigned: true,
        ...split,
        totalCount: unassigned.length
      })
    }
    const filterIsMe = Boolean(snapshot.meId) && filterUserId === snapshot.meId
    const showMe =
      filters.assignee !== 'unassigned' &&
      (!filterUserId || filterIsMe) &&
      (mine.length > 0 || filters.assignee === 'mine' || filterIsMe)
    if (showMe) {
      const split = splitOpenCompleted(mine)
      const meName = snapshot.meDisplayName?.trim()
      columns.push({
        id: 'assignee:me',
        title: meName || 'Você',
        badge: 'Você',
        kind: 'assignee',
        isMe: true,
        ...(snapshot.meId ? { userId: snapshot.meId } : {}),
        ...(snapshot.mePhotoDataUrl ? { photoDataUrl: snapshot.mePhotoDataUrl } : {}),
        ...split,
        totalCount: mine.length
      })
    }
    const sortedOthers = [...others.entries()].sort(([, a], [, b]) => a.displayName.localeCompare(b.displayName, 'pt-BR'))
    for (const [id, entry] of sortedOthers) {
      const split = splitOpenCompleted(entry.tasks)
      columns.push({
        id: `assignee:${id}`,
        title: entry.displayName,
        kind: 'assignee',
        userId: id,
        ...(entry.photoDataUrl ? { photoDataUrl: entry.photoDataUrl } : {}),
        ...split,
        totalCount: entry.tasks.length
      })
    }

    if (assigneeColumnOrder.length > 0) {
      const orderRank = new Map(assigneeColumnOrder.map((id, idx) => [id, idx]))
      columns.sort((a, b) => {
        const ra = orderRank.get(a.id)
        const rb = orderRank.get(b.id)
        if (ra !== undefined && rb !== undefined) return ra - rb
        if (ra !== undefined) return -1
        if (rb !== undefined) return 1
        return 0
      })
    }
    return columns
  }

  // groupBy === 'bucket' (ordena buckets em ordem decrescente de orderHint, paridade Planner Web)
  const sortedActiveBuckets = [...(snapshot.buckets ?? [])]
    .filter((b) => activeIds.has(b.planId))
    .sort((a, b) => {
      const pa = activePlans.findIndex((p) => p.id === a.planId)
      const pb = activePlans.findIndex((p) => p.id === b.planId)
      if (pa !== pb) return pa - pb
      return compareBucketOrderHint(a.orderHint, b.orderHint) || a.name.localeCompare(b.name, 'pt-BR') || a.id.localeCompare(b.id)
    })

  const bucketMap = new Map<string, { bucket: PlanBucket; tasks: TaskInfo[] }>()
  for (const b of sortedActiveBuckets) {
    const key = `id:${b.id}`
    if (filters.bucket !== 'all' && filters.bucket !== key) continue
    if (!bucketMap.has(key)) bucketMap.set(key, { bucket: b, tasks: [] })
  }

  const fallbackBuckets = new Map<string, { title: string; subtitle?: string; planId?: string; tasks: TaskInfo[] }>()
  for (const t of filteredTasks) {
    const key = taskBucketKey(t)
    const known = bucketMap.get(key)
    if (known) {
      known.tasks.push(t)
      continue
    }
    const fbKey = key === 'none' ? 'none' : key
    const existing = fallbackBuckets.get(fbKey)
    if (existing) {
      existing.tasks.push(t)
    } else {
      const planTitle = plansById.get(t.planId)?.title
      fallbackBuckets.set(fbKey, {
        title: t.bucketName.trim() || 'Sem bucket',
        ...(multiplePlans && planTitle && key !== 'none' ? { subtitle: planTitle } : {}),
        planId: t.planId,
        tasks: [t]
      })
    }
  }

  const columns: BoardColumn[] = []
  for (const [key, { bucket, tasks }] of bucketMap.entries()) {
    const split = splitOpenCompleted(tasks, true)
    const planTitle = plansById.get(bucket.planId)?.title
    columns.push({
      id: `bucket:${key}`,
      title: bucket.name || '(sem nome)',
      ...(multiplePlans && planTitle ? { subtitle: planTitle } : {}),
      kind: 'bucket',
      planId: bucket.planId,
      bucketId: bucket.id,
      ...(bucket.etag ? { bucketEtag: bucket.etag } : {}),
      bucketOrderHint: bucket.orderHint,
      ...split,
      totalCount: tasks.length
    })
  }
  for (const [key, entry] of fallbackBuckets.entries()) {
    const split = splitOpenCompleted(entry.tasks, true)
    columns.push({
      id: `bucket:${key}`,
      title: entry.title,
      ...(entry.subtitle ? { subtitle: entry.subtitle } : {}),
      kind: 'bucket',
      ...(entry.planId ? { planId: entry.planId } : {}),
      ...split,
      totalCount: entry.tasks.length
    })
  }
  return columns
}
