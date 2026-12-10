// Lógica pura do Dashboard em tela cheia (v0.2.0, somente leitura).
// Sem acesso a DOM, rede ou Node — compartilhada entre src/board.ts e os testes em Node.
import type { AssigneeInfo, PlanBucket, PlanInfo, Snapshot, TaskInfo } from './protocol'

export type ViewMode = 'board' | 'list'
export type GroupBy = 'bucket' | 'assignee' | 'status'
export type StatusFilter = 'open' | 'not-started' | 'in-progress' | 'overdue' | 'completed' | 'all'
export type PriorityFilter = 'all' | 'urgent' | 'important' | 'medium' | 'low'
export type AssigneeFilter = 'all' | 'mine-or-unassigned' | 'mine' | 'unassigned'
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
  status: 'open',
  priority: 'all',
  bucket: 'all',
  due: 'all',
  category: 'all'
}

export interface BoardColumn {
  id: string
  title: string
  subtitle?: string
  kind: GroupBy
  isMe?: boolean
  isUnassigned?: boolean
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

/** Paleta inspirada nos rótulos do Microsoft Planner (`category1`..`category25`). */
const CATEGORY_PALETTE = [
  '#e11d48', // 1 rosa/vermelho
  '#dc2626', // 2 vermelho
  '#ea580c', // 3 laranja
  '#d97706', // 4 âmbar
  '#16a34a', // 5 verde
  '#0d9488', // 6 azul-petróleo
  '#0284c7', // 7 azul
  '#4f46e5', // 8 índigo
  '#7c3aed', // 9 roxo
  '#9333ea', // 10 violeta
  '#c026d3', // 11 fúcsia
  '#65a30d', // 12 lima
  '#059669', // 13 esmeralda
  '#0891b2', // 14 ciano
  '#2563eb', // 15 azul-royal
  '#b45309', // 16 bronze
  '#9f1239', // 17 vinho
  '#475569', // 18 ardósia
  '#52525b', // 19 zinco
  '#57534e', // 20 pedra
  '#be123c', // 21 carmesim
  '#15803d', // 22 floresta
  '#0369a1', // 23 oceano
  '#6d28d9', // 24 ametista
  '#a16207'  // 25 ocre
]

export function planUrl(planId: string, tenantId: string | null): string {
  return `${PLANNER_WEB}/${encodeURIComponent(planId)}/view/board${tenantId ? `?tid=${encodeURIComponent(tenantId)}` : ''}`
}

export function normalizeSearch(text: string): string {
  return text
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '')
    .toLowerCase()
    .trim()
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

export function dueLabel(iso: string | null, now = Date.now()): { text: string; overdue: boolean } | null {
  if (!iso) return null
  const d = new Date(iso)
  if (Number.isNaN(d.getTime())) return null
  const text = d.toLocaleDateString('pt-BR', { day: '2-digit', month: '2-digit', year: '2-digit', timeZone: 'UTC' })
  return { text, overdue: classifyDueRange(iso, now) === 'overdue' }
}

export function formatDateBr(iso: string | null): string | null {
  if (!iso) return null
  const d = new Date(iso)
  if (Number.isNaN(d.getTime())) return null
  return d.toLocaleDateString('pt-BR', { day: '2-digit', month: '2-digit', year: 'numeric', timeZone: 'UTC' })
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
export function classifyDueRange(iso: string | null, now = Date.now()): Exclude<DueFilter, 'all'> {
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

/** Resolve lista de responsáveis de um card usando nomes em memória ou fallback seguro. */
export function resolveTaskAssignees(task: TaskInfo, snapshot: Pick<Snapshot, 'meId' | 'meDisplayName'>): AssigneeInfo[] {
  if (Array.isArray(task.assignees) && task.assignees.length > 0) {
    return task.assignees.map((a) => ({
      id: a.id,
      displayName: a.isMe ? a.displayName || snapshot.meDisplayName || 'Você' : a.displayName || shortFallbackName(a.id),
      ...(a.isMe ? { isMe: true } : {})
    }))
  }
  if (Array.isArray(task.assigneeIds) && task.assigneeIds.length > 0) {
    return task.assigneeIds.map((uid) => {
      const isMe = Boolean(snapshot.meId && uid === snapshot.meId)
      return {
        id: uid,
        displayName: isMe ? snapshot.meDisplayName || 'Você' : shortFallbackName(uid),
        ...(isMe ? { isMe: true } : {})
      }
    })
  }
  if (task.assignedToMe === true) {
    return [{ id: snapshot.meId || '__me__', displayName: snapshot.meDisplayName || 'Você', isMe: true }]
  }
  if ((task.assigneeCount ?? 0) > 0) {
    return [{ id: '__other__', displayName: (task.assigneeCount ?? 1) > 1 ? `Equipe (${task.assigneeCount})` : 'Outro membro' }]
  }
  return []
}

export function formatAssigneesSummary(assignees: AssigneeInfo[]): string {
  if (assignees.length === 0) return 'Sem responsável'
  return assignees.map((a) => (a.isMe ? 'Você' : a.displayName)).join(', ')
}

export function initialsOf(name: string): string {
  const clean = name.trim()
  if (!clean) return '?'
  if (clean === 'Você') return 'VC'
  const parts = clean.split(/\s+/).filter(Boolean)
  if (parts.length >= 2) return (parts[0][0] + parts[parts.length - 1][0]).toUpperCase()
  return clean.slice(0, 2).toUpperCase()
}

export function hasActiveFilters(filters: BoardFilters): boolean {
  return (
    filters.planId !== DEFAULT_FILTERS.planId ||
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

  for (const b of snapshot.buckets ?? []) {
    if (!activeIds.has(b.planId)) continue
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

/** Ordenação dentro de uma coluna do Quadro: em andamento, não iniciadas, por prazo, orderHint, título. */
export function sortColumnTasks(tasks: TaskInfo[]): TaskInfo[] {
  const rank = (t: TaskInfo) => (t.percentComplete >= 100 ? 2 : t.percentComplete > 0 ? 0 : 1)
  const due = (t: TaskInfo) => (t.dueDateTime ? Date.parse(t.dueDateTime) : Number.MAX_SAFE_INTEGER)
  return [...tasks].sort((a, b) => {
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

function splitOpenCompleted(tasks: TaskInfo[]): { openTasks: TaskInfo[]; completedTasks: TaskInfo[] } {
  const openTasks: TaskInfo[] = []
  const completedTasks: TaskInfo[] = []
  for (const t of tasks) {
    if (t.percentComplete >= 100) completedTasks.push(t)
    else openTasks.push(t)
  }
  return { openTasks: sortColumnTasks(openTasks), completedTasks: sortColumnTasks(completedTasks) }
}

/** Constrói as colunas do Quadro para os 3 modos de agrupamento: Bucket, Atribuído a e Status. */
export function buildBoardColumns(
  snapshot: Snapshot,
  filteredTasks: TaskInfo[],
  groupBy: GroupBy,
  filters: BoardFilters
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
    const others = new Map<string, { displayName: string; tasks: TaskInfo[] }>()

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
        const entry = others.get(a.id) ?? { displayName: a.displayName, tasks: [] }
        entry.tasks.push(t)
        others.set(a.id, entry)
      }
      if (!addedMe && t.assignedToMe === true) {
        mine.push(t)
      }
    }

    const columns: BoardColumn[] = []
    if (filters.assignee !== 'mine') {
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
    if (filters.assignee !== 'unassigned') {
      const split = splitOpenCompleted(mine)
      columns.push({
        id: 'assignee:me',
        title: 'Você',
        ...(snapshot.meDisplayName ? { subtitle: snapshot.meDisplayName } : {}),
        kind: 'assignee',
        isMe: true,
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
        ...split,
        totalCount: entry.tasks.length
      })
    }
    return columns
  }

  // groupBy === 'bucket'
  const bucketMap = new Map<string, { bucket: PlanBucket; tasks: TaskInfo[] }>()
  for (const b of snapshot.buckets ?? []) {
    if (!activeIds.has(b.planId)) continue
    const key = `id:${b.id}`
    if (filters.bucket !== 'all' && filters.bucket !== key) continue
    if (!bucketMap.has(key)) bucketMap.set(key, { bucket: b, tasks: [] })
  }

  const fallbackBuckets = new Map<string, { title: string; subtitle?: string; tasks: TaskInfo[] }>()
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
        tasks: [t]
      })
    }
  }

  const columns: BoardColumn[] = []
  for (const [key, { bucket, tasks }] of bucketMap.entries()) {
    const split = splitOpenCompleted(tasks)
    const planTitle = plansById.get(bucket.planId)?.title
    columns.push({
      id: `bucket:${key}`,
      title: bucket.name || '(sem nome)',
      ...(multiplePlans && planTitle ? { subtitle: planTitle } : {}),
      kind: 'bucket',
      ...split,
      totalCount: tasks.length
    })
  }
  for (const [key, entry] of fallbackBuckets.entries()) {
    const split = splitOpenCompleted(entry.tasks)
    columns.push({
      id: `bucket:${key}`,
      title: entry.title,
      ...(entry.subtitle ? { subtitle: entry.subtitle } : {}),
      kind: 'bucket',
      ...split,
      totalCount: entry.tasks.length
    })
  }
  return columns
}
