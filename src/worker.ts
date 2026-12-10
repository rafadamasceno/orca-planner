// Worker do Planner (v0.3.0: leitura, edição com If-Match ETag, perfis/fotos em memória e dashboard).
//
// Lê do Microsoft Graph os planos visíveis, buckets ordenados (incluindo vazios), cards atribuídos
// a você e cards dos planos visíveis, categorias dos planos e nomes/fotos 48x48 via User.ReadBasic.All
// (exclusivamente em memória do worker, com fallback gracioso em 403/404).
// Aplica edições via PATCH com ETag (If-Match) em /planner/tasks/{id}, /planner/tasks/{id}/details,
// /planner/tasks/{id}/bucketTaskBoardFormat e /planner/buckets/{id}, tratando 409/412 de forma explícita.
// O conteúdo dos cards é de terceiros: a UI só exibe texto puro e envia edições explícitas do usuário.
import { randomUUID } from 'node:crypto'
import type { OrcaWorkerApi } from 'orca/worker'
import { createAuth, PlannerError, type Auth } from './auth'
import { createGraph, type Graph } from './graph'
import type {
  AssigneeInfo,
  BoardPrefs,
  BucketPatch,
  BucketUpdateResult,
  ChecklistItem,
  PlanBucket,
  PlanInfo,
  Snapshot,
  TaskDetails,
  TaskDetailsPatch,
  TaskDetailsUpdateResult,
  TaskInfo,
  TaskPatch,
  TaskUpdateResult
} from './protocol'

const SNAPSHOT_KEY = 'snapshot'
const HIDDEN_KEY = 'hiddenPlans'
const BOARD_PREFS_KEY = 'boardPrefs'
const RETRY_MS = 60_000
const BLOCKED_RETRY_MS = 15 * 60_000
const MAX_DETAILS_CACHE = 100
const MAX_USER_CACHE = 500
const MAX_USER_LOOKUPS_PER_LOAD = 50
const BUCKET_FORMAT_CONCURRENCY = 5
const CATEGORY_KEY = /^category(\d+)$/

export interface BucketBoardFormat {
  orderHint: string
  etag?: string
}

export function extractBucketBoardFormat(raw: any): BucketBoardFormat | null {
  if (!raw || typeof raw !== 'object') return null
  const orderHint = typeof raw.orderHint === 'string' ? raw.orderHint.trim() : ''
  const etag = typeof raw['@odata.etag'] === 'string' && raw['@odata.etag'].trim() ? raw['@odata.etag'].trim() : undefined
  if (!orderHint && !etag) return null
  return { orderHint, ...(etag ? { etag } : {}) }
}

export type WorkerGraph = Pick<Graph, 'get' | 'list' | 'patch'> & Partial<Pick<Graph, 'getPhoto'>>

export interface WorkerDeps {
  auth?: Pick<Auth, 'getAccessToken' | 'start' | 'status' | 'info' | 'disconnect' | 'onConnected' | 'close'>
  graph?: WorkerGraph
  fetchImpl?: typeof fetch
  now?: () => number
}

let stopAll: (() => void) | null = null

const empty = (status: Snapshot['status'], message?: string, tenantId: string | null = null): Snapshot => ({
  status,
  ...(message ? { message } : {}),
  fetchedAt: null,
  tenantId,
  plans: [],
  buckets: [],
  tasks: []
})

export function extractAssigneeIds(assignments: unknown): string[] {
  if (!assignments || typeof assignments !== 'object') return []
  return Object.entries(assignments)
    .filter(([k, v]) => !k.startsWith('@odata.') && Boolean(v) && typeof v === 'object')
    .map(([k]) => String(k))
}

export function extractAppliedCategories(appliedCategories: unknown): string[] {
  if (!appliedCategories || typeof appliedCategories !== 'object') return []
  return Object.entries(appliedCategories)
    .filter(([k, v]) => CATEGORY_KEY.test(k) && v === true)
    .map(([k]) => k)
    .sort((a, b) => Number(a.slice(8)) - Number(b.slice(8)))
}

export function extractCategoryDescriptions(raw: any): Record<string, string> {
  const desc = raw?.categoryDescriptions
  if (!desc || typeof desc !== 'object') return {}
  const result: Record<string, string> = {}
  for (const [k, v] of Object.entries(desc)) {
    if (!CATEGORY_KEY.test(k) || typeof v !== 'string') continue
    const trimmed = v.trim()
    if (trimmed) result[k] = trimmed
  }
  return result
}

/** Comparação ordinal crescente de `orderHint` (tarefas e checklist). String vazia vai para o fim. */
export function compareOrderHint(a: string, b: string): number {
  if (!a && !b) return 0
  if (!a) return 1
  if (!b) return -1
  return a < b ? -1 : a > b ? 1 : 0
}

/** Comparação ordinal DECRESCENTE de `orderHint` para buckets (paridade com o Microsoft Planner Web). */
export function compareBucketOrderHint(a: string, b: string): number {
  if (!a && !b) return 0
  if (!a) return 1
  if (!b) return -1
  return a > b ? -1 : a < b ? 1 : 0
}

export function shortUserFallback(userId: string): string {
  const clean = userId.trim()
  if (!clean) return 'Outro membro'
  const short = clean.length > 8 ? clean.slice(0, 8) : clean
  return `Usuário ${short}`
}

/** Remove nomes e fotos de usuários antes de persistir o snapshot em `storage:own` (privacidade / ADR-004). */
export function stripProfilesForStorage(s: Snapshot): Snapshot {
  const { meDisplayName: _omitMe, mePhotoDataUrl: _omitPhoto, ...rest } = s
  return {
    ...rest,
    tasks: s.tasks.map(({ assignees: _omitAssignees, ...task }) => task)
  }
}

const VALID_VIEW_MODES = new Set(['board', 'list'])
const VALID_GROUP_BY = new Set(['bucket', 'assignee', 'status'])
const VALID_SORT_COLUMNS = new Set(['title', 'plan', 'bucket', 'assignee', 'status', 'priority', 'due', 'checklist'])
const VALID_SORT_DIRS = new Set(['asc', 'desc'])

export function sanitizeBoardPrefs(raw: unknown): BoardPrefs {
  if (!raw || typeof raw !== 'object') return {}
  const obj = raw as Record<string, unknown>
  const out: BoardPrefs = {}
  if (typeof obj.viewMode === 'string' && VALID_VIEW_MODES.has(obj.viewMode)) {
    out.viewMode = obj.viewMode as BoardPrefs['viewMode']
  }
  if (typeof obj.groupBy === 'string' && VALID_GROUP_BY.has(obj.groupBy)) {
    out.groupBy = obj.groupBy as BoardPrefs['groupBy']
  }
  if (typeof obj.sortColumn === 'string' && VALID_SORT_COLUMNS.has(obj.sortColumn)) {
    out.sortColumn = obj.sortColumn as BoardPrefs['sortColumn']
  }
  if (typeof obj.sortDirection === 'string' && VALID_SORT_DIRS.has(obj.sortDirection)) {
    out.sortDirection = obj.sortDirection as BoardPrefs['sortDirection']
  }
  if (obj.filters && typeof obj.filters === 'object') {
    const f = obj.filters as Record<string, unknown>
    const cleanFilters: NonNullable<BoardPrefs['filters']> = {}
    for (const key of ['planId', 'assignee', 'status', 'priority', 'bucket', 'due', 'category'] as const) {
      if (typeof f[key] === 'string' && f[key].length <= 200) {
        cleanFilters[key] = f[key]
      }
    }
    if (Object.keys(cleanFilters).length > 0) out.filters = cleanFilters
  }
  if (Array.isArray(obj.assigneeColumnOrder)) {
    const order = obj.assigneeColumnOrder
      .filter((v): v is string => typeof v === 'string' && v.trim().length > 0 && v.length <= 200)
      .slice(0, 200)
    if (order.length > 0) out.assigneeColumnOrder = [...new Set(order)]
  }
  return out
}

function mapBucket(b: any, fallbackPlanId: string): PlanBucket {
  const etag = typeof b?.['@odata.etag'] === 'string' && b['@odata.etag'].trim() ? b['@odata.etag'] : typeof b?.etag === 'string' && b.etag.trim() ? b.etag : undefined
  return {
    id: String(b.id),
    planId: String(b.planId || fallbackPlanId),
    name: String(b.name ?? ''),
    orderHint: typeof b.orderHint === 'string' ? b.orderHint : '',
    ...(etag ? { etag } : {})
  }
}

function sortBucketsForPlan(buckets: PlanBucket[]): PlanBucket[] {
  return [...buckets].sort(
    (a, b) => compareBucketOrderHint(a.orderHint, b.orderHint) || a.name.localeCompare(b.name, 'pt-BR') || a.id.localeCompare(b.id)
  )
}

function sortAllBuckets(buckets: PlanBucket[], plans: PlanInfo[]): PlanBucket[] {
  const byPlan = new Map<string, PlanBucket[]>()
  for (const b of buckets) {
    const list = byPlan.get(b.planId) ?? []
    list.push(b)
    byPlan.set(b.planId, list)
  }
  const ordered: PlanBucket[] = []
  const seen = new Set<string>()
  for (const p of plans) {
    const list = byPlan.get(p.id)
    if (list) {
      ordered.push(...sortBucketsForPlan(list))
      seen.add(p.id)
    }
  }
  for (const [planId, list] of byPlan.entries()) {
    if (!seen.has(planId)) ordered.push(...sortBucketsForPlan(list))
  }
  return ordered
}

function mapTask(
  t: any,
  bucketName: Map<string, string>,
  assignedToMe: boolean,
  opts: {
    fallbackBucketName?: string
    meId?: string | null
    meDisplayName?: string | null
    users?: Record<string, string>
    photos?: Record<string, string | null>
    bucketFormats?: Record<string, BucketBoardFormat>
  } = {}
): TaskInfo {
  const id = String(t.id)
  const assigneeIds = extractAssigneeIds(t.assignments)
  const rawAssignees = assigneeIds.length
  const bucketId = typeof t.bucketId === 'string' && t.bucketId ? t.bucketId : undefined
  const etag = typeof t['@odata.etag'] === 'string' && t['@odata.etag'].trim() ? t['@odata.etag'] : undefined
  const appliedCategories = extractAppliedCategories(t.appliedCategories)
  const orderHint = typeof t.orderHint === 'string' && t.orderHint ? t.orderHint : undefined
  const fmt = opts.bucketFormats?.[id]
  const bucketOrderHint = (fmt?.orderHint?.trim() ? fmt.orderHint.trim() : undefined) ?? orderHint
  const bucketFormatEtag = fmt?.etag?.trim() ? fmt.etag.trim() : undefined
  const assignees: AssigneeInfo[] = assigneeIds.map((uid) => {
    const isMe = Boolean(opts.meId && uid === opts.meId)
    const resolved = opts.users?.[uid]?.trim()
    const displayName = isMe ? opts.meDisplayName || resolved || 'Você' : resolved || shortUserFallback(uid)
    const photo = opts.photos?.[uid] ?? undefined
    return {
      id: uid,
      displayName,
      ...(isMe ? { isMe: true } : {}),
      ...(photo ? { photoDataUrl: photo } : {})
    }
  })

  return {
    id,
    title: String(t.title ?? '(sem título)'),
    planId: String(t.planId ?? ''),
    ...(bucketId ? { bucketId } : {}),
    bucketName: (bucketId ? bucketName.get(bucketId) : undefined) ?? opts.fallbackBucketName ?? '',
    percentComplete: Number(t.percentComplete ?? 0),
    priority: Number(t.priority ?? 5),
    startDateTime: t.startDateTime ?? null,
    dueDateTime: t.dueDateTime ?? null,
    createdDateTime: t.createdDateTime ?? null,
    ...(etag ? { etag } : {}),
    hasDescription: Boolean(t.hasDescription),
    checklistItemCount: Number(t.checklistItemCount ?? 0),
    activeChecklistItemCount: Number(t.activeChecklistItemCount ?? 0),
    assignedToMe,
    assigneeCount: assignedToMe ? Math.max(rawAssignees, 1) : rawAssignees,
    ...(assigneeIds.length > 0 ? { assigneeIds, assignees } : {}),
    ...(appliedCategories.length > 0 ? { appliedCategories } : {}),
    ...(orderHint ? { orderHint } : {}),
    ...(bucketOrderHint ? { bucketOrderHint } : {}),
    ...(bucketFormatEtag ? { bucketFormatEtag } : {})
  }
}

/** Converte o que o Graph devolve no retrato que o painel e o dashboard usam. Puro, para testar. */
export function buildSnapshot(input: {
  plans: any[]
  tasks: any[]
  planTasks?: Record<string, any[]>
  buckets: Record<string, any[]>
  planDetails?: Record<string, any>
  bucketFormats?: Record<string, BucketBoardFormat>
  users?: Record<string, string>
  photos?: Record<string, string | null>
  me?: { id: string; displayName: string; photoDataUrl?: string | null } | null
  hidden: string[]
  tenantId: string | null
  now: number
}): Snapshot {
  const bucketName = new Map<string, string>()
  const rawBuckets: PlanBucket[] = []
  for (const [planId, list] of Object.entries(input.buckets)) {
    for (const b of list) {
      if (!b?.id) continue
      const mapped = mapBucket(b, planId)
      bucketName.set(mapped.id, mapped.name)
      rawBuckets.push(mapped)
    }
  }

  const mineIds = new Set(input.tasks.map((t) => String(t.id)))
  const merged = new Map<string, any>()
  for (const list of Object.values(input.planTasks ?? {})) {
    for (const t of list) merged.set(String(t.id), t)
  }
  for (const t of input.tasks) {
    const id = String(t.id)
    if (!merged.has(id)) merged.set(id, t)
  }

  let meId = input.me?.id ? String(input.me.id) : null
  if (!meId) {
    for (const t of merged.values()) {
      const id = String(t.id)
      if (!mineIds.has(id)) continue
      const ids = extractAssigneeIds(t.assignments)
      if (ids.length === 1) {
        meId = ids[0]
        break
      }
    }
  }
  const meDisplayName = input.me?.displayName?.trim() || (meId && input.users?.[meId]?.trim()) || null
  const mePhotoDataUrl = input.me?.photoDataUrl ?? (meId ? input.photos?.[meId] ?? null : null)

  const tasks: TaskInfo[] = [...merged.values()].map((t) =>
    mapTask(t, bucketName, mineIds.has(String(t.id)), {
      meId,
      meDisplayName,
      users: input.users,
      photos: input.photos,
      bucketFormats: input.bucketFormats
    })
  )

  const mine = new Map<string, number>()
  const total = new Map<string, number>()
  for (const t of tasks) {
    total.set(t.planId, (total.get(t.planId) ?? 0) + 1)
    if (t.assignedToMe) mine.set(t.planId, (mine.get(t.planId) ?? 0) + 1)
  }

  const known = new Map<string, PlanInfo>()
  for (const p of input.plans) {
    const id = String(p.id)
    const categories = extractCategoryDescriptions(input.planDetails?.[id])
    known.set(id, {
      id,
      title: String(p.title ?? '(sem nome)'),
      container: String(p.container?.type ?? 'desconhecido'),
      mine: mine.get(id) ?? 0,
      total: total.get(id) ?? 0,
      shown: !input.hidden.includes(id),
      ...(Object.keys(categories).length > 0 ? { categories } : {})
    })
  }
  // Card num plano que /me/planner/plans não listou: mostra mesmo assim.
  for (const id of total.keys()) {
    if (!known.has(id)) {
      known.set(id, {
        id,
        title: '(plano não listado)',
        container: 'desconhecido',
        mine: mine.get(id) ?? 0,
        total: total.get(id)!,
        shown: !input.hidden.includes(id)
      })
    }
  }
  const plans = [...known.values()].sort(
    (a, b) => b.mine - a.mine || (b.total ?? 0) - (a.total ?? 0) || a.title.localeCompare(b.title, 'pt-BR')
  )
  const buckets = sortAllBuckets(rawBuckets, plans)

  return {
    status: 'ready',
    fetchedAt: input.now,
    tenantId: input.tenantId,
    ...(meId ? { meId } : {}),
    ...(meDisplayName ? { meDisplayName } : {}),
    ...(mePhotoDataUrl ? { mePhotoDataUrl } : {}),
    plans,
    buckets,
    tasks
  }
}

/** Converte /planner/tasks/{id}/details em modelo do painel, preservando orderHint e ETag. */
export function parseTaskDetails(taskId: string, raw: any, now: number): TaskDetails {
  const description = typeof raw?.description === 'string' ? raw.description.trim() : ''
  const entries = raw?.checklist && typeof raw.checklist === 'object' ? Object.entries(raw.checklist) : []
  const checklist: ChecklistItem[] = entries
    .filter(([, item]) => Boolean(item) && typeof item === 'object')
    .map(([id, item]: [string, any]) => ({
      id: String(id),
      title: String(item.title ?? '(sem título)'),
      isChecked: Boolean(item.isChecked),
      orderHint: typeof item.orderHint === 'string' ? item.orderHint : ''
    }))
    .sort((a, b) => compareOrderHint(a.orderHint, b.orderHint) || a.id.localeCompare(b.id))
  const etag = typeof raw?.['@odata.etag'] === 'string' && raw['@odata.etag'].trim() ? raw['@odata.etag'] : undefined
  return { taskId, description, checklist, fetchedAt: now, ...(etag ? { etag } : {}) }
}

/** Valida e monta o payload de PATCH /planner/tasks/{id}. Puro, para testar. */
export function buildTaskPatchBody(patch: TaskPatch): Record<string, unknown> {
  const body: Record<string, unknown> = {}
  if (patch.title !== undefined) {
    const title = String(patch.title).trim()
    if (!title) throw new PlannerError('invalid', 'O título do card não pode ficar em branco.')
    body.title = title
  }
  if (patch.percentComplete !== undefined) {
    if (patch.percentComplete !== 0 && patch.percentComplete !== 50 && patch.percentComplete !== 100) {
      throw new PlannerError('invalid', 'Status inválido. Use 0, 50 ou 100.')
    }
    body.percentComplete = patch.percentComplete
  }
  if (patch.priority !== undefined) {
    if (typeof patch.priority !== 'number' || !Number.isFinite(patch.priority) || patch.priority < 0 || patch.priority > 10) {
      throw new PlannerError('invalid', 'Prioridade inválida.')
    }
    body.priority = patch.priority
  }
  if (patch.bucketId !== undefined) {
    const bucketId = String(patch.bucketId).trim()
    if (!bucketId) throw new PlannerError('invalid', 'Bucket inválido.')
    body.bucketId = bucketId
  }
  if (patch.startDateTime !== undefined) {
    if (patch.startDateTime === null) {
      body.startDateTime = null
    } else {
      const start = String(patch.startDateTime).trim()
      if (!start || Number.isNaN(Date.parse(start))) {
        throw new PlannerError('invalid', 'Data de início inválida.')
      }
      body.startDateTime = start
    }
  }
  if (patch.dueDateTime !== undefined) {
    if (patch.dueDateTime === null) {
      body.dueDateTime = null
    } else {
      const due = String(patch.dueDateTime).trim()
      if (!due || Number.isNaN(Date.parse(due))) {
        throw new PlannerError('invalid', 'Data de vencimento inválida.')
      }
      body.dueDateTime = due
    }
  }
  if (patch.orderHint !== undefined) {
    if (typeof patch.orderHint !== 'string' || patch.orderHint.length === 0) {
      throw new PlannerError('invalid', 'OrderHint inválido.')
    }
    body.orderHint = patch.orderHint
  }
  if (patch.assignments !== undefined) {
    if (!patch.assignments || typeof patch.assignments !== 'object' || Array.isArray(patch.assignments)) {
      throw new PlannerError('invalid', 'Atribuições inválidas.')
    }
    const assignments: Record<string, unknown> = {}
    for (const [uid, val] of Object.entries(patch.assignments)) {
      const cleanId = uid.trim()
      if (!cleanId || cleanId.startsWith('@odata.')) {
        throw new PlannerError('invalid', 'ID de responsável inválido.')
      }
      if (val === null) {
        assignments[cleanId] = null
      } else if (
        typeof val === 'object' &&
        val['@odata.type'] === '#microsoft.graph.plannerAssignment' &&
        typeof val.orderHint === 'string' &&
        val.orderHint.length > 0
      ) {
        assignments[cleanId] = { '@odata.type': '#microsoft.graph.plannerAssignment', orderHint: val.orderHint }
      } else {
        throw new PlannerError('invalid', 'Formato de atribuição inválido.')
      }
    }
    if (Object.keys(assignments).length === 0) {
      throw new PlannerError('invalid', 'Nenhuma alteração de responsável informada.')
    }
    body.assignments = assignments
  }
  if (Object.keys(body).length === 0) {
    throw new PlannerError('invalid', 'Nenhuma alteração informada para o card.')
  }
  return body
}

/** Valida e monta o payload de PATCH /planner/buckets/{id}. Puro, para testar. */
export function buildBucketPatchBody(patch: BucketPatch): Record<string, unknown> {
  const body: Record<string, unknown> = {}
  if (patch.name !== undefined) {
    const name = String(patch.name).trim()
    if (!name) throw new PlannerError('invalid', 'O nome do bucket não pode ficar em branco.')
    body.name = name
  }
  if (patch.orderHint !== undefined) {
    if (typeof patch.orderHint !== 'string' || patch.orderHint.length === 0) {
      throw new PlannerError('invalid', 'OrderHint do bucket inválido.')
    }
    body.orderHint = patch.orderHint
  }
  if (Object.keys(body).length === 0) {
    throw new PlannerError('invalid', 'Nenhuma alteração informada para o bucket.')
  }
  return body
}

/** Valida e monta o payload de PATCH /planner/tasks/{id}/details. Puro, para testar. */
export function buildDetailsPatchBody(
  patch: TaskDetailsPatch,
  currentChecklist: ChecklistItem[] = [],
  nextId: () => string = randomUUID
): Record<string, unknown> {
  const body: Record<string, unknown> = {}
  if (patch.description !== undefined) {
    body.description = String(patch.description)
  }
  const checklist: Record<string, unknown> = {}
  for (const item of patch.checklistItems ?? []) {
    const id = String(item.id ?? '').trim()
    if (!id) throw new PlannerError('invalid', 'Item do checklist inválido.')
    if (item.delete) {
      checklist[id] = null
      continue
    }
    const entry: Record<string, unknown> = { '@odata.type': '#microsoft.graph.plannerChecklistItem' }
    let changed = false
    if (item.title !== undefined) {
      const title = String(item.title).trim()
      if (!title) throw new PlannerError('invalid', 'O título do item não pode ficar em branco.')
      entry.title = title
      changed = true
    }
    if (item.isChecked !== undefined) {
      entry.isChecked = Boolean(item.isChecked)
      changed = true
    }
    if (!changed) throw new PlannerError('invalid', 'Nenhuma alteração informada para o item.')
    checklist[id] = entry
  }
  if (patch.addChecklistItem) {
    const title = String(patch.addChecklistItem.title ?? '').trim()
    if (!title) throw new PlannerError('invalid', 'Informe o texto do novo item do checklist.')
    const lastHint = currentChecklist.reduce((max, item) => (item.orderHint > max ? item.orderHint : max), '')
    checklist[nextId()] = {
      '@odata.type': '#microsoft.graph.plannerChecklistItem',
      title,
      isChecked: Boolean(patch.addChecklistItem.isChecked),
      orderHint: lastHint ? `${lastHint} !` : ' !'
    }
  }
  if (Object.keys(checklist).length > 0) body.checklist = checklist
  if (Object.keys(body).length === 0) {
    throw new PlannerError('invalid', 'Nenhuma alteração informada para os detalhes do card.')
  }
  return body
}

export default function activate(orca: OrcaWorkerApi, deps: WorkerDeps = {}): void {
  const log = (m: string) => (orca as any).log?.(m)
  const now = deps.now ?? Date.now
  const auth =
    deps.auth ??
    createAuth({
      settings: orca.settings as any,
      secrets: orca.secrets as any,
      protection: async () => ((await (orca.host as any).call('secrets.protection')) as any)?.status ?? 'unavailable',
      fetchImpl: deps.fetchImpl
    })
  const graph: WorkerGraph = deps.graph ?? createGraph({ auth, fetchImpl: deps.fetchImpl })

  let snapshot: Snapshot | null = null
  let loading: Promise<Snapshot> | null = null
  let timer: ReturnType<typeof setTimeout> | null = null
  let pendingFocusTaskId: string | null = null
  const detailsCache = new Map<string, TaskDetails>()
  const planDetailsCache = new Map<string, any>()
  const bucketFormatCache = new Map<string, BucketBoardFormat>()
  const userCache = new Map<string, string>()
  const photoCache = new Map<string, string | null>()
  const missingUsers = new Set<string>()
  let meCache: { id: string; displayName: string; photoDataUrl?: string | null } | null | undefined = undefined
  let usersPermissionDenied = false

  const clearProfileCaches = () => {
    userCache.clear()
    photoCache.clear()
    missingUsers.clear()
    planDetailsCache.clear()
    bucketFormatCache.clear()
    meCache = undefined
    usersPermissionDenied = false
  }

  const bucketFormatsRecord = (): Record<string, BucketBoardFormat> => {
    const out: Record<string, BucketBoardFormat> = {}
    for (const [k, v] of bucketFormatCache.entries()) out[k] = v
    return out
  }

  const cacheUser = (id: string, displayName: string) => {
    if (userCache.has(id)) userCache.delete(id)
    else if (userCache.size >= MAX_USER_CACHE) {
      const oldest = userCache.keys().next().value
      if (oldest !== undefined) userCache.delete(oldest)
    }
    userCache.set(id, displayName)
  }

  const cachePhoto = (id: string, photoDataUrl: string | null) => {
    if (photoCache.has(id)) photoCache.delete(id)
    else if (photoCache.size >= MAX_USER_CACHE) {
      const oldest = photoCache.keys().next().value
      if (oldest !== undefined) photoCache.delete(oldest)
    }
    photoCache.set(id, photoDataUrl)
  }

  const usersRecord = (): Record<string, string> => {
    const out: Record<string, string> = {}
    for (const [k, v] of userCache.entries()) out[k] = v
    return out
  }

  const photosRecord = (): Record<string, string | null> => {
    const out: Record<string, string | null> = {}
    for (const [k, v] of photoCache.entries()) out[k] = v
    return out
  }

  const hidden = async (): Promise<string[]> => {
    const v = await orca.storage.get(HIDDEN_KEY)
    return Array.isArray(v) ? v.map(String) : []
  }
  const refreshMs = async () => {
    const v = Number(await Promise.resolve(orca.settings.get('refreshMinutes')).catch(() => undefined))
    return (Number.isFinite(v) && v >= 5 ? Math.min(v, 120) : 10) * 60_000
  }

  const publish = async (next: Snapshot) => {
    snapshot = next
    // Guarda só retratos bons, sem nomes nem fotos de usuários em disco (privacidade / ADR-004).
    if (next.status === 'ready') await orca.storage.set(SNAPSHOT_KEY, stripProfilesForStorage(next) as any)
    try {
      orca.panels.post('planner.changed', { fetchedAt: next.fetchedAt, status: next.status })
    } catch (e: any) {
      log(`post: ${e.message}`)
    }
  }

  const schedule = async (s: Snapshot, retryAfterMs?: number) => {
    if (timer) clearTimeout(timer)
    const ms =
      s.status === 'ready'
        ? await refreshMs()
        : s.status === 'needs-setup' || s.status === 'unauthenticated'
          ? BLOCKED_RETRY_MS
          : retryAfterMs ?? RETRY_MS
    timer = setTimeout(() => void load(false), ms)
    ;(timer as any).unref?.()
  }

  const resolveProfiles = async (
    allTasks: any[]
  ): Promise<{ me: { id: string; displayName: string; photoDataUrl?: string | null } | null; users: Record<string, string>; photos: Record<string, string | null> }> => {
    if (!usersPermissionDenied && meCache === undefined) {
      try {
        const rawMe = await graph.get('/me?$select=id,displayName')
        if (rawMe?.id) {
          const id = String(rawMe.id)
          const displayName = typeof rawMe.displayName === 'string' && rawMe.displayName.trim() ? rawMe.displayName.trim() : 'Você'
          let photoDataUrl: string | null = null
          if (graph.getPhoto) {
            photoDataUrl = await graph.getPhoto('/me/photos/48x48/$value')
            cachePhoto(id, photoDataUrl)
          }
          meCache = { id, displayName, photoDataUrl }
          cacheUser(id, displayName)
        } else {
          meCache = null
        }
      } catch (e: any) {
        if (e instanceof PlannerError && e.httpStatus === 403) {
          usersPermissionDenied = true
          meCache = null
          log('profiles: 403 em /me, usando fallback de nomes até novo consentimento')
        } else {
          log(`me: ${e?.message ?? e}`)
        }
      }
    }

    const uniqueIds = new Set<string>()
    for (const t of allTasks) {
      for (const uid of extractAssigneeIds(t?.assignments)) {
        if (!userCache.has(uid) && !missingUsers.has(uid)) uniqueIds.add(uid)
      }
    }

    if (!usersPermissionDenied && uniqueIds.size > 0) {
      let lookups = 0
      for (const uid of uniqueIds) {
        if (lookups >= MAX_USER_LOOKUPS_PER_LOAD) break
        lookups++
        try {
          const rawUser = await graph.get(`/users/${encodeURIComponent(uid)}?$select=id,displayName`)
          const displayName = typeof rawUser?.displayName === 'string' ? rawUser.displayName.trim() : ''
          if (displayName) {
            cacheUser(uid, displayName)
          } else {
            missingUsers.add(uid)
          }
        } catch (e: any) {
          if (e instanceof PlannerError && e.httpStatus === 403) {
            usersPermissionDenied = true
            log('profiles: 403 em /users, degradando graciosamente para fallback por ID')
            break
          }
          if (e instanceof PlannerError && e.httpStatus === 404) {
            missingUsers.add(uid)
            continue
          }
          if (e instanceof PlannerError && (e.code === 'offline' || e.code === 'throttled')) {
            log(`users: interrompendo resolução (${e.code})`)
            break
          }
          log(`user ${uid}: ${e?.message ?? e}`)
        }
      }
    }

    // Fotos 48x48 dos colegas com nome resolvido (cache em memória; 404/403 retorna null sem erro).
    if (!usersPermissionDenied && graph.getPhoto) {
      const photoIds = new Set<string>()
      for (const t of allTasks) {
        for (const uid of extractAssigneeIds(t?.assignments)) {
          if (!photoCache.has(uid) && !missingUsers.has(uid)) photoIds.add(uid)
        }
      }
      let photoLookups = 0
      for (const uid of photoIds) {
        if (photoLookups >= MAX_USER_LOOKUPS_PER_LOAD) break
        photoLookups++
        const photo = await graph.getPhoto(`/users/${encodeURIComponent(uid)}/photos/48x48/$value`)
        cachePhoto(uid, photo)
      }
    }

    return { me: meCache ?? null, users: usersRecord(), photos: photosRecord() }
  }

  const fetchBucketFormats = async (
    allRawTasks: any[],
    visiblePlanSet: Set<string>,
    forceRefresh: boolean
  ): Promise<Record<string, BucketBoardFormat>> => {
    const prevFormats = new Map(bucketFormatCache)
    if (forceRefresh) bucketFormatCache.clear()

    const targetIds: string[] = []
    const seen = new Set<string>()
    for (const t of allRawTasks) {
      const id = String(t?.id ?? '')
      const planId = String(t?.planId ?? '')
      if (!id || seen.has(id)) continue
      if (planId && !visiblePlanSet.has(planId)) continue
      if (Number(t?.percentComplete ?? 0) >= 100) continue
      seen.add(id)
      if (!forceRefresh && bucketFormatCache.has(id)) continue
      targetIds.push(id)
    }

    let throttledOrOffline = false
    for (let i = 0; i < targetIds.length; i += BUCKET_FORMAT_CONCURRENCY) {
      if (throttledOrOffline) break
      const batch = targetIds.slice(i, i + BUCKET_FORMAT_CONCURRENCY)
      await Promise.all(
        batch.map(async (id) => {
          try {
            const raw = await graph.get(`/planner/tasks/${encodeURIComponent(id)}/bucketTaskBoardFormat`)
            const fmt = extractBucketBoardFormat(raw)
            if (fmt) bucketFormatCache.set(id, fmt)
          } catch (e: any) {
            if (e instanceof PlannerError && (e.code === 'throttled' || e.httpStatus === 429 || e.code === 'offline')) {
              throttledOrOffline = true
              const prev = prevFormats.get(id)
              if (prev) bucketFormatCache.set(id, prev)
              log(`bucketTaskBoardFormat: interrompendo lote (${e.code})`)
              return
            }
            log(`bucketTaskBoardFormat ${id}: ${e?.message ?? e}`)
          }
        })
      )
    }

    if (throttledOrOffline) {
      for (const [id, prev] of prevFormats.entries()) {
        if (!bucketFormatCache.has(id)) bucketFormatCache.set(id, prev)
      }
    }
    return bucketFormatsRecord()
  }

  const fetchAll = async (forceRefresh = false): Promise<Snapshot> => {
    if (forceRefresh) {
      planDetailsCache.clear()
      missingUsers.clear()
      if (usersPermissionDenied) {
        usersPermissionDenied = false
        meCache = undefined
      }
    }
    const tenantId = ((await orca.settings.get('tenantId')) as string) || null
    const hiddenIds = await hidden()
    const cached =
      snapshot?.status === 'ready'
        ? snapshot
        : ((await orca.storage.get(SNAPSHOT_KEY)) as any as Snapshot | null)
    const prevBucketsByPlan = new Map<string, PlanBucket[]>()
    for (const b of cached?.buckets ?? []) {
      const list = prevBucketsByPlan.get(b.planId) ?? []
      list.push(b)
      prevBucketsByPlan.set(b.planId, list)
    }

    const [plans, tasks] = await Promise.all([graph.list('/me/planner/plans'), graph.list('/me/planner/tasks')])
    const visiblePlanIds = [...new Set(plans.map((p: any) => String(p.id ?? '')).filter((id: string) => id && !hiddenIds.includes(id)))]
    const planTasks: Record<string, any[]> = {}
    // Sequencial de propósito: poucos planos, evita rate limit e traz cards sem responsável / da equipe.
    for (const id of visiblePlanIds) {
      try {
        planTasks[id] = await graph.list(`/planner/plans/${encodeURIComponent(id)}/tasks`)
      } catch (e: any) {
        log(`tasks ${id}: ${e.message}`)
      }
    }
    const bucketPlanIds = [
      ...new Set([...visiblePlanIds, ...tasks.map((t: any) => String(t.planId ?? ''))])
    ].filter((id) => id && !hiddenIds.includes(id))
    const buckets: Record<string, any[]> = {}
    for (const id of bucketPlanIds) {
      try {
        buckets[id] = await graph.list(`/planner/plans/${encodeURIComponent(id)}/buckets`)
      } catch (e: any) {
        log(`buckets ${id}: ${e.message}`)
        buckets[id] = prevBucketsByPlan.get(id) ?? []
      }
    }
    const planDetails: Record<string, any> = {}
    for (const id of visiblePlanIds) {
      if (planDetailsCache.has(id)) {
        planDetails[id] = planDetailsCache.get(id)
        continue
      }
      try {
        const rawDetails = await graph.get(`/planner/plans/${encodeURIComponent(id)}/details`)
        planDetailsCache.set(id, rawDetails)
        planDetails[id] = rawDetails
      } catch (e: any) {
        log(`plan details ${id}: ${e.message}`)
      }
    }

    const allRawTasks: any[] = [...tasks]
    for (const list of Object.values(planTasks)) allRawTasks.push(...list)
    const visiblePlanSet = new Set(bucketPlanIds)
    const [{ me, users, photos }, bucketFormats] = await Promise.all([
      resolveProfiles(allRawTasks),
      fetchBucketFormats(allRawTasks, visiblePlanSet, forceRefresh)
    ])

    const next = buildSnapshot({
      plans,
      tasks,
      planTasks,
      buckets,
      planDetails,
      bucketFormats,
      users,
      photos,
      me,
      hidden: hiddenIds,
      tenantId,
      now: now()
    })
    detailsCache.clear()
    return next
  }

  async function load(forceRefresh = false): Promise<Snapshot> {
    loading ??= (async () => {
      let next: Snapshot
      let retryAfter: number | undefined
      try {
        next = await fetchAll(forceRefresh)
      } catch (e: any) {
        const code = e instanceof PlannerError ? e.code : 'error'
        retryAfter = e?.retryAfterMs
        const status: Snapshot['status'] = code === 'needs-setup' || code === 'unauthenticated' || code === 'offline' ? code : 'error'
        const cached = (snapshot?.status === 'ready' ? snapshot : ((await orca.storage.get(SNAPSHOT_KEY)) as any)) as Snapshot | null
        // Sem rede ou com o Graph pedindo espera: mantém a cópia local e avisa.
        next = cached && (status === 'offline' || status === 'error') ? { ...cached, status, message: e.message } : empty(status, e.message)
        log(`load: ${code}: ${e.message}`)
      }
      await publish(next)
      await schedule(next, retryAfter)
      return next
    })().finally(() => {
      loading = null
    })
    return loading
  }

  const current = async (refresh: boolean): Promise<Snapshot> => {
    if (!refresh && snapshot) return snapshot
    if (!refresh && !snapshot) {
      const cached = (await orca.storage.get(SNAPSHOT_KEY)) as any as Snapshot | null
      if (cached?.status === 'ready') {
        snapshot = cached
        void load(false)
        return cached
      }
    }
    return load(refresh)
  }

  auth.onConnected(() => {
    usersPermissionDenied = false
    meCache = undefined
    void load(true)
  })

  const wrap = <I, O>(fn: (input: I) => Promise<O>) => async (input: I) => {
    try {
      return await fn(input)
    } catch (e: any) {
      throw Object.assign(new Error(e.message), { code: e.code ?? 'action_failed' })
    }
  }

  const cacheDetails = (id: string, details: TaskDetails) => {
    if (detailsCache.has(id)) detailsCache.delete(id)
    else if (detailsCache.size >= MAX_DETAILS_CACHE) {
      const oldest = detailsCache.keys().next().value
      if (oldest !== undefined) detailsCache.delete(oldest)
    }
    detailsCache.set(id, details)
    return details
  }

  const ensureSnapshot = async (): Promise<Snapshot | null> => {
    if (snapshot) return snapshot
    const cached = (await orca.storage.get(SNAPSHOT_KEY)) as any as Snapshot | null
    if (cached?.status === 'ready') {
      snapshot = cached
      return cached
    }
    return null
  }

  const applyFreshTask = async (rawTask: any, bucketFormatOverride?: BucketBoardFormat | null): Promise<TaskInfo> => {
    const snap = await ensureSnapshot()
    const bucketName = new Map<string, string>()
    for (const b of snap?.buckets ?? []) bucketName.set(b.id, b.name)
    const id = String(rawTask.id)
    const prev = snap?.tasks.find((t) => t.id === id)
    const rawBucketId = rawTask.bucketId ? String(rawTask.bucketId) : undefined
    const sameBucket = Boolean(rawBucketId && rawBucketId === prev?.bucketId)
    const fallbackBucket = sameBucket && prev ? prev.bucketName : ''
    if (bucketFormatOverride) {
      bucketFormatCache.set(id, bucketFormatOverride)
    } else if (!sameBucket) {
      bucketFormatCache.delete(id)
    }
    const fmt =
      bucketFormatOverride ??
      bucketFormatCache.get(id) ??
      (sameBucket && (prev?.bucketOrderHint || prev?.bucketFormatEtag)
        ? { orderHint: prev.bucketOrderHint ?? '', ...(prev.bucketFormatEtag ? { etag: prev.bucketFormatEtag } : {}) }
        : undefined)
    const meId = meCache?.id ?? snap?.meId ?? null
    const meDisplayName = meCache?.displayName ?? snap?.meDisplayName ?? null
    const rawAssigneeIds = extractAssigneeIds(rawTask.assignments)
    const assignedToMe = meId && rawTask.assignments !== undefined ? rawAssigneeIds.includes(meId) : prev?.assignedToMe ?? false
    const fresh = mapTask(rawTask, bucketName, assignedToMe, {
      fallbackBucketName: fallbackBucket,
      meId,
      meDisplayName,
      users: usersRecord(),
      photos: photosRecord(),
      ...(fmt ? { bucketFormats: { [id]: fmt } } : {})
    })
    if (snap) {
      const idx = snap.tasks.findIndex((t) => t.id === id)
      const tasks = idx >= 0 ? snap.tasks.map((t, i) => (i === idx ? fresh : t)) : [...snap.tasks, fresh]
      const mine = new Map<string, number>()
      const total = new Map<string, number>()
      for (const t of tasks) {
        total.set(t.planId, (total.get(t.planId) ?? 0) + 1)
        if (t.assignedToMe) mine.set(t.planId, (mine.get(t.planId) ?? 0) + 1)
      }
      const plans = snap.plans.map((p) => ({ ...p, mine: mine.get(p.id) ?? 0, total: total.get(p.id) ?? 0 }))
      await publish({ ...snap, plans, tasks })
    }
    return fresh
  }

  const applyFreshBucketFormat = async (id: string, fmt: BucketBoardFormat | null): Promise<TaskInfo> => {
    if (fmt) bucketFormatCache.set(id, fmt)
    const snap = await ensureSnapshot()
    const idx = snap?.tasks.findIndex((t) => t.id === id) ?? -1
    if (snap && idx >= 0) {
      const cur = snap.tasks[idx]
      const nextBucketOrderHint = (fmt?.orderHint?.trim() ? fmt.orderHint.trim() : undefined) ?? cur.orderHint
      const nextEtag = fmt?.etag?.trim() ? fmt.etag.trim() : cur.bucketFormatEtag
      const updated: TaskInfo = {
        ...cur,
        ...(nextBucketOrderHint ? { bucketOrderHint: nextBucketOrderHint } : {}),
        ...(nextEtag ? { bucketFormatEtag: nextEtag } : {})
      }
      const tasks = snap.tasks.map((t, i) => (i === idx ? updated : t))
      await publish({ ...snap, tasks })
      return updated
    }
    return applyFreshTask(await graph.get(`/planner/tasks/${encodeURIComponent(id)}`), fmt)
  }

  const applyFreshBucket = async (rawBucket: any, fallbackPlanId = ''): Promise<PlanBucket> => {
    const snap = await ensureSnapshot()
    const id = String(rawBucket.id)
    const prev = snap?.buckets?.find((b) => b.id === id)
    const fresh = mapBucket(rawBucket, prev?.planId ?? fallbackPlanId)
    if (snap) {
      const others = (snap.buckets ?? []).filter((b) => b.id !== id)
      const buckets = sortAllBuckets([...others, fresh], snap.plans)
      const tasks = snap.tasks.map((t) => (t.bucketId === id ? { ...t, bucketName: fresh.name } : t))
      await publish({ ...snap, buckets, tasks })
    }
    return fresh
  }

  const syncTaskDetailsMeta = async (id: string, details: TaskDetails) => {
    const snap = await ensureSnapshot()
    if (!snap) return
    const idx = snap.tasks.findIndex((t) => t.id === id)
    if (idx < 0) return
    const checklistItemCount = details.checklist.length
    const activeChecklistItemCount = details.checklist.filter((c) => !c.isChecked).length
    const hasDescription = details.description.length > 0
    const tasks = snap.tasks.map((t, i) =>
      i === idx ? { ...t, hasDescription, checklistItemCount, activeChecklistItemCount } : t
    )
    await publish({ ...snap, tasks })
  }

  const fetchDetails = async (id: string): Promise<TaskDetails> => {
    const raw = await graph.get(`/planner/tasks/${encodeURIComponent(id)}/details`)
    return cacheDetails(id, parseTaskDetails(id, raw, now()))
  }

  orca.panels.handle('planner.get', wrap(async (input: any) => current(input?.refresh === true)))
  orca.panels.handle(
    'plans.set',
    wrap(async (input: any) => {
      const id = String(input?.id ?? '')
      const prevHidden = await hidden()
      const wasHidden = prevHidden.includes(id)
      const list = prevHidden.filter((h) => h !== id)
      if (input?.shown === false) list.push(id)
      await orca.storage.set(HIDDEN_KEY, list)
      if (snapshot) {
        snapshot = { ...snapshot, plans: snapshot.plans.map((p) => (p.id === id ? { ...p, shown: input?.shown !== false } : p)) }
        await publish(snapshot)
        if (input?.shown !== false && wasHidden) void load(false)
      }
      return snapshot ?? (await load(false))
    })
  )
  orca.panels.handle(
    'plan.buckets',
    wrap(async (input: { planId: string }): Promise<PlanBucket[]> => {
      const planId = String(input?.planId ?? '').trim()
      if (!planId) throw new PlannerError('invalid', 'ID do plano inválido.')
      const rawBuckets = await graph.list(`/planner/plans/${encodeURIComponent(planId)}/buckets`)
      const planBuckets = sortBucketsForPlan(rawBuckets.map((b: any) => mapBucket(b, planId)))
      const snap = await ensureSnapshot()
      if (snap) {
        const nextBuckets = sortAllBuckets([...(snap.buckets ?? []).filter((b) => b.planId !== planId), ...planBuckets], snap.plans)
        const bucketName = new Map(planBuckets.map((b) => [b.id, b.name]))
        const tasks = snap.tasks.map((t) =>
          t.planId === planId && t.bucketId ? { ...t, bucketName: bucketName.get(t.bucketId) ?? t.bucketName } : t
        )
        await publish({ ...snap, buckets: nextBuckets, tasks })
      }
      return planBuckets
    })
  )
  orca.panels.handle(
    'task.details',
    wrap(async (input: any) => {
      const id = String(input?.id ?? '').trim()
      if (!id) throw new PlannerError('invalid', 'ID do card inválido.')
      if (input?.refresh !== true) {
        const cached = detailsCache.get(id)
        if (cached) return cached
      }
      return fetchDetails(id)
    })
  )
  orca.panels.handle(
    'task.update',
    wrap(async (input: { id: string; etag?: string; bucketFormatEtag?: string; patch: TaskPatch }): Promise<TaskUpdateResult> => {
      const id = String(input?.id ?? '').trim()
      if (!id) throw new PlannerError('invalid', 'ID do card inválido.')
      const rawPatch: TaskPatch = input?.patch ?? {}
      const { bucketOrderHint, ...taskFields } = rawPatch
      const hasBucketOrderHint = bucketOrderHint !== undefined
      if (hasBucketOrderHint && (typeof bucketOrderHint !== 'string' || bucketOrderHint.length === 0)) {
        throw new PlannerError('invalid', 'OrderHint do bucket inválido.')
      }
      const hasTaskFields = Object.values(taskFields).some((v) => v !== undefined)
      if (!hasTaskFields && !hasBucketOrderHint) {
        throw new PlannerError('invalid', 'Nenhuma alteração informada para o card.')
      }

      const snap = await ensureSnapshot()
      const currentTask = snap?.tasks.find((t) => t.id === id)
      const taskPath = `/planner/tasks/${encodeURIComponent(id)}`
      const formatPath = `${taskPath}/bucketTaskBoardFormat`

      // Caso 1: apenas reordenação vertical no mesmo bucket (PATCH exclusivo em /bucketTaskBoardFormat)
      if (!hasTaskFields && hasBucketOrderHint) {
        const formatEtag =
          (typeof input?.bucketFormatEtag === 'string' && input.bucketFormatEtag.trim() ? input.bucketFormatEtag.trim() : undefined) ??
          bucketFormatCache.get(id)?.etag ??
          currentTask?.bucketFormatEtag
        if (!formatEtag) {
          const freshFmt = extractBucketBoardFormat(await graph.get(formatPath))
          const task = await applyFreshBucketFormat(id, freshFmt)
          return {
            task,
            conflict: true,
            message: 'Ordem atual do card carregada do Planner. Tente reorganizar novamente.'
          }
        }
        try {
          await graph.patch(formatPath, formatEtag, { orderHint: bucketOrderHint })
          const freshFmt = extractBucketBoardFormat(await graph.get(formatPath))
          const task = await applyFreshBucketFormat(id, freshFmt)
          return { task }
        } catch (e: any) {
          if (e instanceof PlannerError && e.code === 'conflict') {
            const freshFmt = extractBucketBoardFormat(await graph.get(formatPath))
            const task = await applyFreshBucketFormat(id, freshFmt)
            return { task, conflict: true, message: e.message }
          }
          throw e
        }
      }

      // Caso 2: campos do card em /planner/tasks/{id} (com opcional reposicionamento em /bucketTaskBoardFormat)
      const body = buildTaskPatchBody(taskFields)
      const etag = typeof input?.etag === 'string' && input.etag.trim() ? input.etag.trim() : currentTask?.etag
      if (!etag) {
        const task = await applyFreshTask(await graph.get(taskPath))
        return {
          task,
          conflict: true,
          message: 'Versão atual do card carregada do Planner. Revise e tente salvar novamente.'
        }
      }
      try {
        await graph.patch(taskPath, etag, body)
        let freshFmt: BucketBoardFormat | null = null
        if (hasBucketOrderHint) {
          const postMoveFmt = extractBucketBoardFormat(await graph.get(formatPath))
          if (postMoveFmt?.etag) {
            await graph.patch(formatPath, postMoveFmt.etag, { orderHint: bucketOrderHint })
            freshFmt = extractBucketBoardFormat(await graph.get(formatPath))
          } else {
            freshFmt = postMoveFmt
          }
        } else if (taskFields.bucketId !== undefined) {
          try {
            freshFmt = extractBucketBoardFormat(await graph.get(formatPath))
          } catch (e: any) {
            log(`bucketTaskBoardFormat post-move ${id}: ${e?.message ?? e}`)
          }
        }
        const task = await applyFreshTask(await graph.get(taskPath), freshFmt)
        return { task }
      } catch (e: any) {
        if (e instanceof PlannerError && e.code === 'conflict') {
          let freshFmt: BucketBoardFormat | null = null
          if (hasBucketOrderHint) {
            try {
              freshFmt = extractBucketBoardFormat(await graph.get(formatPath))
            } catch {}
          }
          const task = await applyFreshTask(await graph.get(taskPath), freshFmt)
          return { task, conflict: true, message: e.message }
        }
        throw e
      }
    })
  )
  orca.panels.handle(
    'task.details.update',
    wrap(async (input: { id: string; patch: TaskDetailsPatch }): Promise<TaskDetailsUpdateResult> => {
      const id = String(input?.id ?? '').trim()
      if (!id) throw new PlannerError('invalid', 'ID do card inválido.')
      const cached = detailsCache.get(id)
      const body = buildDetailsPatchBody(input?.patch ?? {}, cached?.checklist ?? [])
      if (!cached?.etag) {
        const details = await fetchDetails(id)
        await syncTaskDetailsMeta(id, details)
        return {
          details,
          conflict: true,
          message: 'Detalhes mais recentes carregados do Planner. Revise e tente salvar novamente.'
        }
      }
      const detailsPath = `/planner/tasks/${encodeURIComponent(id)}/details`
      try {
        await graph.patch(detailsPath, cached.etag, body)
        const details = await fetchDetails(id)
        await syncTaskDetailsMeta(id, details)
        return { details }
      } catch (e: any) {
        if (e instanceof PlannerError && e.code === 'conflict') {
          const details = await fetchDetails(id)
          await syncTaskDetailsMeta(id, details)
          return { details, conflict: true, message: e.message }
        }
        throw e
      }
    })
  )
  orca.panels.handle(
    'bucket.update',
    wrap(async (input: { id: string; etag?: string; patch: BucketPatch }): Promise<BucketUpdateResult> => {
      const id = String(input?.id ?? '').trim()
      if (!id) throw new PlannerError('invalid', 'ID do bucket inválido.')
      const body = buildBucketPatchBody(input?.patch ?? {})
      const snap = await ensureSnapshot()
      const currentBucket = snap?.buckets?.find((b) => b.id === id)
      const etag = typeof input?.etag === 'string' && input.etag.trim() ? input.etag.trim() : currentBucket?.etag
      const bucketPath = `/planner/buckets/${encodeURIComponent(id)}`
      if (!etag) {
        const bucket = await applyFreshBucket(await graph.get(bucketPath), currentBucket?.planId ?? '')
        return {
          bucket,
          conflict: true,
          message: 'Versão atual da coluna carregada do Planner. Tente reorganizar novamente.'
        }
      }
      try {
        await graph.patch(bucketPath, etag, body)
        const bucket = await applyFreshBucket(await graph.get(bucketPath), currentBucket?.planId ?? '')
        return { bucket }
      } catch (e: any) {
        if (e instanceof PlannerError && e.code === 'conflict') {
          const bucket = await applyFreshBucket(await graph.get(bucketPath), currentBucket?.planId ?? '')
          return { bucket, conflict: true, message: e.message }
        }
        throw e
      }
    })
  )
  orca.panels.handle(
    'board.prefs.get',
    wrap(async (): Promise<BoardPrefs> => {
      const saved = await orca.storage.get(BOARD_PREFS_KEY)
      return sanitizeBoardPrefs(saved)
    })
  )
  orca.panels.handle(
    'board.prefs.set',
    wrap(async (input: BoardPrefs): Promise<BoardPrefs> => {
      const clean = sanitizeBoardPrefs(input)
      await orca.storage.set(BOARD_PREFS_KEY, clean as any)
      return clean
    })
  )
  orca.panels.handle(
    'panel.focusTask',
    wrap(async (input: { taskId: string }): Promise<{ ok: true }> => {
      const taskId = String(input?.taskId ?? '').trim()
      if (!taskId) throw new PlannerError('invalid', 'ID do card inválido.')
      pendingFocusTaskId = taskId
      try {
        orca.panels.post('planner.focusTask', { taskId })
      } catch (e: any) {
        log(`post focusTask: ${e.message}`)
      }
      return { ok: true }
    })
  )
  orca.panels.handle(
    'panel.consumeFocusTask',
    wrap(async (): Promise<{ taskId: string | null }> => {
      const taskId = pendingFocusTaskId
      pendingFocusTaskId = null
      return { taskId }
    })
  )
  orca.panels.handle('auth.info', wrap(async () => auth.info()))
  orca.panels.handle('auth.start', wrap(async (input: any) => auth.start({ clientId: input?.clientId, tenantId: input?.tenantId })))
  orca.panels.handle('auth.status', wrap(async () => auth.status()))
  orca.panels.handle(
    'auth.disconnect',
    wrap(async () => {
      await auth.disconnect()
      await orca.storage.delete(SNAPSHOT_KEY)
      detailsCache.clear()
      clearProfileCaches()
      pendingFocusTaskId = null
      snapshot = null
      return load(false)
    })
  )

  ;(orca.settings as any).onDidChange?.(({ key }: { key: string }) => {
    if (key === 'refreshMinutes' && snapshot) void schedule(snapshot)
  })

  stopAll = () => {
    if (timer) clearTimeout(timer)
    auth.close()
  }
}

export function deactivate(): void {
  stopAll?.()
  stopAll = null
}
