// Worker do Planner (fase 2: leitura e edição via Tasks.ReadWrite + If-Match).
//
// Lê do Microsoft Graph os planos visíveis, cards atribuídos a você e cards dos planos visíveis,
// guarda retrato em orca.storage para abertura offline e aplica edições via PATCH com ETag (409/412).
// O conteúdo dos cards é de terceiros: o painel só exibe e edita campos explícitos do usuário.
import { randomUUID } from 'node:crypto'
import type { OrcaWorkerApi } from 'orca/worker'
import { createAuth, PlannerError, type Auth } from './auth'
import { createGraph, type Graph } from './graph'
import type {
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
const RETRY_MS = 60_000
const BLOCKED_RETRY_MS = 15 * 60_000
const MAX_DETAILS_CACHE = 100

export interface WorkerDeps {
  auth?: Pick<Auth, 'getAccessToken' | 'start' | 'status' | 'info' | 'disconnect' | 'onConnected' | 'close'>
  graph?: Graph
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
  tasks: []
})

function countAssignments(assignments: unknown): number {
  if (!assignments || typeof assignments !== 'object') return 0
  return Object.entries(assignments).filter(([k, v]) => !k.startsWith('@odata.') && Boolean(v) && typeof v === 'object').length
}

function mapBucket(b: any, fallbackPlanId: string): PlanBucket {
  return {
    id: String(b.id),
    planId: String(b.planId || fallbackPlanId),
    name: String(b.name ?? ''),
    orderHint: typeof b.orderHint === 'string' ? b.orderHint : ''
  }
}

function sortBuckets(buckets: PlanBucket[]): PlanBucket[] {
  return [...buckets].sort((a, b) =>
    a.orderHint < b.orderHint ? -1 : a.orderHint > b.orderHint ? 1 : a.name.localeCompare(b.name, 'pt-BR')
  )
}

function mapTask(t: any, bucketName: Map<string, string>, assignedToMe: boolean, fallbackBucketName = ''): TaskInfo {
  const id = String(t.id)
  const rawAssignees = countAssignments(t.assignments)
  const bucketId = t.bucketId ? String(t.bucketId) : undefined
  const etag = typeof t['@odata.etag'] === 'string' && t['@odata.etag'].trim() ? t['@odata.etag'] : undefined
  return {
    id,
    title: String(t.title ?? '(sem título)'),
    planId: String(t.planId ?? ''),
    ...(bucketId ? { bucketId } : {}),
    bucketName: (bucketId ? bucketName.get(bucketId) : undefined) ?? fallbackBucketName,
    percentComplete: Number(t.percentComplete ?? 0),
    priority: Number(t.priority ?? 5),
    dueDateTime: t.dueDateTime ?? null,
    createdDateTime: t.createdDateTime ?? null,
    ...(etag ? { etag } : {}),
    hasDescription: Boolean(t.hasDescription),
    checklistItemCount: Number(t.checklistItemCount ?? 0),
    activeChecklistItemCount: Number(t.activeChecklistItemCount ?? 0),
    assignedToMe,
    assigneeCount: assignedToMe ? Math.max(rawAssignees, 1) : rawAssignees
  }
}

/** Converte o que o Graph devolve no retrato que o painel usa. Puro, para testar. */
export function buildSnapshot(input: {
  plans: any[]
  tasks: any[]
  planTasks?: Record<string, any[]>
  buckets: Record<string, any[]>
  hidden: string[]
  tenantId: string | null
  now: number
}): Snapshot {
  const bucketName = new Map<string, string>()
  const unsortedBuckets: PlanBucket[] = []
  for (const [planId, list] of Object.entries(input.buckets)) {
    for (const b of list) {
      const mapped = mapBucket(b, planId)
      bucketName.set(mapped.id, mapped.name)
      unsortedBuckets.push(mapped)
    }
  }
  const buckets = sortBuckets(unsortedBuckets)
  const mineIds = new Set(input.tasks.map((t) => String(t.id)))
  const merged = new Map<string, any>()
  for (const list of Object.values(input.planTasks ?? {})) {
    for (const t of list) merged.set(String(t.id), t)
  }
  for (const t of input.tasks) {
    const id = String(t.id)
    if (!merged.has(id)) merged.set(id, t)
  }
  const tasks: TaskInfo[] = [...merged.values()].map((t) => mapTask(t, bucketName, mineIds.has(String(t.id))))
  const mine = new Map<string, number>()
  const total = new Map<string, number>()
  for (const t of tasks) {
    total.set(t.planId, (total.get(t.planId) ?? 0) + 1)
    if (t.assignedToMe) mine.set(t.planId, (mine.get(t.planId) ?? 0) + 1)
  }
  const known = new Map<string, PlanInfo>()
  for (const p of input.plans) {
    const id = String(p.id)
    known.set(id, {
      id,
      title: String(p.title ?? '(sem nome)'),
      container: String(p.container?.type ?? 'desconhecido'),
      mine: mine.get(id) ?? 0,
      total: total.get(id) ?? 0,
      shown: !input.hidden.includes(id)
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
  const plans = [...known.values()].sort((a, b) => b.mine - a.mine || (b.total ?? 0) - (a.total ?? 0) || a.title.localeCompare(b.title, 'pt-BR'))
  return { status: 'ready', fetchedAt: input.now, tenantId: input.tenantId, plans, buckets, tasks }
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
    .sort((a, b) => (a.orderHint < b.orderHint ? -1 : a.orderHint > b.orderHint ? 1 : a.id.localeCompare(b.id)))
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
  if (Object.keys(body).length === 0) {
    throw new PlannerError('invalid', 'Nenhuma alteração informada para o card.')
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
  const graph = deps.graph ?? createGraph({ auth, fetchImpl: deps.fetchImpl })

  let snapshot: Snapshot | null = null
  let loading: Promise<Snapshot> | null = null
  let timer: ReturnType<typeof setTimeout> | null = null
  const detailsCache = new Map<string, TaskDetails>()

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
    // Guarda só retratos bons, para o painel abrir com a última cópia mesmo sem rede.
    if (next.status === 'ready') await orca.storage.set(SNAPSHOT_KEY, next as any)
    try {
      orca.panels.post('planner.changed', { fetchedAt: next.fetchedAt, status: next.status })
    } catch (e: any) {
      log(`post: ${e.message}`)
    }
  }

  const schedule = async (s: Snapshot, retryAfterMs?: number) => {
    if (timer) clearTimeout(timer)
    const ms = s.status === 'ready' ? await refreshMs() : s.status === 'needs-setup' || s.status === 'unauthenticated' ? BLOCKED_RETRY_MS : retryAfterMs ?? RETRY_MS
    timer = setTimeout(() => void load(), ms)
    ;(timer as any).unref?.()
  }

  const fetchAll = async (): Promise<Snapshot> => {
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
    const next = buildSnapshot({ plans, tasks, planTasks, buckets, hidden: hiddenIds, tenantId, now: now() })
    detailsCache.clear()
    return next
  }

  async function load(): Promise<Snapshot> {
    loading ??= (async () => {
      let next: Snapshot
      let retryAfter: number | undefined
      try {
        next = await fetchAll()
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
        void load()
        return cached
      }
    }
    return load()
  }

  auth.onConnected(() => void load())

  const wrap = <I, O>(fn: (input: I) => Promise<O>) => async (input: I) => {
    try {
      return await fn(input)
    } catch (e: any) {
      throw Object.assign(new Error(e.message), { code: e.code ?? 'action_failed' })
    }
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
        if (input?.shown !== false && wasHidden) void load()
      }
      return snapshot ?? (await load())
    })
  )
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

  const applyFreshTask = async (rawTask: any): Promise<TaskInfo> => {
    const snap = await ensureSnapshot()
    const bucketName = new Map<string, string>()
    for (const b of snap?.buckets ?? []) bucketName.set(b.id, b.name)
    const id = String(rawTask.id)
    const prev = snap?.tasks.find((t) => t.id === id)
    const rawBucketId = rawTask.bucketId ? String(rawTask.bucketId) : undefined
    const fallbackBucket = rawBucketId && rawBucketId === prev?.bucketId ? prev.bucketName : ''
    const fresh = mapTask(rawTask, bucketName, prev?.assignedToMe ?? false, fallbackBucket)
    if (snap) {
      const idx = snap.tasks.findIndex((t) => t.id === id)
      const tasks = idx >= 0 ? snap.tasks.map((t, i) => (i === idx ? fresh : t)) : [...snap.tasks, fresh]
      await publish({ ...snap, tasks })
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

  orca.panels.handle(
    'plan.buckets',
    wrap(async (input: { planId: string }): Promise<PlanBucket[]> => {
      const planId = String(input?.planId ?? '').trim()
      if (!planId) throw new PlannerError('invalid', 'ID do plano inválido.')
      const rawBuckets = await graph.list(`/planner/plans/${encodeURIComponent(planId)}/buckets`)
      const planBuckets = sortBuckets(rawBuckets.map((b: any) => mapBucket(b, planId)))
      const snap = await ensureSnapshot()
      if (snap) {
        const nextBuckets = sortBuckets([...(snap.buckets ?? []).filter((b) => b.planId !== planId), ...planBuckets])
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
    wrap(async (input: { id: string; etag?: string; patch: TaskPatch }): Promise<TaskUpdateResult> => {
      const id = String(input?.id ?? '').trim()
      if (!id) throw new PlannerError('invalid', 'ID do card inválido.')
      const body = buildTaskPatchBody(input?.patch ?? {})
      const snap = await ensureSnapshot()
      const currentTask = snap?.tasks.find((t) => t.id === id)
      const etag = typeof input?.etag === 'string' && input.etag.trim() ? input.etag.trim() : currentTask?.etag
      const taskPath = `/planner/tasks/${encodeURIComponent(id)}`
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
        const task = await applyFreshTask(await graph.get(taskPath))
        return { task }
      } catch (e: any) {
        if (e instanceof PlannerError && e.code === 'conflict') {
          const task = await applyFreshTask(await graph.get(taskPath))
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
  orca.panels.handle('auth.info', wrap(async () => auth.info()))
  orca.panels.handle('auth.start', wrap(async (input: any) => auth.start({ clientId: input?.clientId, tenantId: input?.tenantId })))
  orca.panels.handle('auth.status', wrap(async () => auth.status()))
  orca.panels.handle(
    'auth.disconnect',
    wrap(async () => {
      await auth.disconnect()
      await orca.storage.delete(SNAPSHOT_KEY)
      detailsCache.clear()
      snapshot = null
      return load()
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
