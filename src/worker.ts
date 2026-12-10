// Worker do Planner (somente leitura: v0.1.1 + dashboard em tela cheia v0.2.0).
// Orca o inicia no primeiro plugin.request do painel ou do editor customizado.
//
// Lê do Microsoft Graph os planos visíveis, buckets ordenados (incluindo vazios), cards
// atribuídos a você e cards dos planos visíveis, categorias dos planos e nomes básicos dos
// responsáveis via User.ReadBasic.All (em cache apenas em memória do worker, com fallback
// gracioso em 403). Guarda o retrato em orca.storage sem persistir nomes de colegas.
//
// Nada aqui escreve no Planner. O conteúdo dos cards é de terceiros: a UI só exibe texto puro.
import type { OrcaWorkerApi } from 'orca/worker'
import { createAuth, PlannerError, type Auth } from './auth'
import { createGraph, type Graph } from './graph'
import type { AssigneeInfo, ChecklistItem, PlanBucket, PlanInfo, Snapshot, TaskDetails, TaskInfo } from './protocol'

const SNAPSHOT_KEY = 'snapshot'
const HIDDEN_KEY = 'hiddenPlans'
const RETRY_MS = 60_000
const BLOCKED_RETRY_MS = 15 * 60_000
const MAX_DETAILS_CACHE = 100
const MAX_USER_CACHE = 500
const MAX_USER_LOOKUPS_PER_LOAD = 50
const CATEGORY_KEY = /^category(\d+)$/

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

/** Comparação ordinal de `orderHint` do Microsoft Planner (string vazia vai para o fim). */
export function compareOrderHint(a: string, b: string): number {
  if (!a && !b) return 0
  if (!a) return 1
  if (!b) return -1
  return a < b ? -1 : a > b ? 1 : 0
}

export function shortUserFallback(userId: string): string {
  const clean = userId.trim()
  if (!clean) return 'Outro membro'
  const short = clean.length > 8 ? clean.slice(0, 8) : clean
  return `Usuário ${short}`
}

/** Remove nomes de colegas antes de persistir o snapshot em `storage:own` (privacidade / ADR-004). */
export function stripProfilesForStorage(s: Snapshot): Snapshot {
  const { meDisplayName: _omitMe, ...rest } = s
  return {
    ...rest,
    tasks: s.tasks.map(({ assignees: _omitAssignees, ...task }) => task)
  }
}

/** Converte o que o Graph devolve no retrato que o painel e o dashboard usam. Puro, para testar. */
export function buildSnapshot(input: {
  plans: any[]
  tasks: any[]
  planTasks?: Record<string, any[]>
  buckets: Record<string, any[]>
  planDetails?: Record<string, any>
  users?: Record<string, string>
  me?: { id: string; displayName: string } | null
  hidden: string[]
  tenantId: string | null
  now: number
}): Snapshot {
  const bucketName = new Map<string, string>()
  const bucketsByPlan = new Map<string, PlanBucket[]>()
  for (const [planId, list] of Object.entries(input.buckets)) {
    const normalized: PlanBucket[] = []
    for (const b of list) {
      const id = String(b.id ?? '')
      if (!id) continue
      const bPlanId = String(b.planId ?? planId)
      const name = String(b.name ?? '')
      const orderHint = typeof b.orderHint === 'string' ? b.orderHint : ''
      bucketName.set(id, name)
      normalized.push({ id, planId: bPlanId, name, orderHint })
    }
    normalized.sort((a, b) => compareOrderHint(a.orderHint, b.orderHint) || a.name.localeCompare(b.name, 'pt-BR') || a.id.localeCompare(b.id))
    bucketsByPlan.set(planId, normalized)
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

  const tasks: TaskInfo[] = [...merged.values()].map((t) => {
    const id = String(t.id)
    const assignedToMe = mineIds.has(id)
    const assigneeIds = extractAssigneeIds(t.assignments)
    const rawAssignees = assigneeIds.length
    const assignees: AssigneeInfo[] = assigneeIds.map((uid) => {
      const isMe = Boolean(meId && uid === meId)
      const resolved = input.users?.[uid]?.trim()
      const displayName = isMe ? meDisplayName || resolved || 'Você' : resolved || shortUserFallback(uid)
      return { id: uid, displayName, ...(isMe ? { isMe: true } : {}) }
    })
    const bucketId = typeof t.bucketId === 'string' && t.bucketId ? t.bucketId : undefined
    const appliedCategories = extractAppliedCategories(t.appliedCategories)
    const orderHint = typeof t.orderHint === 'string' && t.orderHint ? t.orderHint : undefined
    return {
      id,
      title: String(t.title ?? '(sem título)'),
      planId: String(t.planId ?? ''),
      ...(bucketId ? { bucketId } : {}),
      bucketName: (bucketId ? bucketName.get(bucketId) : undefined) ?? '',
      percentComplete: Number(t.percentComplete ?? 0),
      priority: Number(t.priority ?? 5),
      dueDateTime: t.dueDateTime ?? null,
      createdDateTime: t.createdDateTime ?? null,
      hasDescription: Boolean(t.hasDescription),
      checklistItemCount: Number(t.checklistItemCount ?? 0),
      activeChecklistItemCount: Number(t.activeChecklistItemCount ?? 0),
      assignedToMe,
      assigneeCount: assignedToMe ? Math.max(rawAssignees, 1) : rawAssignees,
      ...(assigneeIds.length > 0 ? { assigneeIds, assignees } : {}),
      ...(appliedCategories.length > 0 ? { appliedCategories } : {}),
      ...(orderHint ? { orderHint } : {})
    }
  })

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
  const plans = [...known.values()].sort((a, b) => b.mine - a.mine || (b.total ?? 0) - (a.total ?? 0) || a.title.localeCompare(b.title, 'pt-BR'))

  // Ordena a lista global de buckets seguindo a ordem dos planos e depois o orderHint de cada plano.
  const buckets: PlanBucket[] = []
  const seenBucketPlans = new Set<string>()
  for (const p of plans) {
    const list = bucketsByPlan.get(p.id)
    if (list) {
      buckets.push(...list)
      seenBucketPlans.add(p.id)
    }
  }
  for (const [planId, list] of bucketsByPlan.entries()) {
    if (!seenBucketPlans.has(planId)) buckets.push(...list)
  }

  return {
    status: 'ready',
    fetchedAt: input.now,
    tenantId: input.tenantId,
    ...(meId ? { meId } : {}),
    ...(meDisplayName ? { meDisplayName } : {}),
    plans,
    buckets,
    tasks
  }
}

/** Converte /planner/tasks/{id}/details em modelo de leitura, ordenando o checklist por orderHint. */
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
  return { taskId, description, checklist, fetchedAt: now }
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
  const planDetailsCache = new Map<string, any>()
  const userCache = new Map<string, string>()
  const missingUsers = new Set<string>()
  let meCache: { id: string; displayName: string } | null | undefined = undefined
  let usersPermissionDenied = false

  const clearProfileCaches = () => {
    userCache.clear()
    missingUsers.clear()
    planDetailsCache.clear()
    meCache = undefined
    usersPermissionDenied = false
  }

  const cacheUser = (id: string, displayName: string) => {
    if (userCache.has(id)) userCache.delete(id)
    else if (userCache.size >= MAX_USER_CACHE) {
      const oldest = userCache.keys().next().value
      if (oldest !== undefined) userCache.delete(oldest)
    }
    userCache.set(id, displayName)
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
    // Guarda só retratos bons, sem nomes de colegas em disco (privacidade / ADR-004).
    if (next.status === 'ready') await orca.storage.set(SNAPSHOT_KEY, stripProfilesForStorage(next) as any)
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

  const resolveProfiles = async (allTasks: any[]): Promise<{ me: { id: string; displayName: string } | null; users: Record<string, string> }> => {
    if (!usersPermissionDenied && meCache === undefined) {
      try {
        const rawMe = await graph.get('/me?$select=id,displayName')
        if (rawMe?.id) {
          const id = String(rawMe.id)
          const displayName = typeof rawMe.displayName === 'string' && rawMe.displayName.trim() ? rawMe.displayName.trim() : 'Você'
          meCache = { id, displayName }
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

    const users: Record<string, string> = {}
    for (const [k, v] of userCache.entries()) users[k] = v
    return { me: meCache ?? null, users }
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
    const prevSnap = snapshot ?? (((await orca.storage.get(SNAPSHOT_KEY)) as any) as Snapshot | null)
    const prevBucketsByPlan = new Map<string, PlanBucket[]>()
    for (const b of prevSnap?.buckets ?? []) {
      const list = prevBucketsByPlan.get(b.planId) ?? []
      list.push(b)
      prevBucketsByPlan.set(b.planId, list)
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
    const { me, users } = await resolveProfiles(allRawTasks)

    const next = buildSnapshot({ plans, tasks, planTasks, buckets, planDetails, users, me, hidden: hiddenIds, tenantId, now: now() })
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
    'task.details',
    wrap(async (input: any) => {
      const id = String(input?.id ?? '').trim()
      if (!id) throw new PlannerError('invalid', 'ID do card inválido.')
      if (input?.refresh !== true) {
        const cached = detailsCache.get(id)
        if (cached) return cached
      }
      const raw = await graph.get(`/planner/tasks/${encodeURIComponent(id)}/details`)
      const details = parseTaskDetails(id, raw, now())
      if (detailsCache.has(id)) detailsCache.delete(id)
      else if (detailsCache.size >= MAX_DETAILS_CACHE) {
        const oldest = detailsCache.keys().next().value
        if (oldest !== undefined) detailsCache.delete(oldest)
      }
      detailsCache.set(id, details)
      return details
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
