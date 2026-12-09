// Worker do Planner (fase 1: só leitura). Orca o inicia no primeiro plugin.request do painel.
//
// Lê do Microsoft Graph os planos que você enxerga, os cards atribuídos a você e os cards dos
// planos visíveis (para incluir cards sem responsável no plano Pessoal/backlog), guarda um
// retrato em orca.storage (o painel abre na hora com a cópia local) e relê a cada N minutos
// enquanto o worker estiver vivo. O Planner não avisa mudanças, então é consulta periódica.
//
// Nada aqui escreve no Planner. O conteúdo dos cards é de terceiros: o painel só exibe.
import type { OrcaWorkerApi } from 'orca/worker'
import { createAuth, PlannerError, type Auth } from './auth'
import { createGraph, type Graph } from './graph'
import type { ChecklistItem, PlanInfo, Snapshot, TaskDetails, TaskInfo } from './protocol'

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
  for (const list of Object.values(input.buckets)) for (const b of list) bucketName.set(b.id, String(b.name ?? ''))
  const mineIds = new Set(input.tasks.map((t) => String(t.id)))
  const merged = new Map<string, any>()
  for (const list of Object.values(input.planTasks ?? {})) {
    for (const t of list) merged.set(String(t.id), t)
  }
  for (const t of input.tasks) {
    const id = String(t.id)
    if (!merged.has(id)) merged.set(id, t)
  }
  const tasks: TaskInfo[] = [...merged.values()].map((t) => {
    const id = String(t.id)
    const assignedToMe = mineIds.has(id)
    const rawAssignees = countAssignments(t.assignments)
    return {
      id,
      title: String(t.title ?? '(sem título)'),
      planId: String(t.planId ?? ''),
      bucketName: bucketName.get(t.bucketId) ?? '',
      percentComplete: Number(t.percentComplete ?? 0),
      priority: Number(t.priority ?? 5),
      dueDateTime: t.dueDateTime ?? null,
      createdDateTime: t.createdDateTime ?? null,
      hasDescription: Boolean(t.hasDescription),
      checklistItemCount: Number(t.checklistItemCount ?? 0),
      activeChecklistItemCount: Number(t.activeChecklistItemCount ?? 0),
      assignedToMe,
      assigneeCount: assignedToMe ? Math.max(rawAssignees, 1) : rawAssignees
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
  return { status: 'ready', fetchedAt: input.now, tenantId: input.tenantId, plans, tasks }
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
    .sort((a, b) => (a.orderHint < b.orderHint ? -1 : a.orderHint > b.orderHint ? 1 : a.id.localeCompare(b.id)))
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
      ...new Set([
        ...tasks.map((t: any) => String(t.planId ?? '')),
        ...Object.entries(planTasks)
          .filter(([, list]) => list.length > 0)
          .map(([id]) => id)
      ])
    ].filter((id) => id && !hiddenIds.includes(id))
    const buckets: Record<string, any[]> = {}
    for (const id of bucketPlanIds) {
      try {
        buckets[id] = await graph.list(`/planner/plans/${encodeURIComponent(id)}/buckets`)
      } catch (e: any) {
        log(`buckets ${id}: ${e.message}`)
        buckets[id] = []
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
