// Roda activate(orca) de src/worker.ts sobre um host simulado, com fetch falso (nada vai à rede).
import { createHash } from 'node:crypto'
import { assert, mockHost, mountWorker, test } from 'orca/testing'
import { buildBucketPatchBody, buildDetailsPatchBody, buildSnapshot, buildTaskPatchBody, parseTaskDetails, type WorkerDeps } from './worker'
import * as main from './worker'
import { createAuth, PlannerError } from './auth'
import { createGraph, parseRetryAfterSeconds } from './graph'

const PLANS = [
  { id: 'p1', title: 'Platform Team', container: { type: 'group' } },
  { id: 'p2', title: 'Daily', container: { type: 'roster' } }
]
const TASKS = [
  { id: 't1', title: 'Renovar certificado', planId: 'p1', bucketId: 'b1', percentComplete: 50, priority: 3, dueDateTime: '2026-12-03T00:00:00Z', hasDescription: true, checklistItemCount: 3, activeChecklistItemCount: 1 },
  { id: 't2', title: 'Review load balancer config', planId: 'p1', bucketId: 'b2', percentComplete: 0, priority: 5, dueDateTime: null },
  { id: 't3', title: 'Card órfão', planId: 'p9', bucketId: 'bx', percentComplete: 100, priority: 9 }
]
const BUCKETS = {
  p1: [
    { id: 'b1', name: 'Fazendo' },
    { id: 'b2', name: 'A fazer' }
  ],
  p2: [{ id: 'b3', name: 'Backlog' }]
}
const PLAN_TASKS = {
  p1: [
    { ...TASKS[0], assignments: { me: { '@odata.type': '#microsoft.graph.plannerAssignment' } } },
    { ...TASKS[1], assignments: { me: { '@odata.type': '#microsoft.graph.plannerAssignment' } } },
    {
      id: 't4',
      title: 'Card de colega',
      planId: 'p1',
      bucketId: 'b1',
      percentComplete: 0,
      priority: 5,
      assignments: { '@odata.type': '#microsoft.graph.plannerAssignments', colleague: { orderHint: ' !' }, bogus: null }
    }
  ],
  p2: [
    {
      id: 't5',
      title: 'Card sem responsável',
      planId: 'p2',
      bucketId: 'b3',
      percentComplete: 0,
      priority: 5,
      assignments: {}
    }
  ]
}

test('buildSnapshot junta buckets (incluindo vazios), mescla cards dos planos, conta atribuições e respeita planos ocultos', () => {
  const bucketsWithEmpty = {
    ...BUCKETS,
    p1: [...BUCKETS.p1, { id: 'b-empty', name: 'Teste2', orderHint: '8587' }]
  }
  const s = buildSnapshot({ plans: PLANS, tasks: TASKS, buckets: bucketsWithEmpty, hidden: ['p2'], tenantId: 'tid', now: 1000 })
  assert.equal(s.status, 'ready')
  const t1 = s.tasks.find((t) => t.id === 't1')
  const t2 = s.tasks.find((t) => t.id === 't2')
  assert.equal(t1?.bucketId, 'b1')
  assert.equal(t1?.bucketName, 'Fazendo')
  assert.ok(s.buckets?.some((b) => b.id === 'b1' && b.planId === 'p1' && b.name === 'Fazendo'))
  assert.ok(s.buckets?.some((b) => b.id === 'b-empty' && b.planId === 'p1' && b.name === 'Teste2'))
  assert.equal(t1?.hasDescription, true)
  assert.equal(t1?.checklistItemCount, 3)
  assert.equal(t1?.activeChecklistItemCount, 1)
  assert.equal(t1?.assignedToMe, true)
  assert.equal(t1?.assigneeCount, 1)
  assert.equal(t2?.hasDescription, false)
  assert.equal(t2?.checklistItemCount, 0)
  assert.equal(t2?.activeChecklistItemCount, 0)
  assert.deepEqual(
    s.plans.map((p) => [p.id, p.mine, p.total, p.shown, p.container]),
    [
      ['p1', 2, 2, true, 'group'],
      ['p9', 1, 1, true, 'desconhecido'],
      ['p2', 0, 0, false, 'roster']
    ]
  )

  const merged = buildSnapshot({ plans: PLANS, tasks: TASKS, planTasks: PLAN_TASKS, buckets: BUCKETS, hidden: [], tenantId: 'tid', now: 2000 })
  assert.equal(merged.tasks.length, 5)
  assert.equal(merged.tasks.find((t) => t.id === 't4')?.assignedToMe, false)
  assert.equal(merged.tasks.find((t) => t.id === 't4')?.assigneeCount, 1)
  assert.equal(merged.tasks.find((t) => t.id === 't5')?.assignedToMe, false)
  assert.equal(merged.tasks.find((t) => t.id === 't5')?.assigneeCount, 0)
  assert.equal(merged.tasks.find((t) => t.id === 't5')?.bucketName, 'Backlog')
  assert.equal(merged.tasks.find((t) => t.id === 't3')?.assignedToMe, true)
  assert.deepEqual(
    merged.plans.map((p) => [p.id, p.mine, p.total]),
    [
      ['p1', 2, 3],
      ['p9', 1, 1],
      ['p2', 0, 1]
    ]
  )
})

function fakeGraphFetch(calls: string[], planTasks: Record<string, any[]> = PLAN_TASKS): typeof fetch {
  return (async (url: any, init: any) => {
    const u = String(url)
    const method = String(init?.method ?? 'GET').toUpperCase()
    const pathOnly = u.replace('https://graph.microsoft.com/v1.0', '')
    calls.push(`${method} ${pathOnly}`)
    if (method !== 'GET') {
      assert.equal(method, 'PATCH', 'a fase 2 só faz GET ou PATCH')
      assert.match(pathOnly, /^\/planner\/tasks\/[^/]+(\/details)?$/)
      const headers = (init?.headers ?? {}) as Record<string, string>
      const ifMatch = headers['if-match'] ?? headers['If-Match']
      assert.ok(typeof ifMatch === 'string' && ifMatch.trim().length > 0, 'PATCH exige header If-Match')
    }
    const json = (value: any) => new Response(JSON.stringify(value), { status: 200, headers: { 'content-type': 'application/json' } })
    if (u.endsWith('/me/planner/plans')) return json({ value: PLANS })
    if (u.endsWith('/me/planner/tasks')) return json({ value: TASKS.slice(0, 2), '@odata.nextLink': 'https://graph.microsoft.com/v1.0/me/planner/tasks?page=2' })
    if (u.endsWith('/me/planner/tasks?page=2')) return json({ value: TASKS.slice(2) })
    const mt = u.match(/plans\/([^/]+)\/tasks$/)
    if (mt) return json({ value: planTasks[mt[1]] ?? [] })
    const m = u.match(/plans\/([^/]+)\/buckets$/)
    if (m) return json({ value: (BUCKETS as any)[m[1]] ?? [] })
    return new Response('{}', { status: 404 })
  }) as any
}

test('sem client ID, pede configuração', async () => {
  const host = mockHost({})
  const worker = await mountWorker(main, { host })
  const s: any = await worker.request('planner.get', {})
  assert.equal(s.status, 'needs-setup')
  await worker.deactivate()
})

test('lê planos, cards paginados e buckets só com GET', async () => {
  const calls: string[] = []
  const fetchImpl = fakeGraphFetch(calls)
  const auth = {
    getAccessToken: async () => 'token-falso',
    start: async () => ({ url: 'x' }),
    status: async () => ({ status: 'idle' as const }),
    info: async () => ({ clientId: 'c', tenantId: 't', connected: true, authorizedAt: 1, scopes: 'Tasks.ReadWrite', redirectUri: 'r', protection: 'os-keyring' }),
    disconnect: async () => {},
    onConnected: () => {},
    close: () => {}
  }
  const graph = createGraph({ auth, fetchImpl })
  const host = mockHost({ settings: { tenantId: 't' } })
  const worker = await mountWorker({ default: (orca: any) => main.default(orca, { auth, graph, now: () => 5 }), deactivate: main.deactivate } as any, { host })
  const s: any = await worker.request('planner.get', { refresh: true })
  assert.equal(s.status, 'ready')
  assert.equal(s.tasks.length, 5)
  assert.ok(calls.every((c) => c.startsWith('GET ')))
  assert.ok(calls.includes('GET /planner/plans/p1/tasks'))
  assert.ok(calls.includes('GET /planner/plans/p2/tasks'))
  assert.ok(calls.includes('GET /planner/plans/p1/buckets'))
  assert.ok(calls.includes('GET /planner/plans/p2/buckets'))
  // Ocultar um plano persiste em storage e não dispara releitura.
  const callsBeforeHide = calls.length
  const after: any = await worker.request('plans.set', { id: 'p1', shown: false })
  assert.equal(after.plans.find((p: any) => p.id === 'p1').shown, false)
  assert.deepEqual(host.data().storage.hiddenPlans, ['p1'])
  assert.equal(calls.length, callsBeforeHide)
  await worker.deactivate()
})

test('auth monta URL do Entra com PKCE, escopo Tasks.ReadWrite e sem client secret', async () => {
  const store: Record<string, any> = {}
  const auth = createAuth({
    settings: { get: async (k) => store[k], set: async (k, v) => void (store[k] = v) },
    secrets: { get: async () => null, set: async () => {}, delete: async () => {} },
    listen: async () => ({ close: () => {} })
  })
  const { url } = await auth.start({ clientId: '11111111-2222-3333-4444-555555555555', tenantId: '22222222-3333-4444-5555-666666666666' })
  const u = new URL(url)
  assert.equal(u.origin + u.pathname, 'https://login.microsoftonline.com/22222222-3333-4444-5555-666666666666/oauth2/v2.0/authorize')
  assert.equal(u.searchParams.get('code_challenge_method'), 'S256')
  assert.equal(
    u.searchParams.get('scope'),
    'https://graph.microsoft.com/Tasks.ReadWrite https://graph.microsoft.com/User.ReadBasic.All offline_access'
  )
  assert.equal(u.searchParams.get('redirect_uri'), 'http://localhost:43120/callback')
  assert.equal(u.searchParams.get('client_secret'), null)
  auth.close()
})

test('auth recusa client ID que não é GUID', async () => {
  const auth = createAuth({
    settings: { get: async () => '', set: async () => {} },
    secrets: { get: async () => null, set: async () => {}, delete: async () => {} },
    listen: async () => ({ close: () => {} })
  })
  await assert.rejects(() => auth.start({ clientId: 'meu-app', tenantId: '22222222-3333-4444-5555-666666666666' }))
})

test('graph recusa @odata.nextLink fora de https://graph.microsoft.com antes de enviar token', async () => {
  const calls: string[] = []
  let tokenRequests = 0
  const graph = createGraph({
    auth: {
      getAccessToken: async () => {
        tokenRequests++
        return 'token-falso'
      }
    },
    fetchImpl: (async (url: any) => {
      calls.push(String(url))
      return new Response(
        JSON.stringify({ value: [{ id: 't1' }], '@odata.nextLink': 'https://evil.example.com/v1.0/me/planner/tasks?page=2' }),
        { status: 200, headers: { 'content-type': 'application/json' } }
      )
    }) as any
  })
  await assert.rejects(() => graph.list('/me/planner/tasks'), /unexpected Graph origin/i)
  assert.deepEqual(calls, ['https://graph.microsoft.com/v1.0/me/planner/tasks'])
  assert.equal(tokenRequests, 1)
})

const CLIENT_ID = '11111111-2222-3333-4444-555555555555'
const TENANT_ID = '22222222-3333-4444-5555-666666666666'

function createMemStores(initialSettings: Record<string, any> = {}, initialSecrets: Record<string, string> = {}) {
  const settingsData: Record<string, any> = { ...initialSettings }
  const secretsData: Record<string, string> = { ...initialSecrets }
  let deleteCount = 0
  return {
    settingsData,
    secretsData,
    get deleteCount() {
      return deleteCount
    },
    settings: {
      get: async (k: string) => settingsData[k],
      set: async (k: string, v: any) => void (settingsData[k] = v)
    },
    secrets: {
      get: async (k: string) => secretsData[k] ?? null,
      set: async (k: string, v: string) => void (secretsData[k] = v),
      delete: async (k: string) => {
        deleteCount++
        delete secretsData[k]
      }
    }
  }
}

function stubAuth(overrides: Partial<NonNullable<WorkerDeps['auth']>> = {}) {
  return {
    getAccessToken: async () => 'token-falso',
    start: async () => ({ url: 'x' }),
    status: async () => ({ status: 'idle' as const }),
    info: async () => ({ clientId: 'c', tenantId: 't', connected: true, authorizedAt: 1, scopes: 'Tasks.ReadWrite', redirectUri: 'r', protection: 'os-keyring' }),
    disconnect: async () => {},
    onConnected: () => {},
    close: () => {},
    ...overrides
  }
}

test('auth conclui callback PKCE, valida code_verifier, salva tokens e dispara onConnected', async () => {
  const stores = createMemStores()
  let handle!: (q: URLSearchParams) => Promise<{ status: number; html: string; close?: boolean }>
  let connectedEvents = 0
  let capturedChallenge = ''
  const auth = createAuth({
    settings: stores.settings,
    secrets: stores.secrets,
    listen: async (_port, h) => {
      handle = h
      return { close: () => {} }
    },
    fetchImpl: (async (url: any, init: any) => {
      assert.equal(String(url), `https://login.microsoftonline.com/${TENANT_ID}/oauth2/v2.0/token`)
      const params = new URLSearchParams(String(init?.body))
      assert.equal(params.get('grant_type'), 'authorization_code')
      assert.equal(params.get('code'), 'codigo-123')
      assert.equal(params.get('redirect_uri'), 'http://localhost:43120/callback')
      assert.equal(params.get('client_id'), CLIENT_ID)
      assert.equal(
        params.get('scope'),
        'https://graph.microsoft.com/Tasks.ReadWrite https://graph.microsoft.com/User.ReadBasic.All offline_access'
      )
      const verifier = params.get('code_verifier') ?? ''
      const expected = createHash('sha256').update(verifier).digest('base64').replace(/\+/g, '-').replace(/\//g, '_').replace(/=+$/, '')
      assert.equal(expected, capturedChallenge)
      return new Response(
        JSON.stringify({ access_token: 'at-1', refresh_token: 'rt-1', expires_in: 3600, scope: 'https://graph.microsoft.com/Tasks.ReadWrite' }),
        { status: 200, headers: { 'content-type': 'application/json' } }
      )
    }) as any
  })
  auth.onConnected(() => {
    connectedEvents++
  })
  const { url } = await auth.start({ clientId: CLIENT_ID, tenantId: TENANT_ID })
  const u = new URL(url)
  capturedChallenge = u.searchParams.get('code_challenge') ?? ''
  const state = u.searchParams.get('state') ?? ''

  const res = await handle(new URLSearchParams({ code: 'codigo-123', state }))
  assert.equal(res.status, 200)
  assert.equal(res.close, true)
  assert.equal(connectedEvents, 1)
  assert.equal((await auth.status()).status, 'connected')
  assert.equal((await auth.info()).connected, true)
  const saved = JSON.parse(stores.secretsData['entra.tokens'])
  assert.equal(saved.access_token, 'at-1')
  assert.equal(saved.refresh_token, 'rt-1')
  auth.close()
})

test('auth rejeita state inválido, trata access_denied e falha sem code sem chamar /token', async () => {
  const stores = createMemStores()
  let handle!: (q: URLSearchParams) => Promise<{ status: number; html: string; close?: boolean }>
  const auth = createAuth({
    settings: stores.settings,
    secrets: stores.secrets,
    listen: async (_port, h) => {
      handle = h
      return { close: () => {} }
    },
    fetchImpl: (async () => {
      assert.fail('não deveria chamar /token')
    }) as any
  })
  const { url } = await auth.start({ clientId: CLIENT_ID, tenantId: TENANT_ID })
  const state = new URL(url).searchParams.get('state') ?? ''

  const bad = await handle(new URLSearchParams({ code: 'x', state: 'errado' }))
  assert.equal(bad.status, 400)
  assert.ok(!bad.close)
  assert.equal((await auth.status()).status, 'pending')

  const noCode = await handle(new URLSearchParams({ state }))
  assert.equal(noCode.status, 400)
  assert.equal(noCode.close, true)
  assert.equal((await auth.status()).status, 'failed')

  const { url: url2 } = await auth.start({ clientId: CLIENT_ID, tenantId: TENANT_ID })
  const state2 = new URL(url2).searchParams.get('state') ?? ''
  const denied = await handle(new URLSearchParams({ error: 'access_denied', state: state2 }))
  assert.equal(denied.status, 200)
  assert.equal(denied.close, true)
  assert.deepEqual(await auth.status(), { status: 'failed', message: 'Você recusou o login.' })
  auth.close()
})

test('auth renova token expirado, gira refresh_token e deduplica chamadas concorrentes', async () => {
  const stores = createMemStores(
    { clientId: CLIENT_ID, tenantId: TENANT_ID },
    {
      'entra.tokens': JSON.stringify({
        access_token: 'at-old',
        refresh_token: 'rt-1',
        expires_at: 100,
        authorized_at: 10,
        scopes: 'Tasks.ReadWrite',
        client_id: CLIENT_ID,
        tenant_id: TENANT_ID
      })
    }
  )
  let tokenCalls = 0
  const auth = createAuth({
    settings: stores.settings,
    secrets: stores.secrets,
    now: () => 500,
    fetchImpl: (async (_url: any, init: any) => {
      tokenCalls++
      const params = new URLSearchParams(String(init?.body))
      assert.equal(params.get('grant_type'), 'refresh_token')
      assert.equal(params.get('refresh_token'), 'rt-1')
      await Promise.resolve()
      return new Response(JSON.stringify({ access_token: 'at-2', refresh_token: 'rt-2', expires_in: 3600 }), {
        status: 200,
        headers: { 'content-type': 'application/json' }
      })
    }) as any
  })
  const [t1, t2] = await Promise.all([auth.getAccessToken(), auth.getAccessToken()])
  assert.equal(t1, 'at-2')
  assert.equal(t2, 'at-2')
  assert.equal(tokenCalls, 1)
  assert.equal(JSON.parse(stores.secretsData['entra.tokens']).refresh_token, 'rt-2')
})

test('auth limpa tokens em invalid_grant e preserva tokens em falha de rede', async () => {
  const stores = createMemStores(
    { clientId: CLIENT_ID, tenantId: TENANT_ID },
    {
      'entra.tokens': JSON.stringify({
        access_token: 'at-old',
        refresh_token: 'rt-1',
        expires_at: 100,
        authorized_at: 10,
        scopes: 'Tasks.ReadWrite',
        client_id: CLIENT_ID,
        tenant_id: TENANT_ID
      })
    }
  )
  let mode: 'offline' | 'invalid_grant' = 'offline'
  const auth = createAuth({
    settings: stores.settings,
    secrets: stores.secrets,
    now: () => 500,
    fetchImpl: (async () => {
      if (mode === 'offline') throw new TypeError('network down')
      return new Response(JSON.stringify({ error: 'invalid_grant' }), {
        status: 400,
        headers: { 'content-type': 'application/json' }
      })
    }) as any
  })
  await assert.rejects(() => auth.getAccessToken(), (e: any) => e instanceof PlannerError && e.code === 'offline')
  assert.equal(stores.deleteCount, 0)
  assert.ok(stores.secretsData['entra.tokens'])

  mode = 'invalid_grant'
  await assert.rejects(() => auth.getAccessToken(), (e: any) => e instanceof PlannerError && e.code === 'unauthenticated')
  assert.equal(stores.deleteCount, 1)
  assert.equal(stores.secretsData['entra.tokens'], undefined)
})

test('auth faz fallback para memória quando o chaveiro falha ao salvar', async () => {
  const stores = createMemStores()
  let handle!: (q: URLSearchParams) => Promise<{ status: number; html: string; close?: boolean }>
  const auth = createAuth({
    settings: stores.settings,
    secrets: {
      ...stores.secrets,
      set: async () => {
        throw new Error('keyring indisponível')
      }
    },
    listen: async (_port, h) => {
      handle = h
      return { close: () => {} }
    },
    fetchImpl: (async () =>
      new Response(JSON.stringify({ access_token: 'at-mem', refresh_token: 'rt-mem', expires_in: 3600 }), {
        status: 200,
        headers: { 'content-type': 'application/json' }
      })) as any
  })
  const { url } = await auth.start({ clientId: CLIENT_ID, tenantId: TENANT_ID })
  const state = new URL(url).searchParams.get('state') ?? ''
  await handle(new URLSearchParams({ code: 'codigo-mem', state }))

  assert.equal(await auth.getAccessToken(), 'at-mem')
  const info = await auth.info()
  assert.equal(info.connected, true)
  assert.equal(info.protection, 'unavailable')
  auth.close()
})

test('graph renova token uma vez em 401 e falha como unauthenticated no segundo 401', async () => {
  const forces: boolean[] = []
  let firstCall = true
  const graphOk = createGraph({
    auth: {
      getAccessToken: async (opts) => {
        forces.push(Boolean(opts?.force))
        return `tok-${forces.length}`
      }
    },
    fetchImpl: (async () => {
      if (firstCall) {
        firstCall = false
        return new Response('{}', { status: 401 })
      }
      return new Response(JSON.stringify({ value: [{ id: 't1' }] }), {
        status: 200,
        headers: { 'content-type': 'application/json' }
      })
    }) as any
  })
  const items = await graphOk.list('/me/planner/tasks')
  assert.deepEqual(items, [{ id: 't1' }])
  assert.deepEqual(forces, [false, true])

  let calls = 0
  const graphFail = createGraph({
    auth: { getAccessToken: async () => 'tok' },
    fetchImpl: (async () => {
      calls++
      return new Response('{}', { status: 401 })
    }) as any
  })
  await assert.rejects(() => graphFail.list('/me/planner/tasks'), (e: any) => e instanceof PlannerError && e.code === 'unauthenticated')
  assert.equal(calls, 2)
})

test('graph interpreta Retry-After em segundos e HTTP-date (429/503) e trata 403', async () => {
  const base = Date.parse('Wed, 09 Dec 2026 05:00:00 GMT')
  assert.equal(parseRetryAfterSeconds('120', 0), 120)
  assert.equal(parseRetryAfterSeconds('0', 0), 1)
  assert.equal(parseRetryAfterSeconds('-5', 0), 60)
  assert.equal(parseRetryAfterSeconds('invalido', 0), 60)
  assert.equal(parseRetryAfterSeconds(null, 0), 60)
  assert.equal(parseRetryAfterSeconds('Wed, 09 Dec 2026 05:02:30 GMT', base), 150)
  assert.equal(parseRetryAfterSeconds('Wed, 09 Dec 2026 04:59:00 GMT', base), 1)

  const auth = { getAccessToken: async () => 'tok' }
  const g429 = createGraph({
    auth,
    fetchImpl: (async () => new Response('{}', { status: 429, headers: { 'retry-after': '45' } })) as any
  })
  await assert.rejects(() => g429.list('/me/planner/tasks'), (e: any) => e instanceof PlannerError && e.code === 'throttled' && e.retryAfterMs === 45_000)

  const g503 = createGraph({
    auth,
    now: () => base,
    fetchImpl: (async () => new Response('{}', { status: 503, headers: { 'retry-after': 'Wed, 09 Dec 2026 05:02:30 GMT' } })) as any
  })
  await assert.rejects(() => g503.list('/me/planner/tasks'), (e: any) => e instanceof PlannerError && e.code === 'throttled' && e.retryAfterMs === 150_000)

  const g403 = createGraph({
    auth,
    fetchImpl: (async () => new Response('{}', { status: 403 })) as any
  })
  await assert.rejects(() => g403.list('/me/planner/tasks'), (e: any) => e instanceof PlannerError && e.code === 'error' && /403.*Tasks\.ReadWrite/.test(e.message))
})

test('worker preserva snapshot em cache em erro offline e throttling 429 sem sobrescrever storage', async () => {
  const cachedSnap = {
    status: 'ready',
    fetchedAt: 100,
    tenantId: 't',
    plans: [{ id: 'p1', title: 'Platform Team', container: 'group', mine: 1, shown: true }],
    tasks: [{ id: 't-cache', title: 'Tarefa em cache', planId: 'p1', bucketName: 'Fazendo', percentComplete: 0, priority: 5, dueDateTime: null, createdDateTime: null }]
  }
  const host = mockHost({ settings: { tenantId: 't' }, storage: { snapshot: cachedSnap } })
  let nextErr = new PlannerError('offline', 'Sem conexão.')
  const graph = {
    get: async () => ({}),
    list: async () => {
      throw nextErr
    },
    patch: async () => null
  }
  const auth = stubAuth()
  const worker = await mountWorker({ default: (orca: any) => main.default(orca, { auth, graph }), deactivate: main.deactivate } as any, { host })

  const s1: any = await worker.request('planner.get', { refresh: true })
  assert.equal(s1.status, 'offline')
  assert.equal(s1.fetchedAt, 100)
  assert.equal(s1.tasks.length, 1)
  assert.equal((host.data().storage.snapshot as any).status, 'ready')

  nextErr = new PlannerError('throttled', 'O Graph pediu para esperar 30s.', 30_000)
  const s2: any = await worker.request('planner.get', { refresh: true })
  assert.equal(s2.status, 'error')
  assert.match(s2.message, /30s/)
  assert.equal(s2.fetchedAt, 100)
  assert.equal(s2.tasks.length, 1)
  assert.equal((host.data().storage.snapshot as any).status, 'ready')
  await worker.deactivate()
})

test('worker faz stale-while-revalidate devolvendo cache imediato e atualizando em segundo plano', async () => {
  const cachedSnap = {
    status: 'ready',
    fetchedAt: 100,
    tenantId: 't',
    plans: [{ id: 'p1', title: 'Platform Team', container: 'group', mine: 1, shown: true }],
    tasks: [{ id: 't-old', title: 'Antiga', planId: 'p1', bucketName: 'Fazendo', percentComplete: 0, priority: 5, dueDateTime: null, createdDateTime: null }]
  }
  const host = mockHost({ settings: { tenantId: 't' }, storage: { snapshot: cachedSnap } })
  let release!: () => void
  const gate = new Promise<void>((r) => {
    release = r
  })
  const auth = stubAuth()
  const graph = {
    get: async () => ({}),
    list: async (path: string) => {
      if (path === '/me/planner/plans') {
        await gate
        return PLANS
      }
      if (path === '/me/planner/tasks') return TASKS
      const m = path.match(/plans\/([^/]+)\/buckets$/)
      return m ? (BUCKETS as any)[m[1]] ?? [] : []
    },
    patch: async () => null
  }
  const worker = await mountWorker({ default: (orca: any) => main.default(orca, { auth, graph, now: () => 200 }), deactivate: main.deactivate } as any, { host })

  const first: any = await worker.request('planner.get', {})
  assert.equal(first.fetchedAt, 100)
  assert.equal(first.tasks.length, 1)

  release()
  for (let i = 0; i < 50 && worker.posts.length === 0; i++) {
    await new Promise((r) => setTimeout(r, 0))
  }
  assert.deepEqual(worker.posts[0], { event: 'planner.changed', payload: { fetchedAt: 200, status: 'ready' } })

  const second: any = await worker.request('planner.get', {})
  assert.equal(second.fetchedAt, 200)
  assert.equal(second.tasks.length, 3)
  assert.equal((host.data().storage.snapshot as any).fetchedAt, 200)
  await worker.deactivate()
})

test('worker tolera falha ao ler buckets de um plano sem perder os cards', async () => {
  const baseFetch = fakeGraphFetch([])
  const fetchImpl: typeof fetch = (async (url: any, init: any) => {
    if (String(url).includes('/plans/p1/buckets')) {
      return new Response(JSON.stringify({ error: { message: 'erro interno' } }), {
        status: 500,
        headers: { 'content-type': 'application/json' }
      })
    }
    return baseFetch(url, init)
  }) as any
  const auth = stubAuth()
  const graph = createGraph({ auth, fetchImpl })
  const host = mockHost({ settings: { tenantId: 't' } })
  const worker = await mountWorker({ default: (orca: any) => main.default(orca, { auth, graph, now: () => 5 }), deactivate: main.deactivate } as any, { host })

  const s: any = await worker.request('planner.get', { refresh: true })
  assert.equal(s.status, 'ready')
  assert.equal(s.tasks.length, 5)
  assert.equal(s.tasks.find((t: any) => t.id === 't1')?.bucketName, '')
  await worker.deactivate()
})

test('worker limpa cache e tokens em auth.disconnect', async () => {
  const cachedSnap = {
    status: 'ready',
    fetchedAt: 100,
    tenantId: 't',
    plans: [{ id: 'p1', title: 'Platform Team', container: 'group', mine: 1, shown: true }],
    tasks: [{ id: 't-cache', title: 'Tarefa em cache', planId: 'p1', bucketName: 'Fazendo', percentComplete: 0, priority: 5, dueDateTime: null, createdDateTime: null }]
  }
  const host = mockHost({ settings: { tenantId: 't' }, storage: { snapshot: cachedSnap } })
  let disconnected = false
  const auth = stubAuth({
    getAccessToken: async () => {
      if (disconnected) throw new PlannerError('needs-setup', 'Informe o client ID e o tenant.')
      return 'token-falso'
    },
    disconnect: async () => {
      disconnected = true
    }
  })
  const graph = createGraph({ auth, fetchImpl: fakeGraphFetch([]) })
  const worker = await mountWorker({ default: (orca: any) => main.default(orca, { auth, graph }), deactivate: main.deactivate } as any, { host })

  const s: any = await worker.request('auth.disconnect')
  assert.equal(disconnected, true)
  assert.equal(host.data().storage.snapshot, undefined)
  assert.equal(s.status, 'needs-setup')
  assert.equal(s.tasks.length, 0)
  await worker.deactivate()
})

test('parseTaskDetails normaliza descrição, ordena checklist por orderHint e tolera nulos', () => {
  const parsed = parseTaskDetails(
    't1',
    {
      description: '  Checar certificado e DNS  ',
      checklist: {
        '@odata.type': '#microsoft.graph.plannerChecklistItems',
        c2: { title: 'Segundo item', isChecked: false, orderHint: '858500' },
        c1: { title: 'Primeiro item', isChecked: true, orderHint: '858400' },
        c3: { title: 'Terceiro item', isChecked: false, orderHint: '858500!' },
        invalido: null
      }
    },
    1234
  )
  assert.equal(parsed.taskId, 't1')
  assert.equal(parsed.description, 'Checar certificado e DNS')
  assert.equal(parsed.fetchedAt, 1234)
  assert.deepEqual(
    parsed.checklist.map((c) => [c.id, c.title, c.isChecked]),
    [
      ['c1', 'Primeiro item', true],
      ['c2', 'Segundo item', false],
      ['c3', 'Terceiro item', false]
    ]
  )

  const emptyDetails = parseTaskDetails('t2', { description: null, checklist: null }, 5678)
  assert.equal(emptyDetails.description, '')
  assert.deepEqual(emptyDetails.checklist, [])
})

test('worker lê detalhes via GET, cacheia só em memória e limpa cache em refresh e disconnect', async () => {
  const calls: string[] = []
  let detailHits = 0
  const baseFetch = fakeGraphFetch(calls)
  const fetchImpl: typeof fetch = (async (url: any, init: any) => {
    const u = String(url)
    if (u.includes('/planner/tasks/') && u.endsWith('/details')) {
      assert.ok(!init?.method || init.method === 'GET', 'leitura de detalhes só faz GET')
      calls.push(`${init?.method ?? 'GET'} ${u.replace('https://graph.microsoft.com/v1.0', '')}`)
      detailHits++
      return new Response(
        JSON.stringify({
          description: `Descrição versão ${detailHits}`,
          checklist: {
            b: { title: 'Validar rollback', isChecked: false, orderHint: '8586' },
            a: { title: 'Gerar CSR', isChecked: true, orderHint: '8585' }
          }
        }),
        { status: 200, headers: { 'content-type': 'application/json' } }
      )
    }
    return baseFetch(url, init)
  }) as any

  let connected = true
  const auth = stubAuth({
    getAccessToken: async () => {
      if (!connected) throw new PlannerError('needs-setup', 'Desconectado.')
      return 'token-falso'
    },
    disconnect: async () => {
      connected = false
    }
  })
  const graph = createGraph({ auth, fetchImpl })
  const host = mockHost({ settings: { tenantId: 't' } })
  const worker = await mountWorker({ default: (orca: any) => main.default(orca, { auth, graph, now: () => 900 }), deactivate: main.deactivate } as any, { host })

  await assert.rejects(() => worker.request('task.details', { id: '   ' }), /inválido/i)

  const d1: any = await worker.request('task.details', { id: 'task/1' })
  assert.equal(d1.description, 'Descrição versão 1')
  assert.deepEqual(
    d1.checklist.map((i: any) => i.title),
    ['Gerar CSR', 'Validar rollback']
  )
  assert.equal(detailHits, 1)
  assert.ok(calls.includes('GET /planner/tasks/task%2F1/details'))
  assert.equal(Object.keys(host.data().storage).length, 0)

  const d2: any = await worker.request('task.details', { id: 'task/1' })
  assert.equal(d2.description, 'Descrição versão 1')
  assert.equal(detailHits, 1)

  const d3: any = await worker.request('task.details', { id: 'task/1', refresh: true })
  assert.equal(d3.description, 'Descrição versão 2')
  assert.equal(detailHits, 2)
  assert.equal(Object.keys(host.data().storage).length, 0)

  await worker.request('planner.get', { refresh: true })
  const d4: any = await worker.request('task.details', { id: 'task/1' })
  assert.equal(d4.description, 'Descrição versão 3')
  assert.equal(detailHits, 3)

  await worker.request('auth.disconnect')
  connected = true
  const d5: any = await worker.request('task.details', { id: 'task/1' })
  assert.equal(d5.description, 'Descrição versão 4')
  assert.equal(detailHits, 4)

  assert.ok(calls.every((c) => c.startsWith('GET ')))
  await worker.deactivate()
})

test('worker pula planos ocultos, tolera falha de tasks de um plano e recarrega ao reexibir plano', async () => {
  const calls: string[] = []
  let failP1Tasks = true
  const baseFetch = fakeGraphFetch(calls)
  const fetchImpl: typeof fetch = (async (url: any, init: any) => {
    const u = String(url)
    if (failP1Tasks && u.includes('/plans/p1/tasks')) {
      calls.push(`${init?.method ?? 'GET'} /planner/plans/p1/tasks`)
      return new Response(JSON.stringify({ error: { message: 'erro temporário' } }), {
        status: 500,
        headers: { 'content-type': 'application/json' }
      })
    }
    return baseFetch(url, init)
  }) as any

  const auth = stubAuth()
  const graph = createGraph({ auth, fetchImpl })
  const host = mockHost({ settings: { tenantId: 't' }, storage: { hiddenPlans: ['p2'] } })
  const worker = await mountWorker({ default: (orca: any) => main.default(orca, { auth, graph, now: () => 50 }), deactivate: main.deactivate } as any, { host })

  const s1: any = await worker.request('planner.get', { refresh: true })
  assert.equal(s1.status, 'ready')
  assert.equal(s1.tasks.length, 3)
  assert.ok(calls.includes('GET /planner/plans/p1/tasks'))
  assert.equal(calls.includes('GET /planner/plans/p2/tasks'), false)

  failP1Tasks = false
  const postsBefore = worker.posts.length
  const toggled: any = await worker.request('plans.set', { id: 'p2', shown: true })
  assert.equal(toggled.plans.find((p: any) => p.id === 'p2').shown, true)
  assert.deepEqual(host.data().storage.hiddenPlans, [])

  for (let i = 0; i < 50 && worker.posts.length < postsBefore + 2; i++) {
    await new Promise((r) => setTimeout(r, 0))
  }
  const reloaded: any = await worker.request('planner.get', {})
  assert.equal(reloaded.tasks.length, 5)
  assert.ok(calls.includes('GET /planner/plans/p2/tasks'))
  assert.ok(reloaded.tasks.some((t: any) => t.id === 't5' && t.assignedToMe === false && t.assigneeCount === 0))
  assert.ok(calls.every((c) => c.startsWith('GET ')))
  await worker.deactivate()
})

test('graph.patch valida ETag/origem, envia If-Match, renova em 401 e mapeia 204/409/412', async () => {
  let tokenCount = 0
  let step = 0
  const seen: { url: string; method: string; ifMatch?: string; body?: string }[] = []
  const graph = createGraph({
    auth: {
      getAccessToken: async () => {
        tokenCount++
        return `tok-${tokenCount}`
      }
    },
    fetchImpl: (async (url: any, init: any) => {
      const headers = (init?.headers ?? {}) as Record<string, string>
      seen.push({ url: String(url), method: String(init?.method), ifMatch: headers['if-match'], body: init?.body })
      step++
      if (step === 1) return new Response(null, { status: 204 })
      if (step === 2) return new Response('{}', { status: 401 })
      if (step === 3) return new Response(JSON.stringify({ id: 't1', percentComplete: 100 }), { status: 200 })
      if (step === 4) return new Response('{}', { status: 409 })
      if (step === 5) return new Response('{}', { status: 412 })
      return new Response('{}', { status: 403 })
    }) as any
  })

  await assert.rejects(() => graph.patch('/planner/tasks/t1', '', { percentComplete: 100 }), (e: any) => e instanceof PlannerError && e.code === 'conflict')
  await assert.rejects(() => graph.patch('https://evil.example.com/v1.0/planner/tasks/t1', 'W/"1"', { percentComplete: 100 }), /unexpected Graph origin/i)
  assert.equal(tokenCount, 0)

  assert.equal(await graph.patch('/planner/tasks/t1', 'W/"1"', { percentComplete: 50 }), null)
  assert.equal(seen[0].ifMatch, 'W/"1"')

  const retried = await graph.patch('/planner/tasks/t1', 'W/"2"', { percentComplete: 100 })
  assert.equal(retried.percentComplete, 100)
  assert.equal(seen.length, 3)

  await assert.rejects(() => graph.patch('/planner/tasks/t1', 'W/"2"', { title: 'X' }), (e: any) => e instanceof PlannerError && e.code === 'conflict')
  await assert.rejects(() => graph.patch('/planner/tasks/t1', 'W/"2"', { title: 'Y' }), (e: any) => e instanceof PlannerError && e.code === 'conflict')
  await assert.rejects(() => graph.patch('/planner/tasks/t1', 'W/"2"', { title: 'Z' }), /403.*Tasks\.ReadWrite/)
})

test('buildTaskPatchBody e buildDetailsPatchBody validam campos e constroem payload do Graph', () => {
  assert.deepEqual(
    buildTaskPatchBody({ title: '  Novo título  ', percentComplete: 50, priority: 3, bucketId: 'b2', dueDateTime: null }),
    { title: 'Novo título', percentComplete: 50, priority: 3, bucketId: 'b2', dueDateTime: null }
  )
  assert.throws(() => buildTaskPatchBody({}), /Nenhuma alteração/)
  assert.throws(() => buildTaskPatchBody({ title: '   ' }), /branco/)
  assert.throws(() => buildTaskPatchBody({ percentComplete: 25 as any }), /Status inválido/)
  assert.throws(() => buildTaskPatchBody({ priority: 15 }), /Prioridade inválida/)
  assert.throws(() => buildTaskPatchBody({ bucketId: ' ' }), /Bucket inválido/)
  assert.throws(() => buildTaskPatchBody({ dueDateTime: 'nao-e-data' }), /Data de vencimento inválida/)

  const detailsBody = buildDetailsPatchBody(
    {
      description: 'Notas atualizadas',
      checklistItems: [
        { id: 'c1', isChecked: true },
        { id: 'c2', delete: true }
      ],
      addChecklistItem: { title: '  Revisar PR  ', isChecked: false }
    },
    [
      { id: 'c1', title: 'A', isChecked: false, orderHint: '8585' },
      { id: 'c2', title: 'B', isChecked: true, orderHint: '8586' }
    ],
    () => 'uuid-fixo'
  )
  assert.deepEqual(detailsBody, {
    description: 'Notas atualizadas',
    checklist: {
      c1: { '@odata.type': '#microsoft.graph.plannerChecklistItem', isChecked: true },
      c2: null,
      'uuid-fixo': { '@odata.type': '#microsoft.graph.plannerChecklistItem', title: 'Revisar PR', isChecked: false, orderHint: '8586 !' }
    }
  })
  assert.throws(() => buildDetailsPatchBody({}), /Nenhuma alteração/)
  assert.throws(() => buildDetailsPatchBody({ addChecklistItem: { title: '  ' } }), /novo item/)
})

test('worker task.update envia PATCH com If-Match, recarrega em 409/412 e recupera ETag ausente', async () => {
  const calls: string[] = []
  let serverTask: any = {
    id: 't1',
    title: 'Renovar certificado',
    planId: 'p1',
    bucketId: 'b1',
    percentComplete: 50,
    priority: 3,
    dueDateTime: '2026-12-03T00:00:00Z',
    '@odata.etag': 'W/"v1"',
    assignments: { me: {} }
  }
  let forceConflictStatus: 409 | 412 | null = null

  const fetchImpl: typeof fetch = (async (url: any, init: any) => {
    const u = String(url)
    const method = String(init?.method ?? 'GET').toUpperCase()
    const pathOnly = u.replace('https://graph.microsoft.com/v1.0', '')
    calls.push(`${method} ${pathOnly}`)
    const json = (value: any, status = 200) => new Response(JSON.stringify(value), { status, headers: { 'content-type': 'application/json' } })

    if (method === 'GET') {
      if (pathOnly === '/me/planner/plans') return json({ value: [PLANS[0]] })
      if (pathOnly === '/me/planner/tasks') return json({ value: [serverTask] })
      if (pathOnly === '/planner/plans/p1/tasks') return json({ value: [serverTask] })
      if (pathOnly === '/planner/plans/p1/buckets') return json({ value: BUCKETS.p1 })
      if (pathOnly === '/planner/tasks/t1') return json(serverTask)
      return new Response('{}', { status: 404 })
    }

    assert.equal(method, 'PATCH')
    assert.equal(pathOnly, '/planner/tasks/t1')
    const headers = (init?.headers ?? {}) as Record<string, string>
    assert.ok(headers['if-match'])

    if (forceConflictStatus) {
      const status = forceConflictStatus
      forceConflictStatus = null
      serverTask = { ...serverTask, title: 'Alterado no Planner web', bucketId: 'b2', '@odata.etag': `W/"${status}"` }
      return new Response('{}', { status })
    }

    assert.equal(headers['if-match'], serverTask['@odata.etag'])
    const body = JSON.parse(String(init.body))
    serverTask = { ...serverTask, ...body, '@odata.etag': 'W/"v2"' }
    return new Response(null, { status: 204 })
  }) as any

  const auth = stubAuth()
  const graph = createGraph({ auth, fetchImpl })
  const host = mockHost({ settings: { tenantId: 't' } })
  const worker = await mountWorker({ default: (orca: any) => main.default(orca, { auth, graph, now: () => 100 }), deactivate: main.deactivate } as any, { host })

  await worker.request('planner.get', { refresh: true })
  const ok: any = await worker.request('task.update', {
    id: 't1',
    patch: { title: '  Certificado renovado  ', bucketId: 'b2', percentComplete: 100, priority: 1, dueDateTime: null }
  })
  assert.equal(ok.conflict, undefined)
  assert.equal(ok.task.title, 'Certificado renovado')
  assert.equal(ok.task.bucketId, 'b2')
  assert.equal(ok.task.bucketName, 'A fazer')
  assert.equal(ok.task.percentComplete, 100)
  assert.equal(ok.task.etag, 'W/"v2"')
  assert.equal(ok.task.assignedToMe, true)
  assert.equal((host.data().storage.snapshot as any).tasks[0].title, 'Certificado renovado')

  // Simula alteração concorrente no Planner web -> 409 e 412 recarregam o estado do servidor sem sobrescrever.
  forceConflictStatus = 409
  const c409: any = await worker.request('task.update', { id: 't1', patch: { title: 'Tentativa obsoleta' } })
  assert.equal(c409.conflict, true)
  assert.equal(c409.task.title, 'Alterado no Planner web')
  assert.equal(c409.task.etag, 'W/"409"')

  forceConflictStatus = 412
  const c412: any = await worker.request('task.update', { id: 't1', patch: { title: 'Outra tentativa' } })
  assert.equal(c412.conflict, true)
  assert.equal(c412.task.etag, 'W/"412"')

  // Sem ETag em snapshot antigo em cache, re-lê o card antes de mutar.
  const cachedSnap = host.data().storage.snapshot as any
  delete cachedSnap.tasks[0].etag
  await worker.deactivate()

  const hostLegacy = mockHost({ settings: { tenantId: 't' }, storage: { snapshot: cachedSnap } })
  const callsBeforePatch = calls.length
  const worker2 = await mountWorker({ default: (orca: any) => main.default(orca, { auth, graph, now: () => 200 }), deactivate: main.deactivate } as any, { host: hostLegacy })
  const hydrated: any = await worker2.request('task.update', { id: 't1', patch: { priority: 9 } })
  assert.equal(hydrated.conflict, true)
  assert.equal(hydrated.task.etag, 'W/"412"')
  assert.equal(calls.slice(callsBeforePatch).filter((c) => c.startsWith('PATCH ')).length, 0)
  await worker2.deactivate()
})

test('worker task.details.update atualiza descrição e checklist com ETag, sincroniza snapshot e trata 409', async () => {
  let serverDetails: any = {
    '@odata.etag': 'W/"d1"',
    description: 'Notas v1',
    checklist: {
      c1: { title: 'Item 1', isChecked: false, orderHint: '8585' },
      c2: { title: 'Item 2', isChecked: true, orderHint: '8586' }
    }
  }
  let next409 = false

  const fetchImpl: typeof fetch = (async (url: any, init: any) => {
    const u = String(url)
    const method = String(init?.method ?? 'GET').toUpperCase()
    const pathOnly = u.replace('https://graph.microsoft.com/v1.0', '')
    const json = (value: any, status = 200) => new Response(JSON.stringify(value), { status, headers: { 'content-type': 'application/json' } })
    if (method === 'GET') {
      if (pathOnly === '/me/planner/plans') return json({ value: [PLANS[0]] })
      if (pathOnly === '/me/planner/tasks') return json({ value: [{ ...TASKS[0], '@odata.etag': 'W/"t1"' }] })
      if (pathOnly === '/planner/plans/p1/tasks') return json({ value: [{ ...TASKS[0], '@odata.etag': 'W/"t1"' }] })
      if (pathOnly === '/planner/plans/p1/buckets') return json({ value: BUCKETS.p1 })
      if (pathOnly === '/planner/tasks/t1/details') return json(serverDetails)
      return new Response('{}', { status: 404 })
    }
    assert.equal(method, 'PATCH')
    assert.equal(pathOnly, '/planner/tasks/t1/details')
    const headers = (init?.headers ?? {}) as Record<string, string>
    assert.equal(headers['if-match'], serverDetails['@odata.etag'])
    if (next409) {
      next409 = false
      serverDetails = { ...serverDetails, description: 'Mudou no Planner', '@odata.etag': 'W/"d3"' }
      return new Response('{}', { status: 409 })
    }
    const patch = JSON.parse(String(init.body))
    const nextChecklist = { ...serverDetails.checklist }
    for (const [k, v] of Object.entries<any>(patch.checklist ?? {})) {
      if (v === null) delete nextChecklist[k]
      else nextChecklist[k] = { ...(nextChecklist[k] ?? {}), ...v }
    }
    serverDetails = {
      '@odata.etag': 'W/"d2"',
      description: patch.description ?? serverDetails.description,
      checklist: nextChecklist
    }
    return new Response(null, { status: 204 })
  }) as any

  const auth = stubAuth()
  const graph = createGraph({ auth, fetchImpl })
  const host = mockHost({ settings: { tenantId: 't' } })
  const worker = await mountWorker({ default: (orca: any) => main.default(orca, { auth, graph, now: () => 300 }), deactivate: main.deactivate } as any, { host })

  await worker.request('planner.get', { refresh: true })
  const d0: any = await worker.request('task.details', { id: 't1' })
  assert.equal(d0.etag, 'W/"d1"')

  const res: any = await worker.request('task.details.update', {
    id: 't1',
    patch: {
      description: 'Notas v2',
      checklistItems: [
        { id: 'c1', isChecked: true },
        { id: 'c2', delete: true }
      ],
      addChecklistItem: { title: 'Item 3', isChecked: false }
    }
  })
  assert.equal(res.conflict, undefined)
  assert.equal(res.details.etag, 'W/"d2"')
  assert.equal(res.details.description, 'Notas v2')
  assert.deepEqual(
    res.details.checklist.map((c: any) => [c.title, c.isChecked]),
    [
      ['Item 1', true],
      ['Item 3', false]
    ]
  )
  const snapTask = (host.data().storage.snapshot as any).tasks[0]
  assert.equal(snapTask.checklistItemCount, 2)
  assert.equal(snapTask.activeChecklistItemCount, 1)

  next409 = true
  const conflictRes: any = await worker.request('task.details.update', { id: 't1', patch: { description: 'Sobrescreveria' } })
  assert.equal(conflictRes.conflict, true)
  assert.equal(conflictRes.details.description, 'Mudou no Planner')
  assert.equal(conflictRes.details.etag, 'W/"d3"')
  await worker.deactivate()
})

test('worker busca buckets de plano visível sem cards e preserva buckets em cache quando /buckets sofre 429', async () => {
  const calls: string[] = []
  let failP1Buckets = false
  const plans = [...PLANS, { id: 'pEmpty', title: 'Plano Vazio', container: { type: 'group' } }]
  const fetchImpl: typeof fetch = (async (url: any, init: any) => {
    const pathOnly = String(url).replace('https://graph.microsoft.com/v1.0', '')
    calls.push(`${init?.method ?? 'GET'} ${pathOnly}`)
    const json = (value: any, status = 200) => new Response(JSON.stringify(value), { status, headers: { 'content-type': 'application/json' } })
    if (pathOnly === '/me/planner/plans') return json({ value: plans })
    if (pathOnly === '/me/planner/tasks') return json({ value: TASKS })
    if (pathOnly === '/planner/plans/p1/buckets') {
      if (failP1Buckets) return new Response('{}', { status: 429, headers: { 'retry-after': '10' } })
      return json({ value: BUCKETS.p1 })
    }
    if (pathOnly === '/planner/plans/pEmpty/buckets') {
      return json({ value: [{ id: 'b-empty-plan', name: 'Teste2', orderHint: '8585' }] })
    }
    const mt = pathOnly.match(/^\/planner\/plans\/([^/]+)\/tasks$/)
    if (mt) return json({ value: PLAN_TASKS[mt[1] as keyof typeof PLAN_TASKS] ?? [] })
    const mb = pathOnly.match(/^\/planner\/plans\/([^/]+)\/buckets$/)
    if (mb) return json({ value: (BUCKETS as any)[mb[1]] ?? [] })
    return new Response('{}', { status: 404 })
  }) as any

  const auth = stubAuth()
  const graph = createGraph({ auth, fetchImpl })
  const host = mockHost({ settings: { tenantId: 't' } })
  const worker = await mountWorker({ default: (orca: any) => main.default(orca, { auth, graph, now: () => 400 }), deactivate: main.deactivate } as any, { host })

  const s1: any = await worker.request('planner.get', { refresh: true })
  assert.ok(calls.includes('GET /planner/plans/pEmpty/buckets'))
  assert.ok(s1.buckets.some((b: any) => b.planId === 'pEmpty' && b.name === 'Teste2'))

  failP1Buckets = true
  const s2: any = await worker.request('planner.get', { refresh: true })
  assert.equal(s2.status, 'ready')
  assert.ok(s2.buckets.some((b: any) => b.id === 'b1' && b.planId === 'p1' && b.name === 'Fazendo'))
  assert.equal(s2.tasks.find((t: any) => t.id === 't1')?.bucketName, 'Fazendo')
  await worker.deactivate()
})

test('worker plan.buckets traz buckets vazios novos, renomeia cards e preserva outros planos', async () => {
  let p1Buckets: { id: string; name: string; orderHint?: string }[] = [...BUCKETS.p1]
  const baseFetch = fakeGraphFetch([])
  const fetchImpl: typeof fetch = (async (url: any, init: any) => {
    const pathOnly = String(url).replace('https://graph.microsoft.com/v1.0', '')
    if (pathOnly === '/planner/plans/p1/buckets') {
      return new Response(JSON.stringify({ value: p1Buckets }), {
        status: 200,
        headers: { 'content-type': 'application/json' }
      })
    }
    return baseFetch(url, init)
  }) as any

  const auth = stubAuth()
  const graph = createGraph({ auth, fetchImpl })
  const host = mockHost({ settings: { tenantId: 't' } })
  const worker = await mountWorker({ default: (orca: any) => main.default(orca, { auth, graph, now: () => 500 }), deactivate: main.deactivate } as any, { host })

  await worker.request('planner.get', { refresh: true })
  await assert.rejects(() => worker.request('plan.buckets', { planId: '   ' }), /inválido/i)

  p1Buckets = [
    { id: 'b1', name: 'Em execução', orderHint: '8585' },
    { id: 'b2', name: 'A fazer', orderHint: '8586' },
    { id: 'b-new', name: 'Teste2', orderHint: '8587' }
  ]
  const postsBefore = worker.posts.length
  const returned: any[] = await worker.request('plan.buckets', { planId: 'p1' })
  // Ordem decrescente de orderHint (paridade com o Microsoft Planner Web).
  assert.deepEqual(
    returned.map((b) => [b.id, b.planId, b.name]),
    [
      ['b-new', 'p1', 'Teste2'],
      ['b2', 'p1', 'A fazer'],
      ['b1', 'p1', 'Em execução']
    ]
  )

  const cachedSnap = host.data().storage.snapshot as any
  assert.ok(cachedSnap.buckets.some((b: any) => b.id === 'b-new' && b.name === 'Teste2'))
  assert.ok(cachedSnap.buckets.some((b: any) => b.id === 'b3' && b.planId === 'p2'))
  assert.equal(cachedSnap.tasks.find((t: any) => t.id === 't1')?.bucketName, 'Em execução')
  assert.equal(worker.posts.length, postsBefore + 1)
  await worker.deactivate()
})

test('worker task.update respeita input.etag após polling em segundo plano e retorna conflict 409 sem sobrescrever', async () => {
  const patchIfMatchHeaders: string[] = []
  let serverTask: any = {
    id: 't1',
    title: 'Título visto no painel',
    planId: 'p1',
    bucketId: 'b1',
    percentComplete: 0,
    priority: 5,
    dueDateTime: null,
    '@odata.etag': 'W/"v1"',
    assignments: { me: {} }
  }

  const fetchImpl: typeof fetch = (async (url: any, init: any) => {
    const method = String(init?.method ?? 'GET').toUpperCase()
    const pathOnly = String(url).replace('https://graph.microsoft.com/v1.0', '')
    const json = (value: any, status = 200) => new Response(JSON.stringify(value), { status, headers: { 'content-type': 'application/json' } })
    if (method === 'GET') {
      if (pathOnly === '/me/planner/plans') return json({ value: [PLANS[0]] })
      if (pathOnly === '/me/planner/tasks') return json({ value: [serverTask] })
      if (pathOnly === '/planner/plans/p1/tasks') return json({ value: [serverTask] })
      if (pathOnly === '/planner/plans/p1/buckets') return json({ value: BUCKETS.p1 })
      if (pathOnly === '/planner/tasks/t1') return json(serverTask)
      return new Response('{}', { status: 404 })
    }
    assert.equal(method, 'PATCH')
    const headers = (init?.headers ?? {}) as Record<string, string>
    const ifMatch = headers['if-match'] ?? ''
    patchIfMatchHeaders.push(ifMatch)
    if (ifMatch !== serverTask['@odata.etag']) {
      return new Response('{}', { status: 409 })
    }
    const body = JSON.parse(String(init.body))
    serverTask = { ...serverTask, ...body, '@odata.etag': 'W/"v3"' }
    return new Response(null, { status: 204 })
  }) as any

  const auth = stubAuth()
  const graph = createGraph({ auth, fetchImpl })
  const host = mockHost({ settings: { tenantId: 't' } })
  const worker = await mountWorker({ default: (orca: any) => main.default(orca, { auth, graph, now: () => 600 }), deactivate: main.deactivate } as any, { host })

  const s1: any = await worker.request('planner.get', { refresh: true })
  const panelSeenEtag = s1.tasks[0].etag
  assert.equal(panelSeenEtag, 'W/"v1"')

  // Edição externa no Planner seguida de polling que já atualizou o snapshot do worker para W/"v2".
  serverTask = { ...serverTask, title: 'Título externo v2', '@odata.etag': 'W/"v2"' }
  const s2: any = await worker.request('planner.get', { refresh: true })
  assert.equal(s2.tasks[0].etag, 'W/"v2"')

  const res: any = await worker.request('task.update', {
    id: 't1',
    etag: panelSeenEtag,
    patch: { title: 'Sobrescreveria v2 se usasse currentTask.etag' }
  })
  assert.deepEqual(patchIfMatchHeaders, ['W/"v1"'])
  assert.equal(res.conflict, true)
  assert.equal(res.task.title, 'Título externo v2')
  assert.equal(res.task.etag, 'W/"v2"')
  await worker.deactivate()
})

test('graph.getPhoto valida origem, content-type (jpeg/png), limite de 64 KB e degrada em 404/403', async () => {
  const pngBytes = Uint8Array.from([137, 80, 78, 71, 13, 10, 26, 10])
  let step = 0
  const graph = createGraph({
    auth: { getAccessToken: async () => 'tok' },
    fetchImpl: (async () => {
      step++
      if (step === 1) return new Response(pngBytes, { status: 200, headers: { 'content-type': 'image/png' } })
      if (step === 2) return new Response(pngBytes, { status: 200, headers: { 'content-type': 'image/jpeg; charset=binary' } })
      if (step === 3) return new Response('<svg/>', { status: 200, headers: { 'content-type': 'image/svg+xml' } })
      if (step === 4) return new Response(new Uint8Array(65 * 1024), { status: 200, headers: { 'content-type': 'image/png' } })
      if (step === 5) return new Response('', { status: 404 })
      return new Response('', { status: 403 })
    }) as any
  })

  await assert.rejects(() => graph.getPhoto('https://evil.example.com/me/photos/48x48/$value'), /unexpected Graph origin/i)
  const p1 = await graph.getPhoto('/me/photos/48x48/$value')
  assert.ok(p1?.startsWith('data:image/png;base64,'))
  const p2 = await graph.getPhoto('/users/u1/photos/48x48/$value')
  assert.ok(p2?.startsWith('data:image/jpeg;base64,'))
  assert.equal(await graph.getPhoto('/users/u2/photos/48x48/$value'), null) // SVG recusado
  assert.equal(await graph.getPhoto('/users/u3/photos/48x48/$value'), null) // > 64 KB recusado
  assert.equal(await graph.getPhoto('/users/u4/photos/48x48/$value'), null) // 404
  assert.equal(await graph.getPhoto('/users/u5/photos/48x48/$value'), null) // 403
})

test('worker resolve nomes e fotos 48x48 em memória, deduplica chamadas e nunca persiste nomes/fotos em storage:own', async () => {
  const pngBytes = Uint8Array.from([137, 80, 78, 71, 13, 10, 26, 10])
  const hits: Record<string, number> = {}
  const calls: string[] = []
  const fetchImpl: typeof fetch = (async (url: any, init: any) => {
    const path = String(url).replace('https://graph.microsoft.com/v1.0', '')
    const method = String(init?.method ?? 'GET').toUpperCase()
    calls.push(`${method} ${path}`)
    assert.equal(method, 'GET')
    const json = (v: any) => new Response(JSON.stringify(v), { status: 200, headers: { 'content-type': 'application/json' } })
    if (path === '/me/planner/plans') return json({ value: [{ id: 'p1', title: 'Time', container: { type: 'group' } }] })
    if (path === '/me/planner/tasks') {
      return json({
        value: [{ id: 't1', title: 'Minha tarefa', planId: 'p1', bucketId: 'b1', percentComplete: 0, priority: 5, assignments: { 'u-me': {} } }]
      })
    }
    if (path === '/planner/plans/p1/tasks') {
      return json({
        value: [
          { id: 't1', title: 'Minha tarefa', planId: 'p1', bucketId: 'b1', percentComplete: 0, priority: 5, assignments: { 'u-me': {}, 'u-ana': {} } },
          { id: 't2', title: 'Outra da Ana', planId: 'p1', bucketId: 'b1', percentComplete: 50, priority: 3, assignments: { 'u-ana': {} } }
        ]
      })
    }
    if (path === '/planner/plans/p1/buckets') return json({ value: [{ id: 'b1', planId: 'p1', name: 'Fazendo', orderHint: '8585', '@odata.etag': 'W/"b1"' }] })
    if (path === '/planner/plans/p1/details') return json({ categoryDescriptions: { category1: 'Backend' } })
    if (path.startsWith('/me?')) {
      hits.me = (hits.me ?? 0) + 1
      return json({ id: 'u-me', displayName: 'Pessoa Logada' })
    }
    if (path === '/me/photos/48x48/$value') {
      hits.mePhoto = (hits.mePhoto ?? 0) + 1
      return new Response(pngBytes, { status: 200, headers: { 'content-type': 'image/png' } })
    }
    if (path.startsWith('/users/u-ana?')) {
      hits.ana = (hits.ana ?? 0) + 1
      return json({ id: 'u-ana', displayName: 'Ana Silva' })
    }
    if (path === '/users/u-ana/photos/48x48/$value') {
      hits.anaPhoto = (hits.anaPhoto ?? 0) + 1
      return new Response(pngBytes, { status: 200, headers: { 'content-type': 'image/png' } })
    }
    return new Response('{}', { status: 404 })
  }) as any

  const auth = stubAuth()
  const graph = createGraph({ auth, fetchImpl })
  const host = mockHost({ settings: { tenantId: 't' } })
  const worker = await mountWorker({ default: (orca: any) => main.default(orca, { auth, graph, now: () => 100 }), deactivate: main.deactivate } as any, { host })

  const s1: any = await worker.request('planner.get', { refresh: true })
  assert.equal(s1.meDisplayName, 'Pessoa Logada')
  assert.ok(s1.mePhotoDataUrl?.startsWith('data:image/png;base64,'))
  assert.equal(s1.buckets[0].etag, 'W/"b1"')
  assert.equal(s1.plans[0].categories.category1, 'Backend')
  assert.ok(s1.tasks.find((t: any) => t.id === 't1')?.assignees?.[1]?.photoDataUrl?.startsWith('data:image/png;base64,'))

  // Privacidade: nem nomes nem fotos podem ir para storage:own.
  const storedSnap: any = host.data().storage.snapshot
  assert.equal(storedSnap.meDisplayName, undefined)
  assert.equal(storedSnap.mePhotoDataUrl, undefined)
  assert.equal(storedSnap.tasks[0].assignees, undefined)
  assert.equal(JSON.stringify(storedSnap).includes('data:image/'), false)

  // Cache em memória evita chamadas duplicadas no segundo refresh.
  await worker.request('planner.get', { refresh: true })
  assert.equal(hits.me, 1)
  assert.equal(hits.mePhoto, 1)
  assert.equal(hits.ana, 1)
  assert.equal(hits.anaPhoto, 1)
  await worker.deactivate()
})

test('worker degrada graciosamente em 403 no /me e /users sem quebrar carga de tarefas', async () => {
  let user403Calls = 0
  const fetchImpl: typeof fetch = (async (url: any) => {
    const path = String(url).replace('https://graph.microsoft.com/v1.0', '')
    const json = (v: any) => new Response(JSON.stringify(v), { status: 200, headers: { 'content-type': 'application/json' } })
    if (path === '/me/planner/plans') return json({ value: [{ id: 'p1', title: 'Time', container: { type: 'group' } }] })
    if (path === '/me/planner/tasks') {
      return json({ value: [{ id: 't1', title: 'Minha', planId: 'p1', bucketId: 'b1', percentComplete: 0, priority: 5, assignments: { 'me-guid-1234': {} } }] })
    }
    if (path === '/planner/plans/p1/tasks') {
      return json({
        value: [
          { id: 't1', title: 'Minha', planId: 'p1', bucketId: 'b1', percentComplete: 0, priority: 5, assignments: { 'me-guid-1234': {} } },
          { id: 't2', title: 'Colega', planId: 'p1', bucketId: 'b1', percentComplete: 0, priority: 5, assignments: { 'abcdef12-3456-7890': {} } }
        ]
      })
    }
    if (path === '/planner/plans/p1/buckets') return json({ value: [{ id: 'b1', planId: 'p1', name: 'A fazer', orderHint: '8585' }] })
    if (path.startsWith('/me?') || path.startsWith('/users/')) {
      user403Calls++
      return new Response('{}', { status: 403, headers: { 'content-type': 'application/json' } })
    }
    return new Response('{}', { status: 404 })
  }) as any

  const auth = stubAuth()
  const graph = createGraph({ auth, fetchImpl })
  const host = mockHost({ settings: { tenantId: 't' } })
  const worker = await mountWorker({ default: (orca: any) => main.default(orca, { auth, graph, now: () => 200 }), deactivate: main.deactivate } as any, { host })

  const s: any = await worker.request('planner.get', { refresh: true })
  assert.equal(s.status, 'ready')
  assert.equal(user403Calls, 1)
  assert.equal(s.meId, 'me-guid-1234')
  assert.equal(s.tasks.find((t: any) => t.id === 't2')?.assignees?.[0]?.displayName, 'Usuário abcdef12')
  await worker.deactivate()
})

test('worker bucket.update, board.prefs e allowlist HTTP (somente GET e PATCH em tasks/details/bucketTaskBoardFormat/buckets)', async () => {
  const seenCalls: { method: string; path: string; ifMatch?: string }[] = []
  let serverBucket: any = { id: 'b2', planId: 'p1', name: 'A fazer', orderHint: '8584', '@odata.etag': 'W/"bk1"' }
  let force409 = false

  const fetchImpl: typeof fetch = (async (url: any, init: any) => {
    const method = String(init?.method ?? 'GET').toUpperCase()
    const path = String(url).replace('https://graph.microsoft.com/v1.0', '')
    const headers = (init?.headers ?? {}) as Record<string, string>
    seenCalls.push({ method, path, ifMatch: headers['if-match'] })
    // Enforce allowlist HTTP v0.3.0
    if (method !== 'GET') {
      assert.equal(method, 'PATCH', 'somente GET e PATCH são permitidos')
      assert.ok(
        /^\/planner\/(tasks\/[^/]+(\/(details|bucketTaskBoardFormat))?|buckets\/[^/]+)$/.test(path),
        `PATCH fora da allowlist: ${path}`
      )
      assert.ok(headers['if-match'], 'todo PATCH exige If-Match ETag')
    }

    const json = (v: any) => new Response(JSON.stringify(v), { status: 200, headers: { 'content-type': 'application/json' } })
    if (method === 'GET') {
      if (path === '/me/planner/plans') return json({ value: [PLANS[0]] })
      if (path === '/me/planner/tasks') return json({ value: [TASKS[0]] })
      if (path === '/planner/plans/p1/tasks') return json({ value: [TASKS[0]] })
      if (path === '/planner/plans/p1/buckets') {
        return json({
          value: [
            { id: 'b1', planId: 'p1', name: 'Fazendo', orderHint: '8585', '@odata.etag': 'W/"bk0"' },
            serverBucket
          ]
        })
      }
      if (path === '/planner/buckets/b2') return json(serverBucket)
      return new Response('{}', { status: 404 })
    }

    if (force409) {
      force409 = false
      serverBucket = { ...serverBucket, orderHint: '8583', '@odata.etag': 'W/"bk3"' }
      return new Response('{}', { status: 409 })
    }
    const body = JSON.parse(String(init.body))
    serverBucket = { ...serverBucket, ...body, orderHint: '8586', '@odata.etag': 'W/"bk2"' }
    return new Response(null, { status: 204 })
  }) as any

  assert.deepEqual(
    buildTaskPatchBody({
      startDateTime: '2026-12-01T00:00:00Z',
      orderHint: ' 8585!',
      assignments: { 'u-ana': { '@odata.type': '#microsoft.graph.plannerAssignment', orderHint: ' !' }, 'u-me': null }
    }),
    {
      startDateTime: '2026-12-01T00:00:00Z',
      orderHint: ' 8585!',
      assignments: { 'u-ana': { '@odata.type': '#microsoft.graph.plannerAssignment', orderHint: ' !' }, 'u-me': null }
    }
  )
  assert.deepEqual(buildBucketPatchBody({ orderHint: ' 8585!' }), { orderHint: ' 8585!' })
  assert.throws(() => buildBucketPatchBody({}), /Nenhuma alteração/)

  const auth = stubAuth()
  const graph = createGraph({ auth, fetchImpl })
  const host = mockHost({ settings: { tenantId: 't' } })
  const worker = await mountWorker({ default: (orca: any) => main.default(orca, { auth, graph, now: () => 700 }), deactivate: main.deactivate } as any, { host })

  await worker.request('planner.get', { refresh: true })
  // Move b2 (orderHint 8584) para a esquerda de b1 (orderHint 8585) usando "8585 !" -> servidor gera R=8586 > 8585.
  const moved: any = await worker.request('bucket.update', { id: 'b2', etag: 'W/"bk1"', patch: { orderHint: '8585 !' } })
  assert.equal(moved.conflict, undefined)
  assert.equal(moved.bucket.etag, 'W/"bk2"')
  const storedBuckets = (host.data().storage.snapshot as any).buckets
  assert.deepEqual(
    storedBuckets.map((b: any) => b.id),
    ['b2', 'b1']
  )

  force409 = true
  const conflictBucket: any = await worker.request('bucket.update', { id: 'b2', etag: 'W/"bk2"', patch: { orderHint: ' 8585!' } })
  assert.equal(conflictBucket.conflict, true)
  assert.equal(conflictBucket.bucket.etag, 'W/"bk3"')

  // Persistência de preferências do dashboard em storage:own
  assert.deepEqual(await worker.request('board.prefs.get'), {})
  const savedPrefs: any = await worker.request('board.prefs.set', {
    viewMode: 'list',
    groupBy: 'assignee',
    filters: { planId: 'p1', assignee: 'user:u-ana', status: 'all' },
    sortColumn: 'title',
    sortDirection: 'desc',
    assigneeColumnOrder: ['assignee:u-ana', 'assignee:me']
  })
  assert.equal(savedPrefs.viewMode, 'list')
  assert.equal(savedPrefs.groupBy, 'assignee')
  assert.deepEqual(await worker.request('board.prefs.get'), savedPrefs)

  assert.ok(seenCalls.some((c) => c.method === 'PATCH' && c.path === '/planner/buckets/b2' && c.ifMatch === 'W/"bk1"'))
  await worker.deactivate()
})

test('buildSnapshot ordena buckets em ordem DECRESCENTE de orderHint com valores reais do Planner Web', () => {
  const s = buildSnapshot({
    plans: [{ id: 'p1', title: 'Platform Team', container: { type: 'group' } }],
    tasks: [],
    buckets: {
      p1: [
        { id: 'b-right', planId: 'p1', name: 'Direita', orderHint: '85844<' },
        { id: 'b-left', planId: 'p1', name: 'Esquerda', orderHint: '[3' },
        { id: 'b-mid', planId: 'p1', name: 'Meio', orderHint: '8584851907224350617Pe' }
      ]
    },
    hidden: [],
    tenantId: 't',
    now: 100
  })
  assert.deepEqual(
    (s.buckets ?? []).map((b) => [b.id, b.orderHint]),
    [
      ['b-left', '[3'],
      ['b-mid', '8584851907224350617Pe'],
      ['b-right', '85844<']
    ]
  )
})

test('worker panel.focusTask emite planner.focusTask, mantém pendente até consumeFocusTask e limpa em disconnect', async () => {
  let disconnected = false
  const auth = stubAuth({
    getAccessToken: async () => {
      if (disconnected) throw new PlannerError('needs-setup', 'Desconectado.')
      return 'token-falso'
    },
    disconnect: async () => {
      disconnected = true
    }
  })
  const graph = createGraph({ auth, fetchImpl: fakeGraphFetch([]) })
  const host = mockHost({ settings: { tenantId: 't' } })
  const worker = await mountWorker({ default: (orca: any) => main.default(orca, { auth, graph, now: () => 800 }), deactivate: main.deactivate } as any, { host })

  await assert.rejects(() => worker.request('panel.focusTask', { taskId: '   ' }), /inválido/i)
  assert.deepEqual(await worker.request('panel.consumeFocusTask'), { taskId: null })

  const res: any = await worker.request('panel.focusTask', { taskId: 't1' })
  assert.deepEqual(res, { ok: true })
  assert.ok(worker.posts.some((p) => p.event === 'planner.focusTask' && (p.payload as any)?.taskId === 't1'))

  // Consome uma única vez
  assert.deepEqual(await worker.request('panel.consumeFocusTask'), { taskId: 't1' })
  assert.deepEqual(await worker.request('panel.consumeFocusTask'), { taskId: null })

  // Disconnect também limpa task pendente
  await worker.request('panel.focusTask', { taskId: 't2' })
  await worker.request('auth.disconnect')
  assert.deepEqual(await worker.request('panel.consumeFocusTask'), { taskId: null })
  await worker.deactivate()
})

test('worker sincroniza bucketTaskBoardFormat (cache, 429, fallback) e aplica PATCH com If-Match na reordenação/movimentação', async () => {
  const calls: { method: string; path: string; ifMatch?: string; body?: any }[] = []
  let serverTask1: any = {
    id: 't1',
    title: 'Card 1',
    planId: 'p1',
    bucketId: 'b1',
    percentComplete: 0,
    priority: 5,
    orderHint: '8584A',
    '@odata.etag': 'W/"t1-1"',
    assignments: { me: {} }
  }
  const serverTask2: any = {
    id: 't2',
    title: 'Card 2',
    planId: 'p1',
    bucketId: 'b1',
    percentComplete: 0,
    priority: 5,
    orderHint: '8584B',
    '@odata.etag': 'W/"t2-1"',
    assignments: {}
  }
  const serverTaskDone: any = {
    id: 't-done',
    title: 'Concluída',
    planId: 'p1',
    bucketId: 'b1',
    percentComplete: 100,
    priority: 5,
    orderHint: '8584C',
    '@odata.etag': 'W/"td-1"',
    assignments: {}
  }
  const formats: Record<string, { orderHint: string; '@odata.etag': string }> = {
    t1: { orderHint: '8584Z', '@odata.etag': 'W/"bf1-1"' },
    t2: { orderHint: '', '@odata.etag': 'W/"bf2-1"' } // vazio -> fallback para task.orderHint preservando etag
  }
  let force429OnFormats = false
  let force409OnFormatPatch = false
  let formatGetHits = 0

  const fetchImpl: typeof fetch = (async (url: any, init: any) => {
    const method = String(init?.method ?? 'GET').toUpperCase()
    const path = String(url).replace('https://graph.microsoft.com/v1.0', '')
    const headers = (init?.headers ?? {}) as Record<string, string>
    const body = init?.body ? JSON.parse(String(init.body)) : undefined
    calls.push({ method, path, ifMatch: headers['if-match'], body })

    if (method !== 'GET') {
      assert.equal(method, 'PATCH')
      assert.ok(/^\/planner\/(tasks\/[^/]+(\/(details|bucketTaskBoardFormat))?|buckets\/[^/]+)$/.test(path))
      assert.ok(headers['if-match'])
    }

    const json = (v: any, status = 200) => new Response(JSON.stringify(v), { status, headers: { 'content-type': 'application/json' } })
    if (method === 'GET') {
      if (path === '/me/planner/plans') return json({ value: [PLANS[0]] })
      if (path === '/me/planner/tasks') return json({ value: [serverTask1] })
      if (path === '/planner/plans/p1/tasks') return json({ value: [serverTask1, serverTask2, serverTaskDone] })
      if (path === '/planner/plans/p1/buckets') return json({ value: BUCKETS.p1 })
      if (path === '/planner/tasks/t1') return json(serverTask1)
      const fm = path.match(/^\/planner\/tasks\/([^/]+)\/bucketTaskBoardFormat$/)
      if (fm) {
        formatGetHits++
        if (force429OnFormats) return new Response('{}', { status: 429, headers: { 'retry-after': '5' } })
        const f = formats[fm[1]]
        return f ? json(f) : new Response('{}', { status: 404 })
      }
      return new Response('{}', { status: 404 })
    }

    if (path === '/planner/tasks/t1') {
      assert.equal(headers['if-match'], serverTask1['@odata.etag'])
      serverTask1 = { ...serverTask1, ...body, '@odata.etag': 'W/"t1-2"' }
      formats.t1 = { orderHint: '8585A', '@odata.etag': 'W/"bf1-postmove"' }
      return new Response(null, { status: 204 })
    }
    if (path === '/planner/tasks/t1/bucketTaskBoardFormat') {
      if (force409OnFormatPatch) {
        force409OnFormatPatch = false
        formats.t1 = { orderHint: '8584Y', '@odata.etag': 'W/"bf1-409"' }
        return new Response('{}', { status: 409 })
      }
      assert.equal(headers['if-match'], formats.t1['@odata.etag'])
      formats.t1 = { orderHint: body.orderHint === ' 8584B!' ? '85840' : '85850', '@odata.etag': `W/"bf1-next-${calls.length}"` }
      return new Response(null, { status: 204 })
    }
    return new Response('{}', { status: 404 })
  }) as any

  const auth = stubAuth()
  const graph = createGraph({ auth, fetchImpl })
  const host = mockHost({ settings: { tenantId: 't' } })
  const worker = await mountWorker({ default: (orca: any) => main.default(orca, { auth, graph, now: () => 900 }), deactivate: main.deactivate } as any, { host })

  const s1: any = await worker.request('planner.get', { refresh: true })
  // Deve buscar bucketTaskBoardFormat apenas para cards abertos (t1 e t2), pulando concluída (t-done).
  assert.equal(formatGetHits, 2)
  assert.equal(calls.some((c) => c.path.includes('t-done/bucketTaskBoardFormat')), false)
  const task1 = s1.tasks.find((t: any) => t.id === 't1')
  const task2 = s1.tasks.find((t: any) => t.id === 't2')
  assert.equal(task1.bucketOrderHint, '8584Z')
  assert.equal(task1.bucketFormatEtag, 'W/"bf1-1"')
  // t2 retornou orderHint vazio no formato -> fallback para task.orderHint ('8584B') preservando bucketFormatEtag
  assert.equal(task2.bucketOrderHint, '8584B')
  assert.equal(task2.bucketFormatEtag, 'W/"bf2-1"')

  // 429 durante forceRefresh preserva cache anterior de bucketTaskBoardFormat
  force429OnFormats = true
  const s429: any = await worker.request('planner.get', { refresh: true })
  assert.equal(s429.tasks.find((t: any) => t.id === 't1')?.bucketOrderHint, '8584Z')
  force429OnFormats = false

  // Reordenação vertical no mesmo bucket: apenas PATCH /bucketTaskBoardFormat com If-Match
  const callsBeforeReorder = calls.length
  const reordered: any = await worker.request('task.update', {
    id: 't1',
    bucketFormatEtag: 'W/"bf1-1"',
    patch: { bucketOrderHint: ' 8584B!' }
  })
  assert.equal(reordered.conflict, undefined)
  assert.equal(reordered.task.bucketOrderHint, '85840')
  const reorderPatches = calls.slice(callsBeforeReorder).filter((c) => c.method === 'PATCH')
  assert.equal(reorderPatches.length, 1)
  assert.equal(reorderPatches[0].path, '/planner/tasks/t1/bucketTaskBoardFormat')
  assert.equal(reorderPatches[0].ifMatch, 'W/"bf1-1"')
  assert.deepEqual(reorderPatches[0].body, { orderHint: ' 8584B!' })

  // Conflito 409 no PATCH /bucketTaskBoardFormat recarrega formato autoritativo
  force409OnFormatPatch = true
  const c409: any = await worker.request('task.update', {
    id: 't1',
    bucketFormatEtag: reordered.task.bucketFormatEtag,
    patch: { bucketOrderHint: ' 8584A!' }
  })
  assert.equal(c409.conflict, true)
  assert.equal(c409.task.bucketOrderHint, '8584Y')
  assert.equal(c409.task.bucketFormatEtag, 'W/"bf1-409"')

  // Movimentação de bucket + posição: PATCH /tasks/{id}, GET /bucketTaskBoardFormat pós-move, PATCH /bucketTaskBoardFormat
  const callsBeforeMove = calls.length
  const moved: any = await worker.request('task.update', {
    id: 't1',
    etag: 'W/"t1-1"',
    patch: { bucketId: 'b2', bucketOrderHint: ' 8585A!' }
  })
  assert.equal(moved.conflict, undefined)
  assert.equal(moved.task.bucketId, 'b2')
  assert.equal(moved.task.bucketOrderHint, '85850')
  const movePatches = calls.slice(callsBeforeMove).filter((c) => c.method === 'PATCH')
  assert.deepEqual(
    movePatches.map((c) => [c.path, c.ifMatch, c.body]),
    [
      ['/planner/tasks/t1', 'W/"t1-1"', { bucketId: 'b2' }],
      ['/planner/tasks/t1/bucketTaskBoardFormat', 'W/"bf1-postmove"', { orderHint: ' 8585A!' }]
    ]
  )

  await worker.deactivate()
})
