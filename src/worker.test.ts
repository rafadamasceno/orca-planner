// Roda activate(orca) de src/worker.ts sobre um host simulado, com fetch falso (nada vai à rede).
import { createHash } from 'node:crypto'
import { assert, mockHost, mountWorker, test } from 'orca/testing'
import { buildSnapshot, parseTaskDetails, type WorkerDeps } from './worker'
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

test('buildSnapshot junta buckets, mescla cards dos planos, conta atribuições e respeita planos ocultos', () => {
  const s = buildSnapshot({ plans: PLANS, tasks: TASKS, buckets: BUCKETS, hidden: ['p2'], tenantId: 'tid', now: 1000 })
  assert.equal(s.status, 'ready')
  const t1 = s.tasks.find((t) => t.id === 't1')
  const t2 = s.tasks.find((t) => t.id === 't2')
  assert.equal(t1?.bucketName, 'Fazendo')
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
    calls.push(`${init?.method ?? 'GET'} ${u.replace('https://graph.microsoft.com/v1.0', '')}`)
    assert.ok(!init?.method || init.method === 'GET', 'a fase 1 só faz GET')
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
    info: async () => ({ clientId: 'c', tenantId: 't', connected: true, authorizedAt: 1, scopes: 'Tasks.Read', redirectUri: 'r', protection: 'os-keyring' }),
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

test('auth monta URL do Entra com PKCE, escopo só leitura e sem client secret', async () => {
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
    'https://graph.microsoft.com/Tasks.Read https://graph.microsoft.com/User.ReadBasic.All offline_access'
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
    info: async () => ({ clientId: 'c', tenantId: 't', connected: true, authorizedAt: 1, scopes: 'Tasks.Read', redirectUri: 'r', protection: 'os-keyring' }),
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
        'https://graph.microsoft.com/Tasks.Read https://graph.microsoft.com/User.ReadBasic.All offline_access'
      )
      const verifier = params.get('code_verifier') ?? ''
      const expected = createHash('sha256').update(verifier).digest('base64').replace(/\+/g, '-').replace(/\//g, '_').replace(/=+$/, '')
      assert.equal(expected, capturedChallenge)
      return new Response(
        JSON.stringify({ access_token: 'at-1', refresh_token: 'rt-1', expires_in: 3600, scope: 'https://graph.microsoft.com/Tasks.Read' }),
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
        scopes: 'Tasks.Read',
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
        scopes: 'Tasks.Read',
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
  await assert.rejects(() => g403.list('/me/planner/tasks'), (e: any) => e instanceof PlannerError && e.code === 'error' && /403.*Tasks\.Read/.test(e.message))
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
    }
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
    }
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
    if (u.includes('/planner/tasks/')) {
      assert.ok(!init?.method || init.method === 'GET', 'detalhes na fase 1 só fazem GET')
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

test('buildSnapshot ordena buckets por orderHint, preserva buckets vazios, extrai assigneeIds e categorias', () => {
  const s = buildSnapshot({
    plans: [
      { id: 'p1', title: 'Platform Team', container: { type: 'group' } },
      { id: 'p2', title: 'Plano Vazio', container: { type: 'group' } }
    ],
    tasks: [
      {
        id: 't1',
        title: 'Task 1',
        planId: 'p1',
        bucketId: 'b2',
        percentComplete: 50,
        priority: 1,
        assignments: { 'u-me': { orderHint: ' !' }, 'u-ana': { orderHint: '8585!' } },
        appliedCategories: { category3: true, category1: true, category2: false }
      }
    ],
    buckets: {
      p1: [
        { id: 'b3', planId: 'p1', name: 'Concluído', orderHint: '8586' },
        { id: 'b1', planId: 'p1', name: 'Backlog vazio', orderHint: '8584' },
        { id: 'b2', planId: 'p1', name: 'Fazendo', orderHint: '8585' }
      ],
      p2: [{ id: 'b4', planId: 'p2', name: 'Sem cards ainda', orderHint: '8585' }]
    },
    planDetails: {
      p1: { categoryDescriptions: { category1: 'Infra', category3: 'Urgência', category4: '' } }
    },
    users: { 'u-me': 'Rafa Dev', 'u-ana': 'Ana Silva' },
    me: { id: 'u-me', displayName: 'Rafa Dev' },
    hidden: [],
    tenantId: 'tid',
    now: 5000
  })

  assert.deepEqual(
    (s.buckets ?? []).map((b) => [b.planId, b.id, b.name]),
    [
      ['p1', 'b1', 'Backlog vazio'],
      ['p1', 'b2', 'Fazendo'],
      ['p1', 'b3', 'Concluído'],
      ['p2', 'b4', 'Sem cards ainda']
    ]
  )
  assert.deepEqual(s.plans.find((p) => p.id === 'p1')?.categories, { category1: 'Infra', category3: 'Urgência' })
  const t1 = s.tasks[0]
  assert.equal(t1.bucketId, 'b2')
  assert.equal(t1.bucketName, 'Fazendo')
  assert.deepEqual(t1.assigneeIds, ['u-me', 'u-ana'])
  assert.deepEqual(t1.assignees, [
    { id: 'u-me', displayName: 'Rafa Dev', isMe: true },
    { id: 'u-ana', displayName: 'Ana Silva' }
  ])
  assert.deepEqual(t1.appliedCategories, ['category1', 'category3'])
})

test('worker resolve nomes via User.ReadBasic.All com cache em memória, deduplicação e sem persistir colegas em storage', async () => {
  const calls: string[] = []
  const userHits: Record<string, number> = {}
  const fetchImpl: typeof fetch = (async (url: any, init: any) => {
    const u = String(url)
    const path = u.replace('https://graph.microsoft.com/v1.0', '')
    calls.push(`${init?.method ?? 'GET'} ${path}`)
    assert.ok(!init?.method || init.method === 'GET', 'somente GET')
    const json = (v: any) => new Response(JSON.stringify(v), { status: 200, headers: { 'content-type': 'application/json' } })
    if (path === '/me/planner/plans') return json({ value: [{ id: 'p1', title: 'Time', container: { type: 'group' } }] })
    if (path === '/me/planner/tasks') {
      return json({
        value: [
          { id: 't1', title: 'Minha tarefa', planId: 'p1', bucketId: 'b1', percentComplete: 0, priority: 5, assignments: { 'u-me': {} } }
        ]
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
    if (path === '/planner/plans/p1/buckets') return json({ value: [{ id: 'b1', planId: 'p1', name: 'Fazendo', orderHint: '8585' }] })
    if (path === '/planner/plans/p1/details') return json({ categoryDescriptions: { category1: 'Backend' } })
    if (path.startsWith('/me?')) {
      userHits['me'] = (userHits['me'] ?? 0) + 1
      return json({ id: 'u-me', displayName: 'Pessoa Logada' })
    }
    if (path.startsWith('/users/u-ana?')) {
      userHits['u-ana'] = (userHits['u-ana'] ?? 0) + 1
      return json({ id: 'u-ana', displayName: 'Ana Silva' })
    }
    return new Response('{}', { status: 404 })
  }) as any

  const auth = stubAuth()
  const graph = createGraph({ auth, fetchImpl })
  const host = mockHost({ settings: { tenantId: 't' } })
  const worker = await mountWorker({ default: (orca: any) => main.default(orca, { auth, graph, now: () => 100 }), deactivate: main.deactivate } as any, { host })

  const s1: any = await worker.request('planner.get', { refresh: true })
  assert.equal(s1.status, 'ready')
  assert.equal(s1.meId, 'u-me')
  assert.equal(s1.meDisplayName, 'Pessoa Logada')
  assert.equal(userHits['me'], 1)
  assert.equal(userHits['u-ana'], 1)
  assert.deepEqual(
    s1.tasks.find((t: any) => t.id === 't1')?.assignees,
    [
      { id: 'u-me', displayName: 'Pessoa Logada', isMe: true },
      { id: 'u-ana', displayName: 'Ana Silva' }
    ]
  )

  // Privacidade (ADR-004): nomes de colegas NÃO devem ser gravados em storage:own.
  const storedSnap: any = host.data().storage.snapshot
  assert.equal(storedSnap.meDisplayName, undefined)
  assert.equal(storedSnap.tasks[0].assignees, undefined)
  assert.deepEqual(storedSnap.tasks[0].assigneeIds, ['u-me', 'u-ana'])

  // Segundo refresh usa cache de perfis em memória (não consulta /me nem /users/u-ana novamente).
  const s2: any = await worker.request('planner.get', { refresh: true })
  assert.equal(userHits['me'], 1)
  assert.equal(userHits['u-ana'], 1)
  assert.equal(s2.tasks.find((t: any) => t.id === 't2')?.assignees?.[0]?.displayName, 'Ana Silva')
  assert.ok(calls.every((c) => c.startsWith('GET ')))
  await worker.deactivate()
})

test('worker degrada graciosamente quando /users retorna 403 (sem User.ReadBasic.All) usando fallback por ID', async () => {
  let user403Calls = 0
  const calls: string[] = []
  const fetchImpl: typeof fetch = (async (url: any, init: any) => {
    const u = String(url)
    const path = u.replace('https://graph.microsoft.com/v1.0', '')
    calls.push(`${init?.method ?? 'GET'} ${path}`)
    const json = (v: any) => new Response(JSON.stringify(v), { status: 200, headers: { 'content-type': 'application/json' } })
    if (path === '/me/planner/plans') return json({ value: [{ id: 'p1', title: 'Time', container: { type: 'group' } }] })
    if (path === '/me/planner/tasks') {
      return json({
        value: [{ id: 't1', title: 'Minha', planId: 'p1', bucketId: 'b1', percentComplete: 0, priority: 5, assignments: { 'me-guid-1234': {} } }]
      })
    }
    if (path === '/planner/plans/p1/tasks') {
      return json({
        value: [
          { id: 't1', title: 'Minha', planId: 'p1', bucketId: 'b1', percentComplete: 0, priority: 5, assignments: { 'me-guid-1234': {} } },
          { id: 't2', title: 'Colega A', planId: 'p1', bucketId: 'b1', percentComplete: 0, priority: 5, assignments: { 'abcdef12-3456-7890': {} } },
          { id: 't3', title: 'Colega B', planId: 'p1', bucketId: 'b1', percentComplete: 0, priority: 5, assignments: { '99887766-5544-3322': {} } }
        ]
      })
    }
    if (path === '/planner/plans/p1/buckets') return json({ value: [{ id: 'b1', planId: 'p1', name: 'A fazer', orderHint: '8585' }] })
    if (path.startsWith('/me?') || path.startsWith('/users/')) {
      user403Calls++
      return new Response(JSON.stringify({ error: { code: 'Authorization_RequestDenied' } }), {
        status: 403,
        headers: { 'content-type': 'application/json' }
      })
    }
    return new Response('{}', { status: 404 })
  }) as any

  const auth = stubAuth()
  const graph = createGraph({ auth, fetchImpl })
  const host = mockHost({ settings: { tenantId: 't' } })
  const worker = await mountWorker({ default: (orca: any) => main.default(orca, { auth, graph, now: () => 200 }), deactivate: main.deactivate } as any, { host })

  const s: any = await worker.request('planner.get', { refresh: true })
  assert.equal(s.status, 'ready')
  assert.equal(s.tasks.length, 3)
  // Para imediatamente no primeiro 403 sem bombardear /users/{id}.
  assert.equal(user403Calls, 1)
  // Infere meId pela tarefa atribuída apenas ao usuário logado.
  assert.equal(s.meId, 'me-guid-1234')
  assert.equal(s.tasks.find((t: any) => t.id === 't1')?.assignees?.[0]?.displayName, 'Você')
  assert.equal(s.tasks.find((t: any) => t.id === 't2')?.assignees?.[0]?.displayName, 'Usuário abcdef12')
  assert.ok(calls.every((c) => c.startsWith('GET ')))
  await worker.deactivate()
})

test('worker preserva buckets em cache quando /planner/plans/{id}/buckets retorna 429 após carga válida', async () => {
  let throttleBuckets = false
  const calls: string[] = []
  const baseFetch = fakeGraphFetch(calls)
  const fetchImpl: typeof fetch = (async (url: any, init: any) => {
    const u = String(url)
    if (throttleBuckets && u.includes('/plans/p1/buckets')) {
      calls.push(`${init?.method ?? 'GET'} /planner/plans/p1/buckets`)
      return new Response(JSON.stringify({ error: { message: 'Too Many Requests' } }), {
        status: 429,
        headers: { 'content-type': 'application/json', 'retry-after': '15' }
      })
    }
    return baseFetch(url, init)
  }) as any

  const auth = stubAuth()
  const graph = createGraph({ auth, fetchImpl })
  const host = mockHost({ settings: { tenantId: 't' } })
  let tick = 100
  const worker = await mountWorker({ default: (orca: any) => main.default(orca, { auth, graph, now: () => (tick += 100) }), deactivate: main.deactivate } as any, { host })

  const s1: any = await worker.request('planner.get', { refresh: true })
  assert.equal(s1.status, 'ready')
  assert.deepEqual(
    s1.buckets.filter((b: any) => b.planId === 'p1').map((b: any) => b.id),
    ['b2', 'b1']
  )
  assert.equal(s1.tasks.find((t: any) => t.id === 't1')?.bucketName, 'Fazendo')

  throttleBuckets = true
  const s2: any = await worker.request('planner.get', { refresh: true })
  assert.equal(s2.status, 'ready')
  assert.equal(s2.fetchedAt, 300)
  assert.deepEqual(
    s2.buckets.filter((b: any) => b.planId === 'p1').map((b: any) => b.id),
    ['b2', 'b1']
  )
  assert.equal(s2.tasks.find((t: any) => t.id === 't1')?.bucketName, 'Fazendo')
  assert.ok(calls.every((c) => c.startsWith('GET ')))
  await worker.deactivate()
})
