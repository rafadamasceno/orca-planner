// Roda activate(orca) de src/worker.ts sobre um host simulado, com fetch falso (nada vai à rede).
import { assert, mockHost, mountWorker, test } from 'orca/testing'
import { buildSnapshot } from './worker'
import * as main from './worker'
import { createAuth } from './auth'
import { createGraph } from './graph'

const PLANS = [
  { id: 'p1', title: 'Platform Team', container: { type: 'group' } },
  { id: 'p2', title: 'Daily', container: { type: 'roster' } }
]
const TASKS = [
  { id: 't1', title: 'Renovar certificado', planId: 'p1', bucketId: 'b1', percentComplete: 50, priority: 3, dueDateTime: '2026-12-03T00:00:00Z' },
  { id: 't2', title: 'Review load balancer config', planId: 'p1', bucketId: 'b2', percentComplete: 0, priority: 5, dueDateTime: null },
  { id: 't3', title: 'Card órfão', planId: 'p9', bucketId: 'bx', percentComplete: 100, priority: 9 }
]
const BUCKETS = { p1: [{ id: 'b1', name: 'Fazendo' }, { id: 'b2', name: 'A fazer' }] }

test('buildSnapshot junta buckets, conta cards por plano e respeita planos ocultos', () => {
  const s = buildSnapshot({ plans: PLANS, tasks: TASKS, buckets: BUCKETS, hidden: ['p2'], tenantId: 'tid', now: 1000 })
  assert.equal(s.status, 'ready')
  assert.equal(s.tasks.find((t) => t.id === 't1')?.bucketName, 'Fazendo')
  assert.deepEqual(
    s.plans.map((p) => [p.id, p.mine, p.shown, p.container]),
    [
      ['p1', 2, true, 'group'],
      ['p9', 1, true, 'desconhecido'],
      ['p2', 0, false, 'roster']
    ]
  )
})

function fakeGraphFetch(calls: string[]): typeof fetch {
  return (async (url: any, init: any) => {
    const u = String(url)
    calls.push(`${init?.method ?? 'GET'} ${u.replace('https://graph.microsoft.com/v1.0', '')}`)
    assert.ok(!init?.method || init.method === 'GET', 'a fase 1 só faz GET')
    const json = (value: any) => new Response(JSON.stringify(value), { status: 200, headers: { 'content-type': 'application/json' } })
    if (u.endsWith('/me/planner/plans')) return json({ value: PLANS })
    if (u.endsWith('/me/planner/tasks')) return json({ value: TASKS.slice(0, 2), '@odata.nextLink': 'https://graph.microsoft.com/v1.0/me/planner/tasks?page=2' })
    if (u.endsWith('/me/planner/tasks?page=2')) return json({ value: TASKS.slice(2) })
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
  assert.equal(s.tasks.length, 3)
  assert.ok(calls.every((c) => c.startsWith('GET ')))
  assert.ok(calls.includes('GET /planner/plans/p1/buckets'))
  // Ocultar um plano persiste em storage.
  const after: any = await worker.request('plans.set', { id: 'p1', shown: false })
  assert.equal(after.plans.find((p: any) => p.id === 'p1').shown, false)
  assert.deepEqual(host.data().storage.hiddenPlans, ['p1'])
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
  assert.equal(u.searchParams.get('scope'), 'https://graph.microsoft.com/Tasks.Read offline_access')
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
