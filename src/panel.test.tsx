// `orca plugin test .` roda isto em Node com o mesmo runtime que o Orca usa.
import { assert, mockHost, mount, test } from 'orca/testing'
import * as panel from './panel'
import { dueLabel, planUrl, sortTasks, statusLabel } from './panel'
import type { Snapshot } from './protocol'

const READY: Snapshot = {
  status: 'ready',
  fetchedAt: 1_700_000_000_000,
  tenantId: 'tid',
  plans: [
    { id: 'p1', title: 'Platform Team', container: 'group', mine: 2, shown: true },
    { id: 'p2', title: 'Daily', container: 'roster', mine: 0, shown: true }
  ],
  tasks: [
    { id: 't1', title: 'Renovar certificado', planId: 'p1', bucketName: 'Fazendo', percentComplete: 50, priority: 3, dueDateTime: '2026-12-03T00:00:00Z', createdDateTime: null },
    { id: 't2', title: 'Card concluído', planId: 'p1', bucketName: 'Feito', percentComplete: 100, priority: 5, dueDateTime: null, createdDateTime: null }
  ]
}

const INFO = { clientId: null, tenantId: null, connected: false, authorizedAt: null, scopes: '', redirectUri: 'http://localhost:43120/callback', protection: 'os-keyring' }

test('rótulos de status e prazo', () => {
  assert.equal(statusLabel(0), 'Não iniciada')
  assert.equal(statusLabel(50), 'Em andamento')
  assert.equal(statusLabel(100), 'Concluída')
  assert.equal(dueLabel('2026-12-03T00:00:00Z', Date.parse('2026-11-25T00:00:00Z'))?.text, '03/12/26')
  assert.equal(dueLabel('2026-11-01T00:00:00Z', Date.parse('2026-11-25T00:00:00Z'))?.overdue, true)
  assert.equal(dueLabel(null), null)
})

test('em andamento antes de não iniciada, concluídas no fim', () => {
  const order = sortTasks([
    { ...READY.tasks[1] },
    { ...READY.tasks[0], id: 'a', percentComplete: 0 },
    { ...READY.tasks[0] }
  ] as any).map((t) => t.id)
  assert.deepEqual(order, ['t1', 'a', 't2'])
})

test('sem configuração, mostra a tela Conectar', async () => {
  const host = mockHost({
    requests: {
      'auth.info': () => INFO,
      'planner.get': (): Snapshot => ({ status: 'needs-setup', fetchedAt: null, tenantId: null, plans: [], tasks: [] })
    }
  })
  const view = await mount(panel, { host })
  assert.ok(view.find({ text: 'Conectar ao Planner' }))
  assert.ok(view.find({ text: 'http://localhost:43120/callback' }))
  assert.deepEqual(view.errors, [])
  await view.unmount()
})

test('conectado, mostra só os abertos agrupados por plano', async () => {
  const host = mockHost({
    requests: {
      'auth.info': () => ({ ...INFO, connected: true, clientId: 'c', tenantId: 'tid' }),
      'planner.get': () => READY
    }
  })
  const view = await mount(panel, { host })
  assert.ok(view.find({ text: 'Meus cards' }))
  assert.ok(view.find({ label: 'Renovar certificado' }))
  assert.equal(view.find({ label: 'Card concluído' }), null)
  assert.deepEqual(view.errors, [])
  await view.unmount()
})

test('planUrl monta link do Planner web com e sem tenantId', () => {
  assert.equal(planUrl('plan/1', 'tid-1'), 'https://planner.cloud.microsoft/webui/plan/plan%2F1/view/board?tid=tid-1')
  assert.equal(planUrl('p1', null), 'https://planner.cloud.microsoft/webui/plan/p1/view/board')
})

test('em modo offline com cache, mostra aviso mantendo os cards visíveis', async () => {
  const host = mockHost({
    requests: {
      'auth.info': () => ({ ...INFO, connected: true, clientId: 'c', tenantId: 'tid' }),
      'planner.get': (): Snapshot => ({ ...READY, status: 'offline', message: 'Sem conexão com a Microsoft.' })
    }
  })
  const view = await mount(panel, { host })
  assert.ok(view.find({ type: 'Callout', text: /Mostrando a cópia local\./ }))
  assert.ok(view.find({ label: 'Renovar certificado' }))
  assert.deepEqual(view.errors, [])
  await view.unmount()
})

test('sem cache e com erro, mostra erro e botão Tentar de novo', async () => {
  const host = mockHost({
    requests: {
      'auth.info': () => ({ ...INFO, connected: true, clientId: 'c', tenantId: 'tid' }),
      'planner.get': (): Snapshot => ({ status: 'error', message: 'Graph 500: falha interna', fetchedAt: null, tenantId: null, plans: [], tasks: [] })
    }
  })
  const view = await mount(panel, { host })
  const callout = view.find({ type: 'Callout', text: /Graph 500: falha interna/ })
  assert.ok(callout)
  assert.equal(callout?.props.title, 'Não deu para ler o Planner')
  assert.ok(view.find({ type: 'Button', text: 'Tentar de novo' }))
  assert.deepEqual(view.errors, [])
  await view.unmount()
})

test('sessão expirada (unauthenticated) mostra tela Conectar com aviso', async () => {
  const host = mockHost({
    requests: {
      'auth.info': () => INFO,
      'planner.get': (): Snapshot => ({
        status: 'unauthenticated',
        message: 'O login expirou ou foi revogado. Conecte de novo.',
        fetchedAt: null,
        tenantId: null,
        plans: [],
        tasks: []
      })
    }
  })
  const view = await mount(panel, { host })
  assert.ok(view.find({ text: 'Conectar ao Planner' }))
  assert.ok(view.find({ type: 'Callout', text: /O login expirou ou foi revogado/ }))
  assert.deepEqual(view.errors, [])
  await view.unmount()
})
