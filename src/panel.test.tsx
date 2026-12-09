// `orca plugin test .` roda isto em Node com o mesmo runtime que o Orca usa.
import { assert, mockHost, mount, test } from 'orca/testing'
import * as panel from './panel'
import { assigneeLabel, checklistProgress, dueLabel, filterTasks, isAssignedToMe, isUnassigned, planUrl, priorityLabel, sortTasks, statusLabel } from './panel'
import type { PlanInfo, Snapshot, TaskDetails, TaskInfo } from './protocol'

const READY: Snapshot = {
  status: 'ready',
  fetchedAt: 1_700_000_000_000,
  tenantId: 'tid',
  plans: [
    { id: 'p1', title: 'Platform Team', container: 'group', mine: 2, total: 3, shown: true },
    { id: 'p2', title: 'Daily', container: 'roster', mine: 1, total: 1, shown: true },
    { id: 'p3', title: 'Pessoal', container: 'group', mine: 0, total: 1, shown: true }
  ],
  tasks: [
    {
      id: 't1',
      title: 'Renovar certificado',
      planId: 'p1',
      bucketName: 'Fazendo',
      percentComplete: 50,
      priority: 1,
      dueDateTime: '2026-12-03T00:00:00Z',
      createdDateTime: null,
      hasDescription: true,
      checklistItemCount: 2,
      activeChecklistItemCount: 1,
      assignedToMe: true,
      assigneeCount: 1
    },
    {
      id: 't2',
      title: 'Card concluído',
      planId: 'p1',
      bucketName: 'Feito',
      percentComplete: 100,
      priority: 5,
      dueDateTime: null,
      createdDateTime: null,
      assignedToMe: true,
      assigneeCount: 1
    },
    {
      id: 't3',
      title: 'Revisão de capacidade',
      planId: 'p2',
      bucketName: 'Ações da reunião',
      percentComplete: 0,
      priority: 3,
      dueDateTime: null,
      createdDateTime: null,
      assignedToMe: true,
      assigneeCount: 1
    },
    {
      id: 't4',
      title: 'Definir metas pessoais',
      planId: 'p3',
      bucketName: 'Backlog',
      percentComplete: 0,
      priority: 5,
      dueDateTime: null,
      createdDateTime: null,
      assignedToMe: false,
      assigneeCount: 0
    },
    {
      id: 't5',
      title: 'Card da equipe',
      planId: 'p1',
      bucketName: 'Fazendo',
      percentComplete: 50,
      priority: 5,
      dueDateTime: null,
      createdDateTime: null,
      assignedToMe: false,
      assigneeCount: 1
    }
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
  assert.ok(view.find({ label: 'Definir metas pessoais' }))
  assert.equal(view.find({ label: 'Card da equipe' }), null)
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

test('priorityLabel, checklistProgress, atribuição e filterTasks tratam acentos, status, prioridade e responsável', () => {
  assert.equal(priorityLabel(1), 'Urgente')
  assert.equal(priorityLabel(3), 'Importante')
  assert.equal(priorityLabel(5), 'Média')
  assert.equal(priorityLabel(9), 'Baixa')

  assert.equal(isAssignedToMe(READY.tasks[0]), true)
  assert.equal(isAssignedToMe(READY.tasks[3]), false)
  assert.equal(isAssignedToMe({ ...READY.tasks[0], assignedToMe: undefined }), true)
  assert.equal(isUnassigned(READY.tasks[3]), true)
  assert.equal(isUnassigned(READY.tasks[4]), false)
  assert.equal(assigneeLabel(READY.tasks[0]), 'Você')
  assert.equal(assigneeLabel({ ...READY.tasks[0], assigneeCount: 3 }), 'Você e +2')
  assert.equal(assigneeLabel(READY.tasks[3]), 'Sem responsável')
  assert.equal(assigneeLabel(READY.tasks[4]), 'Outro membro')
  assert.equal(assigneeLabel({ ...READY.tasks[4], assigneeCount: 2 }), 'Equipe (2 pessoas)')

  assert.deepEqual(checklistProgress(READY.tasks[0]), { done: 1, total: 2 })
  assert.equal(checklistProgress(READY.tasks[1]), null)
  assert.deepEqual(checklistProgress({ ...READY.tasks[0], checklistItemCount: 3, activeChecklistItemCount: 5 }), { done: 0, total: 3 })

  const plansById = new Map<string, PlanInfo>(READY.plans.map((p) => [p.id, p]))
  const now = Date.parse('2026-12-10T00:00:00Z')
  assert.deepEqual(
    filterTasks(READY.tasks, plansById, { filter: 'open', priority: 'all', query: '', now }).map((t) => t.id),
    ['t1', 't3', 't4', 't5']
  )
  assert.deepEqual(
    filterTasks(READY.tasks, plansById, { filter: 'open', priority: 'all', assignee: 'mine-or-unassigned', query: '', now }).map((t) => t.id),
    ['t1', 't3', 't4']
  )
  assert.deepEqual(
    filterTasks(READY.tasks, plansById, { filter: 'open', priority: 'all', assignee: 'mine', query: '', now }).map((t) => t.id),
    ['t1', 't3']
  )
  assert.deepEqual(
    filterTasks(READY.tasks, plansById, { filter: 'open', priority: 'all', assignee: 'unassigned', query: '', now }).map((t) => t.id),
    ['t4']
  )
  assert.deepEqual(
    filterTasks(READY.tasks, plansById, { filter: 'in-progress', priority: 'all', assignee: 'mine-or-unassigned', query: '', now }).map((t) => t.id),
    ['t1']
  )
  assert.deepEqual(
    filterTasks(READY.tasks, plansById, { filter: 'overdue', priority: 'all', query: '', now }).map((t) => t.id),
    ['t1']
  )
  assert.deepEqual(
    filterTasks(READY.tasks, plansById, { filter: 'all', priority: 'all', query: '', now }).map((t) => t.id),
    ['t1', 't2', 't3', 't4', 't5']
  )
  assert.deepEqual(
    filterTasks(READY.tasks, plansById, { filter: 'open', priority: 'urgent', query: '', now }).map((t) => t.id),
    ['t1']
  )
  assert.deepEqual(
    filterTasks(READY.tasks, plansById, { filter: 'open', priority: 'important', query: '', now }).map((t) => t.id),
    ['t1', 't3']
  )
  // Busca sem acento e insensível a maiúsculas em título, bucket e nome do plano.
  assert.deepEqual(
    filterTasks(READY.tasks, plansById, { filter: 'open', priority: 'all', query: 'revisao', now }).map((t) => t.id),
    ['t3']
  )
  assert.deepEqual(
    filterTasks(READY.tasks, plansById, { filter: 'open', priority: 'all', query: 'acoes da reuniao', now }).map((t) => t.id),
    ['t3']
  )
  assert.deepEqual(
    filterTasks(READY.tasks, plansById, { filter: 'open', priority: 'all', assignee: 'mine-or-unassigned', query: 'platform', now }).map((t) => t.id),
    ['t1']
  )
  // Compatibilidade com snapshots antigos sem assignedToMe/assigneeCount.
  const legacy: TaskInfo = { id: 'old', title: 'Legado', planId: 'p1', bucketName: 'B', percentComplete: 0, priority: 5, dueDateTime: null, createdDateTime: null }
  assert.deepEqual(filterTasks([legacy], plansById, { filter: 'open', priority: 'all', assignee: 'mine-or-unassigned', query: '', now }).map((t) => t.id), ['old'])
})

test('busca e filtros (incluindo responsável) atualizam os cards visíveis e permitem limpar filtros', async () => {
  const host = mockHost({
    requests: {
      'auth.info': () => ({ ...INFO, connected: true, clientId: 'c', tenantId: 'tid' }),
      'planner.get': () => READY
    }
  })
  const view = await mount(panel, { host })
  assert.ok(view.find({ label: 'Renovar certificado' }))
  assert.ok(view.find({ label: 'Revisão de capacidade' }))
  assert.ok(view.find({ label: 'Definir metas pessoais' }))
  assert.equal(view.find({ label: 'Card da equipe' }), null)
  assert.ok(view.find({ type: 'Badge', text: '3' }))

  await view.select({ type: 'Select', label: 'Responsável' }, 'unassigned')
  assert.ok(view.find({ text: 'Sem responsável' }))
  assert.ok(view.find({ label: 'Definir metas pessoais' }))
  assert.equal(view.find({ label: 'Renovar certificado' }), null)

  await view.select({ type: 'Select', label: 'Responsável' }, 'mine')
  assert.ok(view.find({ label: 'Renovar certificado' }))
  assert.equal(view.find({ label: 'Definir metas pessoais' }), null)

  await view.select({ type: 'Select', label: 'Responsável' }, 'all')
  assert.ok(view.find({ text: 'Todos os cards' }))
  assert.ok(view.find({ label: 'Card da equipe' }))

  await view.press({ type: 'Button', text: 'Limpar filtros' })
  assert.ok(view.find({ text: 'Meus cards' }))
  assert.equal(view.find({ label: 'Card da equipe' }), null)
  assert.ok(view.find({ label: 'Definir metas pessoais' }))

  await view.type({ type: 'Input', label: 'Buscar cards' }, 'certificado')
  assert.ok(view.find({ label: 'Renovar certificado' }))
  assert.equal(view.find({ label: 'Revisão de capacidade' }), null)
  assert.ok(view.find({ type: 'Badge', text: '1' }))

  await view.type({ type: 'Input', label: 'Buscar cards' }, 'inexistente', { replace: true })
  assert.ok(view.find({ type: 'EmptyState', label: 'Nenhum card encontrado' }))
  await view.press({ type: 'Button', text: 'Limpar filtros' })
  assert.ok(view.find({ label: 'Renovar certificado' }))
  assert.ok(view.find({ label: 'Revisão de capacidade' }))

  await view.select({ type: 'Select', label: 'Prioridade' }, 'urgent')
  assert.ok(view.find({ label: 'Renovar certificado' }))
  assert.equal(view.find({ label: 'Revisão de capacidade' }), null)

  await view.select({ type: 'Select', label: 'Status' }, 'all')
  await view.select({ type: 'Select', label: 'Prioridade' }, 'all')
  assert.ok(view.find({ label: 'Card concluído' }))

  assert.deepEqual(view.errors, [])
  assert.deepEqual(view.warnings, [])
  assert.deepEqual(view.refusals, [])
  await view.unmount()
})

test('clique no card carrega detalhes sob demanda, abre Planner web e trata erro com retry', async () => {
  let failOnce = true
  const detailsCalls: { id: string; refresh?: boolean }[] = []
  const host = mockHost({
    requests: {
      'auth.info': () => ({ ...INFO, connected: true, clientId: 'c', tenantId: 'tid' }),
      'planner.get': () => READY,
      'task.details': (input: any): TaskDetails => {
        detailsCalls.push(input)
        if (failOnce) {
          failOnce = false
          throw new Error('Graph 503: indisponível')
        }
        return {
          taskId: input.id,
          description: 'Renovar certificado antes do vencimento.',
          checklist: [
            { id: 'c1', title: 'Gerar CSR', isChecked: true, orderHint: '8585' },
            { id: 'c2', title: 'Validar TLS', isChecked: false, orderHint: '8586' }
          ],
          fetchedAt: 1_700_000_100_000
        }
      }
    }
  })

  const view = await mount(panel, { host })
  await view.press({ label: 'Renovar certificado' })

  // Erro na primeira tentativa mantém o resumo do card e exibe Tentar de novo.
  const kv = view.find({ type: 'KeyValue', label: 'Resumo do card' })
  assert.ok(kv)
  assert.deepEqual((kv?.props.items as any[])?.find((i) => i.label === 'Responsável'), { label: 'Responsável', value: 'Você' })
  assert.ok(view.find({ type: 'Callout', text: /Graph 503: indisponível/ }))
  await view.press({ type: 'Button', text: 'Tentar de novo' })

  assert.ok(view.find({ text: 'Renovar certificado antes do vencimento.' }))
  assert.ok(view.find({ type: 'Badge', text: '1/2' }))
  assert.ok(view.find({ type: 'Checkbox', label: 'Gerar CSR' }))
  assert.ok(view.find({ type: 'Checkbox', label: 'Validar TLS' }))

  await view.press({ type: 'Button', text: 'Abrir no Planner' })
  assert.deepEqual(host.callsOf('shell.openExternal'), [
    { url: 'https://planner.cloud.microsoft/webui/plan/p1/view/board?tid=tid' }
  ])

  await view.press({ type: 'Button', text: '← Voltar' })
  assert.ok(view.find({ text: 'Meus cards' }))
  assert.equal(detailsCalls.length, 2)
  assert.deepEqual(view.errors, [])
  assert.deepEqual(view.warnings, [])
  assert.deepEqual(view.refusals, [])
  await view.unmount()
})
