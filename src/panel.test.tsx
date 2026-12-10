// `orca plugin test .` roda isto em Node com o mesmo runtime que o Orca usa.
import { assert, mockHost, mount, test } from 'orca/testing'
import * as panel from './panel'
import {
  assigneeLabel,
  checklistProgress,
  dueLabel,
  filterTasks,
  formatDueInput,
  hasWriteScope,
  isAssignedToMe,
  isUnassigned,
  parseDueInput,
  planUrl,
  priorityLabel,
  sortTasks,
  statusLabel
} from './panel'
import type { PlanInfo, Snapshot, TaskDetails, TaskDetailsPatch, TaskInfo, TaskPatch } from './protocol'

const READY: Snapshot = {
  status: 'ready',
  fetchedAt: 1_700_000_000_000,
  tenantId: 'tid',
  plans: [
    { id: 'p1', title: 'Platform Team', container: 'group', mine: 2, total: 3, shown: true },
    { id: 'p2', title: 'Daily', container: 'roster', mine: 1, total: 1, shown: true },
    { id: 'p3', title: 'Pessoal', container: 'group', mine: 0, total: 1, shown: true }
  ],
  buckets: [
    { id: 'b1', planId: 'p1', name: 'Fazendo', orderHint: '8585' },
    { id: 'b2', planId: 'p1', name: 'Feito', orderHint: '8586' },
    { id: 'b3', planId: 'p2', name: 'Ações da reunião', orderHint: '8585' },
    { id: 'b4', planId: 'p3', name: 'Backlog', orderHint: '8585' }
  ],
  tasks: [
    {
      id: 't1',
      title: 'Renovar certificado',
      planId: 'p1',
      bucketId: 'b1',
      bucketName: 'Fazendo',
      percentComplete: 50,
      priority: 1,
      dueDateTime: '2026-12-03T00:00:00Z',
      createdDateTime: null,
      etag: 'W/"t1"',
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
      bucketId: 'b2',
      bucketName: 'Feito',
      percentComplete: 100,
      priority: 5,
      dueDateTime: null,
      createdDateTime: null,
      etag: 'W/"t2"',
      assignedToMe: true,
      assigneeCount: 1
    },
    {
      id: 't3',
      title: 'Revisão de capacidade',
      planId: 'p2',
      bucketId: 'b3',
      bucketName: 'Ações da reunião',
      percentComplete: 0,
      priority: 3,
      dueDateTime: null,
      createdDateTime: null,
      etag: 'W/"t3"',
      assignedToMe: true,
      assigneeCount: 1
    },
    {
      id: 't4',
      title: 'Definir metas pessoais',
      planId: 'p3',
      bucketId: 'b4',
      bucketName: 'Backlog',
      percentComplete: 0,
      priority: 5,
      dueDateTime: null,
      createdDateTime: null,
      etag: 'W/"t4"',
      assignedToMe: false,
      assigneeCount: 0
    },
    {
      id: 't5',
      title: 'Card da equipe',
      planId: 'p1',
      bucketId: 'b1',
      bucketName: 'Fazendo',
      percentComplete: 50,
      priority: 5,
      dueDateTime: null,
      createdDateTime: null,
      etag: 'W/"t5"',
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
      'auth.info': () => ({ ...INFO, connected: true, clientId: 'c', tenantId: 'tid', scopes: 'Tasks.ReadWrite' }),
      'planner.get': () => READY,
      'panel.consumeFocusTask': () => ({ taskId: null })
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
      'auth.info': () => ({ ...INFO, connected: true, clientId: 'c', tenantId: 'tid', scopes: 'Tasks.ReadWrite' }),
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
      'auth.info': () => ({ ...INFO, connected: true, clientId: 'c', tenantId: 'tid', scopes: 'Tasks.ReadWrite' }),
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
      'auth.info': () => ({ ...INFO, connected: true, clientId: 'c', tenantId: 'tid', scopes: 'Tasks.ReadWrite' }),
      'planner.get': () => READY,
      'panel.consumeFocusTask': () => ({ taskId: null })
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
      'auth.info': () => ({ ...INFO, connected: true, clientId: 'c', tenantId: 'tid', scopes: 'Tasks.ReadWrite' }),
      'planner.get': () => READY,
      'panel.consumeFocusTask': () => ({ taskId: null }),
      'task.details': (input: any): TaskDetails => {
        detailsCalls.push(input)
        if (failOnce) {
          failOnce = false
          throw new Error('Graph 503: indisponível')
        }
        return {
          taskId: input.id,
          description: 'Renovar certificado antes do vencimento.',
          etag: 'W/"d1"',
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

  assert.equal(view.find({ type: 'Textarea', label: 'Descrição' })?.props.value, 'Renovar certificado antes do vencimento.')
  assert.ok(view.find({ type: 'Badge', text: '1/2' }))
  assert.ok(view.find({ type: 'Checkbox', label: 'Gerar CSR' }))
  assert.ok(view.find({ type: 'Checkbox', label: 'Validar TLS' }))
  assert.ok(view.find({ type: 'IconButton', label: 'Remover Gerar CSR' }))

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

test('hasWriteScope, formatDueInput e parseDueInput validam escopo e formato de prazo', () => {
  assert.equal(hasWriteScope(null), true)
  assert.equal(hasWriteScope(INFO), true)
  assert.equal(hasWriteScope({ ...INFO, connected: true, scopes: 'Tasks.ReadWrite' }), true)
  assert.equal(hasWriteScope({ ...INFO, connected: true, scopes: 'https://graph.microsoft.com/Tasks.ReadWrite offline_access' }), true)
  assert.equal(hasWriteScope({ ...INFO, connected: true, scopes: 'Tasks.Read' }), false)

  assert.equal(formatDueInput('2026-12-03T00:00:00Z'), '2026-12-03')
  assert.equal(formatDueInput(null), '')
  assert.deepEqual(parseDueInput('  '), { ok: true, iso: null })
  assert.deepEqual(parseDueInput('2026-12-31'), { ok: true, iso: '2026-12-31T00:00:00Z' })
  assert.equal(parseDueInput('2026-02-31').ok, false)
  assert.equal(parseDueInput('31/12/2026').ok, false)
})

test('TaskDetail edita status, bucket, prioridade, título, prazo, descrição e checklist', async () => {
  let taskState: TaskInfo = { ...READY.tasks[0] }
  let detailsState: TaskDetails = {
    taskId: 't1',
    description: 'Descrição inicial',
    etag: 'W/"d1"',
    checklist: [
      { id: 'c1', title: 'Gerar CSR', isChecked: true, orderHint: '8585' },
      { id: 'c2', title: 'Validar TLS', isChecked: false, orderHint: '8586' }
    ],
    fetchedAt: 1_700_000_100_000
  }
  const taskUpdates: TaskPatch[] = []
  const taskEtags: (string | undefined)[] = []
  const detailsUpdates: TaskDetailsPatch[] = []

  const host = mockHost({
    requests: {
      'auth.info': () => ({ ...INFO, connected: true, clientId: 'c', tenantId: 'tid', scopes: 'Tasks.ReadWrite' }),
      'planner.get': () => ({ ...READY, tasks: [taskState, ...READY.tasks.slice(1)] }),
      'panel.consumeFocusTask': () => ({ taskId: null }),
      'task.details': () => detailsState,
      'task.update': ({ etag, patch }: { id: string; etag?: string; patch: TaskPatch }) => {
        taskUpdates.push(patch)
        taskEtags.push(etag)
        taskState = {
          ...taskState,
          ...patch,
          bucketName: patch.bucketId === 'b2' ? 'Feito' : taskState.bucketName,
          etag: 'W/"t-next"'
        }
        return { task: taskState }
      },
      'task.details.update': ({ patch }: { id: string; patch: TaskDetailsPatch }) => {
        detailsUpdates.push(patch)
        let checklist = [...detailsState.checklist]
        for (const item of patch.checklistItems ?? []) {
          if (item.delete) checklist = checklist.filter((c) => c.id !== item.id)
          else checklist = checklist.map((c) => (c.id === item.id ? { ...c, isChecked: item.isChecked ?? c.isChecked } : c))
        }
        if (patch.addChecklistItem) {
          checklist.push({
            id: 'c3',
            title: patch.addChecklistItem.title,
            isChecked: Boolean(patch.addChecklistItem.isChecked),
            orderHint: '8586 !'
          })
        }
        detailsState = {
          ...detailsState,
          description: patch.description ?? detailsState.description,
          checklist,
          etag: 'W/"d-next"'
        }
        return { details: detailsState }
      }
    }
  })

  const view = await mount(panel, { host })
  await view.press({ label: 'Renovar certificado' })

  await view.select({ type: 'Select', label: 'Status' }, '100')
  await view.select({ type: 'Select', label: 'Bucket' }, 'b2')
  await view.select({ type: 'Select', label: 'Prioridade' }, '3')

  const kv = view.find({ type: 'KeyValue', label: 'Resumo do card' })
  assert.deepEqual((kv?.props.items as any[])?.find((i) => i.label === 'Status')?.value, 'Concluída')
  assert.deepEqual((kv?.props.items as any[])?.find((i) => i.label === 'Bucket')?.value, 'Feito')
  assert.deepEqual((kv?.props.items as any[])?.find((i) => i.label === 'Prioridade')?.value, 'Importante')

  await view.type({ type: 'Input', label: 'Título' }, 'Título editado', { replace: true })
  await view.press({ type: 'Button', text: 'Limpar prazo' })
  await view.press({ type: 'Button', text: 'Salvar card' })

  await view.type({ type: 'Textarea', label: 'Descrição' }, 'Nova nota detalhada', { replace: true })
  await view.press({ type: 'Button', text: 'Salvar descrição' })

  await view.toggle({ type: 'Checkbox', label: 'Validar TLS' })
  await view.type({ type: 'Input', label: 'Novo item do checklist' }, 'Conferir DNS', { replace: true })
  await view.press({ type: 'Button', text: 'Adicionar' })
  await view.press({ type: 'IconButton', label: 'Remover Gerar CSR' })

  assert.deepEqual(taskUpdates, [
    { percentComplete: 100 },
    { bucketId: 'b2' },
    { priority: 3 },
    { title: 'Título editado', dueDateTime: null }
  ])
  assert.deepEqual(taskEtags, ['W/"t1"', 'W/"t-next"', 'W/"t-next"', 'W/"t-next"'])
  assert.deepEqual(detailsUpdates, [
    { description: 'Nova nota detalhada' },
    { checklistItems: [{ id: 'c2', isChecked: true }] },
    { addChecklistItem: { title: 'Conferir DNS', isChecked: false } },
    { checklistItems: [{ id: 'c1', delete: true }] }
  ])
  assert.ok(view.find({ type: 'Badge', text: '1/2' }))
  assert.equal(view.find({ type: 'Input', label: 'Novo item do checklist' })?.props.value, '')
  assert.deepEqual(view.errors, [])
  assert.deepEqual(view.warnings, [])
  assert.deepEqual(view.refusals, [])
  await view.unmount()
})

test('TaskDetail lista bucket vazio e Atualizar detalhes e buckets carrega bucket novo', async () => {
  let serverBuckets = [
    { id: 'b1', planId: 'p1', name: 'Fazendo', orderHint: '8585' },
    { id: 'b-empty-init', planId: 'p1', name: 'Bucket inicial vazio', orderHint: '8586' }
  ]
  const detailsCalls: { id: string; refresh?: boolean }[] = []
  const bucketCalls: string[] = []
  const taskUpdates: TaskPatch[] = []

  const host = mockHost({
    requests: {
      'auth.info': () => ({ ...INFO, connected: true, clientId: 'c', tenantId: 'tid', scopes: 'Tasks.ReadWrite' }),
      // Simula snapshot antigo em cache ainda sem buckets do plano p1 para validar hidratação automática ao abrir.
      'planner.get': () => ({ ...READY, buckets: READY.buckets?.filter((b) => b.planId !== 'p1') }),
      'panel.consumeFocusTask': () => ({ taskId: null }),
      'task.details': (input: any) => {
        detailsCalls.push(input)
        return { taskId: input.id, description: '', checklist: [], fetchedAt: 1, etag: 'W/"d1"' }
      },
      'plan.buckets': (input: { planId: string }) => {
        bucketCalls.push(input.planId)
        return serverBuckets
      },
      'task.update': ({ patch }: { id: string; patch: TaskPatch }) => {
        taskUpdates.push(patch)
        return {
          task: { ...READY.tasks[0], bucketId: patch.bucketId, bucketName: 'Teste2', etag: 'W/"t-moved"' }
        }
      }
    }
  })

  const view = await mount(panel, { host })
  await view.press({ label: 'Renovar certificado' })

  assert.deepEqual(bucketCalls, ['p1'])
  const bucketSelectBefore = view.find({ type: 'Select', label: 'Bucket' })
  assert.ok((bucketSelectBefore?.props.options as any[])?.some((o) => o.label === 'Bucket inicial vazio'))

  serverBuckets = [
    ...serverBuckets,
    { id: 'b-new', planId: 'p1', name: 'Teste2', orderHint: '8587' }
  ]
  await view.press({ type: 'IconButton', label: 'Atualizar detalhes e buckets' })

  assert.equal(detailsCalls.length, 2)
  assert.equal(detailsCalls[1].refresh, true)
  assert.deepEqual(bucketCalls, ['p1', 'p1'])

  const bucketSelectAfter = view.find({ type: 'Select', label: 'Bucket' })
  assert.ok((bucketSelectAfter?.props.options as any[])?.some((o) => o.value === 'b-new' && o.label === 'Teste2'))

  await view.select({ type: 'Select', label: 'Bucket' }, 'b-new')
  assert.deepEqual(taskUpdates, [{ bucketId: 'b-new' }])

  assert.deepEqual(view.errors, [])
  assert.deepEqual(view.warnings, [])
  assert.deepEqual(view.refusals, [])
  await view.unmount()
})

test('conflito 409 atualiza rascunhos e sessão Tasks.Read exibe aviso e bloqueia edição', async () => {
  const hostConflict = mockHost({
    requests: {
      'auth.info': () => ({ ...INFO, connected: true, clientId: 'c', tenantId: 'tid', scopes: 'Tasks.ReadWrite' }),
      'planner.get': () => READY,
      'panel.consumeFocusTask': () => ({ taskId: null }),
      'task.details': () => ({ taskId: 't1', description: '', checklist: [], fetchedAt: 1, etag: 'W/"d1"' }),
      'task.update': () => ({
        task: {
          ...READY.tasks[0],
          title: 'Editado no Planner web',
          dueDateTime: '2026-12-25T00:00:00Z',
          bucketId: 'b2',
          bucketName: 'Feito',
          etag: 'W/"t-409"'
        },
        conflict: true,
        message: 'Conflito 409 detectado. Dados recarregados.'
      })
    }
  })

  const v1 = await mount(panel, { host: hostConflict })
  await v1.press({ label: 'Renovar certificado' })
  await v1.type({ type: 'Input', label: 'Título' }, 'Meu rascunho', { replace: true })
  await v1.type({ type: 'Input', label: 'Prazo (AAAA-MM-DD)' }, '2027-02-01', { replace: true })
  await v1.select({ type: 'Select', label: 'Status' }, '100')
  assert.ok(v1.find({ type: 'Callout', text: /Conflito 409 detectado/ }))
  assert.equal(v1.find({ type: 'Input', label: 'Título' })?.props.value, 'Editado no Planner web')
  assert.equal(v1.find({ type: 'Input', label: 'Prazo (AAAA-MM-DD)' })?.props.value, '2026-12-25')
  assert.deepEqual(v1.errors, [])
  await v1.unmount()

  const hostLegacyScope = mockHost({
    requests: {
      'auth.info': () => ({ ...INFO, connected: true, clientId: 'c', tenantId: 'tid', scopes: 'Tasks.Read' }),
      'planner.get': () => READY,
      'panel.consumeFocusTask': () => ({ taskId: null }),
      'task.details': () => ({ taskId: 't1', description: 'Texto', checklist: [], fetchedAt: 1, etag: 'W/"d1"' })
    }
  })

  const v2 = await mount(panel, { host: hostLegacyScope })
  await v2.press({ label: 'Renovar certificado' })
  assert.ok(v2.find({ type: 'Callout', text: /Desconecte e conecte novamente/ }))
  assert.equal(v2.find({ type: 'Select', label: 'Status' })?.props.disabled, true)
  assert.equal(v2.find({ type: 'Textarea', label: 'Descrição' })?.props.disabled, true)
  assert.deepEqual(v2.errors, [])
  assert.deepEqual(v2.warnings, [])
  assert.deepEqual(v2.refusals, [])
  await v2.unmount()
})

test('TaskDetail preserva rascunhos não salvos ao mudar selects e normaliza comparação de prazo', async () => {
  let taskState: TaskInfo = {
    ...READY.tasks[0],
    dueDateTime: '2026-12-03T14:30:00.000Z',
    etag: 'W/"t-iso"'
  }
  const updates: { etag?: string; patch: TaskPatch }[] = []

  const host = mockHost({
    requests: {
      'auth.info': () => ({ ...INFO, connected: true, clientId: 'c', tenantId: 'tid', scopes: 'Tasks.ReadWrite' }),
      'planner.get': () => ({ ...READY, tasks: [taskState, ...READY.tasks.slice(1)] }),
      'panel.consumeFocusTask': () => ({ taskId: null }),
      'task.details': () => ({ taskId: 't1', description: '', checklist: [], fetchedAt: 1, etag: 'W/"d1"' }),
      'task.update': ({ etag, patch }: { id: string; etag?: string; patch: TaskPatch }) => {
        updates.push({ etag, patch })
        taskState = {
          ...taskState,
          ...patch,
          bucketName: patch.bucketId === 'b2' ? 'Feito' : taskState.bucketName,
          etag: `W/"t-${updates.length}"`
        }
        return { task: taskState }
      }
    }
  })

  const view = await mount(panel, { host })
  await view.press({ label: 'Renovar certificado' })

  await view.type({ type: 'Input', label: 'Título' }, 'Rascunho pendente', { replace: true })
  await view.type({ type: 'Input', label: 'Prazo (AAAA-MM-DD)' }, '2027-01-15', { replace: true })

  await view.select({ type: 'Select', label: 'Status' }, '100')
  await view.select({ type: 'Select', label: 'Bucket' }, 'b2')
  await view.select({ type: 'Select', label: 'Prioridade' }, '3')

  // Alterar Status/Bucket/Prioridade não deve apagar rascunhos ainda não salvos de Título e Prazo.
  assert.equal(view.find({ type: 'Input', label: 'Título' })?.props.value, 'Rascunho pendente')
  assert.equal(view.find({ type: 'Input', label: 'Prazo (AAAA-MM-DD)' })?.props.value, '2027-01-15')

  // Restaura prazo exibido (2026-12-03) e salva apenas o título: Graph devolveu T14:30:00.000Z, então dueDateTime não deve ir no patch.
  await view.type({ type: 'Input', label: 'Prazo (AAAA-MM-DD)' }, '2026-12-03', { replace: true })
  await view.press({ type: 'Button', text: 'Salvar card' })

  assert.deepEqual(updates, [
    { etag: 'W/"t-iso"', patch: { percentComplete: 100 } },
    { etag: 'W/"t-1"', patch: { bucketId: 'b2' } },
    { etag: 'W/"t-2"', patch: { priority: 3 } },
    { etag: 'W/"t-3"', patch: { title: 'Rascunho pendente' } }
  ])
  assert.equal('dueDateTime' in updates[3].patch, false)
  assert.deepEqual(view.errors, [])
  assert.deepEqual(view.warnings, [])
  assert.deepEqual(view.refusals, [])
  await view.unmount()
})

test('planner.focusTask e panel.consumeFocusTask abrem TaskDetail diretamente no painel lateral', async () => {
  let pending: string | null = 't3'
  const host = mockHost({
    requests: {
      'auth.info': () => ({ ...INFO, connected: true, clientId: 'c', tenantId: 'tid', scopes: 'Tasks.ReadWrite' }),
      'planner.get': () => READY,
      'panel.consumeFocusTask': () => {
        const out = pending
        pending = null
        return { taskId: out }
      },
      'task.details': (input: { id: string }) => ({
        taskId: input.id,
        description: `Detalhes de ${input.id}`,
        checklist: [],
        fetchedAt: 1,
        etag: `W/"d-${input.id}"`
      })
    }
  })

  // Ao abrir o painel com card pendente em panel.consumeFocusTask, abre t3 diretamente.
  const view = await mount(panel, { host })
  assert.ok(view.find({ type: 'Heading', text: 'Revisão de capacidade' }))
  assert.equal(view.find({ type: 'Textarea', label: 'Descrição' })?.props.value, 'Detalhes de t3')

  // Evento ao vivo planner.focusTask alterna diretamente para t1.
  await view.post('planner.focusTask', { taskId: 't1' })
  assert.ok(view.find({ type: 'Heading', text: 'Renovar certificado' }))
  assert.equal(view.find({ type: 'Textarea', label: 'Descrição' })?.props.value, 'Detalhes de t1')
  assert.deepEqual(view.errors, [])
  assert.deepEqual(view.warnings, [])
  assert.deepEqual(view.refusals, [])
  await view.unmount()
})
