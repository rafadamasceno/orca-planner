// Testes automatizados sem rede para o modelo do Dashboard em tela cheia (v0.3.0)
// e checagem estática de segurança (zero rede / zero innerHTML / zero eval) em src/board.ts.
import { readFileSync } from 'node:fs'
import { fileURLToPath } from 'node:url'
import { dirname, join } from 'node:path'
import { assert, test } from 'orca/testing'
import type { Snapshot } from './protocol'
import {
  buildBoardColumns,
  buildCardDropPatch,
  classifyDueRange,
  compareBucketOrderHint,
  comparePlannerOrderHint,
  computeBucketColumnOrderHint,
  computeBucketOrderHint,
  computeOrderHint,
  computePlannerOrderHint,
  dateInputToIso,
  DEFAULT_FILTERS,
  dueLabel,
  filterBoardTasks,
  formatAssigneesSummary,
  formatDateInput,
  hasActiveFilters,
  hasWriteScope,
  hydrateBoardPrefs,
  initialsOf,
  listAssigneeUsers,
  listBucketOptions,
  listCategoryOptions,
  reorderIdList,
  resolveTaskAssignees,
  serializeBoardPrefs,
  sortBoardTasksForList,
  type BoardFilters
} from './board-model'

const NOW = Date.parse('2026-12-09T12:00:00Z') // Quarta-feira
const FAKE_PHOTO = 'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNk+A8AAQUBAScY42YAAAAASUVORK5CYII='

const SNAPSHOT: Snapshot = {
  status: 'ready',
  fetchedAt: NOW - 120_000,
  tenantId: 'tid-demo',
  meId: 'u-me',
  meDisplayName: 'Marina Souza',
  mePhotoDataUrl: FAKE_PHOTO,
  plans: [
    {
      id: 'p1',
      title: 'Platform Team',
      container: 'group',
      mine: 2,
      total: 4,
      shown: true,
      categories: { category1: 'Infra', category2: 'Segurança' }
    },
    {
      id: 'p2',
      title: 'Weekly Sync',
      container: 'roster',
      mine: 1,
      total: 2,
      shown: true,
      categories: { category1: 'Ação' }
    },
    {
      id: 'p-hidden',
      title: 'Oculto',
      container: 'group',
      mine: 1,
      total: 1,
      shown: false
    }
  ],
  buckets: [
    { id: 'b1', planId: 'p1', name: 'Backlog', orderHint: '[3', etag: 'W/"b1"' },
    { id: 'b2', planId: 'p1', name: 'Em progresso', orderHint: '8584851907224350617Pe', etag: 'W/"b2"' },
    { id: 'b3', planId: 'p1', name: 'Revisão vazia', orderHint: '85844<', etag: 'W/"b3"' },
    { id: 'b4', planId: 'p2', name: 'Ações da reunião', orderHint: '8585', etag: 'W/"b4"' }
  ],
  tasks: [
    {
      id: 't1',
      title: 'Renovar certificado TLS',
      planId: 'p1',
      bucketId: 'b2',
      bucketName: 'Em progresso',
      percentComplete: 50,
      priority: 1,
      startDateTime: '2026-12-01T00:00:00Z',
      dueDateTime: '2026-12-07T00:00:00Z', // atrasada
      createdDateTime: '2026-12-01T00:00:00Z',
      etag: 'W/"t1"',
      orderHint: '[D',
      hasDescription: true,
      checklistItemCount: 3,
      activeChecklistItemCount: 1,
      assignedToMe: true,
      assigneeCount: 2,
      assigneeIds: ['u-me', 'u-ana'],
      assignees: [
        { id: 'u-me', displayName: 'Marina Souza', isMe: true, photoDataUrl: FAKE_PHOTO },
        { id: 'u-ana', displayName: 'Ana Silva', photoDataUrl: FAKE_PHOTO }
      ],
      appliedCategories: ['category1', 'category2']
    },
    {
      id: 't2',
      title: 'Documentar runbook',
      planId: 'p1',
      bucketId: 'b1',
      bucketName: 'Backlog',
      percentComplete: 0,
      priority: 3,
      dueDateTime: '2026-12-09T00:00:00Z', // hoje
      createdDateTime: null,
      etag: 'W/"t2"',
      orderHint: '[D',
      assignedToMe: false,
      assigneeCount: 0,
      assigneeIds: []
    },
    {
      id: 't3',
      title: 'Ajustar alertas de latência',
      planId: 'p1',
      bucketId: 'b2',
      bucketName: 'Em progresso',
      percentComplete: 100,
      priority: 5,
      dueDateTime: '2026-12-10T00:00:00Z', // amanhã
      createdDateTime: null,
      etag: 'W/"t3"',
      assignedToMe: true,
      assigneeCount: 1,
      assigneeIds: ['u-me'],
      assignees: [{ id: 'u-me', displayName: 'Marina Souza', isMe: true, photoDataUrl: FAKE_PHOTO }]
    },
    {
      id: 't4',
      title: 'Revisar quotas de API',
      planId: 'p1',
      bucketId: 'b1',
      bucketName: 'Backlog',
      percentComplete: 0,
      priority: 9,
      dueDateTime: '2026-12-18T00:00:00Z', // próxima semana
      createdDateTime: null,
      etag: 'W/"t4"',
      orderHint: '8584047174863664185P,',
      assignedToMe: false,
      assigneeCount: 1,
      assigneeIds: ['u-bruno'],
      assignees: [{ id: 'u-bruno', displayName: 'Bruno Costa' }]
    },
    {
      id: 't5',
      title: 'Alinhar pauta da sprint',
      planId: 'p2',
      bucketId: 'b4',
      bucketName: 'Ações da reunião',
      percentComplete: 0,
      priority: 5,
      dueDateTime: null,
      createdDateTime: null,
      etag: 'W/"t5"',
      assignedToMe: true,
      assigneeCount: 1,
      assigneeIds: ['u-me'],
      assignees: [{ id: 'u-me', displayName: 'Marina Souza', isMe: true, photoDataUrl: FAKE_PHOTO }],
      appliedCategories: ['category1']
    },
    {
      id: 't6',
      title: 'Card de plano oculto',
      planId: 'p-hidden',
      bucketId: 'bh',
      bucketName: 'Oculto',
      percentComplete: 0,
      priority: 1,
      dueDateTime: null,
      createdDateTime: null,
      assignedToMe: true,
      assigneeCount: 1
    }
  ]
}

test('classifyDueRange e dueLabel usam a mesma fronteira de calendário UTC para atrasadas (mesmo < 24h)', () => {
  assert.equal(classifyDueRange(null, NOW), 'no-date')
  assert.equal(classifyDueRange('2026-12-08T00:00:00Z', NOW), 'overdue')
  assert.equal(classifyDueRange('2026-12-09T00:00:00Z', NOW), 'today')
  assert.equal(classifyDueRange('2026-12-10T00:00:00Z', NOW), 'tomorrow')
  assert.equal(classifyDueRange('2026-12-12T00:00:00Z', NOW), 'this-week')
  assert.equal(classifyDueRange('2026-12-13T00:00:00Z', NOW), 'this-week')
  assert.equal(classifyDueRange('2026-12-14T00:00:00Z', NOW), 'next-week')
  assert.equal(classifyDueRange('2026-12-20T00:00:00Z', NOW), 'next-week')
  assert.equal(classifyDueRange('2026-12-25T00:00:00Z', NOW), 'future')

  const yesterdayEvening = '2026-12-08T18:00:00Z'
  assert.equal(classifyDueRange(yesterdayEvening, NOW), 'overdue')
  assert.deepEqual(dueLabel(yesterdayEvening, NOW), { text: '08/12/26', overdue: true })

  const todayMidnight = '2026-12-09T00:00:00Z'
  assert.equal(classifyDueRange(todayMidnight, NOW), 'today')
  assert.deepEqual(dueLabel(todayMidnight, NOW), { text: '09/12/26', overdue: false })

  assert.equal(formatDateInput('2026-12-09T00:00:00Z'), '2026-12-09')
  assert.equal(dateInputToIso('2026-12-09'), '2026-12-09T00:00:00Z')
  assert.equal(dateInputToIso(''), null)
  assert.equal(hasWriteScope('Tasks.ReadWrite User.ReadBasic.All'), true)
  assert.equal(hasWriteScope('Tasks.Read User.ReadBasic.All'), false)
})

test('agrupamento por Bucket preserva orderHint de buckets e cards, mantém buckets vazios e separa concluídas', () => {
  const filters: BoardFilters = { ...DEFAULT_FILTERS, planId: 'p1', status: 'all' }
  const filtered = filterBoardTasks(SNAPSHOT, filters, NOW)
  const cols = buildBoardColumns(SNAPSHOT, filtered, 'bucket', filters)

  assert.deepEqual(
    cols.map((c) => [c.title, c.openTasks.map((t) => t.id), c.completedTasks.map((t) => t.id)]),
    [
      ['Backlog', ['t2', 't4'], []],
      ['Em progresso', ['t1'], ['t3']],
      ['Revisão vazia', [], []]
    ]
  )

  // Em ordem DECRESCENTE do Planner Web, '[D' > '8584047174863664185P,' -> t2 fica no topo e t4 abaixo.
  // Quando t4 recebe um orderHint maior ('[E'), passa para o topo acima de t2.
  const reorderedSnap: Snapshot = {
    ...SNAPSHOT,
    tasks: SNAPSHOT.tasks.map((t) => (t.id === 't4' ? { ...t, orderHint: '[E' } : t))
  }
  const cols2 = buildBoardColumns(reorderedSnap, filterBoardTasks(reorderedSnap, filters, NOW), 'bucket', filters)
  assert.deepEqual(cols2[0].openTasks.map((t) => t.id), ['t4', 't2'])
})

test('agrupamento por Atribuído a exibe nome real + badge Você, fotos, duplica multi-atribuídos e respeita ordem salva', () => {
  const filters: BoardFilters = { ...DEFAULT_FILTERS, status: 'all' }
  const filtered = filterBoardTasks(SNAPSHOT, filters, NOW)
  const cols = buildBoardColumns(SNAPSHOT, filtered, 'assignee', filters)

  assert.deepEqual(
    cols.map((c) => [c.id, c.title, c.badge ?? null, c.openTasks.map((t) => t.id), c.completedTasks.map((t) => t.id)]),
    [
      ['assignee:unassigned', 'Não atribuídas', null, ['t2'], []],
      ['assignee:me', 'Marina Souza', 'Você', ['t1', 't5'], ['t3']],
      ['assignee:u-ana', 'Ana Silva', null, ['t1'], []],
      ['assignee:u-bruno', 'Bruno Costa', null, ['t4'], []]
    ]
  )
  assert.equal(cols.find((c) => c.id === 'assignee:me')?.photoDataUrl, FAKE_PHOTO)
  assert.equal(cols.find((c) => c.id === 'assignee:u-ana')?.photoDataUrl, FAKE_PHOTO)
  assert.equal(cols.find((c) => c.id === 'assignee:u-bruno')?.photoDataUrl, undefined)

  // Ordem personalizada salva em board.prefs
  const customOrder = ['assignee:u-bruno', 'assignee:me', 'assignee:u-ana', 'assignee:unassigned']
  const reorderedCols = buildBoardColumns(SNAPSHOT, filtered, 'assignee', filters, customOrder)
  assert.deepEqual(
    reorderedCols.map((c) => c.id),
    customOrder
  )
})

test('Atribuído a oculta colunas vazias do usuário e de Não atribuídas (paridade com Planner Web)', () => {
  const personalSnap: Snapshot = {
    ...SNAPSHOT,
    plans: [{ id: 'p-personal', title: 'Pessoal', container: 'group', mine: 0, total: 1, shown: true }],
    buckets: [{ id: 'bp', planId: 'p-personal', name: 'A fazer', orderHint: '[3' }],
    tasks: [
      {
        id: 'tp1',
        title: 'Card pessoal sem responsável',
        planId: 'p-personal',
        bucketId: 'bp',
        bucketName: 'A fazer',
        percentComplete: 0,
        priority: 5,
        dueDateTime: null,
        createdDateTime: null,
        assignedToMe: false,
        assigneeCount: 0,
        assigneeIds: []
      }
    ]
  }

  // Padrão (all): mostra apenas Não atribuídas, sem criar coluna vazia do usuário logado.
  const defaultCols = buildBoardColumns(personalSnap, personalSnap.tasks, 'assignee', DEFAULT_FILTERS)
  assert.deepEqual(
    defaultCols.map((c) => c.id),
    ['assignee:unassigned']
  )

  // Quando o usuário filtra explicitamente por "Só meus", a coluna assignee:me aparece.
  const mineOnlyFilters: BoardFilters = { ...DEFAULT_FILTERS, assignee: 'mine' }
  const mineCols = buildBoardColumns(personalSnap, [], 'assignee', mineOnlyFilters)
  assert.deepEqual(
    mineCols.map((c) => c.id),
    ['assignee:me']
  )

  // Quando não há cards sem responsável, Não atribuídas fica oculta (exceto se filtrada explicitamente).
  const onlyAssigned = SNAPSHOT.tasks.filter((t) => t.id === 't1')
  const assignedCols = buildBoardColumns(SNAPSHOT, onlyAssigned, 'assignee', DEFAULT_FILTERS)
  assert.deepEqual(
    assignedCols.map((c) => c.id),
    ['assignee:me', 'assignee:u-ana']
  )
})

test('agrupamento por Status sempre exibe Não iniciada, Em andamento e Concluída', () => {
  const filters: BoardFilters = { ...DEFAULT_FILTERS, status: 'all' }
  const filtered = filterBoardTasks(SNAPSHOT, filters, NOW)
  const cols = buildBoardColumns(SNAPSHOT, filtered, 'status', filters)

  assert.deepEqual(
    cols.map((c) => [c.title, c.openTasks.map((t) => t.id)]),
    [
      ['Não iniciada', ['t2', 't4', 't5']],
      ['Em andamento', ['t1']],
      ['Concluída', ['t3']]
    ]
  )
})

test('filtros combinam plano, bucket, prioridade, status, usuário individual, prazo, rótulo e busca sem acento', () => {
  assert.equal(DEFAULT_FILTERS.status, 'all')
  assert.equal(hasActiveFilters(DEFAULT_FILTERS), false)
  assert.equal(hasActiveFilters({ ...DEFAULT_FILTERS, status: 'open' }), true)
  // Seleção de plano é contexto/navegação, não conta como filtro ativo em "Limpar filtros".
  assert.equal(hasActiveFilters({ ...DEFAULT_FILTERS, planId: 'p1' }), false)
  assert.equal(hasActiveFilters({ ...DEFAULT_FILTERS, planId: 'p1', priority: 'urgent' }), true)
  // Padrão (status='all') inclui concluídas (t3) mas continua respeitando planos ocultos (t6).
  assert.equal(filterBoardTasks(SNAPSHOT, DEFAULT_FILTERS, NOW).some((t) => t.id === 't3'), true)
  assert.equal(filterBoardTasks(SNAPSHOT, { ...DEFAULT_FILTERS, status: 'open' }, NOW).some((t) => t.id === 't3'), false)
  assert.equal(
    filterBoardTasks(SNAPSHOT, DEFAULT_FILTERS, NOW).some((t) => t.id === 't6'),
    false
  )
  assert.deepEqual(
    filterBoardTasks(SNAPSHOT, { ...DEFAULT_FILTERS, query: 'ana silva' }, NOW).map((t) => t.id),
    ['t1']
  )
  assert.deepEqual(
    filterBoardTasks(SNAPSHOT, { ...DEFAULT_FILTERS, query: 'seguranca' }, NOW).map((t) => t.id),
    ['t1']
  )
  // Filtro por usuário individual (user:<id>)
  assert.deepEqual(
    listAssigneeUsers(SNAPSHOT, 'all').map((u) => [u.id, u.displayName, Boolean(u.isMe)]),
    [
      ['u-me', 'Marina Souza', true],
      ['u-ana', 'Ana Silva', false],
      ['u-bruno', 'Bruno Costa', false]
    ]
  )
  assert.deepEqual(
    filterBoardTasks(SNAPSHOT, { ...DEFAULT_FILTERS, assignee: 'user:u-bruno' }, NOW).map((t) => t.id),
    ['t4']
  )
  assert.deepEqual(
    filterBoardTasks(SNAPSHOT, { ...DEFAULT_FILTERS, assignee: 'user:u-ana' }, NOW).map((t) => t.id),
    ['t1']
  )
  assert.deepEqual(
    filterBoardTasks(SNAPSHOT, { ...DEFAULT_FILTERS, bucket: 'id:b1' }, NOW).map((t) => t.id),
    ['t2', 't4']
  )
  assert.deepEqual(
    filterBoardTasks(SNAPSHOT, { ...DEFAULT_FILTERS, priority: 'urgent' }, NOW).map((t) => t.id),
    ['t1']
  )
  assert.deepEqual(
    filterBoardTasks(SNAPSHOT, { ...DEFAULT_FILTERS, due: 'overdue' }, NOW).map((t) => t.id),
    ['t1']
  )
  assert.deepEqual(
    filterBoardTasks(SNAPSHOT, { ...DEFAULT_FILTERS, category: 'category2' }, NOW).map((t) => t.id),
    ['t1']
  )
  assert.equal(listBucketOptions(SNAPSHOT, 'p1').length, 3)
  assert.deepEqual(
    listCategoryOptions(SNAPSHOT, 'p1').map((c) => [c.key, c.label]),
    [
      ['category1', 'Infra'],
      ['category2', 'Segurança']
    ]
  )
})

test('ordenação da visualização Lista ordena corretamente por colunas asc e desc', () => {
  const all = filterBoardTasks(SNAPSHOT, { ...DEFAULT_FILTERS, status: 'all' }, NOW)
  assert.deepEqual(
    sortBoardTasksForList(all, SNAPSHOT, 'title', 'asc').map((t) => t.id),
    ['t3', 't5', 't2', 't1', 't4']
  )
  assert.deepEqual(
    sortBoardTasksForList(all, SNAPSHOT, 'title', 'desc').map((t) => t.id),
    ['t4', 't1', 't2', 't5', 't3']
  )
  const byPriorityAsc = sortBoardTasksForList(all, SNAPSHOT, 'priority', 'asc').map((t) => t.id)
  assert.equal(byPriorityAsc[0], 't1')
  assert.equal(byPriorityAsc[byPriorityAsc.length - 1], 't4')
  const byChecklistDesc = sortBoardTasksForList(all, SNAPSHOT, 'checklist', 'desc').map((t) => t.id)
  assert.equal(byChecklistDesc[0], 't1')
})

test('initialsOf usa iniciais reais e nunca retorna VC; resolveTaskAssignees preserva fallback offline', () => {
  assert.equal(initialsOf('Marina Souza'), 'MS')
  assert.equal(initialsOf('Ana Silva'), 'AS')
  assert.equal(initialsOf('Bruno'), 'BR')
  assert.notEqual(initialsOf('Você'), 'VC')

  const offlineTask = { ...SNAPSHOT.tasks[0], assignees: undefined }
  const resolved = resolveTaskAssignees(offlineTask, { meId: 'u-me', meDisplayName: null, mePhotoDataUrl: null })
  assert.deepEqual(resolved, [
    { id: 'u-me', displayName: 'Você', isMe: true },
    { id: 'u-ana', displayName: 'Usuário u-ana' }
  ])
  assert.equal(formatAssigneesSummary(resolved), 'Você, Usuário u-ana')
})

test('hydrateBoardPrefs e serializeBoardPrefs preservam preferências válidas e descartam inválidas', () => {
  const hydrated = hydrateBoardPrefs({
    viewMode: 'list',
    groupBy: 'assignee',
    filters: { planId: 'p1', assignee: 'user:u-ana', status: 'all', priority: 'urgent', bucket: 'id:b1', due: 'today', category: 'category1' },
    sortColumn: 'priority',
    sortDirection: 'desc',
    assigneeColumnOrder: ['assignee:u-ana', 'assignee:me']
  })
  assert.equal(hydrated.viewMode, 'list')
  assert.equal(hydrated.groupBy, 'assignee')
  assert.equal(hydrated.filters.assignee, 'user:u-ana')
  assert.equal(hydrated.sortColumn, 'priority')
  assert.equal(hydrated.sortDirection, 'desc')
  assert.deepEqual(hydrated.assigneeColumnOrder, ['assignee:u-ana', 'assignee:me'])

  const serialized = serializeBoardPrefs(hydrated)
  assert.deepEqual(serialized.assigneeColumnOrder, ['assignee:u-ana', 'assignee:me'])
  assert.equal(serialized.filters?.planId, 'p1')
})

test('computeOrderHint, buildCardDropPatch e computeBucketColumnOrderHint cobrem drag-and-drop completo', () => {
  // Ordem DECRESCENTE unificada (paridade exata com Planner Web para buckets e cards):
  // Valores reais observados no Graph: '[D' (topo) > '8584047174863664185P,' (baixo).
  assert.equal(comparePlannerOrderHint('[D', '8584047174863664185P,') < 0, true)
  assert.equal(computePlannerOrderHint('', ''), ' !')
  assert.equal(computePlannerOrderHint('', '[D'), '[D !')
  assert.equal(computePlannerOrderHint('8584047174863664185P,', ''), ' 8584047174863664185P,!')
  assert.equal(computePlannerOrderHint('[D', '8584047174863664185P,'), '8584047174863664185P, [D!')
  assert.equal(computeOrderHint('', '[D'), '[D !')

  const filters: BoardFilters = { ...DEFAULT_FILTERS, status: 'all' }
  const allTasks = filterBoardTasks(SNAPSHOT, filters, NOW)
  const bucketCols = buildBoardColumns(SNAPSHOT, allTasks, 'bucket', filters)
  const statusCols = buildBoardColumns(SNAPSHOT, allTasks, 'status', filters)
  const assigneeCols = buildBoardColumns(SNAPSHOT, allTasks, 'assignee', filters)

  // Mover t2 (p1/b1) para Em progresso (p1/b2) no topo, antes de t1 ('[D') -> gera R > '[D'
  const moveBucketTop = buildCardDropPatch({
    task: SNAPSHOT.tasks[1],
    targetColumn: bucketCols.find((c) => c.bucketId === 'b2')!,
    sourceColumnId: 'bucket:id:b1',
    targetIndex: 0,
    snapshot: SNAPSHOT
  })
  assert.deepEqual(moveBucketTop, { patch: { bucketId: 'b2', orderHint: '[D !' } })

  // Mover t2 (p1/b1) para o fundo de Em progresso (p1/b2), depois de t1 ('[D') -> gera R < '[D'
  const moveBucketBottom = buildCardDropPatch({
    task: SNAPSHOT.tasks[1],
    targetColumn: bucketCols.find((c) => c.bucketId === 'b2')!,
    sourceColumnId: 'bucket:id:b1',
    snapshot: SNAPSHOT
  })
  assert.deepEqual(moveBucketBottom, { patch: { bucketId: 'b2', orderHint: ' [D!' } })

  // Bloqueia mover card de p1 para bucket de p2
  const crossPlan = buildCardDropPatch({
    task: SNAPSHOT.tasks[1],
    targetColumn: bucketCols.find((c) => c.bucketId === 'b4')!,
    sourceColumnId: 'bucket:id:b1',
    snapshot: SNAPSHOT
  })
  assert.ok(crossPlan && 'error' in crossPlan)

  // Reordenar t4 ('8584047174863664185P,') para o topo antes de t2 ('[D') dentro do mesmo bucket b1
  const reorderSameBucketTop = buildCardDropPatch({
    task: SNAPSHOT.tasks[3],
    targetColumn: bucketCols.find((c) => c.bucketId === 'b1')!,
    sourceColumnId: 'bucket:id:b1',
    targetIndex: 0,
    snapshot: SNAPSHOT
  })
  assert.deepEqual(reorderSameBucketTop, { patch: { orderHint: '[D !' } })

  // Reordenar t2 ('[D') para o fundo depois de t4 ('8584047174863664185P,') dentro do mesmo bucket b1
  const reorderSameBucketBottom = buildCardDropPatch({
    task: SNAPSHOT.tasks[1],
    targetColumn: bucketCols.find((c) => c.bucketId === 'b1')!,
    sourceColumnId: 'bucket:id:b1',
    targetIndex: 1,
    snapshot: SNAPSHOT
  })
  assert.deepEqual(reorderSameBucketBottom, { patch: { orderHint: ' 8584047174863664185P,!' } })

  // Arrastar t2 (Não iniciada) para Em andamento
  const moveStatus = buildCardDropPatch({
    task: SNAPSHOT.tasks[1],
    targetColumn: statusCols.find((c) => c.id === 'status:in-progress')!,
    snapshot: SNAPSHOT
  })
  assert.deepEqual(moveStatus, { patch: { percentComplete: 50 } })

  // Arrastar t4 (Bruno) para Ana Silva
  const moveAssignee = buildCardDropPatch({
    task: SNAPSHOT.tasks[3],
    targetColumn: assigneeCols.find((c) => c.id === 'assignee:u-ana')!,
    sourceColumnId: 'assignee:u-bruno',
    snapshot: SNAPSHOT
  })
  assert.deepEqual(moveAssignee, {
    patch: {
      assignments: {
        'u-ana': { '@odata.type': '#microsoft.graph.plannerAssignment', orderHint: ' !' },
        'u-bruno': null
      }
    }
  })

  // Arrastar t4 (Bruno) para Não atribuídas
  const unassign = buildCardDropPatch({
    task: SNAPSHOT.tasks[3],
    targetColumn: assigneeCols.find((c) => c.id === 'assignee:unassigned')!,
    sourceColumnId: 'assignee:u-bruno',
    snapshot: SNAPSHOT
  })
  assert.deepEqual(unassign, { patch: { assignments: { 'u-bruno': null } } })

  // Reordenar coluna de bucket com valores reais do Planner Web (ordem DECRESCENTE: [3 -> 8584851907224350617Pe -> 85844<)
  const p1Buckets = SNAPSHOT.buckets!.filter((b) => b.planId === 'p1')
  assert.equal(compareBucketOrderHint('[3', '8584851907224350617Pe') < 0, true)
  assert.equal(compareBucketOrderHint('8584851907224350617Pe', '85844<') < 0, true)
  assert.equal(computeBucketOrderHint('', '[3'), '[3 !')
  assert.equal(computeBucketOrderHint('85844<', ''), ' 85844<!')
  assert.equal(computeBucketOrderHint('[3', '85844<'), '85844< [3!')

  // b3 (85844<) movido para antes de b1 ([3) -> esquerda de [3 -> "[3 !"
  assert.equal(computeBucketColumnOrderHint(p1Buckets, 'b3', 'b1', false), '[3 !')
  // b1 ([3) movido para depois de b3 (85844<) -> direita de 85844< -> " 85844<!"
  assert.equal(computeBucketColumnOrderHint(p1Buckets, 'b1', 'b3', true), ' 85844<!')
  // b2 (meio) movido para depois de b3 ou b1 movido entre b2 e b3 -> "85844< 8584851907224350617Pe!"
  assert.equal(computeBucketColumnOrderHint(p1Buckets, 'b1', 'b2', true), '85844< 8584851907224350617Pe!')
  assert.deepEqual(reorderIdList(['a', 'b', 'c'], 'c', 'a', false), ['c', 'a', 'b'])
})

test('frame isolado (src/board.ts e src/board-styles.ts) não tem chamadas de rede, innerHTML nem eval', () => {
  const dir = dirname(fileURLToPath(import.meta.url))
  const boardSrc = readFileSync(join(dir, 'board.ts'), 'utf8')
  const stylesSrc = readFileSync(join(dir, 'board-styles.ts'), 'utf8')
  const combined = `${boardSrc}\n${stylesSrc}`

  assert.equal(/\bfetch\s*\(/.test(combined), false, 'src/board.ts não pode chamar fetch')
  assert.equal(/\bXMLHttpRequest\b/.test(combined), false, 'src/board.ts não pode usar XMLHttpRequest')
  assert.equal(/\bWebSocket\b/.test(combined), false, 'src/board.ts não pode usar WebSocket')
  assert.equal(/\.innerHTML\b/.test(combined), false, 'src/board.ts não pode usar innerHTML (conteúdo não confiável)')
  assert.equal(/\.outerHTML\b/.test(combined), false, 'src/board.ts não pode usar outerHTML')
  assert.equal(/\beval\s*\(/.test(combined), false, 'src/board.ts não pode usar eval')
  assert.equal(/new\s+Function\b/.test(combined), false, 'src/board.ts não pode usar new Function')
  assert.equal(/url\(\s*['"]?https?:/i.test(stylesSrc), false, 'CSS não pode carregar URLs externas')
  assert.equal(/applyEdit\s*\(/.test(boardSrc), false, 'dashboard não deve editar o documento virtual .planner')
})
