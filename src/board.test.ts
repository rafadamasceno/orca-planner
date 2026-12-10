// Testes automatizados sem rede para o modelo do Dashboard em tela cheia (v0.2.0)
// e checagem estática de segurança (zero rede / zero innerHTML / zero eval) em src/board.ts.
import { readFileSync } from 'node:fs'
import { fileURLToPath } from 'node:url'
import { dirname, join } from 'node:path'
import { assert, test } from 'orca/testing'
import type { Snapshot } from './protocol'
import {
  buildBoardColumns,
  classifyDueRange,
  DEFAULT_FILTERS,
  dueLabel,
  filterBoardTasks,
  formatAssigneesSummary,
  hasActiveFilters,
  initialsOf,
  listBucketOptions,
  listCategoryOptions,
  resolveTaskAssignees,
  sortBoardTasksForList,
  type BoardFilters
} from './board-model'

const NOW = Date.parse('2026-12-09T12:00:00Z') // Quarta-feira

const SNAPSHOT: Snapshot = {
  status: 'ready',
  fetchedAt: NOW - 120_000,
  tenantId: 'tid-demo',
  meId: 'u-me',
  meDisplayName: 'Rafa Dev',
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
    { id: 'b1', planId: 'p1', name: 'Backlog', orderHint: '8584' },
    { id: 'b2', planId: 'p1', name: 'Em progresso', orderHint: '8585' },
    { id: 'b3', planId: 'p1', name: 'Revisão vazia', orderHint: '8586' },
    { id: 'b4', planId: 'p2', name: 'Ações da reunião', orderHint: '8585' }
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
      dueDateTime: '2026-12-07T00:00:00Z', // atrasada
      createdDateTime: '2026-12-01T00:00:00Z',
      hasDescription: true,
      checklistItemCount: 3,
      activeChecklistItemCount: 1,
      assignedToMe: true,
      assigneeCount: 2,
      assigneeIds: ['u-me', 'u-ana'],
      assignees: [
        { id: 'u-me', displayName: 'Rafa Dev', isMe: true },
        { id: 'u-ana', displayName: 'Ana Silva' }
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
      assignedToMe: true,
      assigneeCount: 1,
      assigneeIds: ['u-me'],
      assignees: [{ id: 'u-me', displayName: 'Rafa Dev', isMe: true }]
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
      assignedToMe: true,
      assigneeCount: 1,
      assigneeIds: ['u-me'],
      assignees: [{ id: 'u-me', displayName: 'Rafa Dev', isMe: true }],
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

test('classifyDueRange classifica corretamente todas as faixas de prazo do Planner', () => {
  assert.equal(classifyDueRange(null, NOW), 'no-date')
  assert.equal(classifyDueRange('2026-12-08T00:00:00Z', NOW), 'overdue')
  assert.equal(classifyDueRange('2026-12-09T00:00:00Z', NOW), 'today')
  assert.equal(classifyDueRange('2026-12-10T00:00:00Z', NOW), 'tomorrow')
  assert.equal(classifyDueRange('2026-12-12T00:00:00Z', NOW), 'this-week')
  assert.equal(classifyDueRange('2026-12-13T00:00:00Z', NOW), 'this-week') // domingo desta semana
  assert.equal(classifyDueRange('2026-12-14T00:00:00Z', NOW), 'next-week') // segunda da próxima semana
  assert.equal(classifyDueRange('2026-12-20T00:00:00Z', NOW), 'next-week')
  assert.equal(classifyDueRange('2026-12-25T00:00:00Z', NOW), 'future')
})

test('dueLabel e classifyDueRange usam a mesma fronteira de calendário UTC para atrasadas (mesmo < 24h)', () => {
  const yesterdayEvening = '2026-12-08T18:00:00Z' // 18h antes de NOW (2026-12-09T12:00:00Z)
  assert.equal(classifyDueRange(yesterdayEvening, NOW), 'overdue')
  assert.deepEqual(dueLabel(yesterdayEvening, NOW), { text: '08/12/26', overdue: true })

  const todayMidnight = '2026-12-09T00:00:00Z'
  assert.equal(classifyDueRange(todayMidnight, NOW), 'today')
  assert.deepEqual(dueLabel(todayMidnight, NOW), { text: '09/12/26', overdue: false })
})

test('agrupamento por Bucket preserva ordem de orderHint, mantém buckets vazios e separa concluídas', () => {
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
})

test('agrupamento por Atribuído a cria Não atribuídas, Você e colegas em ordem alfabética e duplica cards multi-atribuídos', () => {
  const filters: BoardFilters = { ...DEFAULT_FILTERS, status: 'all' }
  const filtered = filterBoardTasks(SNAPSHOT, filters, NOW)
  const cols = buildBoardColumns(SNAPSHOT, filtered, 'assignee', filters)

  assert.deepEqual(
    cols.map((c) => [c.title, c.openTasks.map((t) => t.id), c.completedTasks.map((t) => t.id)]),
    [
      ['Não atribuídas', ['t2'], []],
      ['Você', ['t1', 't5'], ['t3']],
      ['Ana Silva', ['t1'], []],
      ['Bruno Costa', ['t4'], []]
    ]
  )
  // t1 (atribuída a Você + Ana Silva) aparece nas duas colunas.
  assert.ok(cols.find((c) => c.title === 'Você')?.openTasks.some((t) => t.id === 't1'))
  assert.ok(cols.find((c) => c.title === 'Ana Silva')?.openTasks.some((t) => t.id === 't1'))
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

test('filtros combinam plano, bucket, prioridade, status, responsável, prazo, rótulo e busca sem acento', () => {
  assert.equal(hasActiveFilters(DEFAULT_FILTERS), false)
  // Planos ocultos nunca aparecem.
  assert.equal(
    filterBoardTasks(SNAPSHOT, { ...DEFAULT_FILTERS, status: 'all' }, NOW).some((t) => t.id === 't6'),
    false
  )
  // Busca por nome do responsável e rótulo sem acento.
  assert.deepEqual(
    filterBoardTasks(SNAPSHOT, { ...DEFAULT_FILTERS, query: 'ana silva' }, NOW).map((t) => t.id),
    ['t1']
  )
  assert.deepEqual(
    filterBoardTasks(SNAPSHOT, { ...DEFAULT_FILTERS, query: 'seguranca' }, NOW).map((t) => t.id),
    ['t1']
  )
  // Filtro por bucket específico.
  assert.deepEqual(
    filterBoardTasks(SNAPSHOT, { ...DEFAULT_FILTERS, bucket: 'id:b1' }, NOW).map((t) => t.id),
    ['t2', 't4']
  )
  // Filtro por prioridade.
  assert.deepEqual(
    filterBoardTasks(SNAPSHOT, { ...DEFAULT_FILTERS, priority: 'urgent' }, NOW).map((t) => t.id),
    ['t1']
  )
  assert.deepEqual(
    filterBoardTasks(SNAPSHOT, { ...DEFAULT_FILTERS, priority: 'low' }, NOW).map((t) => t.id),
    ['t4']
  )
  // Filtro por faixa de prazo.
  assert.deepEqual(
    filterBoardTasks(SNAPSHOT, { ...DEFAULT_FILTERS, due: 'overdue' }, NOW).map((t) => t.id),
    ['t1']
  )
  assert.deepEqual(
    filterBoardTasks(SNAPSHOT, { ...DEFAULT_FILTERS, due: 'today' }, NOW).map((t) => t.id),
    ['t2']
  )
  assert.deepEqual(
    filterBoardTasks(SNAPSHOT, { ...DEFAULT_FILTERS, due: 'no-date' }, NOW).map((t) => t.id),
    ['t5']
  )
  // Filtro por rótulo/categoria.
  assert.deepEqual(
    filterBoardTasks(SNAPSHOT, { ...DEFAULT_FILTERS, category: 'category2' }, NOW).map((t) => t.id),
    ['t1']
  )
  // Opções de bucket e categoria listadas corretamente.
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
  const byTitleAsc = sortBoardTasksForList(all, SNAPSHOT, 'title', 'asc').map((t) => t.id)
  assert.deepEqual(byTitleAsc, ['t3', 't5', 't2', 't1', 't4'])

  const byTitleDesc = sortBoardTasksForList(all, SNAPSHOT, 'title', 'desc').map((t) => t.id)
  assert.deepEqual(byTitleDesc, ['t4', 't1', 't2', 't5', 't3'])

  const byPriorityAsc = sortBoardTasksForList(all, SNAPSHOT, 'priority', 'asc').map((t) => t.id)
  assert.equal(byPriorityAsc[0], 't1') // urgente primeiro
  assert.equal(byPriorityAsc[byPriorityAsc.length - 1], 't4') // baixa por último

  const byChecklistDesc = sortBoardTasksForList(all, SNAPSHOT, 'checklist', 'desc').map((t) => t.id)
  assert.equal(byChecklistDesc[0], 't1') // 2/3 concluído
})

test('resolveTaskAssignees trata fallback offline sem nomes em memória e formata iniciais', () => {
  const offlineTask = { ...SNAPSHOT.tasks[0], assignees: undefined }
  const resolved = resolveTaskAssignees(offlineTask, { meId: 'u-me', meDisplayName: null })
  assert.deepEqual(resolved, [
    { id: 'u-me', displayName: 'Você', isMe: true },
    { id: 'u-ana', displayName: 'Usuário u-ana' }
  ])
  assert.equal(formatAssigneesSummary(resolved), 'Você, Usuário u-ana')
  assert.equal(initialsOf('Ana Silva'), 'AS')
  assert.equal(initialsOf('Você'), 'VC')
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
  assert.equal(/applyEdit\s*\(/.test(boardSrc), false, 'dashboard v0.2.0 não deve editar o documento .planner')
})
