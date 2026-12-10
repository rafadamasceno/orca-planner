// Dashboard em tela cheia do Microsoft Planner (v0.2.0 — somente leitura).
// Roda no frame isolado do Orca (customEditors + newFiles): ZERO acesso à rede.
// Toda comunicação com o Microsoft Graph passa pelo worker via `orca.plugin.request`.
// Todo conteúdo de terceiros (títulos, descrições, checklists, nomes) é inserido
// exclusivamente via `textContent` (nunca `innerHTML`).
import type { PlanInfo, Snapshot, TaskDetails, TaskInfo } from './protocol'
import {
  buildBoardColumns,
  categoryColor,
  categoryLabel,
  checklistProgress,
  DEFAULT_FILTERS,
  dueLabel,
  filterBoardTasks,
  formatAssigneesSummary,
  formatDateBr,
  formatRelativePtBr,
  getActivePlans,
  hasActiveFilters,
  initialsOf,
  listBucketOptions,
  listCategoryOptions,
  planUrl,
  priorityLabel,
  resolveTaskAssignees,
  sortBoardTasksForList,
  statusLabel,
  type AssigneeFilter,
  type BoardColumn,
  type BoardFilters,
  type DueFilter,
  type GroupBy,
  type PriorityFilter,
  type SortColumn,
  type SortDirection,
  type StatusFilter,
  type ViewMode
} from './board-model'
import { BOARD_CSS } from './board-styles'

type DetailEntry = {
  loading: boolean
  data?: TaskDetails
  error?: string
}

interface BoardState {
  snapshot: Snapshot | null
  busy: boolean
  problem: string | null
  viewMode: ViewMode
  groupBy: GroupBy
  filters: BoardFilters
  sortColumn: SortColumn
  sortDirection: SortDirection
  selectedTaskId: string | null
  detailsById: Record<string, DetailEntry>
}

const SVG_NS = 'http://www.w3.org/2000/svg'

function el<K extends keyof HTMLElementTagNameMap>(
  tag: K,
  attrs: Record<string, string | boolean | number | undefined> = {},
  ...children: (Node | string | null | undefined | false)[]
): HTMLElementTagNameMap[K] {
  const node = document.createElement(tag)
  for (const [k, v] of Object.entries(attrs)) {
    if (v === undefined || v === false) continue
    if (k === 'className') node.className = String(v)
    else if (v === true) node.setAttribute(k, '')
    else node.setAttribute(k, String(v))
  }
  for (const child of children) {
    if (child === null || child === undefined || child === false) continue
    node.append(typeof child === 'string' ? document.createTextNode(child) : child)
  }
  return node
}

function svgIcon(paths: string[], className = '', size = 14): SVGSVGElement {
  const svg = document.createElementNS(SVG_NS, 'svg')
  svg.setAttribute('viewBox', '0 0 24 24')
  svg.setAttribute('width', String(size))
  svg.setAttribute('height', String(size))
  svg.setAttribute('fill', 'none')
  svg.setAttribute('stroke', 'currentColor')
  svg.setAttribute('stroke-width', '2')
  svg.setAttribute('stroke-linecap', 'round')
  svg.setAttribute('stroke-linejoin', 'round')
  svg.setAttribute('aria-hidden', 'true')
  if (className) svg.setAttribute('class', className)
  for (const d of paths) {
    const p = document.createElementNS(SVG_NS, 'path')
    p.setAttribute('d', d)
    svg.append(p)
  }
  return svg
}

const ICONS = {
  layers: () => svgIcon(['M12 2 2 7l10 5 10-5-10-5Z', 'M2 17l10 5 10-5', 'M2 12l10 5 10-5'], 'brand-icon', 18),
  board: () => svgIcon(['M3 3h5v18H3z', 'M10 3h5v12h-5z', 'M17 3h4v16h-4z'], '', 13),
  list: () => svgIcon(['M8 6h13', 'M8 12h13', 'M8 18h13', 'M3 6h.01', 'M3 12h.01', 'M3 18h.01'], '', 13),
  refresh: (spinning = false) =>
    svgIcon(['M21 12a9 9 0 1 1-2.64-6.36', 'M21 3v6h-6'], spinning ? 'spin' : '', 14),
  search: () => svgIcon(['M11 19a8 8 0 1 0 0-16 8 8 0 0 0 0 16Z', 'm21 21-4.3-4.3'], 'search-icon', 14),
  external: () => svgIcon(['M15 3h6v6', 'M10 14 21 3', 'M18 13v6a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2V8a2 2 0 0 1 2-2h6'], '', 13),
  close: () => svgIcon(['M18 6 6 18', 'M6 6l12 12'], '', 14),
  note: () => svgIcon(['M14 2H6a2 2 0 0 0-2 2v16a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V8z', 'M14 2v6h6', 'M8 13h8', 'M8 17h5'], '', 12),
  checkSquare: () => svgIcon(['m9 11 3 3L22 4', 'M21 12v7a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2V5a2 2 0 0 1 2-2h11'], '', 12)
}

function setSelectOptions(select: HTMLSelectElement, options: { value: string; label: string }[], currentValue: string): string {
  const signature = options.map((o) => `${o.value}\u0000${o.label}`).join('\u0001')
  if (select.dataset.sig !== signature) {
    select.replaceChildren()
    for (const opt of options) {
      const o = document.createElement('option')
      o.value = opt.value
      o.textContent = opt.label
      select.append(o)
    }
    select.dataset.sig = signature
  }
  const valid = options.some((o) => o.value === currentValue) ? currentValue : options[0]?.value ?? ''
  if (select.value !== valid) select.value = valid
  return valid
}

function createCategoryChips(task: TaskInfo, plan?: PlanInfo): HTMLElement | null {
  const keys = task.appliedCategories ?? []
  if (keys.length === 0) return null
  const wrap = el('div', { className: 'card-categories' })
  for (const key of keys) {
    const chip = el('span', { className: 'cat-chip' }, categoryLabel(key, plan))
    chip.style.backgroundColor = categoryColor(key)
    wrap.append(chip)
  }
  return wrap
}

function createPriorityPill(priority: number): HTMLElement | null {
  if (priority === 1) return el('span', { className: 'pill pill-danger' }, 'Urgente')
  if (priority === 3) return el('span', { className: 'pill pill-warning' }, 'Importante')
  return null
}

function createStatusPill(percentComplete: number): HTMLElement {
  const cls = percentComplete >= 100 ? 'pill pill-success' : percentComplete > 0 ? 'pill pill-accent' : 'pill pill-muted'
  return el('span', { className: cls }, statusLabel(percentComplete))
}

function createDuePill(task: TaskInfo): HTMLElement | null {
  const due = dueLabel(task.dueDateTime)
  if (!due) return null
  const isLate = due.overdue && task.percentComplete < 100
  return el('span', { className: isLate ? 'pill pill-danger' : 'pill pill-muted' }, isLate ? `Atrasada · ${due.text}` : `Prazo ${due.text}`)
}

function mountBoard(): void {
  // Injeta estilos locais uma única vez.
  const style = document.createElement('style')
  style.textContent = BOARD_CSS
  document.head.append(style)

  const root = document.getElementById('root') ?? document.body
  root.replaceChildren()

  const state: BoardState = {
    snapshot: null,
    busy: false,
    problem: null,
    viewMode: 'board',
    groupBy: 'bucket',
    filters: { ...DEFAULT_FILTERS },
    sortColumn: 'due',
    sortDirection: 'asc',
    selectedTaskId: null,
    detailsById: {}
  }

  // Elementos persistentes da barra superior (preserva foco durante busca/filtros).
  const planSelect = el('select', { className: 'select select-plan', 'aria-label': 'Plano' })
  const countBadge = el('span', { className: 'pill pill-accent' }, '0 cards')

  const boardBtn = el('button', { type: 'button', className: 'segmented-btn', 'aria-pressed': 'true' }, ICONS.board(), 'Quadro')
  const listBtn = el('button', { type: 'button', className: 'segmented-btn', 'aria-pressed': 'false' }, ICONS.list(), 'Lista')
  const viewSwitch = el('div', { className: 'segmented', role: 'group', 'aria-label': 'Visualização' }, boardBtn, listBtn)

  const groupSelect = el('select', { className: 'select', 'aria-label': 'Agrupar por' })
  setSelectOptions(
    groupSelect,
    [
      { value: 'bucket', label: 'Bucket' },
      { value: 'assignee', label: 'Atribuído a' },
      { value: 'status', label: 'Status' }
    ],
    state.groupBy
  )
  const groupWrap = el('label', { className: 'control-label' }, 'Agrupar por', groupSelect)

  const timestampEl = el('span', { className: 'timestamp' }, '')
  const refreshIconWrap = el('span', {}, ICONS.refresh(false))
  const refreshBtn = el('button', { type: 'button', className: 'btn', title: 'Atualizar dados do Planner' }, refreshIconWrap, 'Atualizar')

  const searchInput = el('input', {
    type: 'search',
    className: 'search-input',
    placeholder: 'Buscar por título, bucket, plano, responsável ou rótulo...',
    'aria-label': 'Buscar cards'
  })
  const searchWrap = el('div', { className: 'search-wrap' }, ICONS.search(), searchInput)

  const assigneeSelect = el('select', { className: 'select', 'aria-label': 'Filtrar por responsável' })
  setSelectOptions(
    assigneeSelect,
    [
      { value: 'all', label: 'Todos os responsáveis' },
      { value: 'mine-or-unassigned', label: 'Meus e sem responsável' },
      { value: 'mine', label: 'Só meus' },
      { value: 'unassigned', label: 'Sem responsável' }
    ],
    state.filters.assignee
  )

  const statusSelect = el('select', { className: 'select', 'aria-label': 'Filtrar por status' })
  setSelectOptions(
    statusSelect,
    [
      { value: 'open', label: 'Abertas' },
      { value: 'not-started', label: 'Não iniciadas' },
      { value: 'in-progress', label: 'Em andamento' },
      { value: 'overdue', label: 'Atrasadas' },
      { value: 'completed', label: 'Concluídas' },
      { value: 'all', label: 'Todas (com concluídas)' }
    ],
    state.filters.status
  )

  const prioritySelect = el('select', { className: 'select', 'aria-label': 'Filtrar por prioridade' })
  setSelectOptions(
    prioritySelect,
    [
      { value: 'all', label: 'Qualquer prioridade' },
      { value: 'urgent', label: 'Urgente' },
      { value: 'important', label: 'Urgente e importante' },
      { value: 'medium', label: 'Média' },
      { value: 'low', label: 'Baixa' }
    ],
    state.filters.priority
  )

  const bucketSelect = el('select', { className: 'select', 'aria-label': 'Filtrar por bucket' })

  const dueSelect = el('select', { className: 'select', 'aria-label': 'Filtrar por prazo' })
  setSelectOptions(
    dueSelect,
    [
      { value: 'all', label: 'Qualquer prazo' },
      { value: 'overdue', label: 'Atrasadas' },
      { value: 'today', label: 'Hoje' },
      { value: 'tomorrow', label: 'Amanhã' },
      { value: 'this-week', label: 'Esta semana' },
      { value: 'next-week', label: 'Próxima semana' },
      { value: 'future', label: 'Futuro' },
      { value: 'no-date', label: 'Sem data' }
    ],
    state.filters.due
  )

  const categorySelect = el('select', { className: 'select', 'aria-label': 'Filtrar por rótulo' })
  const clearBtn = el('button', { type: 'button', className: 'btn btn-ghost btn-sm' }, ICONS.close(), 'Limpar filtros')

  const topbar = el(
    'header',
    { className: 'topbar' },
    el(
      'div',
      { className: 'topbar-row' },
      el(
        'div',
        { className: 'topbar-left' },
        el('div', { className: 'brand' }, ICONS.layers(), 'Quadro do Planner'),
        el('span', { className: 'pill pill-muted' }, 'Somente leitura'),
        planSelect,
        countBadge
      ),
      el('div', { className: 'topbar-right' }, viewSwitch, groupWrap, timestampEl, refreshBtn)
    ),
    el('div', { className: 'filters-row' }, searchWrap, assigneeSelect, statusSelect, prioritySelect, bucketSelect, dueSelect, categorySelect, clearBtn)
  )

  const bannerSlot = el('div')
  const mainArea = el('main', { className: 'main-area' })
  const drawerSlot = el('div', { style: 'display:contents' })
  const workspace = el('div', { className: 'workspace' }, mainArea, drawerSlot)
  const shell = el('div', { className: 'app-shell' }, topbar, bannerSlot, workspace)
  root.append(shell)

  // Ações RPC (zero rede direta — tudo via worker)
  async function loadSnapshot(refresh = false): Promise<void> {
    const prevFetchedAt = state.snapshot?.fetchedAt ?? null
    state.busy = true
    updateTopbarControls()
    try {
      const snap = (await orca.plugin.request('planner.get', { refresh }, { timeoutMs: 120_000 })) as Snapshot
      state.snapshot = snap
      state.problem = null
      if (refresh || (snap.fetchedAt !== null && snap.fetchedAt !== prevFetchedAt)) {
        state.detailsById = {}
        if (state.selectedTaskId && snap.tasks.some((t) => t.id === state.selectedTaskId)) {
          void loadTaskDetails(state.selectedTaskId, false)
        }
      }
    } catch (e: any) {
      state.problem = e?.message ?? 'Erro ao carregar dados do Planner.'
    } finally {
      state.busy = false
      renderAll()
    }
  }

  async function loadTaskDetails(id: string, refresh = false): Promise<void> {
    const prev = state.detailsById[id]
    state.detailsById[id] = { loading: true, ...(prev?.data ? { data: prev.data } : {}) }
    renderDrawer()
    try {
      const data = (await orca.plugin.request('task.details', { id, refresh }, { timeoutMs: 30_000 })) as TaskDetails
      state.detailsById[id] = { loading: false, data }
    } catch (e: any) {
      state.detailsById[id] = {
        loading: false,
        ...(prev?.data ? { data: prev.data } : {}),
        error: e?.message ?? 'Não foi possível carregar os detalhes do card.'
      }
    }
    renderDrawer()
  }

  function selectTask(id: string): void {
    state.selectedTaskId = id
    const entry = state.detailsById[id]
    if (!entry?.data && !entry?.loading) {
      void loadTaskDetails(id, false)
    }
    renderContent()
    renderDrawer()
  }

  function closeDrawer(): void {
    if (!state.selectedTaskId) return
    state.selectedTaskId = null
    renderContent()
    renderDrawer()
  }

  function resetFilters(): void {
    state.filters = { ...DEFAULT_FILTERS }
    searchInput.value = ''
    renderAll()
  }

  function openExternalUrl(url: string): void {
    void orca.shell?.openExternal(url).catch(() => {})
  }

  // Event listeners nos controles persistentes
  boardBtn.addEventListener('click', () => {
    if (state.viewMode === 'board') return
    state.viewMode = 'board'
    renderAll()
  })
  listBtn.addEventListener('click', () => {
    if (state.viewMode === 'list') return
    state.viewMode = 'list'
    renderAll()
  })
  groupSelect.addEventListener('change', () => {
    state.groupBy = groupSelect.value as GroupBy
    renderContent()
  })
  planSelect.addEventListener('change', () => {
    state.filters.planId = planSelect.value
    state.filters.bucket = 'all'
    state.filters.category = 'all'
    renderAll()
  })
  searchInput.addEventListener('input', () => {
    state.filters.query = searchInput.value
    renderResults()
  })
  assigneeSelect.addEventListener('change', () => {
    state.filters.assignee = assigneeSelect.value as AssigneeFilter
    renderResults()
  })
  statusSelect.addEventListener('change', () => {
    state.filters.status = statusSelect.value as StatusFilter
    renderResults()
  })
  prioritySelect.addEventListener('change', () => {
    state.filters.priority = prioritySelect.value as PriorityFilter
    renderResults()
  })
  bucketSelect.addEventListener('change', () => {
    state.filters.bucket = bucketSelect.value
    renderResults()
  })
  dueSelect.addEventListener('change', () => {
    state.filters.due = dueSelect.value as DueFilter
    renderResults()
  })
  categorySelect.addEventListener('change', () => {
    state.filters.category = categorySelect.value
    renderResults()
  })
  clearBtn.addEventListener('click', resetFilters)
  refreshBtn.addEventListener('click', () => void loadSnapshot(true))

  document.addEventListener('keydown', (ev) => {
    if (ev.key === 'Escape' && state.selectedTaskId) {
      closeDrawer()
    }
  })

  function updateTopbarControls(): void {
    boardBtn.setAttribute('aria-pressed', String(state.viewMode === 'board'))
    listBtn.setAttribute('aria-pressed', String(state.viewMode === 'list'))
    groupWrap.style.display = state.viewMode === 'board' ? 'inline-flex' : 'none'
    groupSelect.value = state.groupBy

    refreshBtn.disabled = state.busy
    refreshIconWrap.replaceChildren(ICONS.refresh(state.busy))

    const snap = state.snapshot
    const ready = Boolean(snap && snap.fetchedAt !== null && snap.status !== 'needs-setup' && snap.status !== 'unauthenticated')
    planSelect.disabled = !ready
    searchInput.disabled = !ready
    assigneeSelect.disabled = !ready
    statusSelect.disabled = !ready
    prioritySelect.disabled = !ready
    bucketSelect.disabled = !ready
    dueSelect.disabled = !ready
    categorySelect.disabled = !ready

    if (snap && ready) {
      const shownPlans = snap.plans.filter((p) => p.shown)
      const planOptions = [
        { value: 'all', label: `Todos os planos visíveis (${shownPlans.length})` },
        ...shownPlans.map((p) => ({
          value: p.id,
          label: `${p.title}${p.container === 'roster' ? ' (roster)' : ''} (${p.total ?? p.mine})`
        }))
      ]
      state.filters.planId = setSelectOptions(planSelect, planOptions, state.filters.planId)

      const bucketOpts = [{ value: 'all', label: 'Todos os buckets' }, ...listBucketOptions(snap, state.filters.planId)]
      state.filters.bucket = setSelectOptions(bucketSelect, bucketOpts, state.filters.bucket)

      const catOpts = listCategoryOptions(snap, state.filters.planId)
      if (catOpts.length > 0) {
        categorySelect.style.display = ''
        state.filters.category = setSelectOptions(
          categorySelect,
          [{ value: 'all', label: 'Todos os rótulos' }, ...catOpts.map((c) => ({ value: c.key, label: c.label }))],
          state.filters.category
        )
      } else {
        categorySelect.style.display = 'none'
        state.filters.category = 'all'
      }

      timestampEl.textContent = snap.fetchedAt ? `Atualizado ${formatRelativePtBr(snap.fetchedAt)}` : ''
    } else {
      setSelectOptions(planSelect, [{ value: 'all', label: 'Todos os planos visíveis' }], 'all')
      setSelectOptions(bucketSelect, [{ value: 'all', label: 'Todos os buckets' }], 'all')
      categorySelect.style.display = 'none'
      timestampEl.textContent = ''
    }

    assigneeSelect.value = state.filters.assignee
    statusSelect.value = state.filters.status
    prioritySelect.value = state.filters.priority
    dueSelect.value = state.filters.due
    clearBtn.style.display = ready && hasActiveFilters(state.filters) ? 'inline-flex' : 'none'
  }

  function renderBanner(): void {
    bannerSlot.replaceChildren()
    if (state.problem) {
      const retryBtn = el('button', { type: 'button', className: 'btn btn-sm' }, 'Tentar de novo')
      retryBtn.addEventListener('click', () => void loadSnapshot(true))
      bannerSlot.append(
        el(
          'div',
          { className: 'banner banner-danger', role: 'alert' },
          el('span', { className: 'banner-text' }, state.problem),
          retryBtn
        )
      )
      return
    }
    const snap = state.snapshot
    if (snap && snap.fetchedAt !== null && snap.status !== 'ready') {
      const retryBtn = el('button', { type: 'button', className: 'btn btn-sm' }, 'Tentar novamente')
      retryBtn.addEventListener('click', () => void loadSnapshot(true))
      bannerSlot.append(
        el(
          'div',
          { className: 'banner', role: 'status' },
          el('span', { className: 'banner-text' }, `Mostrando a cópia local. ${snap.message ?? ''}`),
          retryBtn
        )
      )
    }
  }

  function renderCard(task: TaskInfo, snap: Snapshot, plansById: Map<string, PlanInfo>, multiplePlans: boolean): HTMLElement {
    const plan = plansById.get(task.planId)
    const completed = task.percentComplete >= 100
    const selected = state.selectedTaskId === task.id
    const btn = el('button', {
      type: 'button',
      className: completed ? 'card card-completed' : 'card',
      'aria-current': selected ? 'true' : 'false'
    })
    btn.addEventListener('click', () => selectTask(task.id))

    const catChips = createCategoryChips(task, plan)
    if (catChips) btn.append(catChips)

    btn.append(el('div', { className: 'card-title' }, task.title))

    const meta = el('div', { className: 'card-meta' })
    if (state.groupBy !== 'status' && task.percentComplete > 0 && task.percentComplete < 100) {
      meta.append(createStatusPill(task.percentComplete))
    }
    const prio = createPriorityPill(task.priority)
    if (prio) meta.append(prio)
    const due = createDuePill(task)
    if (due) meta.append(due)
    const check = checklistProgress(task)
    if (check) {
      meta.append(el('span', { className: check.done === check.total ? 'pill pill-success' : 'pill pill-muted' }, ICONS.checkSquare(), `${check.done}/${check.total}`))
    }
    if (task.hasDescription) {
      meta.append(el('span', { className: 'pill pill-muted', title: 'Possui descrição' }, ICONS.note()))
    }
    if (meta.childNodes.length > 0) btn.append(meta)

    // Rodapé do card: contexto (plano/bucket) + avatares dos responsáveis
    const contextParts: string[] = []
    if (multiplePlans && plan?.title) contextParts.push(plan.title)
    if (state.groupBy !== 'bucket' && task.bucketName) contextParts.push(task.bucketName)

    const assignees = resolveTaskAssignees(task, snap)
    const footer = el('div', { className: 'card-footer' })
    footer.append(el('span', { className: 'card-context' }, contextParts.join(' · ') || (assignees.length === 0 ? 'Sem responsável' : '')))

    if (assignees.length > 0) {
      const stack = el('div', { className: 'avatar-stack', title: formatAssigneesSummary(assignees) })
      for (const a of assignees.slice(0, 3)) {
        const label = a.isMe ? 'Você' : a.displayName
        stack.append(el('span', { className: a.isMe ? 'avatar avatar-me' : 'avatar', title: label }, initialsOf(label)))
      }
      if (assignees.length > 3) {
        stack.append(el('span', { className: 'avatar', title: formatAssigneesSummary(assignees) }, `+${assignees.length - 3}`))
      }
      footer.append(stack)
    }

    if (contextParts.length > 0 || assignees.length > 0) btn.append(footer)
    return btn
  }

  function renderBoardView(snap: Snapshot, filtered: TaskInfo[]): void {
    const activePlans = getActivePlans(snap, state.filters.planId)
    const plansById = new Map(activePlans.map((p) => [p.id, p]))
    const multiplePlans = activePlans.length > 1
    const columns = buildBoardColumns(snap, filtered, state.groupBy, state.filters)

    if (columns.length === 0) {
      const clearAction = hasActiveFilters(state.filters)
        ? (() => {
            const b = el('button', { type: 'button', className: 'btn btn-primary' }, 'Limpar filtros')
            b.addEventListener('click', resetFilters)
            return b
          })()
        : null
      mainArea.replaceChildren(
        el(
          'div',
          { className: 'center-state' },
          el(
            'div',
            { className: 'state-card' },
            el('h2', {}, 'Nenhuma coluna para exibir'),
            el(
              'p',
              {},
              activePlans.length === 0
                ? 'Todos os planos estão ocultos no momento. Reative um plano no painel lateral Planner.'
                : 'Nenhum card ou bucket corresponde aos filtros selecionados.'
            ),
            clearAction
          )
        )
      )
      return
    }

    const scroller = el('div', { className: 'board-scroll', role: 'region', 'aria-label': 'Quadro de tarefas' })
    for (const col of columns) {
      scroller.append(renderColumn(col, snap, plansById, multiplePlans))
    }
    mainArea.replaceChildren(scroller)
  }

  function renderColumn(col: BoardColumn, snap: Snapshot, plansById: Map<string, PlanInfo>, multiplePlans: boolean): HTMLElement {
    const titleWrap = el('div', { className: 'column-title-wrap' }, el('h3', { className: 'column-title', title: col.title }, col.title))
    if (col.subtitle) titleWrap.append(el('span', { className: 'column-subtitle', title: col.subtitle }, col.subtitle))

    const header = el('div', { className: 'column-header' }, titleWrap, el('span', { className: 'pill pill-muted' }, String(col.totalCount)))
    const body = el('div', { className: 'column-body' })

    if (col.openTasks.length === 0 && col.completedTasks.length === 0) {
      const emptyBox = el('div', { className: 'column-empty' }, el('span', {}, 'Nenhum card nesta coluna'))
      if (col.id === 'status:completed' && state.filters.status === 'open') {
        const showCompletedBtn = el('button', { type: 'button', className: 'btn btn-sm' }, 'Mostrar concluídas')
        showCompletedBtn.addEventListener('click', () => {
          state.filters.status = 'all'
          renderAll()
        })
        emptyBox.append(showCompletedBtn)
      }
      body.append(emptyBox)
    } else {
      for (const t of col.openTasks) {
        body.append(renderCard(t, snap, plansById, multiplePlans))
      }
      if (col.completedTasks.length > 0) {
        const list = el('div', { className: 'completed-list' })
        for (const t of col.completedTasks) {
          list.append(renderCard(t, snap, plansById, multiplePlans))
        }
        const details = el(
          'details',
          { className: 'completed-details' },
          el('summary', {}, `Concluídas (${col.completedTasks.length})`),
          list
        )
        body.append(details)
      }
    }

    return el('section', { className: 'column', 'aria-label': col.title }, header, body)
  }

  function renderListView(snap: Snapshot, filtered: TaskInfo[]): void {
    if (filtered.length === 0) {
      const clearAction = hasActiveFilters(state.filters)
        ? (() => {
            const b = el('button', { type: 'button', className: 'btn btn-primary' }, 'Limpar filtros')
            b.addEventListener('click', resetFilters)
            return b
          })()
        : null
      mainArea.replaceChildren(
        el(
          'div',
          { className: 'center-state' },
          el(
            'div',
            { className: 'state-card' },
            el('h2', {}, 'Nenhum card encontrado'),
            el(
              'p',
              {},
              hasActiveFilters(state.filters)
                ? 'Nenhum card corresponde aos filtros ativos.'
                : 'Nenhum card disponível nos planos visíveis.'
            ),
            clearAction
          )
        )
      )
      return
    }

    const plansById = new Map(snap.plans.map((p) => [p.id, p]))
    const sorted = sortBoardTasksForList(filtered, snap, state.sortColumn, state.sortDirection)

    const columns: { key: SortColumn; label: string }[] = [
      { key: 'title', label: 'Tarefa' },
      { key: 'plan', label: 'Plano' },
      { key: 'bucket', label: 'Bucket' },
      { key: 'assignee', label: 'Responsável' },
      { key: 'status', label: 'Status' },
      { key: 'priority', label: 'Prioridade' },
      { key: 'due', label: 'Prazo' },
      { key: 'checklist', label: 'Checklist' }
    ]

    const headerRow = el('tr')
    for (const col of columns) {
      const active = state.sortColumn === col.key
      const sortAttr = active ? (state.sortDirection === 'asc' ? 'ascending' : 'descending') : 'none'
      const arrow = active ? (state.sortDirection === 'asc' ? ' ▲' : ' ▼') : ''
      const sortBtn = el('button', { type: 'button', className: 'th-sort' }, `${col.label}${arrow}`)
      sortBtn.addEventListener('click', () => {
        if (state.sortColumn === col.key) {
          state.sortDirection = state.sortDirection === 'asc' ? 'desc' : 'asc'
        } else {
          state.sortColumn = col.key
          state.sortDirection = 'asc'
        }
        renderContent()
      })
      headerRow.append(el('th', { scope: 'col', 'aria-sort': sortAttr }, sortBtn))
    }

    const tbody = el('tbody')
    for (const task of sorted) {
      const plan = plansById.get(task.planId)
      const assignees = resolveTaskAssignees(task, snap)
      const due = dueLabel(task.dueDateTime)
      const isLate = Boolean(due?.overdue && task.percentComplete < 100)
      const check = checklistProgress(task)
      const selected = state.selectedTaskId === task.id

      const tr = el('tr', { tabindex: '0', 'aria-selected': selected ? 'true' : 'false' })
      tr.addEventListener('click', () => selectTask(task.id))
      tr.addEventListener('keydown', (ev) => {
        if (ev.key === 'Enter' || ev.key === ' ') {
          ev.preventDefault()
          selectTask(task.id)
        }
      })

      const titleCell = el('td', { className: task.percentComplete >= 100 ? 'cell-title cell-title-done' : 'cell-title' }, task.title)
      const cats = createCategoryChips(task, plan)
      if (cats) {
        cats.style.marginTop = '4px'
        titleCell.append(cats)
      }

      const prioPill = createPriorityPill(task.priority) ?? el('span', { className: 'cell-muted' }, priorityLabel(task.priority))
      const dueNode = due
        ? el('span', { className: isLate ? 'pill pill-danger' : 'cell-nowrap' }, isLate ? `${due.text} (atrasada)` : due.text)
        : el('span', { className: 'cell-muted' }, '—')
      const checkNode = check
        ? el('span', { className: check.done === check.total ? 'pill pill-success' : 'pill pill-muted' }, `${check.done}/${check.total}`)
        : el('span', { className: 'cell-muted' }, '—')

      tr.append(
        titleCell,
        el('td', { className: 'cell-muted' }, plan?.title ?? '(plano não listado)'),
        el('td', { className: 'cell-muted' }, task.bucketName || 'Sem bucket'),
        el('td', {}, formatAssigneesSummary(assignees)),
        el('td', { className: 'cell-nowrap' }, createStatusPill(task.percentComplete)),
        el('td', { className: 'cell-nowrap' }, prioPill),
        el('td', { className: 'cell-nowrap' }, dueNode),
        el('td', { className: 'cell-nowrap' }, checkNode)
      )
      tbody.append(tr)
    }

    const table = el('table', { className: 'data-table', 'aria-label': 'Lista de tarefas do Planner' }, el('thead', {}, headerRow), tbody)
    mainArea.replaceChildren(el('div', { className: 'list-scroll' }, table))
  }

  function renderContent(): void {
    const snap = state.snapshot
    if (!snap) {
      mainArea.replaceChildren(
        el(
          'div',
          { className: 'center-state' },
          el(
            'div',
            { className: 'state-card' },
            el('h2', {}, 'Carregando quadro do Planner...'),
            el('div', { className: 'skeleton-line', style: 'width:85%' }),
            el('div', { className: 'skeleton-line', style: 'width:65%' }),
            el('div', { className: 'skeleton-line', style: 'width:75%' })
          )
        )
      )
      countBadge.textContent = '0 cards'
      return
    }

    if (snap.status === 'needs-setup' || snap.status === 'unauthenticated') {
      const retryBtn = el('button', { type: 'button', className: 'btn btn-primary' }, 'Verificar conexão')
      retryBtn.addEventListener('click', () => void loadSnapshot(true))
      mainArea.replaceChildren(
        el(
          'div',
          { className: 'center-state' },
          el(
            'div',
            { className: 'state-card' },
            el('h2', {}, snap.status === 'unauthenticated' ? 'Sessão do Planner expirada' : 'Conecte sua conta do Planner'),
            el(
              'p',
              {},
              snap.message ??
                'Abra o painel lateral "Planner" na barra direita do Orca para informar Client ID / Tenant ID e entrar com sua conta Microsoft.'
            ),
            el(
              'p',
              {},
              'Assim que o login for concluído no painel lateral, este quadro em tela cheia será atualizado automaticamente.'
            ),
            el('div', { className: 'drawer-actions' }, retryBtn)
          )
        )
      )
      countBadge.textContent = 'Desconectado'
      return
    }

    if (snap.fetchedAt === null) {
      const retryBtn = el('button', { type: 'button', className: 'btn btn-primary' }, 'Tentar de novo')
      retryBtn.addEventListener('click', () => void loadSnapshot(true))
      mainArea.replaceChildren(
        el(
          'div',
          { className: 'center-state' },
          el(
            'div',
            { className: 'state-card' },
            el('h2', {}, 'Não deu para ler o Planner'),
            el('p', {}, snap.message ?? 'Erro desconhecido ao consultar o Microsoft Graph.'),
            el('div', { className: 'drawer-actions' }, retryBtn)
          )
        )
      )
      countBadge.textContent = '0 cards'
      return
    }

    const filtered = filterBoardTasks(snap, state.filters)
    countBadge.textContent = filtered.length === 1 ? '1 card' : `${filtered.length} cards`

    if (state.viewMode === 'list') {
      renderListView(snap, filtered)
    } else {
      renderBoardView(snap, filtered)
    }
  }

  function renderDrawer(): void {
    drawerSlot.replaceChildren()
    const snap = state.snapshot
    const id = state.selectedTaskId
    if (!snap || !id) return
    const task = snap.tasks.find((t) => t.id === id)
    if (!task) return

    const plan = snap.plans.find((p) => p.id === task.planId)
    const detailState = state.detailsById[task.id]
    const data = detailState?.data
    const assignees = resolveTaskAssignees(task, snap)
    const dueText = formatDateBr(task.dueDateTime)
    const dueInfo = dueLabel(task.dueDateTime)
    const isLate = Boolean(dueInfo?.overdue && task.percentComplete < 100)
    const createdText = formatDateBr(task.createdDateTime)

    const refreshDetailBtn = el(
      'button',
      { type: 'button', className: 'btn btn-ghost btn-icon', title: 'Atualizar detalhes', 'aria-label': 'Atualizar detalhes', disabled: Boolean(detailState?.loading) },
      ICONS.refresh(Boolean(detailState?.loading))
    )
    refreshDetailBtn.addEventListener('click', () => void loadTaskDetails(task.id, true))

    const closeBtn = el(
      'button',
      { type: 'button', className: 'btn btn-ghost btn-icon', title: 'Fechar detalhes (Esc)', 'aria-label': 'Fechar detalhes' },
      ICONS.close()
    )
    closeBtn.addEventListener('click', closeDrawer)

    const header = el(
      'div',
      { className: 'drawer-header' },
      el('div', { className: 'drawer-header-left' }, el('span', { className: 'drawer-header-title' }, 'Detalhes do card'), el('span', { className: 'pill pill-muted' }, 'Somente leitura')),
      el('div', { className: 'drawer-actions' }, refreshDetailBtn, closeBtn)
    )

    const openWebBtn = el('button', { type: 'button', className: 'btn btn-sm' }, ICONS.external(), 'Abrir no Planner')
    openWebBtn.addEventListener('click', () => openExternalUrl(planUrl(task.planId, snap.tenantId)))

    const meta = el('dl', { className: 'meta-grid' })
    const addMeta = (label: string, content: Node | string) => {
      meta.append(el('dt', {}, label), el('dd', {}, content))
    }

    addMeta('Plano', plan ? `${plan.title}${plan.container === 'roster' ? ' (roster)' : ''}` : '(plano não listado)')
    addMeta('Bucket', task.bucketName || 'Sem bucket')

    if (assignees.length > 0) {
      const wrap = el('div', { className: 'assignee-list' })
      for (const a of assignees) {
        const display = a.isMe ? (snap.meDisplayName ? `Você (${snap.meDisplayName})` : 'Você') : a.displayName
        const avLabel = a.isMe ? 'Você' : a.displayName
        wrap.append(
          el('span', { className: 'assignee-tag' }, el('span', { className: a.isMe ? 'avatar avatar-me' : 'avatar' }, initialsOf(avLabel)), display)
        )
      }
      addMeta('Responsáveis', wrap)
    } else {
      addMeta('Responsáveis', el('span', { className: 'cell-muted' }, 'Sem responsável'))
    }

    addMeta('Status', createStatusPill(task.percentComplete))
    addMeta('Prioridade', createPriorityPill(task.priority) ?? priorityLabel(task.priority))
    if (dueText) {
      addMeta('Prazo', isLate ? el('span', { className: 'pill pill-danger' }, `${dueText} (atrasada)`) : dueText)
    }
    if (createdText) addMeta('Criada em', createdText)

    const catChips = createCategoryChips(task, plan)
    if (catChips) addMeta('Rótulos', catChips)

    const body = el(
      'div',
      { className: 'drawer-body' },
      el('h2', { className: 'drawer-task-title' }, task.title),
      el('div', { className: 'drawer-actions' }, openWebBtn),
      meta
    )

    if (detailState?.loading && !data) {
      body.append(
        el('div', { className: 'skeleton-line', style: 'width:40%' }),
        el('div', { className: 'skeleton-line', style: 'width:100%' }),
        el('div', { className: 'skeleton-line', style: 'width:85%' })
      )
    }

    if (detailState?.error) {
      const retryBtn = el('button', { type: 'button', className: 'btn btn-sm' }, 'Tentar de novo')
      retryBtn.addEventListener('click', () => void loadTaskDetails(task.id, true))
      body.append(
        el(
          'div',
          { className: 'error-box', role: 'alert' },
          el('strong', {}, 'Não deu para carregar os detalhes'),
          el('span', {}, detailState.error),
          el('div', {}, retryBtn)
        )
      )
    }

    if (data) {
      const descSection = el('section', { style: 'display:flex;flex-direction:column;gap:6px' }, el('h3', { className: 'section-heading' }, 'Descrição'))
      if (data.description) {
        descSection.append(el('div', { className: 'description-box' }, data.description))
      } else {
        descSection.append(el('span', { className: 'cell-muted' }, 'Sem descrição.'))
      }
      body.append(descSection)

      const totalCheck = data.checklist.length
      const doneCheck = data.checklist.filter((c) => c.isChecked).length
      const checkHeader = el(
        'div',
        { className: 'section-header-row' },
        el('h3', { className: 'section-heading' }, 'Checklist'),
        totalCheck > 0 ? el('span', { className: doneCheck === totalCheck ? 'pill pill-success' : 'pill pill-muted' }, `${doneCheck}/${totalCheck}`) : null
      )
      const checkSection = el('section', { style: 'display:flex;flex-direction:column;gap:6px' }, checkHeader)
      if (totalCheck > 0) {
        const ul = el('ul', { className: 'checklist-list' })
        for (const item of data.checklist) {
          const cb = el('input', { type: 'checkbox', disabled: true })
          cb.checked = item.isChecked
          ul.append(el('li', { className: 'checklist-item' }, cb, el('span', { className: item.isChecked ? 'checklist-done' : '' }, item.title)))
        }
        checkSection.append(ul)
      } else {
        checkSection.append(el('span', { className: 'cell-muted' }, 'Nenhum item de checklist.'))
      }
      body.append(checkSection)
    }

    const footer = el('div', { className: 'drawer-footer' }, 'Visualização somente leitura. Para editar este card, abra no Planner.')
    const drawer = el('aside', { className: 'drawer', role: 'region', 'aria-label': 'Detalhes do card' }, header, body, footer)
    drawerSlot.append(drawer)
  }

  function renderResults(): void {
    clearBtn.style.display = state.snapshot && hasActiveFilters(state.filters) ? 'inline-flex' : 'none'
    renderContent()
    renderDrawer()
  }

  function renderAll(): void {
    updateTopbarControls()
    renderBanner()
    renderContent()
    renderDrawer()
  }

  // Ouve mudanças do worker (novo retrato, login, troca de planos ocultos).
  orca.plugin.on('planner.changed', () => {
    void loadSnapshot(false)
  })

  // Ouve trocas de tema do Orca (as variáveis --orca-* e a classe light/dark já são atualizadas pelo shell).
  orca.on('theme', () => {
    renderAll()
  })

  // Consome o documento virtual `.planner` sem nunca aplicar edições (evita estado dirty).
  if (orca.document) {
    void orca.document.get().catch(() => {})
  }

  // Atualiza timestamp relativo periodicamente enquanto a aba estiver aberta.
  const relTimer = window.setInterval(() => {
    if (state.snapshot?.fetchedAt) {
      timestampEl.textContent = `Atualizado ${formatRelativePtBr(state.snapshot.fetchedAt)}`
    }
  }, 30_000)
  window.addEventListener('beforeunload', () => window.clearInterval(relTimer))

  renderAll()
  void loadSnapshot(false)
}

mountBoard()
