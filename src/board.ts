// Dashboard interativo em tela cheia do Microsoft Planner (v0.3.0).
// Roda no frame isolado do Orca (customEditors + newFiles): ZERO acesso à rede.
// Toda comunicação com o Microsoft Graph passa pelo worker via `orca.plugin.request`.
// Todo conteúdo de terceiros (títulos, descrições, checklists, nomes) é inserido
// exclusivamente via `textContent` ou `.value` (nunca `innerHTML`).
import type {
  AuthInfo,
  BoardPrefs,
  BucketUpdateResult,
  PlanBucket,
  PlanInfo,
  Snapshot,
  TaskDetails,
  TaskDetailsPatch,
  TaskDetailsUpdateResult,
  TaskInfo,
  TaskPatch,
  TaskUpdateResult
} from './protocol'
import {
  buildBoardColumns,
  buildCardDropPatch,
  categoryColor,
  categoryLabel,
  checklistProgress,
  compareBucketOrderHint,
  computeBucketColumnOrderHint,
  dateInputToIso,
  DEFAULT_FILTERS,
  dueLabel,
  filterBoardTasks,
  formatAssigneesSummary,
  formatDateBr,
  formatDateInput,
  formatRelativePtBr,
  getActivePlans,
  hasActiveFilters,
  hasWriteScope,
  hydrateBoardPrefs,
  initialsOf,
  listAssigneeUsers,
  listBucketOptions,
  listCategoryOptions,
  planUrl,
  priorityLabel,
  reorderIdList,
  resolveTaskAssignees,
  serializeBoardPrefs,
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

type NoticeState = {
  tone: 'success' | 'warning' | 'danger'
  text: string
}

type ActiveDrag =
  | { kind: 'card'; taskId: string; sourceColumnId: string }
  | { kind: 'column'; columnId: string; kindType: GroupBy; planId?: string; bucketId?: string; bucketEtag?: string }
  | null

interface DropdownOption {
  value: string
  label: string
  badge?: string
  colorDot?: string
  avatar?: { displayName: string; photoDataUrl?: string; isMe?: boolean }
  dividerBefore?: boolean
}

interface FilterDropdown {
  root: HTMLElement
  trigger: HTMLButtonElement
  popover: HTMLElement
  setOptions(options: DropdownOption[], currentValue: string): string
  setDisabled(disabled: boolean): void
  setVisible(visible: boolean): void
  close(): void
}

interface BoardState {
  snapshot: Snapshot | null
  authInfo: AuthInfo | null
  busy: boolean
  problem: string | null
  boardNotice: NoticeState | null
  viewMode: ViewMode
  groupBy: GroupBy
  filters: BoardFilters
  sortColumn: SortColumn
  sortDirection: SortDirection
  assigneeColumnOrder: string[]
  selectedTaskId: string | null
  detailsById: Record<string, DetailEntry>
  savingTask: boolean
  savingDetails: boolean
  modalNotice: NoticeState | null
  titleDraft: string
  descDraft: string
  newChecklistDraft: string
  draftTaskId: string | null
  draftDetailsSyncedAt: number | null
  activeDrag: ActiveDrag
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
  chevronDown: () => svgIcon(['m6 9 6 6 6-6'], 'dropdown-chevron', 13),
  check: () => svgIcon(['M20 6 9 17l-5-5'], 'dropdown-check', 13),
  note: () => svgIcon(['M14 2H6a2 2 0 0 0-2 2v16a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V8z', 'M14 2v6h6', 'M8 13h8', 'M8 17h5'], '', 12),
  checkSquare: () => svgIcon(['m9 11 3 3L22 4', 'M21 12v7a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2V5a2 2 0 0 1 2-2h11'], '', 12),
  grip: () => svgIcon(['M9 5h.01', 'M9 12h.01', 'M9 19h.01', 'M15 5h.01', 'M15 12h.01', 'M15 19h.01'], '', 12),
  sidebar: () => svgIcon(['M3 5a2 2 0 0 1 2-2h14a2 2 0 0 1 2 2v14a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2Z', 'M15 3v18'], '', 13)
}

function createAvatar(opts: { displayName: string; photoDataUrl?: string; isMe?: boolean; size?: 'sm' | 'default' | 'md' }): HTMLElement {
  const sizeClass = opts.size === 'sm' ? ' avatar-sm' : opts.size === 'md' ? ' avatar-md' : ''
  const meClass = opts.isMe ? ' avatar-me' : ''
  const initials = initialsOf(opts.displayName)
  const wrap = el('span', {
    className: `avatar${sizeClass}${meClass}`,
    title: opts.displayName,
    'data-initials': initials
  })
  if (opts.photoDataUrl && opts.photoDataUrl.startsWith('data:image/')) {
    const img = document.createElement('img')
    img.className = 'avatar-img'
    img.alt = ''
    img.src = opts.photoDataUrl
    img.addEventListener('error', () => {
      wrap.replaceChildren(document.createTextNode(initials))
    })
    wrap.append(img)
  } else {
    wrap.textContent = initials
  }
  return wrap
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
  const style = document.createElement('style')
  style.textContent = BOARD_CSS
  document.head.append(style)

  const root = document.getElementById('root') ?? document.body
  root.replaceChildren()

  const state: BoardState = {
    snapshot: null,
    authInfo: null,
    busy: false,
    problem: null,
    boardNotice: null,
    viewMode: 'board',
    groupBy: 'bucket',
    filters: { ...DEFAULT_FILTERS },
    sortColumn: 'due',
    sortDirection: 'asc',
    assigneeColumnOrder: [],
    selectedTaskId: null,
    detailsById: {},
    savingTask: false,
    savingDetails: false,
    modalNotice: null,
    titleDraft: '',
    descDraft: '',
    newChecklistDraft: '',
    draftTaskId: null,
    draftDetailsSyncedAt: null,
    activeDrag: null
  }

  let openDropdown: FilterDropdown | null = null
  const allDropdowns: FilterDropdown[] = []
  let boardNoticeTimer: number | null = null

  function showBoardNotice(notice: NoticeState | null, autoDismissMs = 5000): void {
    if (boardNoticeTimer !== null) {
      window.clearTimeout(boardNoticeTimer)
      boardNoticeTimer = null
    }
    state.boardNotice = notice
    renderBanner()
    if (notice && autoDismissMs > 0) {
      boardNoticeTimer = window.setTimeout(() => {
        state.boardNotice = null
        boardNoticeTimer = null
        renderBanner()
      }, autoDismissMs)
    }
  }

  function closeAllDropdowns(): void {
    if (openDropdown) {
      openDropdown.close()
      openDropdown = null
    }
  }

  function createFilterDropdown(config: {
    key: string
    ariaLabel: string
    triggerClass?: string
    onSelect: (value: string) => void
  }): FilterDropdown {
    let options: DropdownOption[] = []
    let value = ''
    let focusedIdx = -1
    let isOpen = false

    const triggerContent = el('span', { className: 'dropdown-trigger-content' })
    const trigger = el(
      'button',
      {
        type: 'button',
        className: config.triggerClass ? `dropdown-trigger ${config.triggerClass}` : 'dropdown-trigger',
        'aria-label': config.ariaLabel,
        'aria-haspopup': 'listbox',
        'aria-expanded': 'false',
        'data-filter': config.key
      },
      triggerContent,
      ICONS.chevronDown()
    )
    const popover = el('div', {
      className: 'dropdown-popover',
      role: 'listbox',
      'aria-label': config.ariaLabel,
      'data-popover': config.key,
      'data-open': 'false'
    })
    const wrapper = el('div', { className: 'dropdown', 'data-dropdown': config.key }, trigger, popover)

    function renderTrigger(): void {
      const selected = options.find((o) => o.value === value) ?? options[0]
      triggerContent.replaceChildren()
      if (selected?.avatar) {
        triggerContent.append(createAvatar({ ...selected.avatar, size: 'sm' }))
      } else if (selected?.colorDot) {
        const dot = el('span', { className: 'cat-dot' })
        dot.style.backgroundColor = selected.colorDot
        triggerContent.append(dot)
      }
      triggerContent.append(el('span', { className: 'dropdown-trigger-label' }, selected?.label ?? ''))
      if (selected?.badge) {
        triggerContent.append(el('span', { className: 'badge-me' }, selected.badge))
      }
    }

    function renderOptions(): void {
      popover.replaceChildren()
      options.forEach((opt, idx) => {
        if (opt.dividerBefore) popover.append(el('div', { className: 'dropdown-divider', role: 'separator' }))
        const main = el('span', { className: 'dropdown-option-main' })
        if (opt.avatar) {
          main.append(createAvatar({ ...opt.avatar, size: 'sm' }))
        } else if (opt.colorDot) {
          const dot = el('span', { className: 'cat-dot' })
          dot.style.backgroundColor = opt.colorDot
          main.append(dot)
        }
        main.append(el('span', { className: 'dropdown-option-text' }, opt.label))
        if (opt.badge) main.append(el('span', { className: 'badge-me' }, opt.badge))

        const isSelected = opt.value === value
        const btn = el(
          'button',
          {
            type: 'button',
            className: 'dropdown-option',
            role: 'option',
            'aria-selected': String(isSelected),
            'data-value': opt.value,
            'data-focused': String(idx === focusedIdx)
          },
          main,
          isSelected ? ICONS.check() : null
        )
        btn.addEventListener('click', (ev) => {
          ev.stopPropagation()
          selectOption(opt.value)
        })
        popover.append(btn)
      })
    }

    function positionPopover(): void {
      // Sempre ancora abaixo do botão; ajusta alinhamento horizontal apenas se encostar na borda direita.
      popover.setAttribute('data-align', 'left')
      const triggerRect = trigger.getBoundingClientRect()
      const availBelow = Math.max(120, Math.floor(window.innerHeight - triggerRect.bottom - 14))
      popover.style.maxHeight = `${Math.min(320, availBelow)}px`
      const popRect = popover.getBoundingClientRect()
      if (popRect.right > window.innerWidth - 8) {
        popover.setAttribute('data-align', 'right')
      }
    }

    function open(): void {
      if (trigger.disabled || isOpen) return
      closeAllDropdowns()
      isOpen = true
      focusedIdx = Math.max(0, options.findIndex((o) => o.value === value))
      renderOptions()
      popover.setAttribute('data-open', 'true')
      trigger.setAttribute('aria-expanded', 'true')
      positionPopover()
      openDropdown = api
    }

    function close(): void {
      if (!isOpen) return
      isOpen = false
      popover.setAttribute('data-open', 'false')
      trigger.setAttribute('aria-expanded', 'false')
      if (openDropdown === api) openDropdown = null
    }

    function selectOption(nextVal: string): void {
      const changed = nextVal !== value
      value = nextVal
      renderTrigger()
      close()
      trigger.focus()
      if (changed) config.onSelect(nextVal)
    }

    function moveFocus(delta: number): void {
      if (options.length === 0) return
      focusedIdx = (focusedIdx + delta + options.length) % options.length
      renderOptions()
      const btns = popover.querySelectorAll<HTMLButtonElement>('[role="option"]')
      btns[focusedIdx]?.scrollIntoView({ block: 'nearest' })
    }

    trigger.addEventListener('click', (ev) => {
      ev.stopPropagation()
      if (isOpen) close()
      else open()
    })

    wrapper.addEventListener('keydown', (ev) => {
      if (ev.key === 'Escape' && isOpen) {
        ev.preventDefault()
        ev.stopPropagation()
        close()
        trigger.focus()
      } else if (ev.key === 'ArrowDown') {
        ev.preventDefault()
        if (!isOpen) open()
        else moveFocus(1)
      } else if (ev.key === 'ArrowUp') {
        ev.preventDefault()
        if (!isOpen) open()
        else moveFocus(-1)
      } else if (ev.key === 'Enter' && isOpen && focusedIdx >= 0 && options[focusedIdx]) {
        ev.preventDefault()
        selectOption(options[focusedIdx].value)
      }
    })

    const api: FilterDropdown = {
      root: wrapper,
      trigger,
      popover,
      setOptions(nextOptions, currentValue) {
        options = nextOptions
        value = options.some((o) => o.value === currentValue) ? currentValue : options[0]?.value ?? ''
        renderTrigger()
        if (isOpen) renderOptions()
        return value
      },
      setDisabled(disabled) {
        trigger.disabled = disabled
        if (disabled) close()
      },
      setVisible(visible) {
        wrapper.style.display = visible ? 'inline-flex' : 'none'
        if (!visible) close()
      },
      close
    }
    allDropdowns.push(api)
    return api
  }

  function persistPrefs(): void {
    void orca.plugin.request('board.prefs.set', serializeBoardPrefs(state)).catch(() => {})
  }

  function canEdit(): boolean {
    if (!state.authInfo) return true
    return hasWriteScope(state.authInfo.scopes)
  }

  // Controles persistentes da barra superior
  const planDropdown = createFilterDropdown({
    key: 'plan',
    ariaLabel: 'Plano',
    triggerClass: 'dropdown-trigger-plan',
    onSelect: (val) => {
      state.filters.planId = val
      state.filters.bucket = 'all'
      state.filters.category = 'all'
      persistPrefs()
      renderAll()
    }
  })

  const countBadge = el('span', { className: 'pill pill-accent' }, '0 cards')
  const modeBadge = el('span', { className: 'pill pill-muted' }, 'Interativo')

  const boardBtn = el('button', { type: 'button', className: 'segmented-btn', 'aria-pressed': 'true' }, ICONS.board(), 'Quadro')
  const listBtn = el('button', { type: 'button', className: 'segmented-btn', 'aria-pressed': 'false' }, ICONS.list(), 'Lista')
  const viewSwitch = el('div', { className: 'segmented', role: 'group', 'aria-label': 'Visualização' }, boardBtn, listBtn)

  const groupDropdown = createFilterDropdown({
    key: 'group',
    ariaLabel: 'Agrupar por',
    onSelect: (val) => {
      state.groupBy = val as GroupBy
      persistPrefs()
      renderContent()
    }
  })
  groupDropdown.setOptions(
    [
      { value: 'bucket', label: 'Bucket' },
      { value: 'assignee', label: 'Atribuído a' },
      { value: 'status', label: 'Status' }
    ],
    state.groupBy
  )
  const groupWrap = el('div', { className: 'control-label' }, el('span', {}, 'Agrupar por'), groupDropdown.root)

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

  const assigneeDropdown = createFilterDropdown({
    key: 'assignee',
    ariaLabel: 'Filtrar por responsável',
    onSelect: (val) => {
      state.filters.assignee = val as AssigneeFilter
      persistPrefs()
      renderResults()
    }
  })

  const statusDropdown = createFilterDropdown({
    key: 'status',
    ariaLabel: 'Filtrar por status',
    onSelect: (val) => {
      state.filters.status = val as StatusFilter
      persistPrefs()
      renderResults()
    }
  })
  const STATUS_OPTIONS: DropdownOption[] = [
    { value: 'all', label: 'Todas (com concluídas)' },
    { value: 'open', label: 'Abertas' },
    { value: 'not-started', label: 'Não iniciadas' },
    { value: 'in-progress', label: 'Em andamento' },
    { value: 'overdue', label: 'Atrasadas' },
    { value: 'completed', label: 'Concluídas' }
  ]
  statusDropdown.setOptions(STATUS_OPTIONS, state.filters.status)

  const priorityDropdown = createFilterDropdown({
    key: 'priority',
    ariaLabel: 'Filtrar por prioridade',
    onSelect: (val) => {
      state.filters.priority = val as PriorityFilter
      persistPrefs()
      renderResults()
    }
  })
  const PRIORITY_OPTIONS: DropdownOption[] = [
    { value: 'all', label: 'Qualquer prioridade' },
    { value: 'urgent', label: 'Urgente' },
    { value: 'important', label: 'Urgente e importante' },
    { value: 'medium', label: 'Média' },
    { value: 'low', label: 'Baixa' }
  ]
  priorityDropdown.setOptions(PRIORITY_OPTIONS, state.filters.priority)

  const bucketDropdown = createFilterDropdown({
    key: 'bucket',
    ariaLabel: 'Filtrar por bucket',
    onSelect: (val) => {
      state.filters.bucket = val
      persistPrefs()
      renderResults()
    }
  })

  const dueDropdown = createFilterDropdown({
    key: 'due',
    ariaLabel: 'Filtrar por prazo',
    onSelect: (val) => {
      state.filters.due = val as DueFilter
      persistPrefs()
      renderResults()
    }
  })
  const DUE_OPTIONS: DropdownOption[] = [
    { value: 'all', label: 'Qualquer prazo' },
    { value: 'overdue', label: 'Atrasadas' },
    { value: 'today', label: 'Hoje' },
    { value: 'tomorrow', label: 'Amanhã' },
    { value: 'this-week', label: 'Esta semana' },
    { value: 'next-week', label: 'Próxima semana' },
    { value: 'future', label: 'Futuro' },
    { value: 'no-date', label: 'Sem data' }
  ]
  dueDropdown.setOptions(DUE_OPTIONS, state.filters.due)

  const categoryDropdown = createFilterDropdown({
    key: 'category',
    ariaLabel: 'Filtrar por rótulo',
    onSelect: (val) => {
      state.filters.category = val
      persistPrefs()
      renderResults()
    }
  })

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
        modeBadge,
        planDropdown.root,
        countBadge
      ),
      el('div', { className: 'topbar-right' }, viewSwitch, groupWrap, timestampEl, refreshBtn)
    ),
    el(
      'div',
      { className: 'filters-row' },
      searchWrap,
      assigneeDropdown.root,
      statusDropdown.root,
      priorityDropdown.root,
      bucketDropdown.root,
      dueDropdown.root,
      categoryDropdown.root,
      clearBtn
    )
  )

  const bannerSlot = el('div')
  const mainArea = el('main', { className: 'main-area' })
  const drawerSlot = el('div', { style: 'display:contents' })
  const modalSlot = el('div', { style: 'display:contents' })
  const workspace = el('div', { className: 'workspace' }, mainArea, drawerSlot)
  const shell = el('div', { className: 'app-shell' }, topbar, bannerSlot, workspace, modalSlot)
  root.append(shell)

  // Preservação de scroll durante re-renderizações reais
  function captureScroll(): { mainLeft: number; mainTop: number; cols: Map<string, number> } {
    const scroller = mainArea.querySelector<HTMLElement>('.board-scroll, .list-scroll')
    const cols = new Map<string, number>()
    mainArea.querySelectorAll<HTMLElement>('.column-body[data-col-id]').forEach((node) => {
      const id = node.dataset.colId
      if (id) cols.set(id, node.scrollTop)
    })
    return { mainLeft: scroller?.scrollLeft ?? 0, mainTop: scroller?.scrollTop ?? 0, cols }
  }

  function restoreScroll(saved: { mainLeft: number; mainTop: number; cols: Map<string, number> }): void {
    const scroller = mainArea.querySelector<HTMLElement>('.board-scroll, .list-scroll')
    if (scroller) {
      scroller.scrollLeft = saved.mainLeft
      scroller.scrollTop = saved.mainTop
    }
    mainArea.querySelectorAll<HTMLElement>('.column-body[data-col-id]').forEach((node) => {
      const id = node.dataset.colId
      if (id && saved.cols.has(id)) node.scrollTop = saved.cols.get(id)!
    })
  }

  /** Atualiza apenas o destaque de seleção in-place (ZERO reconstrução do DOM, ZERO pulo de scroll). */
  function updateSelectionHighlights(): void {
    const sel = state.selectedTaskId
    mainArea.querySelectorAll<HTMLElement>('.card[data-task-id]').forEach((card) => {
      card.setAttribute('aria-current', String(card.dataset.taskId === sel))
    })
    mainArea.querySelectorAll<HTMLElement>('tr[data-task-id]').forEach((row) => {
      row.setAttribute('aria-selected', String(row.dataset.taskId === sel))
    })
  }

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

  async function refreshAuthInfo(): Promise<void> {
    try {
      state.authInfo = (await orca.plugin.request('auth.info')) as AuthInfo
    } catch {
      // ignore
    }
  }

  async function loadTaskDetails(id: string, refresh = false): Promise<void> {
    const prev = state.detailsById[id]
    state.detailsById[id] = { loading: true, ...(prev?.data ? { data: prev.data } : {}) }
    renderOverlay()
    try {
      const data = (await orca.plugin.request('task.details', { id, refresh }, { timeoutMs: 30_000 })) as TaskDetails
      state.detailsById[id] = { loading: false, data }
      if (state.selectedTaskId === id && state.draftDetailsSyncedAt !== data.fetchedAt) {
        state.descDraft = data.description
        state.draftDetailsSyncedAt = data.fetchedAt
      }
    } catch (e: any) {
      state.detailsById[id] = {
        loading: false,
        ...(prev?.data ? { data: prev.data } : {}),
        error: e?.message ?? 'Não foi possível carregar os detalhes do card.'
      }
    }
    renderOverlay()
  }

  async function ensurePlanBuckets(planId: string): Promise<void> {
    const snap = state.snapshot
    if (!snap) return
    if ((snap.buckets ?? []).some((b) => b.planId === planId)) return
    try {
      const buckets = (await orca.plugin.request('plan.buckets', { planId }, { timeoutMs: 30_000 })) as PlanBucket[]
      if (state.snapshot && Array.isArray(buckets)) {
        state.snapshot = {
          ...state.snapshot,
          buckets: [...(state.snapshot.buckets ?? []).filter((b) => b.planId !== planId), ...buckets]
        }
        renderOverlay()
      }
    } catch {
      // ignora silenciosamente; o modal ainda permite demais edições
    }
  }

  function applyTaskLocally(updated: TaskInfo): void {
    if (!state.snapshot) return
    const tasks = state.snapshot.tasks.map((t) => (t.id === updated.id ? updated : t))
    state.snapshot = { ...state.snapshot, tasks }
  }

  function applyBucketLocally(updated: PlanBucket): void {
    if (!state.snapshot) return
    const others = (state.snapshot.buckets ?? []).filter((b) => b.id !== updated.id)
    const nextBuckets = [...others, updated]
    // Mantém ordenação por plano + orderHint
    const byPlan = new Map<string, PlanBucket[]>()
    for (const b of nextBuckets) {
      const list = byPlan.get(b.planId) ?? []
      list.push(b)
      byPlan.set(b.planId, list)
    }
    const ordered: PlanBucket[] = []
    for (const p of state.snapshot.plans) {
      const list = byPlan.get(p.id)
      if (list) {
        list.sort((a, b) => compareBucketOrderHint(a.orderHint, b.orderHint) || a.name.localeCompare(b.name, 'pt-BR') || a.id.localeCompare(b.id))
        ordered.push(...list)
        byPlan.delete(p.id)
      }
    }
    for (const list of byPlan.values()) {
      list.sort((a, b) => compareBucketOrderHint(a.orderHint, b.orderHint) || a.name.localeCompare(b.name, 'pt-BR') || a.id.localeCompare(b.id))
      ordered.push(...list)
    }
    state.snapshot = { ...state.snapshot, buckets: ordered }
  }

  async function saveTaskPatch(
    taskId: string,
    patch: TaskPatch,
    opts: { etag?: string; bucketFormatEtag?: string; surface?: 'modal' | 'board' } = {}
  ): Promise<TaskUpdateResult | null> {
    if (state.savingTask) return null
    state.savingTask = true
    if (opts.surface === 'modal') {
      state.modalNotice = null
      renderOverlay()
    }
    try {
      const curTask = state.snapshot?.tasks.find((t) => t.id === taskId)
      const etag = opts.etag ?? curTask?.etag
      const bucketFormatEtag = opts.bucketFormatEtag ?? curTask?.bucketFormatEtag
      const res = (await orca.plugin.request(
        'task.update',
        { id: taskId, ...(etag ? { etag } : {}), ...(bucketFormatEtag ? { bucketFormatEtag } : {}), patch },
        { timeoutMs: 30_000 }
      )) as TaskUpdateResult
      applyTaskLocally(res.task)
      if (state.selectedTaskId === taskId && (patch.title !== undefined || res.conflict)) {
        state.titleDraft = res.task.title
      }
      const notice: NoticeState = res.conflict
        ? { tone: 'warning', text: res.message ?? 'Conflito (409/412): dados mais recentes foram carregados do Planner.' }
        : { tone: 'success', text: 'Alteração salva no Planner.' }
      if (opts.surface === 'modal') state.modalNotice = notice
      else showBoardNotice(notice, res.conflict ? 7000 : 3000)
      renderAll()
      return res
    } catch (e: any) {
      const notice: NoticeState = { tone: 'danger', text: e?.message ?? 'Erro ao salvar alteração no Planner.' }
      if (opts.surface === 'modal') state.modalNotice = notice
      else showBoardNotice(notice, 6000)
      renderOverlay()
      return null
    } finally {
      state.savingTask = false
      renderOverlay()
    }
  }

  async function saveDetailsPatch(
    taskId: string,
    patch: TaskDetailsPatch,
    opts: { clearNewItem?: boolean } = {}
  ): Promise<void> {
    if (state.savingDetails) return
    state.savingDetails = true
    state.modalNotice = null
    renderOverlay()
    try {
      const res = (await orca.plugin.request('task.details.update', { id: taskId, patch }, { timeoutMs: 30_000 })) as TaskDetailsUpdateResult
      state.detailsById[taskId] = { loading: false, data: res.details }
      if (state.snapshot) {
        const checklistItemCount = res.details.checklist.length
        const activeChecklistItemCount = res.details.checklist.filter((c) => !c.isChecked).length
        const hasDescription = res.details.description.length > 0
        state.snapshot = {
          ...state.snapshot,
          tasks: state.snapshot.tasks.map((t) =>
            t.id === taskId ? { ...t, hasDescription, checklistItemCount, activeChecklistItemCount } : t
          )
        }
      }
      if (patch.description !== undefined || res.conflict) {
        state.descDraft = res.details.description
        state.draftDetailsSyncedAt = res.details.fetchedAt
      }
      if (opts.clearNewItem && !res.conflict) state.newChecklistDraft = ''
      state.modalNotice = res.conflict
        ? { tone: 'warning', text: res.message ?? 'Detalhes alterados no Planner. Dados mais recentes carregados.' }
        : { tone: 'success', text: 'Detalhes salvos no Planner.' }
      renderAll()
    } catch (e: any) {
      state.modalNotice = { tone: 'danger', text: e?.message ?? 'Erro ao salvar detalhes do card.' }
      renderOverlay()
    } finally {
      state.savingDetails = false
      renderOverlay()
    }
  }

  async function saveBucketOrder(bucketId: string, etag: string | undefined, orderHint: string): Promise<void> {
    try {
      const res = (await orca.plugin.request(
        'bucket.update',
        { id: bucketId, ...(etag ? { etag } : {}), patch: { orderHint } },
        { timeoutMs: 30_000 }
      )) as BucketUpdateResult
      applyBucketLocally(res.bucket)
      showBoardNotice(
        res.conflict
          ? { tone: 'warning', text: res.message ?? 'A ordem da coluna mudou no Planner. Dados recarregados.' }
          : { tone: 'success', text: 'Ordem da coluna salva no Planner.' },
        res.conflict ? 7000 : 3000
      )
      renderAll()
    } catch (e: any) {
      showBoardNotice({ tone: 'danger', text: e?.message ?? 'Não foi possível reordenar a coluna.' }, 6000)
    }
  }

  function selectTask(id: string): void {
    const task = state.snapshot?.tasks.find((t) => t.id === id)
    if (!task) return
    state.selectedTaskId = id
    if (state.draftTaskId !== id) {
      state.draftTaskId = id
      state.titleDraft = task.title
      state.newChecklistDraft = ''
      state.modalNotice = null
      const cached = state.detailsById[id]?.data
      state.descDraft = cached?.description ?? ''
      state.draftDetailsSyncedAt = cached?.fetchedAt ?? null
    }
    const entry = state.detailsById[id]
    if (!entry?.data && !entry?.loading) {
      void loadTaskDetails(id, false)
    }
    if (state.viewMode === 'board') {
      void ensurePlanBuckets(task.planId)
    }
    // Sem reconstruir mainArea -> ZERO pulo de scroll!
    updateSelectionHighlights()
    renderOverlay()
  }

  function closeOverlay(): void {
    if (!state.selectedTaskId) return
    state.selectedTaskId = null
    state.draftTaskId = null
    state.modalNotice = null
    // Sem reconstruir mainArea -> ZERO pulo de scroll!
    updateSelectionHighlights()
    renderOverlay()
  }

  function resetFilters(): void {
    state.filters = { ...DEFAULT_FILTERS, planId: state.filters.planId }
    searchInput.value = ''
    persistPrefs()
    renderAll()
  }

  async function sendToSidebar(taskId: string, surface: 'board' | 'modal' = 'board'): Promise<void> {
    try {
      await orca.plugin.request('panel.focusTask', { taskId })
      const notice: NoticeState = { tone: 'success', text: 'Card enviado para o painel lateral.' }
      if (surface === 'modal') {
        state.modalNotice = notice
        renderOverlay()
      } else {
        showBoardNotice(notice, 2500)
      }
    } catch (e: any) {
      const notice: NoticeState = { tone: 'danger', text: e?.message ?? 'Não foi possível enviar o card para o painel lateral.' }
      if (surface === 'modal') {
        state.modalNotice = notice
        renderOverlay()
      } else {
        showBoardNotice(notice, 4000)
      }
    }
  }

  function openExternalUrl(url: string): void {
    void orca.shell?.openExternal(url).catch(() => {})
  }

  // Event listeners nos controles persistentes
  boardBtn.addEventListener('click', () => {
    if (state.viewMode === 'board') return
    state.viewMode = 'board'
    persistPrefs()
    renderAll()
  })
  listBtn.addEventListener('click', () => {
    if (state.viewMode === 'list') return
    state.viewMode = 'list'
    persistPrefs()
    renderAll()
  })
  searchInput.addEventListener('input', () => {
    state.filters.query = searchInput.value
    renderResults()
  })
  clearBtn.addEventListener('click', resetFilters)
  refreshBtn.addEventListener('click', () => void loadSnapshot(true))

  document.addEventListener('click', () => {
    closeAllDropdowns()
  })
  window.addEventListener('resize', () => {
    closeAllDropdowns()
  })
  document.addEventListener('keydown', (ev) => {
    if (ev.key === 'Escape') {
      if (openDropdown) {
        closeAllDropdowns()
      } else if (state.selectedTaskId) {
        closeOverlay()
      }
    }
  })

  function updateTopbarControls(): void {
    boardBtn.setAttribute('aria-pressed', String(state.viewMode === 'board'))
    listBtn.setAttribute('aria-pressed', String(state.viewMode === 'list'))
    groupWrap.style.display = state.viewMode === 'board' ? 'inline-flex' : 'none'
    groupDropdown.setOptions(
      [
        { value: 'bucket', label: 'Bucket' },
        { value: 'assignee', label: 'Atribuído a' },
        { value: 'status', label: 'Status' }
      ],
      state.groupBy
    )

    modeBadge.textContent = canEdit() ? 'Interativo' : 'Somente leitura'
    modeBadge.className = canEdit() ? 'pill pill-accent' : 'pill pill-muted'

    refreshBtn.disabled = state.busy
    refreshIconWrap.replaceChildren(ICONS.refresh(state.busy))

    const snap = state.snapshot
    const ready = Boolean(snap && snap.fetchedAt !== null && snap.status !== 'needs-setup' && snap.status !== 'unauthenticated')
    planDropdown.setDisabled(!ready)
    groupDropdown.setDisabled(!ready)
    searchInput.disabled = !ready
    assigneeDropdown.setDisabled(!ready)
    statusDropdown.setDisabled(!ready)
    priorityDropdown.setDisabled(!ready)
    bucketDropdown.setDisabled(!ready)
    dueDropdown.setDisabled(!ready)
    categoryDropdown.setDisabled(!ready)

    if (snap && ready) {
      const shownPlans = snap.plans.filter((p) => p.shown)
      const planOptions: DropdownOption[] = [
        { value: 'all', label: `Todos os planos visíveis (${shownPlans.length})` },
        ...shownPlans.map((p) => ({
          value: p.id,
          label: `${p.title}${p.container === 'roster' ? ' (roster)' : ''} (${p.total ?? p.mine})`
        }))
      ]
      state.filters.planId = planDropdown.setOptions(planOptions, state.filters.planId)

      const users = listAssigneeUsers(snap, state.filters.planId)
      const assigneeOptions: DropdownOption[] = [
        { value: 'all', label: 'Todos os responsáveis' },
        { value: 'mine-or-unassigned', label: 'Meus e sem responsável' },
        { value: 'mine', label: 'Só meus' },
        { value: 'unassigned', label: 'Sem responsável' },
        ...users.map((u, idx) => ({
          value: `user:${u.id}`,
          label: u.displayName,
          ...(u.isMe ? { badge: 'Você' } : {}),
          avatar: { displayName: u.displayName, photoDataUrl: u.photoDataUrl, isMe: u.isMe },
          dividerBefore: idx === 0
        }))
      ]
      state.filters.assignee = assigneeDropdown.setOptions(assigneeOptions, state.filters.assignee) as AssigneeFilter

      const bucketOpts: DropdownOption[] = [
        { value: 'all', label: 'Todos os buckets' },
        ...listBucketOptions(snap, state.filters.planId).map((b) => ({ value: b.value, label: b.label }))
      ]
      state.filters.bucket = bucketDropdown.setOptions(bucketOpts, state.filters.bucket)

      const catOpts = listCategoryOptions(snap, state.filters.planId)
      if (catOpts.length > 0) {
        categoryDropdown.setVisible(true)
        state.filters.category = categoryDropdown.setOptions(
          [
            { value: 'all', label: 'Todos os rótulos' },
            ...catOpts.map((c) => ({ value: c.key, label: c.label, colorDot: c.color }))
          ],
          state.filters.category
        )
      } else {
        categoryDropdown.setVisible(false)
        state.filters.category = 'all'
      }

      timestampEl.textContent = snap.fetchedAt ? `Atualizado ${formatRelativePtBr(snap.fetchedAt)}` : ''
    } else {
      planDropdown.setOptions([{ value: 'all', label: 'Todos os planos visíveis' }], 'all')
      assigneeDropdown.setOptions([{ value: 'all', label: 'Todos os responsáveis' }], 'all')
      bucketDropdown.setOptions([{ value: 'all', label: 'Todos os buckets' }], 'all')
      categoryDropdown.setVisible(false)
      timestampEl.textContent = ''
    }

    statusDropdown.setOptions(STATUS_OPTIONS, state.filters.status)
    priorityDropdown.setOptions(PRIORITY_OPTIONS, state.filters.priority)
    dueDropdown.setOptions(DUE_OPTIONS, state.filters.due)
    clearBtn.style.display = ready && hasActiveFilters(state.filters) ? 'inline-flex' : 'none'
  }

  function renderBanner(): void {
    bannerSlot.replaceChildren()
    if (state.problem) {
      const retryBtn = el('button', { type: 'button', className: 'btn btn-sm' }, 'Tentar de novo')
      retryBtn.addEventListener('click', () => void loadSnapshot(true))
      bannerSlot.append(
        el('div', { className: 'banner banner-danger', role: 'alert' }, el('span', { className: 'banner-text' }, state.problem), retryBtn)
      )
      return
    }
    if (state.boardNotice) {
      const cls =
        state.boardNotice.tone === 'danger'
          ? 'banner banner-danger'
          : state.boardNotice.tone === 'success'
            ? 'banner banner-success'
            : 'banner'
      const dismissBtn = el('button', { type: 'button', className: 'btn btn-ghost btn-sm', 'aria-label': 'Fechar aviso' }, ICONS.close())
      dismissBtn.addEventListener('click', () => showBoardNotice(null, 0))
      bannerSlot.append(
        el('div', { className: cls, role: state.boardNotice.tone === 'danger' ? 'alert' : 'status' }, el('span', { className: 'banner-text' }, state.boardNotice.text), dismissBtn)
      )
      return
    }
    const snap = state.snapshot
    if (snap && snap.fetchedAt !== null && snap.status !== 'ready') {
      const retryBtn = el('button', { type: 'button', className: 'btn btn-sm' }, 'Tentar novamente')
      retryBtn.addEventListener('click', () => void loadSnapshot(true))
      bannerSlot.append(
        el('div', { className: 'banner', role: 'status' }, el('span', { className: 'banner-text' }, `Mostrando a cópia local. ${snap.message ?? ''}`), retryBtn)
      )
    }
  }

  function clearDragVisuals(): void {
    mainArea.querySelectorAll('.drop-target, .drop-before, .drop-after, .col-drop-before, .col-drop-after, .dragging').forEach((n) => {
      n.classList.remove('drop-target', 'drop-before', 'drop-after', 'col-drop-before', 'col-drop-after', 'dragging')
    })
  }

  function renderCard(
    task: TaskInfo,
    col: BoardColumn,
    snap: Snapshot,
    plansById: Map<string, PlanInfo>,
    multiplePlans: boolean
  ): HTMLElement {
    const plan = plansById.get(task.planId)
    const completed = task.percentComplete >= 100
    const selected = state.selectedTaskId === task.id
    const draggable = canEdit() && !completed
    const btn = el('div', {
      role: 'button',
      tabindex: '0',
      className: completed ? 'card card-completed' : 'card',
      'aria-current': selected ? 'true' : 'false',
      'data-task-id': task.id,
      'data-col-id': col.id,
      draggable: draggable ? 'true' : undefined
    })
    btn.addEventListener('click', () => selectTask(task.id))
    btn.addEventListener('keydown', (ev) => {
      if (ev.target !== btn) return
      if (ev.key === 'Enter' || ev.key === ' ') {
        ev.preventDefault()
        selectTask(task.id)
      }
    })

    if (draggable) {
      btn.addEventListener('dragstart', (ev) => {
        ev.stopPropagation()
        state.activeDrag = { kind: 'card', taskId: task.id, sourceColumnId: col.id }
        btn.classList.add('dragging')
        if (ev.dataTransfer) {
          ev.dataTransfer.effectAllowed = 'move'
          ev.dataTransfer.setData('text/plain', `card:${task.id}:${col.id}`)
        }
      })
      btn.addEventListener('dragend', () => {
        state.activeDrag = null
        clearDragVisuals()
      })
    }

    // Reordenação vertical dentro de Bucket ao arrastar um card sobre outro card
    if (col.kind === 'bucket' && !completed) {
      btn.addEventListener('dragover', (ev) => {
        if (state.activeDrag?.kind !== 'card' || state.activeDrag.taskId === task.id) return
        ev.preventDefault()
        ev.stopPropagation()
        const rect = btn.getBoundingClientRect()
        const after = ev.clientY > rect.top + rect.height / 2
        btn.classList.toggle('drop-before', !after)
        btn.classList.toggle('drop-after', after)
      })
      btn.addEventListener('dragleave', () => {
        btn.classList.remove('drop-before', 'drop-after')
      })
      btn.addEventListener('drop', (ev) => {
        if (state.activeDrag?.kind !== 'card' || state.activeDrag.taskId === task.id) return
        ev.preventDefault()
        ev.stopPropagation()
        const draggedId = state.activeDrag.taskId
        const sourceColumnId = state.activeDrag.sourceColumnId
        const rect = btn.getBoundingClientRect()
        const after = ev.clientY > rect.top + rect.height / 2
        state.activeDrag = null
        clearDragVisuals()

        const draggedTask = state.snapshot?.tasks.find((t) => t.id === draggedId)
        if (!draggedTask || !state.snapshot) return
        const siblings = col.openTasks.filter((t) => t.id !== draggedId)
        const targetSibIdx = siblings.findIndex((t) => t.id === task.id)
        const targetIndex = targetSibIdx < 0 ? siblings.length : targetSibIdx + (after ? 1 : 0)
        const result = buildCardDropPatch({ task: draggedTask, targetColumn: col, sourceColumnId, targetIndex, snapshot: state.snapshot })
        if (!result) return
        if ('error' in result) {
          showBoardNotice({ tone: 'warning', text: result.error }, 5000)
          return
        }
        void saveTaskPatch(draggedTask.id, result.patch, {
          etag: draggedTask.etag,
          bucketFormatEtag: draggedTask.bucketFormatEtag,
          surface: 'board'
        })
      })
    }

    const catChips = createCategoryChips(task, plan)
    if (catChips) btn.append(catChips)

    const sendSidebarBtn = el(
      'button',
      {
        type: 'button',
        className: 'card-sidebar-btn',
        title: 'Enviar para o painel lateral',
        'aria-label': 'Enviar para o painel lateral',
        'data-action': 'send-to-sidebar'
      },
      ICONS.sidebar()
    )
    sendSidebarBtn.addEventListener('click', (ev) => {
      ev.stopPropagation()
      void sendToSidebar(task.id, 'board')
    })
    sendSidebarBtn.addEventListener('keydown', (ev) => {
      ev.stopPropagation()
    })
    btn.append(el('div', { className: 'card-head' }, el('div', { className: 'card-title' }, task.title), sendSidebarBtn))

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

    const contextParts: string[] = []
    if (multiplePlans && plan?.title) contextParts.push(plan.title)
    if (state.groupBy !== 'bucket' && task.bucketName) contextParts.push(task.bucketName)

    const assignees = resolveTaskAssignees(task, snap)
    const footer = el('div', { className: 'card-footer' })
    footer.append(el('span', { className: 'card-context' }, contextParts.join(' · ') || (assignees.length === 0 ? 'Sem responsável' : '')))

    if (assignees.length > 0) {
      const stack = el('div', { className: 'avatar-stack', title: formatAssigneesSummary(assignees) })
      for (const a of assignees.slice(0, 3)) {
        stack.append(createAvatar({ displayName: a.displayName, photoDataUrl: a.photoDataUrl, isMe: a.isMe }))
      }
      if (assignees.length > 3) {
        stack.append(el('span', { className: 'avatar', title: formatAssigneesSummary(assignees) }, `+${assignees.length - 3}`))
      }
      footer.append(stack)
    }

    if (contextParts.length > 0 || assignees.length > 0) btn.append(footer)
    return btn
  }

  function handleColumnDrop(drag: Extract<NonNullable<ActiveDrag>, { kind: 'column' }>, targetCol: BoardColumn, placeAfter: boolean, columns: BoardColumn[]): void {
    const snap = state.snapshot
    if (!snap || drag.columnId === targetCol.id) return

    if (drag.kindType === 'assignee' && targetCol.kind === 'assignee') {
      const ids = columns.map((c) => c.id)
      const next = reorderIdList(ids, drag.columnId, targetCol.id, placeAfter)
      if (!next) return
      state.assigneeColumnOrder = next
      persistPrefs()
      renderContent()
      return
    }

    if (drag.kindType === 'bucket' && targetCol.kind === 'bucket') {
      if (!drag.bucketId || !targetCol.bucketId) return
      if (drag.planId && targetCol.planId && drag.planId !== targetCol.planId) {
        showBoardNotice({ tone: 'warning', text: 'Só é possível reorganizar colunas dentro do mesmo plano.' }, 5000)
        return
      }
      const planBuckets = (snap.buckets ?? []).filter((b) => b.planId === drag.planId)
      const orderHint = computeBucketColumnOrderHint(planBuckets, drag.bucketId, targetCol.bucketId, placeAfter)
      if (!orderHint) return
      void saveBucketOrder(drag.bucketId, drag.bucketEtag, orderHint)
    }
  }

  function renderBoardView(snap: Snapshot, filtered: TaskInfo[]): void {
    const activePlans = getActivePlans(snap, state.filters.planId)
    const plansById = new Map(activePlans.map((p) => [p.id, p]))
    const multiplePlans = activePlans.length > 1
    const columns = buildBoardColumns(snap, filtered, state.groupBy, state.filters, state.assigneeColumnOrder)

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
      scroller.append(renderColumn(col, columns, snap, plansById, multiplePlans))
    }
    mainArea.replaceChildren(scroller)
  }

  function renderColumn(
    col: BoardColumn,
    allColumns: BoardColumn[],
    snap: Snapshot,
    plansById: Map<string, PlanInfo>,
    multiplePlans: boolean
  ): HTMLElement {
    const canDragColumn = (col.kind === 'bucket' && Boolean(col.bucketId) && canEdit()) || col.kind === 'assignee'

    const titleLine = el('div', { className: 'column-title-line' }, el('h3', { className: 'column-title', title: col.title }, col.title))
    if (col.badge) {
      titleLine.append(el('span', { className: 'badge-me' }, col.badge))
    }
    const titleWrap = el('div', { className: 'column-title-wrap' }, titleLine)
    if (col.subtitle) titleWrap.append(el('span', { className: 'column-subtitle', title: col.subtitle }, col.subtitle))

    const headerLeft = el('div', { className: 'column-header-left' })
    if (canDragColumn) headerLeft.append(ICONS.grip())
    if (col.kind === 'assignee' && !col.isUnassigned) {
      headerLeft.append(createAvatar({ displayName: col.title, photoDataUrl: col.photoDataUrl, isMe: col.isMe, size: 'md' }))
    }
    headerLeft.append(titleWrap)

    const header = el(
      'div',
      {
        className: 'column-header',
        draggable: canDragColumn ? 'true' : undefined,
        title: canDragColumn ? 'Arraste para reorganizar a coluna' : undefined
      },
      headerLeft,
      el('span', { className: 'pill pill-muted' }, String(col.totalCount))
    )

    const body = el('div', { className: 'column-body', 'data-col-id': col.id })
    const section = el(
      'section',
      {
        className: 'column',
        'aria-label': col.title,
        'data-col-id': col.id,
        'data-col-kind': col.kind,
        ...(col.bucketId ? { 'data-bucket-id': col.bucketId } : {})
      },
      header,
      body
    )

    if (canDragColumn) {
      header.addEventListener('dragstart', (ev) => {
        state.activeDrag = {
          kind: 'column',
          columnId: col.id,
          kindType: col.kind,
          planId: col.planId,
          bucketId: col.bucketId,
          bucketEtag: col.bucketEtag
        }
        section.classList.add('dragging')
        if (ev.dataTransfer) {
          ev.dataTransfer.effectAllowed = 'move'
          ev.dataTransfer.setData('text/plain', `col:${col.id}`)
        }
      })
      header.addEventListener('dragend', () => {
        state.activeDrag = null
        clearDragVisuals()
      })
    }

    // Drag-over e Drop na coluna (suporta tanto cards quanto reordenação de colunas)
    section.addEventListener('dragover', (ev) => {
      if (!state.activeDrag) return
      if (state.activeDrag.kind === 'column') {
        if (state.activeDrag.columnId === col.id || state.activeDrag.kindType !== col.kind) return
        ev.preventDefault()
        const rect = section.getBoundingClientRect()
        const after = ev.clientX > rect.left + rect.width / 2
        section.classList.toggle('col-drop-before', !after)
        section.classList.toggle('col-drop-after', after)
        return
      }
      if (state.activeDrag.kind === 'card') {
        ev.preventDefault()
        section.classList.add('drop-target')
      }
    })
    section.addEventListener('dragleave', (ev) => {
      if (!section.contains(ev.relatedTarget as Node | null)) {
        section.classList.remove('drop-target', 'col-drop-before', 'col-drop-after')
      }
    })
    section.addEventListener('drop', (ev) => {
      if (!state.activeDrag) return
      ev.preventDefault()
      const drag = state.activeDrag
      const rect = section.getBoundingClientRect()
      const after = ev.clientX > rect.left + rect.width / 2
      state.activeDrag = null
      clearDragVisuals()

      if (drag.kind === 'column') {
        handleColumnDrop(drag, col, after, allColumns)
        return
      }
      const draggedTask = state.snapshot?.tasks.find((t) => t.id === drag.taskId)
      if (!draggedTask || !state.snapshot) return
      const result = buildCardDropPatch({
        task: draggedTask,
        targetColumn: col,
        sourceColumnId: drag.sourceColumnId,
        snapshot: state.snapshot
      })
      if (!result) return
      if ('error' in result) {
        showBoardNotice({ tone: 'warning', text: result.error }, 5000)
        return
      }
      void saveTaskPatch(draggedTask.id, result.patch, {
        etag: draggedTask.etag,
        bucketFormatEtag: draggedTask.bucketFormatEtag,
        surface: 'board'
      })
    })

    if (col.openTasks.length === 0 && col.completedTasks.length === 0) {
      const emptyBox = el('div', { className: 'column-empty' }, el('span', {}, 'Nenhum card nesta coluna'))
      if (col.id === 'status:completed' && state.filters.status === 'open') {
        const showCompletedBtn = el('button', { type: 'button', className: 'btn btn-sm' }, 'Mostrar concluídas')
        showCompletedBtn.addEventListener('click', () => {
          state.filters.status = 'all'
          persistPrefs()
          renderAll()
        })
        emptyBox.append(showCompletedBtn)
      }
      body.append(emptyBox)
    } else {
      for (const t of col.openTasks) {
        body.append(renderCard(t, col, snap, plansById, multiplePlans))
      }
      if (col.completedTasks.length > 0) {
        const list = el('div', { className: 'completed-list' })
        for (const t of col.completedTasks) {
          list.append(renderCard(t, col, snap, plansById, multiplePlans))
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

    return section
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
        persistPrefs()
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

      const tr = el('tr', { tabindex: '0', 'aria-selected': selected ? 'true' : 'false', 'data-task-id': task.id })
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

      const assigneeCell = el('td')
      if (assignees.length > 0) {
        const wrap = el('span', { className: 'cell-assignees' })
        wrap.append(createAvatar({ displayName: assignees[0].displayName, photoDataUrl: assignees[0].photoDataUrl, isMe: assignees[0].isMe, size: 'sm' }))
        wrap.append(el('span', {}, formatAssigneesSummary(assignees)))
        assigneeCell.append(wrap)
      } else {
        assigneeCell.append(el('span', { className: 'cell-muted' }, 'Sem responsável'))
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
        assigneeCell,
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
    const savedScroll = captureScroll()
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
    restoreScroll(savedScroll)
  }

  /** Modo Quadro: Modal centralizado estilo Planner web (com edição via ETag If-Match). */
  function renderModal(snap: Snapshot, task: TaskInfo): void {
    const plan = snap.plans.find((p) => p.id === task.planId)
    const detailState = state.detailsById[task.id]
    const data = detailState?.data
    const assignees = resolveTaskAssignees(task, snap)
    const createdText = formatDateBr(task.createdDateTime)
    const editable = canEdit()
    const planBuckets = (snap.buckets ?? []).filter((b) => b.planId === task.planId)

    const backdrop = el('div', { className: 'modal-backdrop', 'data-testid': 'card-modal-backdrop' })
    backdrop.addEventListener('click', (ev) => {
      if (ev.target === backdrop) closeOverlay()
    })

    const refreshDetailBtn = el(
      'button',
      {
        type: 'button',
        className: 'btn btn-ghost btn-icon',
        title: 'Atualizar detalhes',
        'aria-label': 'Atualizar detalhes',
        disabled: Boolean(detailState?.loading)
      },
      ICONS.refresh(Boolean(detailState?.loading))
    )
    refreshDetailBtn.addEventListener('click', () => void loadTaskDetails(task.id, true))

    const openWebBtn = el('button', { type: 'button', className: 'btn btn-sm' }, ICONS.external(), 'Abrir no Planner')
    openWebBtn.addEventListener('click', () => openExternalUrl(planUrl(task.planId, snap.tenantId)))

    const sendSidebarModalBtn = el(
      'button',
      {
        type: 'button',
        className: 'btn btn-ghost btn-icon',
        title: 'Enviar para o painel lateral',
        'aria-label': 'Enviar para o painel lateral',
        'data-action': 'send-to-sidebar'
      },
      ICONS.sidebar()
    )
    sendSidebarModalBtn.addEventListener('click', () => void sendToSidebar(task.id, 'modal'))

    const closeBtn = el(
      'button',
      { type: 'button', className: 'btn btn-ghost btn-icon', title: 'Fechar (Esc)', 'aria-label': 'Fechar modal' },
      ICONS.close()
    )
    closeBtn.addEventListener('click', closeOverlay)

    const header = el(
      'div',
      { className: 'modal-header' },
      el(
        'div',
        { className: 'modal-plan-crumb' },
        ICONS.layers(),
        el('span', { className: 'modal-plan-name' }, plan ? `${plan.title}${plan.container === 'roster' ? ' (roster)' : ''}` : '(plano não listado)')
      ),
      el('div', { className: 'drawer-actions' }, openWebBtn, sendSidebarModalBtn, refreshDetailBtn, closeBtn)
    )

    const body = el('div', { className: 'modal-body' })

    if (!editable) {
      body.append(
        el(
          'div',
          { className: 'modal-notice modal-notice-warning', role: 'status' },
          'Sessão atual somente leitura (Tasks.Read). Reconecte no painel lateral "Planner" para habilitar edições com Tasks.ReadWrite.'
        )
      )
    }

    if (state.modalNotice) {
      body.append(
        el(
          'div',
          {
            className: `modal-notice modal-notice-${state.modalNotice.tone}`,
            role: state.modalNotice.tone === 'danger' ? 'alert' : 'status',
            'data-testid': 'modal-notice'
          },
          state.modalNotice.text
        )
      )
    }

    // Título editável
    const titleInput = el('input', {
      type: 'text',
      className: 'modal-title-input',
      'aria-label': 'Título do card',
      disabled: !editable || state.savingTask
    })
    titleInput.value = state.titleDraft
    const saveTitleBtn = el(
      'button',
      {
        type: 'button',
        className: 'btn btn-primary btn-sm',
        disabled: !editable || state.savingTask || !state.titleDraft.trim() || state.titleDraft.trim() === task.title
      },
      'Salvar título'
    )
    saveTitleBtn.style.display = state.titleDraft.trim() !== task.title ? 'inline-flex' : 'none'
    titleInput.addEventListener('input', () => {
      state.titleDraft = titleInput.value
      const dirty = state.titleDraft.trim() !== task.title
      saveTitleBtn.style.display = dirty ? 'inline-flex' : 'none'
      saveTitleBtn.disabled = !editable || state.savingTask || !state.titleDraft.trim() || !dirty
    })
    const commitTitle = () => {
      const next = state.titleDraft.trim()
      if (!editable || !next || next === task.title) return
      void saveTaskPatch(task.id, { title: next }, { etag: task.etag, surface: 'modal' })
    }
    titleInput.addEventListener('keydown', (ev) => {
      if (ev.key === 'Enter') {
        ev.preventDefault()
        commitTitle()
      }
    })
    saveTitleBtn.addEventListener('click', commitTitle)
    body.append(el('div', { className: 'modal-title-row' }, titleInput, saveTitleBtn))

    const submeta = el('div', { className: 'modal-submeta' })
    if (createdText) submeta.append(el('span', {}, `Criada em ${createdText}`))
    const catChips = createCategoryChips(task, plan)
    if (catChips) submeta.append(catChips)
    if (submeta.childNodes.length > 0) body.append(submeta)

    // Responsáveis com foto/iniciais
    const assigneesWrap = el('div', { className: 'assignee-list' })
    if (assignees.length > 0) {
      for (const a of assignees) {
        assigneesWrap.append(
          el(
            'span',
            { className: 'assignee-tag' },
            createAvatar({ displayName: a.displayName, photoDataUrl: a.photoDataUrl, isMe: a.isMe, size: 'sm' }),
            el('span', {}, a.displayName),
            a.isMe ? el('span', { className: 'badge-me' }, 'Você') : null
          )
        )
      }
    } else {
      assigneesWrap.append(el('span', { className: 'cell-muted' }, 'Sem responsável'))
    }
    body.append(el('div', { className: 'field-group' }, el('span', { className: 'field-label' }, 'Responsáveis'), assigneesWrap))

    // Grid 2 colunas (Status, Prioridade, Bucket, Data de início, Data de conclusão)
    const statusSel = el('select', { className: 'field-select', 'aria-label': 'Status do card', disabled: !editable || state.savingTask })
    for (const opt of [
      { value: '0', label: 'Não iniciada' },
      { value: '50', label: 'Em andamento' },
      { value: '100', label: 'Concluída' }
    ]) {
      const o = document.createElement('option')
      o.value = opt.value
      o.textContent = opt.label
      statusSel.append(o)
    }
    statusSel.value = task.percentComplete >= 100 ? '100' : task.percentComplete > 0 ? '50' : '0'
    statusSel.addEventListener('change', () => {
      const nextPct = Number(statusSel.value) as 0 | 50 | 100
      void saveTaskPatch(task.id, { percentComplete: nextPct }, { etag: task.etag, surface: 'modal' })
    })

    const prioSel = el('select', { className: 'field-select', 'aria-label': 'Prioridade do card', disabled: !editable || state.savingTask })
    for (const opt of [
      { value: '1', label: 'Urgente' },
      { value: '3', label: 'Importante' },
      { value: '5', label: 'Média' },
      { value: '9', label: 'Baixa' }
    ]) {
      const o = document.createElement('option')
      o.value = opt.value
      o.textContent = opt.label
      prioSel.append(o)
    }
    prioSel.value = [1, 3, 5, 9].includes(task.priority) ? String(task.priority) : '5'
    prioSel.addEventListener('change', () => {
      void saveTaskPatch(task.id, { priority: Number(prioSel.value) }, { etag: task.etag, surface: 'modal' })
    })

    const bucketSel = el('select', {
      className: 'field-select',
      'aria-label': 'Bucket do card',
      disabled: !editable || state.savingTask || planBuckets.length === 0
    })
    if (planBuckets.length > 0) {
      for (const b of planBuckets) {
        const o = document.createElement('option')
        o.value = b.id
        o.textContent = b.name || '(sem nome)'
        bucketSel.append(o)
      }
      if (task.bucketId && planBuckets.some((b) => b.id === task.bucketId)) bucketSel.value = task.bucketId
    } else {
      const o = document.createElement('option')
      o.value = ''
      o.textContent = task.bucketName || 'Sem bucket'
      bucketSel.append(o)
    }
    bucketSel.addEventListener('change', () => {
      if (bucketSel.value && bucketSel.value !== task.bucketId) {
        void saveTaskPatch(task.id, { bucketId: bucketSel.value }, { etag: task.etag, surface: 'modal' })
      }
    })

    const startInput = el('input', {
      type: 'date',
      className: 'field-input',
      'aria-label': 'Data de início',
      disabled: !editable || state.savingTask
    })
    startInput.value = formatDateInput(task.startDateTime)
    startInput.addEventListener('change', () => {
      const iso = dateInputToIso(startInput.value)
      void saveTaskPatch(task.id, { startDateTime: iso }, { etag: task.etag, surface: 'modal' })
    })
    const clearStartBtn = el(
      'button',
      {
        type: 'button',
        className: 'btn btn-ghost btn-sm',
        title: 'Limpar data de início',
        disabled: !editable || state.savingTask || !task.startDateTime
      },
      ICONS.close()
    )
    clearStartBtn.addEventListener('click', () => {
      void saveTaskPatch(task.id, { startDateTime: null }, { etag: task.etag, surface: 'modal' })
    })

    const dueInput = el('input', {
      type: 'date',
      className: 'field-input',
      'aria-label': 'Data de conclusão',
      disabled: !editable || state.savingTask
    })
    dueInput.value = formatDateInput(task.dueDateTime)
    dueInput.addEventListener('change', () => {
      const iso = dateInputToIso(dueInput.value)
      void saveTaskPatch(task.id, { dueDateTime: iso }, { etag: task.etag, surface: 'modal' })
    })
    const clearDueBtn = el(
      'button',
      {
        type: 'button',
        className: 'btn btn-ghost btn-sm',
        title: 'Limpar data de conclusão',
        disabled: !editable || state.savingTask || !task.dueDateTime
      },
      ICONS.close()
    )
    clearDueBtn.addEventListener('click', () => {
      void saveTaskPatch(task.id, { dueDateTime: null }, { etag: task.etag, surface: 'modal' })
    })

    body.append(
      el(
        'div',
        { className: 'modal-grid' },
        el('label', { className: 'field-group' }, el('span', { className: 'field-label' }, 'Status'), statusSel),
        el('label', { className: 'field-group' }, el('span', { className: 'field-label' }, 'Prioridade'), prioSel),
        el(
          'div',
          { className: 'field-group' },
          el('span', { className: 'field-label' }, 'Data de início'),
          el('div', { className: 'date-field-row' }, startInput, clearStartBtn)
        ),
        el(
          'div',
          { className: 'field-group' },
          el('span', { className: 'field-label' }, 'Data de conclusão'),
          el('div', { className: 'date-field-row' }, dueInput, clearDueBtn)
        ),
        el('label', { className: 'field-group field-group-full' }, el('span', { className: 'field-label' }, 'Bucket'), bucketSel)
      )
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
      // Anotações (texto puro) com Salvar / Descartar
      const descArea = el('textarea', {
        className: 'field-textarea',
        'aria-label': 'Anotações',
        placeholder: 'Adicione anotações em texto puro...',
        disabled: !editable || state.savingDetails
      })
      descArea.value = state.descDraft
      const saveDescBtn = el('button', { type: 'button', className: 'btn btn-primary btn-sm', disabled: state.savingDetails }, 'Salvar anotações')
      const discardDescBtn = el('button', { type: 'button', className: 'btn btn-ghost btn-sm', disabled: state.savingDetails }, 'Descartar')
      const descActions = el('div', { className: 'drawer-actions' }, saveDescBtn, discardDescBtn)
      descActions.style.display = editable && state.descDraft !== data.description ? 'flex' : 'none'

      descArea.addEventListener('input', () => {
        state.descDraft = descArea.value
        descActions.style.display = editable && state.descDraft !== data.description ? 'flex' : 'none'
      })
      saveDescBtn.addEventListener('click', () => {
        void saveDetailsPatch(task.id, { description: state.descDraft })
      })
      discardDescBtn.addEventListener('click', () => {
        state.descDraft = data.description
        descArea.value = data.description
        descActions.style.display = 'none'
      })

      body.append(
        el(
          'section',
          { style: 'display:flex;flex-direction:column;gap:6px' },
          el('h3', { className: 'section-heading' }, 'Anotações'),
          descArea,
          descActions
        )
      )

      // Lista de verificação interativa
      const totalCheck = data.checklist.length
      const doneCheck = data.checklist.filter((c) => c.isChecked).length
      const checkHeader = el(
        'div',
        { className: 'section-header-row' },
        el('h3', { className: 'section-heading' }, 'Lista de verificação'),
        totalCheck > 0 ? el('span', { className: doneCheck === totalCheck ? 'pill pill-success' : 'pill pill-muted' }, `${doneCheck}/${totalCheck}`) : null
      )
      const checkSection = el('section', { style: 'display:flex;flex-direction:column;gap:8px' }, checkHeader)
      if (totalCheck > 0) {
        const ul = el('ul', { className: 'checklist-list' })
        for (const item of data.checklist) {
          const cb = el('input', {
            type: 'checkbox',
            disabled: !editable || state.savingDetails,
            'aria-label': item.title
          })
          cb.checked = item.isChecked
          cb.addEventListener('change', () => {
            void saveDetailsPatch(task.id, { checklistItems: [{ id: item.id, isChecked: cb.checked }] })
          })
          const removeBtn = editable
            ? el(
                'button',
                {
                  type: 'button',
                  className: 'btn btn-ghost btn-sm',
                  title: 'Remover item',
                  'aria-label': `Remover ${item.title}`,
                  disabled: state.savingDetails
                },
                ICONS.close()
              )
            : null
          removeBtn?.addEventListener('click', () => {
            void saveDetailsPatch(task.id, { checklistItems: [{ id: item.id, delete: true }] })
          })
          ul.append(
            el(
              'li',
              { className: 'checklist-item' },
              cb,
              el('span', { className: item.isChecked ? 'checklist-text checklist-done' : 'checklist-text' }, item.title),
              removeBtn
            )
          )
        }
        checkSection.append(ul)
      } else {
        checkSection.append(el('span', { className: 'cell-muted' }, 'Nenhum item na lista de verificação.'))
      }

      if (editable) {
        const newInput = el('input', {
          type: 'text',
          className: 'field-input',
          placeholder: 'Adicionar um item...',
          'aria-label': 'Novo item da lista de verificação',
          disabled: state.savingDetails
        })
        newInput.value = state.newChecklistDraft
        const addBtn = el(
          'button',
          { type: 'button', className: 'btn btn-sm', disabled: state.savingDetails || !state.newChecklistDraft.trim() },
          'Adicionar'
        )
        newInput.addEventListener('input', () => {
          state.newChecklistDraft = newInput.value
          addBtn.disabled = state.savingDetails || !state.newChecklistDraft.trim()
        })
        const submitNewItem = () => {
          const txt = state.newChecklistDraft.trim()
          if (!txt || state.savingDetails) return
          void saveDetailsPatch(task.id, { addChecklistItem: { title: txt } }, { clearNewItem: true })
        }
        newInput.addEventListener('keydown', (ev) => {
          if (ev.key === 'Enter') {
            ev.preventDefault()
            submitNewItem()
          }
        })
        addBtn.addEventListener('click', submitNewItem)
        checkSection.append(el('div', { className: 'checklist-add-row' }, newInput, addBtn))
      }

      body.append(checkSection)
    }

    const modal = el('div', { className: 'modal', role: 'dialog', 'aria-modal': 'true', 'aria-label': task.title }, header, body)
    backdrop.append(modal)
    modalSlot.replaceChildren(backdrop)
  }

  /** Modo Lista: Drawer lateral direito (sem pulo de scroll). */
  function renderDrawer(snap: Snapshot, task: TaskInfo): void {
    const plan = snap.plans.find((p) => p.id === task.planId)
    const detailState = state.detailsById[task.id]
    const data = detailState?.data
    const assignees = resolveTaskAssignees(task, snap)
    const startText = formatDateBr(task.startDateTime)
    const dueText = formatDateBr(task.dueDateTime)
    const dueInfo = dueLabel(task.dueDateTime)
    const isLate = Boolean(dueInfo?.overdue && task.percentComplete < 100)
    const createdText = formatDateBr(task.createdDateTime)

    const refreshDetailBtn = el(
      'button',
      {
        type: 'button',
        className: 'btn btn-ghost btn-icon',
        title: 'Atualizar detalhes',
        'aria-label': 'Atualizar detalhes',
        disabled: Boolean(detailState?.loading)
      },
      ICONS.refresh(Boolean(detailState?.loading))
    )
    refreshDetailBtn.addEventListener('click', () => void loadTaskDetails(task.id, true))

    const sendSidebarDrawerBtn = el(
      'button',
      {
        type: 'button',
        className: 'btn btn-ghost btn-icon',
        title: 'Enviar para o painel lateral',
        'aria-label': 'Enviar para o painel lateral',
        'data-action': 'send-to-sidebar'
      },
      ICONS.sidebar()
    )
    sendSidebarDrawerBtn.addEventListener('click', () => void sendToSidebar(task.id, 'board'))

    const closeBtn = el(
      'button',
      { type: 'button', className: 'btn btn-ghost btn-icon', title: 'Fechar detalhes (Esc)', 'aria-label': 'Fechar detalhes' },
      ICONS.close()
    )
    closeBtn.addEventListener('click', closeOverlay)

    const header = el(
      'div',
      { className: 'drawer-header' },
      el('div', { className: 'drawer-header-left' }, el('span', { className: 'drawer-header-title' }, 'Detalhes do card')),
      el('div', { className: 'drawer-actions' }, sendSidebarDrawerBtn, refreshDetailBtn, closeBtn)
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
        wrap.append(
          el(
            'span',
            { className: 'assignee-tag' },
            createAvatar({ displayName: a.displayName, photoDataUrl: a.photoDataUrl, isMe: a.isMe, size: 'sm' }),
            el('span', {}, a.displayName),
            a.isMe ? el('span', { className: 'badge-me' }, 'Você') : null
          )
        )
      }
      addMeta('Responsáveis', wrap)
    } else {
      addMeta('Responsáveis', el('span', { className: 'cell-muted' }, 'Sem responsável'))
    }

    addMeta('Status', createStatusPill(task.percentComplete))
    addMeta('Prioridade', createPriorityPill(task.priority) ?? priorityLabel(task.priority))
    if (startText) addMeta('Início', startText)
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
          ul.append(el('li', { className: 'checklist-item' }, cb, el('span', { className: item.isChecked ? 'checklist-text checklist-done' : 'checklist-text' }, item.title)))
        }
        checkSection.append(ul)
      } else {
        checkSection.append(el('span', { className: 'cell-muted' }, 'Nenhum item de checklist.'))
      }
      body.append(checkSection)
    }

    const footer = el('div', { className: 'drawer-footer' }, 'Para editar o card no modal completo, alterne para a visualização Quadro ou abra no Planner.')
    const drawer = el('aside', { className: 'drawer', role: 'region', 'aria-label': 'Detalhes do card' }, header, body, footer)
    drawerSlot.replaceChildren(drawer)
  }

  function renderOverlay(): void {
    drawerSlot.replaceChildren()
    modalSlot.replaceChildren()
    const snap = state.snapshot
    const id = state.selectedTaskId
    if (!snap || !id) return
    const task = snap.tasks.find((t) => t.id === id)
    if (!task) return

    if (state.viewMode === 'board') {
      renderModal(snap, task)
    } else {
      renderDrawer(snap, task)
    }
  }

  function renderResults(): void {
    clearBtn.style.display = state.snapshot && hasActiveFilters(state.filters) ? 'inline-flex' : 'none'
    renderContent()
    renderOverlay()
  }

  function renderAll(): void {
    updateTopbarControls()
    renderBanner()
    renderContent()
    renderOverlay()
  }

  // Ouve mudanças do worker (novo retrato, login, troca de planos ocultos).
  orca.plugin.on('planner.changed', () => {
    void refreshAuthInfo().then(() => loadSnapshot(false))
  })

  // Ouve trocas de tema do Orca (as variáveis --orca-* e a classe light/dark já são atualizadas pelo shell).
  orca.on('theme', () => {
    renderAll()
  })

  // Consome o documento virtual `.planner` sem nunca aplicar edições (evita estado dirty).
  if (orca.document) {
    void orca.document.get().catch(() => {})
  }

  const relTimer = window.setInterval(() => {
    if (state.snapshot?.fetchedAt) {
      timestampEl.textContent = `Atualizado ${formatRelativePtBr(state.snapshot.fetchedAt)}`
    }
  }, 30_000)
  window.addEventListener('beforeunload', () => window.clearInterval(relTimer))

  // Hidrata preferências persistidas e informações de auth antes da primeira carga do snapshot.
  void (async () => {
    const [prefs, info] = await Promise.all([
      orca.plugin.request('board.prefs.get').catch(() => ({} as BoardPrefs)),
      orca.plugin.request('auth.info').catch(() => null)
    ])
    const hydrated = hydrateBoardPrefs(prefs as BoardPrefs)
    state.viewMode = hydrated.viewMode
    state.groupBy = hydrated.groupBy
    state.filters = hydrated.filters
    state.sortColumn = hydrated.sortColumn
    state.sortDirection = hydrated.sortDirection
    state.assigneeColumnOrder = hydrated.assigneeColumnOrder
    state.authInfo = info as AuthInfo | null
    renderAll()
    await loadSnapshot(false)
  })()
}

mountBoard()
