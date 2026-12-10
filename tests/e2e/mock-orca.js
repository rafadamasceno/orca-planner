// Mock fiel de window.orca para testes E2E em navegador (dados 100% sintéticos).
// Simula ETags, conflitos 409, fotos PNG base64 válidas, board.prefs em localStorage e eventos.
(() => {
  const PREFS_KEY = 'orca_e2e_board_prefs'
  const STATE_KEY = 'orca_e2e_board_state'

  // PNG 1x1 colorido válido (carrega com naturalWidth === 1 em Chromium).
  const PHOTO_ME =
    'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg=='
  const PHOTO_ANA =
    'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg=='

  const USERS = {
    'u-me': { id: 'u-me', displayName: 'Marina Souza', isMe: true, photoDataUrl: PHOTO_ME },
    'u-ana': { id: 'u-ana', displayName: 'Ana Silva', photoDataUrl: PHOTO_ANA },
    'u-bruno': { id: 'u-bruno', displayName: 'Bruno Costa' }, // sem foto -> testa fallback de iniciais "BC"
    'u-carla': { id: 'u-carla', displayName: 'Carla Lima' }
  }

  function makeInitialData() {
    const now = Date.now()
    const plans = [
      {
        id: 'p1',
        title: 'Platform Team',
        container: 'group',
        mine: 10,
        total: 22,
        shown: true,
        categories: { category1: 'Infra', category2: 'Segurança', category3: 'Frontend' }
      },
      {
        id: 'p2',
        title: 'Weekly Sync',
        container: 'roster',
        mine: 2,
        total: 4,
        shown: true,
        categories: { category1: 'Ação' }
      }
    ]
    const buckets = [
      { id: 'b1', planId: 'p1', name: 'Backlog', orderHint: '[3', etag: 'W/"b1-1"' },
      { id: 'b2', planId: 'p1', name: 'Em progresso', orderHint: '8584851907224350617Pe', etag: 'W/"b2-1"' },
      { id: 'b3', planId: 'p1', name: 'Revisão', orderHint: '85844<', etag: 'W/"b3-1"' },
      { id: 'b4', planId: 'p2', name: 'Ações da reunião', orderHint: '8585', etag: 'W/"b4-1"' }
    ]

    const makeAssignees = (ids) => ids.map((id) => ({ ...USERS[id] })).filter(Boolean)

    const tasks = [
      {
        id: 't1',
        title: 'Renovar certificado TLS da API',
        planId: 'p1',
        bucketId: 'b2',
        bucketName: 'Em progresso',
        percentComplete: 50,
        priority: 1,
        startDateTime: '2026-12-01T00:00:00Z',
        dueDateTime: '2026-12-03T00:00:00Z',
        createdDateTime: '2026-11-28T00:00:00Z',
        etag: 'W/"t1-1"',
        orderHint: '8585A',
        bucketOrderHint: '8585A',
        bucketFormatEtag: 'W/"bf-t1-1"',
        hasDescription: true,
        checklistItemCount: 2,
        activeChecklistItemCount: 1,
        assignedToMe: true,
        assigneeCount: 2,
        assigneeIds: ['u-me', 'u-ana'],
        assignees: makeAssignees(['u-me', 'u-ana']),
        appliedCategories: ['category1', 'category2']
      },
      {
        id: 't2',
        title: 'Documentar runbook de rollback',
        planId: 'p1',
        bucketId: 'b1',
        bucketName: 'Backlog',
        percentComplete: 0,
        priority: 3,
        startDateTime: null,
        dueDateTime: '2026-12-18T00:00:00Z',
        createdDateTime: '2026-12-01T00:00:00Z',
        etag: 'W/"t2-1"',
        orderHint: '8584A',
        bucketOrderHint: '8584A',
        bucketFormatEtag: 'W/"bf-t2-1"',
        hasDescription: false,
        checklistItemCount: 0,
        activeChecklistItemCount: 0,
        assignedToMe: false,
        assigneeCount: 0,
        assigneeIds: []
      },
      {
        id: 't3',
        title: 'Revisar quotas de telemetria',
        planId: 'p1',
        bucketId: 'b1',
        bucketName: 'Backlog',
        percentComplete: 0,
        priority: 5,
        startDateTime: null,
        dueDateTime: '2026-12-20T00:00:00Z',
        createdDateTime: '2026-12-02T00:00:00Z',
        etag: 'W/"t3-1"',
        orderHint: '8584B',
        bucketOrderHint: '8584B',
        bucketFormatEtag: 'W/"bf-t3-1"',
        hasDescription: false,
        checklistItemCount: 0,
        activeChecklistItemCount: 0,
        assignedToMe: false,
        assigneeCount: 1,
        assigneeIds: ['u-bruno'],
        assignees: makeAssignees(['u-bruno']),
        appliedCategories: ['category3']
      },
      {
        id: 't4',
        title: 'Publicar guia de observabilidade',
        planId: 'p1',
        bucketId: 'b2',
        bucketName: 'Em progresso',
        percentComplete: 100,
        priority: 5,
        startDateTime: null,
        dueDateTime: null,
        createdDateTime: '2026-11-20T00:00:00Z',
        etag: 'W/"t4-1"',
        orderHint: '8585B',
        bucketOrderHint: '8585B',
        bucketFormatEtag: 'W/"bf-t4-1"',
        hasDescription: false,
        checklistItemCount: 0,
        activeChecklistItemCount: 0,
        assignedToMe: true,
        assigneeCount: 1,
        assigneeIds: ['u-me'],
        assignees: makeAssignees(['u-me'])
      },
      {
        id: 't5',
        title: 'Alinhar pauta da semana',
        planId: 'p2',
        bucketId: 'b4',
        bucketName: 'Ações da reunião',
        percentComplete: 0,
        priority: 3,
        startDateTime: null,
        dueDateTime: '2026-12-15T00:00:00Z',
        createdDateTime: '2026-12-05T00:00:00Z',
        etag: 'W/"t5-1"',
        orderHint: '8585A',
        bucketOrderHint: '8585A',
        bucketFormatEtag: 'W/"bf-t5-1"',
        hasDescription: false,
        checklistItemCount: 0,
        activeChecklistItemCount: 0,
        assignedToMe: true,
        assigneeCount: 1,
        assigneeIds: ['u-me'],
        assignees: makeAssignees(['u-me']),
        appliedCategories: ['category1']
      }
    ]

    // Adiciona mais 30 tarefas sintéticas para garantir overflow vertical amplo na visualização Lista.
    for (let i = 6; i <= 35; i++) {
      const assigneeId = i % 4 === 0 ? 'u-carla' : i % 3 === 0 ? 'u-bruno' : i % 2 === 0 ? 'u-ana' : 'u-me'
      const inB1 = i % 2 === 0
      tasks.push({
        id: `t${i}`,
        title: `Tarefa operacional #${String(i).padStart(2, '0')}`,
        planId: 'p1',
        bucketId: inB1 ? 'b1' : 'b2',
        bucketName: inB1 ? 'Backlog' : 'Em progresso',
        percentComplete: inB1 ? 0 : 50,
        priority: i % 5 === 0 ? 1 : i % 3 === 0 ? 3 : 5,
        startDateTime: null,
        dueDateTime: `2026-12-${String(Math.min(28, 10 + (i % 18))).padStart(2, '0')}T00:00:00Z`,
        createdDateTime: '2026-12-01T00:00:00Z',
        etag: `W/"t${i}-1"`,
        orderHint: `${inB1 ? '8584' : '8585'}${String.fromCharCode(65 + i)}`,
        bucketOrderHint: `${inB1 ? '8584' : '8585'}${String.fromCharCode(65 + i)}`,
        bucketFormatEtag: `W/"bf-t${i}-1"`,
        hasDescription: false,
        checklistItemCount: 0,
        activeChecklistItemCount: 0,
        assignedToMe: assigneeId === 'u-me',
        assigneeCount: 1,
        assigneeIds: [assigneeId],
        assignees: makeAssignees([assigneeId])
      })
    }

    const detailsById = {
      t1: {
        taskId: 't1',
        description: 'Verificar cadeia intermediária antes da virada do certificado.',
        checklist: [
          { id: 'c1', title: 'Gerar CSR', isChecked: true, orderHint: '8585' },
          { id: 'c2', title: 'Validar TLS em staging', isChecked: false, orderHint: '8586' }
        ],
        fetchedAt: now,
        etag: 'W/"d1-1"'
      }
    }

    return {
      snapshot: {
        status: 'ready',
        fetchedAt: now - 60_000,
        tenantId: '00000000-0000-0000-0000-000000000001',
        meId: 'u-me',
        meDisplayName: 'Marina Souza',
        mePhotoDataUrl: PHOTO_ME,
        plans,
        buckets,
        tasks
      },
      detailsById,
      scopes: 'Tasks.ReadWrite User.ReadBasic.All offline_access',
      forceNextTaskConflict: false,
      forceNextDetailsConflict: false,
      etagSeq: 2
    }
  }

  let data = makeInitialData()
  const requests = []
  const openedUrls = []
  const pluginListeners = new Map()
  const frameListeners = new Map()

  function loadPrefs() {
    try {
      const raw = window.localStorage.getItem(PREFS_KEY)
      return raw ? JSON.parse(raw) : {}
    } catch {
      return {}
    }
  }

  function savePrefs(prefs) {
    try {
      window.localStorage.setItem(PREFS_KEY, JSON.stringify(prefs))
    } catch {}
    return prefs
  }

  function compareBucketOrderHint(a, b) {
    if (!a && !b) return 0
    if (!a) return 1
    if (!b) return -1
    return a > b ? -1 : a < b ? 1 : 0
  }

  /**
   * Simula fielmente a semântica do servidor Graph para `"<A> <B>!"`: gera um `R` com `A < R < B`
   * em ordem ASCII crescente (portanto em buckets decrescentes, `"<X> !"` fica à esquerda de X e
   * `" <X>!"` fica à direita de X).
   */
  function normalizeMockOrderHint(hint, allHints) {
    const trimmed = String(hint ?? '')
    const parts = trimmed.replace(/!$/, '').split(' ')
    const a = parts[0] ?? ''
    const b = parts[1] ?? ''
    if (!a && b) {
      // Gera R < b
      return `${b.slice(0, -1)}${String.fromCharCode(Math.max(33, b.charCodeAt(b.length - 1) - 1))}Z`
    }
    if (a && !b) {
      // Gera R > a
      return `${a}z`
    }
    if (a && b) {
      // Gera a < R < b
      if (!b.startsWith(a)) return `${a}z`
      const nextCode = b.charCodeAt(a.length)
      return `${a}${String.fromCharCode(Math.max(33, nextCode - 1))}Z`
    }
    const max = allHints.reduce((m, h) => (h > m ? h : m), '8584')
    return `${max}z`
  }

  function sortBuckets() {
    data.snapshot.buckets.sort((a, b) => {
      if (a.planId !== b.planId) return a.planId.localeCompare(b.planId)
      return compareBucketOrderHint(a.orderHint, b.orderHint) || a.name.localeCompare(b.name, 'pt-BR')
    })
  }

  async function handleRequest(name, input) {
    requests.push({ name, input: input === undefined ? undefined : JSON.parse(JSON.stringify(input)) })
    switch (name) {
      case 'board.prefs.get':
        return loadPrefs()
      case 'board.prefs.set':
        return savePrefs(input ?? {})
      case 'auth.info':
        return {
          clientId: '11111111-2222-3333-4444-555555555555',
          tenantId: '22222222-3333-4444-5555-666666666666',
          connected: true,
          authorizedAt: Date.now() - 3600_000,
          scopes: data.scopes,
          redirectUri: 'http://localhost:43120/callback',
          protection: 'os-keyring'
        }
      case 'planner.get':
        if (input?.refresh) data.snapshot.fetchedAt = Date.now()
        return JSON.parse(JSON.stringify(data.snapshot))
      case 'plan.buckets':
        return JSON.parse(JSON.stringify(data.snapshot.buckets.filter((b) => b.planId === input?.planId)))
      case 'task.details': {
        const id = input?.id
        if (!data.detailsById[id]) {
          data.detailsById[id] = { taskId: id, description: '', checklist: [], fetchedAt: Date.now(), etag: `W/"d-${id}-1"` }
        }
        return JSON.parse(JSON.stringify(data.detailsById[id]))
      }
      case 'task.update': {
        const task = data.snapshot.tasks.find((t) => t.id === input?.id)
        if (!task) throw new Error('Card não encontrado')
        if (data.forceNextTaskConflict || (input?.etag && input.etag !== task.etag)) {
          data.forceNextTaskConflict = false
          task.title = 'Título atualizado externamente no Planner'
          task.etag = `W/"${task.id}-${++data.etagSeq}"`
          return {
            task: JSON.parse(JSON.stringify(task)),
            conflict: true,
            message: 'Conflito 409: o card foi alterado no Planner antes desta atualização. Recarregando os dados mais recentes.'
          }
        }
        const patch = input?.patch ?? {}
        if (patch.title !== undefined) task.title = patch.title.trim()
        if (patch.percentComplete !== undefined) task.percentComplete = patch.percentComplete
        if (patch.priority !== undefined) task.priority = patch.priority
        if (patch.startDateTime !== undefined) task.startDateTime = patch.startDateTime
        if (patch.dueDateTime !== undefined) task.dueDateTime = patch.dueDateTime
        if (patch.bucketId !== undefined) {
          task.bucketId = patch.bucketId
          const b = data.snapshot.buckets.find((x) => x.id === patch.bucketId)
          if (b) task.bucketName = b.name
        }
        if (patch.orderHint !== undefined) {
          const siblingHints = data.snapshot.tasks.filter((t) => t.bucketId === task.bucketId).map((t) => t.orderHint || '')
          task.orderHint = normalizeMockOrderHint(patch.orderHint, siblingHints)
        }
        if (patch.bucketOrderHint !== undefined) {
          const siblingHints = data.snapshot.tasks
            .filter((t) => t.bucketId === task.bucketId)
            .map((t) => t.bucketOrderHint || t.orderHint || '')
          task.bucketOrderHint = normalizeMockOrderHint(patch.bucketOrderHint, siblingHints)
          task.bucketFormatEtag = `W/"bf-${task.id}-${++data.etagSeq}"`
        }
        if (patch.assignments) {
          const idSet = new Set(task.assigneeIds ?? [])
          for (const [uid, val] of Object.entries(patch.assignments)) {
            if (val === null) idSet.delete(uid)
            else idSet.add(uid)
          }
          const nextIds = [...idSet]
          task.assigneeIds = nextIds
          task.assignees = nextIds.map((uid) => USERS[uid] ? { ...USERS[uid] } : { id: uid, displayName: `Usuário ${uid}` })
          task.assignedToMe = nextIds.includes('u-me')
          task.assigneeCount = nextIds.length
        }
        task.etag = `W/"${task.id}-${++data.etagSeq}"`
        return { task: JSON.parse(JSON.stringify(task)) }
      }
      case 'task.details.update': {
        const id = input?.id
        const cur = data.detailsById[id] ?? { taskId: id, description: '', checklist: [], fetchedAt: Date.now(), etag: `W/"d-${id}-1"` }
        if (data.forceNextDetailsConflict) {
          data.forceNextDetailsConflict = false
          cur.description = 'Anotação alterada externamente no Planner'
          cur.etag = `W/"d-${id}-${++data.etagSeq}"`
          cur.fetchedAt = Date.now()
          data.detailsById[id] = cur
          return { details: JSON.parse(JSON.stringify(cur)), conflict: true, message: 'Conflito 409 nos detalhes.' }
        }
        const patch = input?.patch ?? {}
        if (patch.description !== undefined) cur.description = patch.description
        for (const item of patch.checklistItems ?? []) {
          if (item.delete) {
            cur.checklist = cur.checklist.filter((c) => c.id !== item.id)
          } else {
            cur.checklist = cur.checklist.map((c) =>
              c.id === item.id
                ? {
                    ...c,
                    ...(item.title !== undefined ? { title: item.title } : {}),
                    ...(item.isChecked !== undefined ? { isChecked: item.isChecked } : {})
                  }
                : c
            )
          }
        }
        if (patch.addChecklistItem) {
          cur.checklist.push({
            id: `c-${++data.etagSeq}`,
            title: patch.addChecklistItem.title.trim(),
            isChecked: Boolean(patch.addChecklistItem.isChecked),
            orderHint: `859${data.etagSeq}`
          })
        }
        cur.etag = `W/"d-${id}-${++data.etagSeq}"`
        cur.fetchedAt = Date.now()
        data.detailsById[id] = cur
        const task = data.snapshot.tasks.find((t) => t.id === id)
        if (task) {
          task.hasDescription = cur.description.length > 0
          task.checklistItemCount = cur.checklist.length
          task.activeChecklistItemCount = cur.checklist.filter((c) => !c.isChecked).length
        }
        return { details: JSON.parse(JSON.stringify(cur)) }
      }
      case 'bucket.update': {
        const bucket = data.snapshot.buckets.find((b) => b.id === input?.id)
        if (!bucket) throw new Error('Bucket não encontrado')
        const patch = input?.patch ?? {}
        if (patch.name !== undefined) bucket.name = patch.name.trim()
        if (patch.orderHint !== undefined) {
          const hints = data.snapshot.buckets.filter((b) => b.planId === bucket.planId).map((b) => b.orderHint)
          bucket.orderHint = normalizeMockOrderHint(patch.orderHint, hints)
        }
        bucket.etag = `W/"${bucket.id}-${++data.etagSeq}"`
        sortBuckets()
        return { bucket: JSON.parse(JSON.stringify(bucket)) }
      }
      case 'panel.focusTask': {
        if (!input?.taskId) throw new Error('ID do card inválido.')
        return { ok: true }
      }
      default:
        throw new Error(`Método mock não suportado: ${name}`)
    }
  }

  window.__orcaMock = {
    requests,
    openedUrls,
    setForceNextTaskConflict(val) {
      data.forceNextTaskConflict = Boolean(val)
    },
    setScopes(scopes) {
      data.scopes = scopes
    },
    clearRequests() {
      requests.length = 0
    },
    resetPrefs() {
      window.localStorage.removeItem(PREFS_KEY)
      window.localStorage.removeItem(STATE_KEY)
    },
    emitTheme(colorScheme) {
      document.documentElement.classList.remove('dark', 'light')
      document.documentElement.classList.add(colorScheme)
      for (const fn of frameListeners.get('theme') ?? []) fn({ colorScheme })
    }
  }

  window.orca = {
    api: { major: 1, minor: 10 },
    locale: 'pt-BR',
    host: {
      call: async () => ({}),
      has: () => true
    },
    plugin: {
      request: handleRequest,
      on(event, fn) {
        const set = pluginListeners.get(event) ?? new Set()
        set.add(fn)
        pluginListeners.set(event, set)
        return { dispose: () => set.delete(fn) }
      }
    },
    on(event, fn) {
      const set = frameListeners.get(event) ?? new Set()
      set.add(fn)
      frameListeners.set(event, set)
      return { dispose: () => set.delete(fn) }
    },
    shell: {
      async openExternal(url) {
        openedUrls.push(url)
        return { opened: true }
      }
    },
    document: {
      async get() {
        return { version: 1, readOnly: true, content: { kind: 'text', text: '' } }
      },
      onDidChange() {
        return { dispose() {} }
      },
      async applyEdit() {
        throw new Error('not_permitted')
      }
    }
  }
})()
