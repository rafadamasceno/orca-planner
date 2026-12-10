import { test, expect } from '@playwright/test'
import { startHarnessServer } from './server.mjs'

let server

test.beforeAll(async () => {
  server = await startHarnessServer(0)
})

test.afterAll(async () => {
  await server?.close()
})

test.beforeEach(async ({ page }) => {
  await page.goto(server.url)
  await page.evaluate(() => window.__orcaMock.resetPrefs())
  await page.reload()
  await expect(page.locator('.card').first()).toBeVisible()
})

test('1. Todos os dropdowns/popovers de filtro abrem sempre abaixo do botão e dentro da viewport', async ({ page }) => {
  const viewport = page.viewportSize()
  const filterKeys = ['plan', 'group', 'assignee', 'status', 'priority', 'bucket', 'due', 'category']

  for (const key of filterKeys) {
    const trigger = page.locator(`[data-filter="${key}"]`)
    await expect(trigger).toBeVisible()
    await trigger.click()

    const popover = page.locator(`[data-popover="${key}"][data-open="true"]`)
    await expect(popover).toBeVisible()

    const tBox = await trigger.boundingBox()
    const pBox = await popover.boundingBox()
    expect(tBox).not.toBeNull()
    expect(pBox).not.toBeNull()

    // Popover sempre abaixo do botão (tolerância de 1px de subpixel)
    expect(pBox.y).toBeGreaterThanOrEqual(tBox.y + tBox.height - 1)
    // Popover nunca vaza fora da viewport
    expect(pBox.x).toBeGreaterThanOrEqual(0)
    expect(pBox.x + pBox.width).toBeLessThanOrEqual(viewport.width + 1)
    expect(pBox.y + pBox.height).toBeLessThanOrEqual(viewport.height + 1)

    // Escape fecha o popover
    await page.keyboard.press('Escape')
    await expect(popover).toBeHidden()
  }
})

test('2. Modo Lista preserva scrollTop sem pulo ao clicar em task no meio da tabela e ao fechar o drawer', async ({ page }) => {
  await page.getByRole('button', { name: 'Lista' }).click()
  const listScroll = page.locator('.list-scroll')
  await expect(listScroll).toBeVisible()

  const scrollInfo = await listScroll.evaluate((el) => {
    el.scrollTop = 360
    return { scrollTop: el.scrollTop, scrollHeight: el.scrollHeight, clientHeight: el.clientHeight }
  })
  expect(scrollInfo.scrollTop).toBeGreaterThanOrEqual(300)

  // Cabeçalho da tabela permanece fixo (position: sticky) no topo da .list-scroll durante o scroll
  const thead = page.locator('table.data-table thead')
  await expect(thead).toBeVisible()
  const listBox = await listScroll.boundingBox()
  const theadBox = await thead.boundingBox()
  expect(listBox).not.toBeNull()
  expect(theadBox).not.toBeNull()
  expect(Math.abs(theadBox.y - listBox.y)).toBeLessThanOrEqual(2)

  // Clica em uma linha já visível no meio da viewport rolada (evita scrollIntoView artificial do Playwright)
  const visibleRowIdx = await listScroll.evaluate((el) => {
    const rect = el.getBoundingClientRect()
    const midY = rect.top + rect.height / 2
    const rows = [...el.querySelectorAll('tbody tr')]
    return rows.findIndex((r) => {
      const rr = r.getBoundingClientRect()
      return rr.top >= rect.top + 48 && rr.bottom <= rect.bottom - 10 && rr.top <= midY && rr.bottom >= midY
    })
  })
  expect(visibleRowIdx).toBeGreaterThan(0)
  const targetRow = page.locator('tbody tr').nth(visibleRowIdx)
  await targetRow.click()

  const drawer = page.locator('aside.drawer')
  await expect(drawer).toBeVisible()

  const afterClickScrollTop = await listScroll.evaluate((el) => el.scrollTop)
  expect(Math.abs(afterClickScrollTop - scrollInfo.scrollTop)).toBeLessThanOrEqual(2)
  await expect(targetRow).toHaveAttribute('aria-selected', 'true')

  // Fechar drawer também preserva scrollTop intacto
  await page.getByRole('button', { name: 'Fechar detalhes' }).click()
  await expect(drawer).toBeHidden()
  const afterCloseScrollTop = await listScroll.evaluate((el) => el.scrollTop)
  expect(Math.abs(afterCloseScrollTop - scrollInfo.scrollTop)).toBeLessThanOrEqual(2)
})

test('3. Preferências (viewMode, groupBy, plano, filtros e ordenação) persistem após page.reload()', async ({ page }) => {
  // Padrão inicial deve ser status = Todas (com concluídas)
  await expect(page.locator('[data-filter="status"]')).toContainText('Todas (com concluídas)')

  // Muda para Atribuído a, seleciona plano p1, status Abertas (não-padrão) e prioridade Urgente e importante
  await page.locator('[data-filter="group"]').click()
  await page.locator('[data-popover="group"] [data-value="assignee"]').click()

  await page.locator('[data-filter="plan"]').click()
  await page.locator('[data-popover="plan"] [data-value="p1"]').click()

  await page.locator('[data-filter="status"]').click()
  await page.locator('[data-popover="status"] [data-value="open"]').click()

  await page.locator('[data-filter="priority"]').click()
  await page.locator('[data-popover="priority"] [data-value="important"]').click()

  // Recarrega a página e confirma restauração completa via board.prefs.get
  await page.reload()
  await expect(page.locator('[data-filter="group"]')).toContainText('Atribuído a')
  await expect(page.locator('[data-filter="plan"]')).toContainText('Platform Team')
  await expect(page.locator('[data-filter="status"]')).toContainText('Abertas')
  await expect(page.locator('[data-filter="priority"]')).toContainText('Urgente e importante')

  // Também testa persistência do modo Lista
  await page.getByRole('button', { name: 'Lista' }).click()
  await page.reload()
  await expect(page.getByRole('button', { name: 'Lista' })).toHaveAttribute('aria-pressed', 'true')
  await expect(page.locator('table.data-table')).toBeVisible()
})

test('4. Cabeçalho do usuário (nome real + badge Você distinto), iniciais reais (nunca VC) e fotos carregadas + fallback', async ({ page }) => {
  await page.locator('[data-filter="group"]').click()
  await page.locator('[data-popover="group"] [data-value="assignee"]').click()

  const meCol = page.locator('section.column[data-col-id="assignee:me"]')
  await expect(meCol).toBeVisible()
  await expect(meCol.locator('.column-title')).toHaveText('Marina Souza')

  const badge = meCol.locator('.badge-me')
  await expect(badge).toHaveText('Você')
  const badgeColors = await badge.evaluate((el) => {
    const s = getComputedStyle(el)
    const headerBg = getComputedStyle(el.closest('.column-header')).backgroundColor
    return { badgeBg: s.backgroundColor, headerBg }
  })
  expect(badgeColors.badgeBg).not.toBe(badgeColors.headerBg)

  // Fotos base64 carregam com naturalWidth > 0 para Marina e Ana
  const meImg = meCol.locator('.column-header img.avatar-img')
  await expect(meImg).toBeVisible()
  expect(await meImg.evaluate((img) => img.complete && img.naturalWidth > 0)).toBe(true)

  const anaCol = page.locator('section.column[data-col-id="assignee:u-ana"]')
  const anaImg = anaCol.locator('.column-header img.avatar-img')
  await expect(anaImg).toBeVisible()
  expect(await anaImg.evaluate((img) => img.complete && img.naturalWidth > 0)).toBe(true)

  // Bruno (sem foto) exibe iniciais reais "BC"
  const brunoCol = page.locator('section.column[data-col-id="assignee:u-bruno"]')
  await expect(brunoCol.locator('.column-header .avatar')).toHaveText('BC')
  await expect(brunoCol.locator('.column-header img')).toHaveCount(0)

  // Nenhum avatar na página pode exibir "VC"
  const allAvatarTexts = await page.locator('.avatar').allTextContents()
  for (const txt of allAvatarTexts) {
    expect(txt.trim()).not.toBe('VC')
  }
})

test('5. Filtro de responsáveis lista usuários individuais com foto/iniciais + badge Você e filtra corretamente', async ({ page }) => {
  await page.locator('[data-filter="assignee"]').click()
  const popover = page.locator('[data-popover="assignee"][data-open="true"]')
  await expect(popover).toBeVisible()

  await expect(popover.locator('[data-value="user:u-me"]')).toContainText('Marina Souza')
  await expect(popover.locator('[data-value="user:u-me"] .badge-me')).toHaveText('Você')
  await expect(popover.locator('[data-value="user:u-bruno"]')).toContainText('Bruno Costa')

  await popover.locator('[data-value="user:u-bruno"]').click()
  await expect(page.locator('[data-filter="assignee"]')).toContainText('Bruno Costa')

  // Card t3 (Bruno) visível; card t2 (sem responsável) oculto
  await expect(page.locator('.card[data-task-id="t3"]')).toBeVisible()
  await expect(page.locator('.card[data-task-id="t2"]')).toHaveCount(0)
})

test('6. Modal estilo Planner no Quadro (edição + ETag + conflito 409) vs Drawer no modo Lista', async ({ page }) => {
  await page.locator('.card[data-task-id="t1"]').click()

  const modal = page.locator('[role="dialog"]')
  await expect(modal).toBeVisible()
  await expect(page.locator('aside.drawer')).toHaveCount(0)

  // Edita título
  const titleInput = modal.getByLabel('Título do card')
  await titleInput.fill('Renovar certificado TLS v2')
  await modal.getByRole('button', { name: 'Salvar título' }).click()
  await expect(modal.locator('[data-testid="modal-notice"]')).toContainText('salva')

  // Edita prioridade e data de início
  await modal.getByLabel('Prioridade do card').selectOption('3')
  await modal.getByLabel('Data de início').fill('2026-12-02')

  // Edita anotações e checklist
  const notes = modal.getByLabel('Anotações')
  await notes.fill('Nova anotação em texto puro.')
  await modal.getByRole('button', { name: 'Salvar anotações' }).click()
  await expect(modal.locator('[data-testid="modal-notice"]')).toContainText('salvos')

  await modal.getByRole('checkbox', { name: 'Validar TLS em staging' }).check()
  await modal.getByLabel('Novo item da lista de verificação').fill('Atualizar monitoramento')
  await modal.getByRole('button', { name: 'Adicionar' }).click()
  await expect(modal.locator('.checklist-list')).toContainText('Atualizar monitoramento')

  // Valida que payloads incluíram ETag
  const updateCalls = await page.evaluate(() =>
    window.__orcaMock.requests.filter((r) => r.name === 'task.update' || r.name === 'task.details.update')
  )
  const taskUpdates = updateCalls.filter((r) => r.name === 'task.update')
  expect(taskUpdates.length).toBeGreaterThanOrEqual(3)
  expect(taskUpdates.every((r) => typeof r.input.etag === 'string' && r.input.etag.startsWith('W/'))).toBe(true)

  // Simula conflito 409 e verifica aviso + recarregamento do título autoritativo
  await page.evaluate(() => window.__orcaMock.setForceNextTaskConflict(true))
  await modal.getByLabel('Status do card').selectOption('100')
  await expect(modal.locator('[data-testid="modal-notice"]')).toContainText('Conflito 409')
  await expect(modal.getByLabel('Título do card')).toHaveValue('Título atualizado externamente no Planner')

  // Fecha modal por Esc, muda para Lista e confirma Drawer
  await page.keyboard.press('Escape')
  await expect(modal).toHaveCount(0)

  await page.getByRole('button', { name: 'Lista' }).click()
  await page.locator('tbody tr[data-task-id="t2"]').click()
  await expect(page.locator('aside.drawer')).toBeVisible()
  await expect(page.locator('[role="dialog"]')).toHaveCount(0)
})

test('7. Drag & Drop: cards entre colunas (Bucket, Status, Atribuído a), bloqueio entre planos, reordenação vertical e colunas', async ({ page }) => {
  // 7a. Arrastar card t2 (Backlog b1) para Em progresso (b2)
  await page.evaluate(() => window.__orcaMock.clearRequests())
  const t2Card = page.locator('.card[data-task-id="t2"]')
  const b2Col = page.locator('section.column[data-col-id="bucket:id:b2"] .column-body')
  await t2Card.dragTo(b2Col)

  await expect(page.locator('section.column[data-col-id="bucket:id:b2"] .card[data-task-id="t2"]')).toBeVisible()
  const bucketMove = await page.evaluate(() => window.__orcaMock.requests.find((r) => r.name === 'task.update' && r.input.id === 't2'))
  expect(bucketMove?.input?.patch?.bucketId).toBe('b2')
  expect(typeof bucketMove?.input?.patch?.bucketOrderHint).toBe('string')
  expect(bucketMove?.input?.etag).toBeTruthy()

  // 7b. Tentar arrastar t3 (p1/b1) para bucket de outro plano (p2/b4) -> bloqueia com aviso
  await page.evaluate(() => window.__orcaMock.clearRequests())
  await page.locator('.card[data-task-id="t3"]').dragTo(page.locator('section.column[data-col-id="bucket:id:b4"] .column-body'))
  await expect(page.locator('.banner')).toContainText('planos diferentes')
  const crossPlanCalls = await page.evaluate(() => window.__orcaMock.requests.filter((r) => r.name === 'task.update'))
  expect(crossPlanCalls.length).toBe(0)

  // 7c. Reordenar card verticalmente dentro de Backlog (p1): arrastar t6 sobre o topo de t3 ('8584B')
  // Em ordem CRESCENTE de bucketTaskBoardFormat, mover para o topo acima de t3 gera ' 8584B!' (R < '8584B').
  await page.locator('[data-filter="plan"]').click()
  await page.locator('[data-popover="plan"] [data-value="p1"]').click()
  await page.evaluate(() => window.__orcaMock.clearRequests())
  const b1CardsBefore = await page.locator('section.column[data-col-id="bucket:id:b1"] .card').evaluateAll((els) => els.map((e) => e.dataset.taskId))
  expect(b1CardsBefore[0]).toBe('t3')
  const secondId = b1CardsBefore[1]
  await page.locator(`.card[data-task-id="${secondId}"]`).dragTo(page.locator('.card[data-task-id="t3"]'), {
    targetPosition: { x: 40, y: 4 }
  })
  const reorderCall = await page.evaluate((id) => window.__orcaMock.requests.find((r) => r.name === 'task.update' && r.input.id === id), secondId)
  expect(reorderCall?.input?.patch?.bucketOrderHint).toBe(' 8584B!')
  expect(reorderCall?.input?.bucketFormatEtag).toBeTruthy()
  expect(reorderCall?.input?.patch?.bucketId).toBeUndefined()
  const b1CardsAfter = await page.locator('section.column[data-col-id="bucket:id:b1"] .card').evaluateAll((els) => els.map((e) => e.dataset.taskId))
  expect(b1CardsAfter[0]).toBe(secondId)

  // 7d. Reordenar coluna de bucket: arrastar cabeçalho de Revisão (b3, '85844<') para a esquerda de Backlog (b1, '[3')
  // Em ordem decrescente do Planner Web, mover à esquerda de '[3' gera orderHint '[3 !' (R > '[3').
  await page.evaluate(() => window.__orcaMock.clearRequests())
  const b3Header = page.locator('section.column[data-col-id="bucket:id:b3"] .column-header')
  const b1Section = page.locator('section.column[data-col-id="bucket:id:b1"]')
  await b3Header.dragTo(b1Section, { targetPosition: { x: 15, y: 20 } })
  const bucketUpdateCall = await page.evaluate(() => window.__orcaMock.requests.find((r) => r.name === 'bucket.update'))
  expect(bucketUpdateCall?.input?.id).toBe('b3')
  expect(bucketUpdateCall?.input?.patch?.orderHint).toBe('[3 !')
  expect(bucketUpdateCall?.input?.etag).toBeTruthy()
  const colOrderAfter = await page.locator('section.column').evaluateAll((els) => els.map((e) => e.dataset.bucketId))
  expect(colOrderAfter[0]).toBe('b3')

  // 7e. Arrastar card entre colunas no agrupamento Status (Não iniciada -> Em andamento)
  await page.locator('[data-filter="group"]').click()
  await page.locator('[data-popover="group"] [data-value="status"]').click()
  await page.evaluate(() => window.__orcaMock.clearRequests())
  await page.locator('.card[data-task-id="t3"]').dragTo(page.locator('section.column[data-col-id="status:in-progress"] .column-body'))
  const statusMove = await page.evaluate(() => window.__orcaMock.requests.find((r) => r.name === 'task.update' && r.input.id === 't3'))
  expect(statusMove?.input?.patch?.percentComplete).toBe(50)

  // 7f. Arrastar card entre colunas em Atribuído a (Bruno -> Ana) e reordenar colunas de Atribuído a com persistência
  await page.locator('[data-filter="group"]').click()
  await page.locator('[data-popover="group"] [data-value="assignee"]').click()
  await page.evaluate(() => window.__orcaMock.clearRequests())
  const brunoCard = page.locator('section.column[data-col-id="assignee:u-bruno"] .card[data-task-id="t3"]')
  await brunoCard.dragTo(page.locator('section.column[data-col-id="assignee:u-ana"] .column-body'))
  const assignMove = await page.evaluate(() => window.__orcaMock.requests.find((r) => r.name === 'task.update' && r.input.id === 't3'))
  expect(assignMove?.input?.patch?.assignments?.['u-ana']?.['@odata.type']).toBe('#microsoft.graph.plannerAssignment')
  expect(assignMove?.input?.patch?.assignments?.['u-bruno']).toBeNull()

  // Reordenar coluna Ana antes de Marina (assignee:me) e confirmar persistência após reload
  const anaHeader = page.locator('section.column[data-col-id="assignee:u-ana"] .column-header')
  const meSection = page.locator('section.column[data-col-id="assignee:me"]')
  await anaHeader.dragTo(meSection, { targetPosition: { x: 15, y: 20 } })
  const assigneeColsBeforeReload = await page.locator('section.column').evaluateAll((els) => els.map((e) => e.dataset.colId))
  expect(assigneeColsBeforeReload.indexOf('assignee:u-ana')).toBeLessThan(assigneeColsBeforeReload.indexOf('assignee:me'))

  await page.reload()
  const assigneeColsAfterReload = await page.locator('section.column').evaluateAll((els) => els.map((e) => e.dataset.colId))
  expect(assigneeColsAfterReload.indexOf('assignee:u-ana')).toBeLessThan(assigneeColsAfterReload.indexOf('assignee:me'))
})

test('8. Selecionar plano não exibe Limpar filtros e Limpar filtros restaura status Todas mantendo o plano', async ({ page }) => {
  const clearBtn = page.getByRole('button', { name: 'Limpar filtros' })
  await expect(clearBtn).toBeHidden()
  await expect(page.locator('[data-filter="status"]')).toContainText('Todas (com concluídas)')

  // Concluídas (t4 em Em progresso) ficam recolhidas em "Concluídas (1)" no estado padrão.
  await expect(page.locator('section.column[data-col-id="bucket:id:b2"] details.completed-details summary')).toContainText('Concluídas (1)')

  // Selecionar plano p1 é contexto/navegação — não deve exibir "Limpar filtros".
  await page.locator('[data-filter="plan"]').click()
  await page.locator('[data-popover="plan"] [data-value="p1"]').click()
  await expect(page.locator('[data-filter="plan"]')).toContainText('Platform Team')
  await expect(clearBtn).toBeHidden()

  // Ativar filtros de status, prioridade e busca dentro de p1 exibe "Limpar filtros".
  await page.locator('[data-filter="status"]').click()
  await page.locator('[data-popover="status"] [data-value="open"]').click()
  await page.locator('[data-filter="priority"]').click()
  await page.locator('[data-popover="priority"] [data-value="urgent"]').click()
  await page.getByLabel('Buscar cards').fill('certificado')
  await expect(clearBtn).toBeVisible()

  // Clicar em "Limpar filtros" restaura status para "Todas (com concluídas)" mantendo Platform Team (p1) selecionado.
  await clearBtn.click()
  await expect(clearBtn).toBeHidden()
  await expect(page.locator('[data-filter="plan"]')).toContainText('Platform Team')
  await expect(page.locator('[data-filter="status"]')).toContainText('Todas (com concluídas)')
  await expect(page.locator('[data-filter="priority"]')).toContainText('Qualquer prioridade')
  await expect(page.getByLabel('Buscar cards')).toHaveValue('')
})

test('9. Botão Enviar para o painel lateral no card (sem abrir modal) e no Modal chama panel.focusTask', async ({ page }) => {
  await page.evaluate(() => window.__orcaMock.clearRequests())

  // Clique no botão do card t1 envia panel.focusTask e NÃO abre o modal.
  const cardSidebarBtn = page.locator('.card[data-task-id="t1"] [data-action="send-to-sidebar"]')
  await expect(cardSidebarBtn).toBeVisible()
  await cardSidebarBtn.click()

  await expect(page.locator('[role="dialog"]')).toHaveCount(0)
  await expect(page.locator('.banner')).toContainText('painel lateral')
  const cardCall = await page.evaluate(() => window.__orcaMock.requests.find((r) => r.name === 'panel.focusTask'))
  expect(cardCall?.input).toEqual({ taskId: 't1' })

  // Abrir o modal de t1 e clicar no botão Enviar para o painel lateral no cabeçalho do modal.
  await page.evaluate(() => window.__orcaMock.clearRequests())
  await page.locator('.card[data-task-id="t1"]').click()
  const modal = page.locator('[role="dialog"]')
  await expect(modal).toBeVisible()

  await modal.locator('[data-action="send-to-sidebar"]').click()
  await expect(modal.locator('[data-testid="modal-notice"]')).toContainText('painel lateral')
  const modalCall = await page.evaluate(() => window.__orcaMock.requests.find((r) => r.name === 'panel.focusTask'))
  expect(modalCall?.input).toEqual({ taskId: 't1' })
})
