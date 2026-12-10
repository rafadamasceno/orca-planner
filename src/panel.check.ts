// `orca plugin check` desenha o painel uma vez por cenário, com o worker num host novo.
import { defineCheck } from 'orca/testing'

export default defineCheck({
  // Sem client ID: a tela Conectar.
  fresh: {},
  // Com a cópia local de um retrato: o quadro abre sem rede (o worker tenta reler e falha).
  cached: {
    settings: { clientId: '11111111-2222-3333-4444-555555555555', tenantId: '22222222-3333-4444-5555-666666666666' },
    storage: {
      snapshot: {
        status: 'ready',
        fetchedAt: Date.now() - 2 * 60_000,
        tenantId: '22222222-3333-4444-5555-666666666666',
        plans: [
          { id: 'p1', title: 'Platform Team', container: 'group', mine: 3, total: 4, shown: true },
          { id: 'p2', title: 'Weekly Sync', container: 'roster', mine: 2, total: 3, shown: true }
        ],
        buckets: [
          { id: 'b1', planId: 'p1', name: 'Fazendo', orderHint: '8585' },
          { id: 'b2', planId: 'p1', name: 'A fazer', orderHint: '8586' },
          { id: 'b3', planId: 'p2', name: 'Ações da reunião', orderHint: '8585' }
        ],
        tasks: [
          { id: 't1', title: 'Renovar certificado TLS da API', planId: 'p1', bucketId: 'b1', bucketName: 'Fazendo', percentComplete: 50, priority: 1, dueDateTime: '2026-12-03T00:00:00Z', createdDateTime: null, etag: 'W/"t1"', hasDescription: true, checklistItemCount: 3, activeChecklistItemCount: 1, assignedToMe: true, assigneeCount: 1 },
          { id: 't2', title: 'Revisar regras do balanceador', planId: 'p1', bucketId: 'b1', bucketName: 'Fazendo', percentComplete: 50, priority: 3, dueDateTime: '2026-12-18T00:00:00Z', createdDateTime: null, etag: 'W/"t2"', assignedToMe: true, assigneeCount: 1 },
          { id: 't3', title: 'Documentar runbook de rollback', planId: 'p1', bucketId: 'b2', bucketName: 'A fazer', percentComplete: 0, priority: 5, dueDateTime: null, createdDateTime: null, etag: 'W/"t3"', assignedToMe: true, assigneeCount: 1 },
          { id: 't4', title: 'Validar métricas de latência pós-release', planId: 'p2', bucketId: 'b3', bucketName: 'Ações da reunião', percentComplete: 50, priority: 3, dueDateTime: '2026-12-15T00:00:00Z', createdDateTime: null, etag: 'W/"t4"', checklistItemCount: 2, activeChecklistItemCount: 2, assignedToMe: true, assigneeCount: 1 },
          { id: 't5', title: 'Compartilhar resumo da sprint', planId: 'p2', bucketId: 'b3', bucketName: 'Ações da reunião', percentComplete: 0, priority: 5, dueDateTime: null, createdDateTime: null, etag: 'W/"t5"', assignedToMe: true, assigneeCount: 1 },
          { id: 't6', title: 'Definir agenda da retrospectiva', planId: 'p2', bucketId: 'b3', bucketName: 'Ações da reunião', percentComplete: 0, priority: 5, dueDateTime: null, createdDateTime: null, assignedToMe: false, assigneeCount: 0 },
          { id: 't7', title: 'Atualizar dashboard de observabilidade', planId: 'p1', bucketId: 'b1', bucketName: 'Fazendo', percentComplete: 50, priority: 5, dueDateTime: null, createdDateTime: null, etag: 'W/"t7"', assignedToMe: false, assigneeCount: 1 }
        ]
      }
    }
  }
})
