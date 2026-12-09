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
          { id: 'p1', title: 'Platform Team', container: 'group', mine: 3, shown: true },
          { id: 'p2', title: 'Weekly Sync', container: 'roster', mine: 2, shown: true }
        ],
        tasks: [
          { id: 't1', title: 'Renovar certificado TLS da API', planId: 'p1', bucketName: 'Fazendo', percentComplete: 50, priority: 1, dueDateTime: '2026-12-03T00:00:00Z', createdDateTime: null },
          { id: 't2', title: 'Revisar regras do balanceador', planId: 'p1', bucketName: 'Fazendo', percentComplete: 50, priority: 3, dueDateTime: '2026-12-18T00:00:00Z', createdDateTime: null },
          { id: 't3', title: 'Documentar runbook de rollback', planId: 'p1', bucketName: 'A fazer', percentComplete: 0, priority: 5, dueDateTime: null, createdDateTime: null },
          { id: 't4', title: 'Validar métricas de latência pós-release', planId: 'p2', bucketName: 'Ações da reunião', percentComplete: 50, priority: 3, dueDateTime: '2026-12-15T00:00:00Z', createdDateTime: null },
          { id: 't5', title: 'Compartilhar resumo da sprint', planId: 'p2', bucketName: 'Ações da reunião', percentComplete: 0, priority: 5, dueDateTime: null, createdDateTime: null }
        ]
      }
    }
  }
})
