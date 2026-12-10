// O contrato painel <-> worker, declarado uma vez: src/panel.tsx e src/worker.ts leem daqui.
export {}

/** Estado de um retrato do Planner. `ready` tem cards; os outros pedem uma ação ou explicam o erro. */
export type Status = 'needs-setup' | 'unauthenticated' | 'ready' | 'offline' | 'error'

export interface PlanInfo {
  id: string
  title: string
  /** `group` (grupo do Microsoft 365) ou `roster` (itens de ação de reunião/Loop), ou desconhecido. */
  container: string
  /** Quantos cards atribuídos a você estão neste plano. */
  mine: number
  /** Total de cards carregados neste plano (seus, sem responsável e da equipe). */
  total?: number
  /** Se o plano aparece no painel. */
  shown: boolean
}

export interface PlanBucket {
  id: string
  planId: string
  name: string
  orderHint: string
}

export interface TaskInfo {
  id: string
  title: string
  planId: string
  bucketId?: string
  bucketName: string
  /** 0 não iniciada, 50 em andamento, 100 concluída. */
  percentComplete: number
  /** 0 a 10; o Planner usa 1 urgente, 3 importante, 5 média, 9 baixa. */
  priority: number
  /** ISO 8601, ou null. */
  dueDateTime: string | null
  createdDateTime: string | null
  etag?: string
  hasDescription?: boolean
  checklistItemCount?: number
  activeChecklistItemCount?: number
  assignedToMe?: boolean
  assigneeCount?: number
}

export interface ChecklistItem {
  id: string
  title: string
  isChecked: boolean
  orderHint: string
}

export interface TaskDetails {
  taskId: string
  description: string
  checklist: ChecklistItem[]
  fetchedAt: number
  etag?: string
}

export interface Snapshot {
  status: Status
  message?: string
  fetchedAt: number | null
  tenantId: string | null
  plans: PlanInfo[]
  buckets?: PlanBucket[]
  tasks: TaskInfo[]
}

export interface TaskPatch {
  title?: string
  percentComplete?: 0 | 50 | 100
  priority?: number
  bucketId?: string
  dueDateTime?: string | null
}

export interface TaskUpdateResult {
  task: TaskInfo
  /** True quando houve conflito (409/412) ou ETag ausente e o estado mais recente foi recarregado. */
  conflict?: boolean
  message?: string
}

export interface ChecklistItemPatch {
  id: string
  title?: string
  isChecked?: boolean
  delete?: boolean
}

export interface TaskDetailsPatch {
  description?: string
  addChecklistItem?: { title: string; isChecked?: boolean }
  checklistItems?: ChecklistItemPatch[]
}

export interface TaskDetailsUpdateResult {
  details: TaskDetails
  conflict?: boolean
  message?: string
}

export interface AuthInfo {
  clientId: string | null
  tenantId: string | null
  connected: boolean
  authorizedAt: number | null
  scopes: string
  redirectUri: string
  protection: string
}

export type LoginStatus = { status: 'idle' | 'pending' | 'connected' | 'failed'; message?: string }

declare module 'orca' {
  interface PluginRequests {
    /** O último retrato; `refresh` força ler o Graph de novo. */
    'planner.get': { input: { refresh?: boolean }; output: Snapshot }
    /** Mostra ou esconde um plano no painel. */
    'plans.set': { input: { id: string; shown: boolean }; output: Snapshot }
    /** Lê os buckets atuais de um plano no Graph e sincroniza o snapshot local. */
    'plan.buckets': { input: { planId: string }; output: PlanBucket[] }
    /** Dados da conexão, sem tokens. */
    'auth.info': { output: AuthInfo }
    /** Salva client ID e tenant (quando vierem) e devolve a URL de login. */
    'auth.start': { input: { clientId?: string; tenantId?: string }; output: { url: string } }
    'auth.status': { output: LoginStatus }
    /** Deletes tokens stored locally. Does not revoke consent in Entra. */
    'auth.disconnect': { output: Snapshot }
    /** Lê descrição e checklist de um card sob demanda. */
    'task.details': { input: { id: string; refresh?: boolean }; output: TaskDetails }
    /** Atualiza campos do card usando ETag (If-Match) e devolve o estado autoritativo. */
    'task.update': { input: { id: string; etag?: string; patch: TaskPatch }; output: TaskUpdateResult }
    /** Atualiza descrição e checklist do card usando o ETag próprio de /details. */
    'task.details.update': { input: { id: string; patch: TaskDetailsPatch }; output: TaskDetailsUpdateResult }
  }
  interface PluginPanelEvents {
    /** Enviado a cada retrato novo e quando o login termina. */
    'planner.changed': { fetchedAt: number | null; status: Status }
  }
}
