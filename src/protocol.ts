// O contrato painel <-> worker, declarado uma vez: src/panel.tsx e src/worker.ts leem daqui.
export {}

/** Estado de um retrato do Planner. `ready` tem cards; os outros pedem uma ação ou explicam o erro. */
export type Status = 'needs-setup' | 'unauthenticated' | 'ready' | 'offline' | 'error'

export interface PlanBucket {
  id: string
  planId: string
  name: string
  orderHint: string
}

export interface AssigneeInfo {
  id: string
  displayName: string
  isMe?: boolean
}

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
  /** Rótulos/categorias do plano (`category1`..`category25` -> nome configurado no Planner). */
  categories?: Record<string, string>
}

export interface TaskInfo {
  id: string
  title: string
  planId: string
  /** ID do bucket no Planner (para agrupamento exato no dashboard). */
  bucketId?: string
  bucketName: string
  /** 0 não iniciada, 50 em andamento, 100 concluída. */
  percentComplete: number
  /** 0 a 10; o Planner usa 1 urgente, 3 importante, 5 média, 9 baixa. */
  priority: number
  /** ISO 8601, ou null. */
  dueDateTime: string | null
  createdDateTime: string | null
  hasDescription?: boolean
  checklistItemCount?: number
  activeChecklistItemCount?: number
  assignedToMe?: boolean
  assigneeCount?: number
  /** IDs dos usuários atribuídos ao card (chaves válidas de `assignments`, sem `@odata.*`). */
  assigneeIds?: string[]
  /** Nomes resolvidos em memória via `User.ReadBasic.All` (com fallback seguro quando indisponível). */
  assignees?: AssigneeInfo[]
  /** Chaves de categoria aplicadas no card (ex.: `category1`). */
  appliedCategories?: string[]
  /** OrderHint do card no bucket, quando fornecido pelo Graph. */
  orderHint?: string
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
}

export interface Snapshot {
  status: Status
  message?: string
  fetchedAt: number | null
  tenantId: string | null
  /** ID do usuário autenticado (`/me`), quando disponível. */
  meId?: string | null
  /** Nome do usuário autenticado (`/me`), apenas em memória do worker. */
  meDisplayName?: string | null
  plans: PlanInfo[]
  /** Buckets de todos os planos visíveis, ordenados por `orderHint` (inclui buckets vazios). */
  buckets?: PlanBucket[]
  tasks: TaskInfo[]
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
    /** Dados da conexão, sem tokens. */
    'auth.info': { output: AuthInfo }
    /** Salva client ID e tenant (quando vierem) e devolve a URL de login. */
    'auth.start': { input: { clientId?: string; tenantId?: string }; output: { url: string } }
    'auth.status': { output: LoginStatus }
    /** Deletes tokens stored locally. Does not revoke consent in Entra. */
    'auth.disconnect': { output: Snapshot }
    /** Lê descrição e checklist de um card sob demanda (somente leitura). */
    'task.details': { input: { id: string; refresh?: boolean }; output: TaskDetails }
  }
  interface PluginPanelEvents {
    /** Enviado a cada retrato novo e quando o login termina. */
    'planner.changed': { fetchedAt: number | null; status: Status }
  }
}
