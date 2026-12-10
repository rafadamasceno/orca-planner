// O contrato painel/dashboard <-> worker, declarado uma vez: src/panel.tsx, src/board.ts e src/worker.ts leem daqui.
export {}

/** Estado de um retrato do Planner. `ready` tem cards; os outros pedem uma ação ou explicam o erro. */
export type Status = 'needs-setup' | 'unauthenticated' | 'ready' | 'offline' | 'error'

export interface PlanBucket {
  id: string
  planId: string
  name: string
  orderHint: string
  etag?: string
}

export interface AssigneeInfo {
  id: string
  displayName: string
  isMe?: boolean
  /** Foto 48x48 em data URL (apenas em memória do worker; nunca persistida em storage:own). */
  photoDataUrl?: string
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
  /** ID do bucket no Planner (para edição e agrupamento exato no dashboard). */
  bucketId?: string
  bucketName: string
  /** 0 não iniciada, 50 em andamento, 100 concluída. */
  percentComplete: number
  /** 0 a 10; o Planner usa 1 urgente, 3 importante, 5 média, 9 baixa. */
  priority: number
  /** Data de início ISO 8601, ou null. */
  startDateTime?: string | null
  /** ISO 8601, ou null. */
  dueDateTime: string | null
  createdDateTime: string | null
  etag?: string
  hasDescription?: boolean
  checklistItemCount?: number
  activeChecklistItemCount?: number
  assignedToMe?: boolean
  assigneeCount?: number
  /** IDs dos usuários atribuídos ao card (chaves válidas de `assignments`, sem `@odata.*`). */
  assigneeIds?: string[]
  /** Nomes e fotos resolvidos em memória via `User.ReadBasic.All` (com fallback seguro). */
  assignees?: AssigneeInfo[]
  /** Chaves de categoria aplicadas no card (ex.: `category1`). */
  appliedCategories?: string[]
  /** OrderHint do card no bucket, quando fornecido pelo Graph. */
  orderHint?: string
  /** OrderHint do card no quadro de buckets (`/bucketTaskBoardFormat`), quando disponível. */
  bucketOrderHint?: string
  /** ETag de `/planner/tasks/{id}/bucketTaskBoardFormat` para reordenação com `If-Match`. */
  bucketFormatEtag?: string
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
  /** ID do usuário autenticado (`/me`), quando disponível. */
  meId?: string | null
  /** Nome do usuário autenticado (`/me`), apenas em memória do worker. */
  meDisplayName?: string | null
  /** Foto 48x48 do usuário autenticado (`/me/photos/48x48/$value`), apenas em memória do worker. */
  mePhotoDataUrl?: string | null
  plans: PlanInfo[]
  /** Buckets de todos os planos visíveis, ordenados por `orderHint` (inclui buckets vazios). */
  buckets?: PlanBucket[]
  tasks: TaskInfo[]
}

export type TaskAssignmentPatchValue =
  | { '@odata.type': '#microsoft.graph.plannerAssignment'; orderHint: string }
  | null

export interface TaskPatch {
  title?: string
  percentComplete?: 0 | 50 | 100
  priority?: number
  bucketId?: string
  startDateTime?: string | null
  dueDateTime?: string | null
  orderHint?: string
  bucketOrderHint?: string
  assignments?: Record<string, TaskAssignmentPatchValue>
}

export interface TaskUpdateResult {
  task: TaskInfo
  /** True quando houve conflito (409/412) ou ETag ausente e o estado mais recente foi recarregado. */
  conflict?: boolean
  message?: string
}

export interface BucketPatch {
  name?: string
  orderHint?: string
}

export interface BucketUpdateResult {
  bucket: PlanBucket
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

export interface BoardPrefs {
  viewMode?: 'board' | 'list'
  groupBy?: 'bucket' | 'assignee' | 'status'
  filters?: {
    planId?: string
    assignee?: string
    status?: string
    priority?: string
    bucket?: string
    due?: string
    category?: string
  }
  sortColumn?: 'title' | 'plan' | 'bucket' | 'assignee' | 'status' | 'priority' | 'due' | 'checklist'
  sortDirection?: 'asc' | 'desc'
  /** Ordem manual de colunas no agrupamento `Atribuído a` (IDs das colunas, ex.: `assignee:me`). */
  assigneeColumnOrder?: string[]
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
    'task.update': { input: { id: string; etag?: string; bucketFormatEtag?: string; patch: TaskPatch }; output: TaskUpdateResult }
    /** Atualiza descrição e checklist do card usando o ETag próprio de /details. */
    'task.details.update': { input: { id: string; patch: TaskDetailsPatch }; output: TaskDetailsUpdateResult }
    /** Atualiza ordem/nome de um bucket usando ETag (If-Match). */
    'bucket.update': { input: { id: string; etag?: string; patch: BucketPatch }; output: BucketUpdateResult }
    /** Lê preferências persistidas do dashboard em tela cheia (`storage:own`). */
    'board.prefs.get': { output: BoardPrefs }
    /** Salva preferências do dashboard em tela cheia (`storage:own`). */
    'board.prefs.set': { input: BoardPrefs; output: BoardPrefs }
    /** Envia um card do dashboard para abrir em destaque no painel lateral. */
    'panel.focusTask': { input: { taskId: string }; output: { ok: true } }
    /** Consome (lê e limpa) um card pendente enviado ao painel lateral antes de ele abrir. */
    'panel.consumeFocusTask': { output: { taskId: string | null } }
  }
  interface PluginPanelEvents {
    /** Enviado a cada retrato novo e quando o login termina. */
    'planner.changed': { fetchedAt: number | null; status: Status }
    /** Solicita ao painel lateral abrir os detalhes do card indicado. */
    'planner.focusTask': { taskId: string }
  }
}
