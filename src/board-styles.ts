// Estilos isolados do Dashboard em tela cheia usando exclusivamente tokens --orca-*.
// Zero fontes/recursos externos: 100% compatível com o frame isolado sem rede do Orca.

export const BOARD_CSS = `
:root {
  color-scheme: light dark;
  --planner-surface-col: color-mix(in srgb, var(--orca-muted) 55%, var(--orca-background));
  --planner-surface-hover: color-mix(in srgb, var(--orca-accent) 45%, var(--orca-card));
  --planner-border-soft: color-mix(in srgb, var(--orca-border) 75%, transparent);
  --planner-warning-bg: color-mix(in srgb, #d97706 16%, var(--orca-card));
  --planner-warning-fg: #d97706;
  --planner-success-bg: color-mix(in srgb, #16a34a 16%, var(--orca-card));
  --planner-success-fg: #16a34a;
  --planner-danger-bg: color-mix(in srgb, var(--orca-destructive) 16%, var(--orca-card));
  --planner-danger-fg: var(--orca-destructive);
  --planner-accent-bg: color-mix(in srgb, var(--orca-primary) 14%, var(--orca-card));
  --planner-accent-fg: var(--orca-primary);
}

html.dark {
  --planner-warning-fg: #fbbf24;
  --planner-success-fg: #4ade80;
}

*, *::before, *::after {
  box-sizing: border-box;
}

html, body {
  margin: 0;
  padding: 0;
  width: 100%;
  height: 100%;
  overflow: hidden;
  background: var(--orca-background);
  color: var(--orca-foreground);
  font-family: var(--orca-font-sans, system-ui, -apple-system, BlinkMacSystemFont, "Segoe UI", sans-serif);
  font-size: 13px;
  line-height: 1.45;
  -webkit-font-smoothing: antialiased;
}

#root, .app-shell {
  display: flex;
  flex-direction: column;
  width: 100%;
  height: 100vh;
  overflow: hidden;
  background: var(--orca-background);
  color: var(--orca-foreground);
}

button, input, select {
  font: inherit;
  color: inherit;
}

button:focus-visible,
input:focus-visible,
select:focus-visible,
summary:focus-visible,
tr[tabindex]:focus-visible {
  outline: 2px solid var(--orca-ring);
  outline-offset: 1px;
}

/* Header & Toolbar */
.topbar {
  flex-shrink: 0;
  display: flex;
  flex-direction: column;
  gap: 8px;
  padding: 10px 16px;
  background: var(--orca-card);
  border-bottom: 1px solid var(--orca-border);
}

.topbar-row {
  display: flex;
  align-items: center;
  justify-content: space-between;
  gap: 10px;
  flex-wrap: wrap;
}

.topbar-left, .topbar-right {
  display: flex;
  align-items: center;
  gap: 8px;
  flex-wrap: wrap;
}

.brand {
  display: inline-flex;
  align-items: center;
  gap: 8px;
  font-weight: 600;
  font-size: 14px;
  letter-spacing: -0.01em;
}

.brand-icon {
  width: 18px;
  height: 18px;
  color: var(--orca-primary);
  flex-shrink: 0;
}

.pill {
  display: inline-flex;
  align-items: center;
  gap: 4px;
  padding: 2px 8px;
  border-radius: 999px;
  font-size: 11px;
  font-weight: 500;
  background: var(--orca-secondary);
  color: var(--orca-secondary-foreground);
  white-space: nowrap;
}

.pill-accent {
  background: var(--planner-accent-bg);
  color: var(--planner-accent-fg);
}

.pill-muted {
  background: var(--orca-muted);
  color: var(--orca-muted-foreground);
}

.pill-danger {
  background: var(--planner-danger-bg);
  color: var(--planner-danger-fg);
}

.pill-warning {
  background: var(--planner-warning-bg);
  color: var(--planner-warning-fg);
}

.pill-success {
  background: var(--planner-success-bg);
  color: var(--planner-success-fg);
}

/* Controls */
.select, .search-input {
  height: 30px;
  padding: 0 10px;
  border-radius: var(--orca-radius, 6px);
  border: 1px solid var(--orca-input);
  background: var(--orca-background);
  color: var(--orca-foreground);
  font-size: 12.5px;
}

.select {
  padding-right: 24px;
  cursor: pointer;
  max-width: 240px;
}

.select-plan {
  font-weight: 500;
  max-width: 280px;
}

.search-wrap {
  position: relative;
  flex: 1 1 220px;
  min-width: 180px;
  max-width: 360px;
}

.search-input {
  width: 100%;
  padding-left: 28px;
}

.search-icon {
  position: absolute;
  left: 8px;
  top: 50%;
  transform: translateY(-50%);
  width: 14px;
  height: 14px;
  color: var(--orca-muted-foreground);
  pointer-events: none;
}

.segmented {
  display: inline-flex;
  padding: 2px;
  border-radius: var(--orca-radius, 6px);
  background: var(--orca-muted);
  border: 1px solid var(--orca-border);
}

.segmented-btn {
  display: inline-flex;
  align-items: center;
  gap: 5px;
  height: 24px;
  padding: 0 10px;
  border: 0;
  border-radius: calc(var(--orca-radius, 6px) - 2px);
  background: transparent;
  color: var(--orca-muted-foreground);
  font-size: 12px;
  font-weight: 500;
  cursor: pointer;
}

.segmented-btn[aria-pressed="true"] {
  background: var(--orca-card);
  color: var(--orca-foreground);
  box-shadow: 0 1px 2px rgba(0, 0, 0, 0.12);
}

.btn {
  display: inline-flex;
  align-items: center;
  justify-content: center;
  gap: 5px;
  height: 30px;
  padding: 0 10px;
  border-radius: var(--orca-radius, 6px);
  border: 1px solid var(--orca-border);
  background: var(--orca-secondary);
  color: var(--orca-secondary-foreground);
  font-size: 12px;
  font-weight: 500;
  cursor: pointer;
  white-space: nowrap;
}

.btn:hover:not(:disabled) {
  background: var(--orca-accent);
  color: var(--orca-accent-foreground);
}

.btn:disabled {
  opacity: 0.55;
  cursor: default;
}

.btn-primary {
  background: var(--orca-primary);
  color: var(--orca-primary-foreground);
  border-color: transparent;
}

.btn-primary:hover:not(:disabled) {
  opacity: 0.92;
  background: var(--orca-primary);
  color: var(--orca-primary-foreground);
}

.btn-ghost {
  background: transparent;
  border-color: transparent;
  color: var(--orca-muted-foreground);
}

.btn-ghost:hover:not(:disabled) {
  background: var(--orca-muted);
  color: var(--orca-foreground);
}

.btn-icon {
  width: 30px;
  padding: 0;
}

.btn-sm {
  height: 26px;
  padding: 0 8px;
  font-size: 12px;
}

.control-label {
  display: inline-flex;
  align-items: center;
  gap: 6px;
  font-size: 12px;
  color: var(--orca-muted-foreground);
}

.timestamp {
  font-size: 11.5px;
  color: var(--orca-muted-foreground);
  white-space: nowrap;
}

.filters-row {
  display: flex;
  align-items: center;
  gap: 6px;
  flex-wrap: wrap;
}

/* Warning Banner */
.banner {
  flex-shrink: 0;
  display: flex;
  align-items: center;
  justify-content: space-between;
  gap: 12px;
  padding: 8px 16px;
  font-size: 12.5px;
  background: var(--planner-warning-bg);
  color: var(--orca-foreground);
  border-bottom: 1px solid var(--orca-border);
}

.banner-text {
  display: flex;
  align-items: center;
  gap: 8px;
}

.banner-danger {
  background: var(--planner-danger-bg);
}

/* Main workspace + drawer split */
.workspace {
  flex: 1 1 auto;
  min-height: 0;
  display: flex;
  overflow: hidden;
  position: relative;
}

.main-area {
  flex: 1 1 auto;
  min-width: 0;
  min-height: 0;
  display: flex;
  flex-direction: column;
  overflow: hidden;
}

/* Kanban Board View */
.board-scroll {
  flex: 1 1 auto;
  min-height: 0;
  display: flex;
  align-items: flex-start;
  gap: 14px;
  padding: 16px;
  overflow-x: auto;
  overflow-y: hidden;
}

.column {
  width: 304px;
  min-width: 288px;
  max-width: 320px;
  flex: 0 0 auto;
  max-height: 100%;
  display: flex;
  flex-direction: column;
  border-radius: calc(var(--orca-radius, 8px) + 2px);
  background: var(--planner-surface-col);
  border: 1px solid var(--planner-border-soft);
  overflow: hidden;
}

.column-header {
  flex-shrink: 0;
  display: flex;
  align-items: flex-start;
  justify-content: space-between;
  gap: 8px;
  padding: 10px 12px 8px;
  border-bottom: 1px solid var(--planner-border-soft);
}

.column-title-wrap {
  min-width: 0;
  display: flex;
  flex-direction: column;
  gap: 2px;
}

.column-title {
  margin: 0;
  font-size: 13px;
  font-weight: 600;
  color: var(--orca-foreground);
  overflow: hidden;
  text-overflow: ellipsis;
  white-space: nowrap;
}

.column-subtitle {
  font-size: 11px;
  color: var(--orca-muted-foreground);
  overflow: hidden;
  text-overflow: ellipsis;
  white-space: nowrap;
}

.column-body {
  flex: 1 1 auto;
  min-height: 0;
  overflow-y: auto;
  padding: 10px;
  display: flex;
  flex-direction: column;
  gap: 8px;
}

.column-empty {
  padding: 18px 10px;
  text-align: center;
  font-size: 12px;
  color: var(--orca-muted-foreground);
  border: 1px dashed var(--orca-border);
  border-radius: var(--orca-radius, 6px);
  display: flex;
  flex-direction: column;
  align-items: center;
  gap: 8px;
}

/* Task Card */
.card {
  width: 100%;
  text-align: left;
  display: flex;
  flex-direction: column;
  gap: 7px;
  padding: 10px 11px;
  border-radius: var(--orca-radius, 8px);
  border: 1px solid var(--orca-border);
  background: var(--orca-card);
  color: var(--orca-card-foreground);
  cursor: pointer;
  transition: border-color 0.12s ease, background-color 0.12s ease, box-shadow 0.12s ease;
}

.card:hover {
  border-color: var(--orca-ring);
  background: var(--planner-surface-hover);
}

.card[aria-current="true"] {
  border-color: var(--orca-primary);
  box-shadow: 0 0 0 1px var(--orca-primary);
}

.card-completed {
  opacity: 0.72;
}

.card-title {
  font-size: 13px;
  font-weight: 500;
  line-height: 1.35;
  color: var(--orca-card-foreground);
  word-break: break-word;
}

.card-completed .card-title {
  text-decoration: line-through;
  color: var(--orca-muted-foreground);
}

.card-categories {
  display: flex;
  flex-wrap: wrap;
  gap: 4px;
}

.cat-chip {
  display: inline-flex;
  align-items: center;
  gap: 4px;
  max-width: 100%;
  padding: 1px 6px;
  border-radius: 4px;
  font-size: 10.5px;
  font-weight: 600;
  color: #ffffff;
  overflow: hidden;
  text-overflow: ellipsis;
  white-space: nowrap;
}

.card-meta {
  display: flex;
  flex-wrap: wrap;
  align-items: center;
  gap: 5px;
}

.card-footer {
  display: flex;
  align-items: center;
  justify-content: space-between;
  gap: 8px;
  padding-top: 4px;
  border-top: 1px solid var(--planner-border-soft);
  font-size: 11px;
  color: var(--orca-muted-foreground);
}

.card-context {
  min-width: 0;
  overflow: hidden;
  text-overflow: ellipsis;
  white-space: nowrap;
}

.avatar-stack {
  display: inline-flex;
  align-items: center;
  gap: 3px;
  flex-shrink: 0;
}

.avatar {
  display: inline-flex;
  align-items: center;
  justify-content: center;
  width: 22px;
  height: 22px;
  border-radius: 999px;
  font-size: 10px;
  font-weight: 600;
  background: var(--orca-secondary);
  color: var(--orca-secondary-foreground);
  border: 1px solid var(--orca-border);
  flex-shrink: 0;
}

.avatar-me {
  background: var(--planner-accent-bg);
  color: var(--planner-accent-fg);
  border-color: var(--planner-accent-fg);
}

.completed-details {
  margin-top: 4px;
  border-top: 1px solid var(--planner-border-soft);
  padding-top: 6px;
}

.completed-details > summary {
  cursor: pointer;
  font-size: 12px;
  font-weight: 500;
  color: var(--orca-muted-foreground);
  padding: 4px 2px;
  user-select: none;
}

.completed-list {
  display: flex;
  flex-direction: column;
  gap: 7px;
  margin-top: 6px;
}

/* List / Table View */
.list-scroll {
  flex: 1 1 auto;
  min-height: 0;
  overflow: auto;
  padding: 14px 16px;
}

.data-table {
  width: 100%;
  border-collapse: separate;
  border-spacing: 0;
  background: var(--orca-card);
  border: 1px solid var(--orca-border);
  border-radius: var(--orca-radius, 8px);
  overflow: hidden;
}

.data-table thead th {
  position: sticky;
  top: 0;
  z-index: 2;
  text-align: left;
  padding: 0;
  background: var(--orca-muted);
  border-bottom: 1px solid var(--orca-border);
  font-size: 11.5px;
  font-weight: 600;
  color: var(--orca-muted-foreground);
  white-space: nowrap;
}

.th-sort {
  width: 100%;
  display: inline-flex;
  align-items: center;
  justify-content: flex-start;
  gap: 4px;
  padding: 8px 10px;
  border: 0;
  background: transparent;
  color: inherit;
  font-weight: 600;
  cursor: pointer;
  text-align: left;
}

.th-sort:hover {
  color: var(--orca-foreground);
}

.data-table tbody tr {
  cursor: pointer;
  transition: background-color 0.1s ease;
}

.data-table tbody tr:hover {
  background: var(--planner-surface-hover);
}

.data-table tbody tr[aria-selected="true"] {
  background: var(--planner-accent-bg);
}

.data-table tbody td {
  padding: 8px 10px;
  border-bottom: 1px solid var(--planner-border-soft);
  vertical-align: middle;
  font-size: 12.5px;
}

.data-table tbody tr:last-child td {
  border-bottom: 0;
}

.cell-title {
  font-weight: 500;
  max-width: 340px;
  word-break: break-word;
}

.cell-title-done {
  text-decoration: line-through;
  color: var(--orca-muted-foreground);
}

.cell-muted {
  color: var(--orca-muted-foreground);
}

.cell-nowrap {
  white-space: nowrap;
}

/* Detail Drawer (Read-Only) */
.drawer {
  flex: 0 0 380px;
  width: 380px;
  max-width: 100%;
  min-height: 0;
  display: flex;
  flex-direction: column;
  background: var(--orca-card);
  border-left: 1px solid var(--orca-border);
  overflow: hidden;
}

.drawer-header {
  flex-shrink: 0;
  display: flex;
  align-items: center;
  justify-content: space-between;
  gap: 8px;
  padding: 10px 14px;
  border-bottom: 1px solid var(--orca-border);
}

.drawer-header-left {
  display: flex;
  align-items: center;
  gap: 8px;
}

.drawer-header-title {
  font-size: 12.5px;
  font-weight: 600;
  color: var(--orca-muted-foreground);
}

.drawer-body {
  flex: 1 1 auto;
  min-height: 0;
  overflow-y: auto;
  padding: 14px;
  display: flex;
  flex-direction: column;
  gap: 14px;
}

.drawer-task-title {
  margin: 0;
  font-size: 15px;
  font-weight: 600;
  line-height: 1.35;
  word-break: break-word;
}

.drawer-actions {
  display: flex;
  align-items: center;
  gap: 8px;
  flex-wrap: wrap;
}

.meta-grid {
  margin: 0;
  display: grid;
  grid-template-columns: 104px 1fr;
  gap: 7px 10px;
  font-size: 12.5px;
}

.meta-grid dt {
  color: var(--orca-muted-foreground);
  font-weight: 500;
}

.meta-grid dd {
  margin: 0;
  word-break: break-word;
}

.assignee-list {
  display: flex;
  flex-wrap: wrap;
  gap: 5px;
}

.assignee-tag {
  display: inline-flex;
  align-items: center;
  gap: 5px;
  padding: 2px 7px 2px 3px;
  border-radius: 999px;
  background: var(--orca-muted);
  font-size: 12px;
}

.assignee-tag .avatar {
  width: 18px;
  height: 18px;
  font-size: 9px;
}

.section-heading {
  margin: 0;
  font-size: 12px;
  font-weight: 600;
  text-transform: uppercase;
  letter-spacing: 0.03em;
  color: var(--orca-muted-foreground);
}

.section-header-row {
  display: flex;
  align-items: center;
  justify-content: space-between;
  gap: 8px;
}

.description-box {
  padding: 10px 12px;
  border-radius: var(--orca-radius, 6px);
  border: 1px solid var(--orca-border);
  background: var(--orca-background);
  white-space: pre-wrap;
  word-break: break-word;
  font-size: 12.5px;
  line-height: 1.5;
}

.checklist-list {
  list-style: none;
  margin: 0;
  padding: 0;
  display: flex;
  flex-direction: column;
  gap: 6px;
}

.checklist-item {
  display: flex;
  align-items: flex-start;
  gap: 8px;
  padding: 6px 8px;
  border-radius: var(--orca-radius, 6px);
  background: var(--orca-background);
  border: 1px solid var(--planner-border-soft);
  font-size: 12.5px;
}

.checklist-item input[type="checkbox"] {
  margin-top: 2px;
  flex-shrink: 0;
}

.checklist-done {
  text-decoration: line-through;
  color: var(--orca-muted-foreground);
}

.drawer-footer {
  flex-shrink: 0;
  padding: 9px 14px;
  border-top: 1px solid var(--orca-border);
  font-size: 11.5px;
  color: var(--orca-muted-foreground);
  background: var(--orca-background);
}

/* States: Loading, Setup, Error, Empty */
.center-state {
  flex: 1 1 auto;
  display: flex;
  align-items: center;
  justify-content: center;
  padding: 32px 20px;
}

.state-card {
  max-width: 440px;
  width: 100%;
  padding: 22px;
  border-radius: calc(var(--orca-radius, 8px) + 2px);
  border: 1px solid var(--orca-border);
  background: var(--orca-card);
  display: flex;
  flex-direction: column;
  gap: 12px;
  text-align: left;
}

.state-card h2 {
  margin: 0;
  font-size: 15px;
  font-weight: 600;
}

.state-card p {
  margin: 0;
  color: var(--orca-muted-foreground);
  font-size: 13px;
}

.skeleton-line {
  height: 12px;
  border-radius: 4px;
  background: var(--orca-muted);
  opacity: 0.7;
}

.error-box {
  padding: 10px 12px;
  border-radius: var(--orca-radius, 6px);
  background: var(--planner-danger-bg);
  border: 1px solid var(--planner-danger-fg);
  font-size: 12.5px;
  display: flex;
  flex-direction: column;
  gap: 8px;
}

.spin {
  animation: planner-spin 0.9s linear infinite;
}

@keyframes planner-spin {
  from { transform: rotate(0deg); }
  to { transform: rotate(360deg); }
}

@media (max-width: 820px) {
  .drawer {
    position: absolute;
    inset: 0 0 0 auto;
    z-index: 20;
    width: min(380px, 100%);
    box-shadow: -8px 0 24px rgba(0, 0, 0, 0.25);
  }
}
`
