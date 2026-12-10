// Harness HTTP local (127.0.0.1) para testes E2E do Dashboard em tela cheia (src/board.ts).
// Compila src/board.ts em memória com esbuild e serve com tokens reais --orca-* (dark/light)
// e um mock fiel de window.orca (ETags, conflitos 409, fotos base64 e board.prefs).
import { createServer } from 'node:http'
import { readFileSync } from 'node:fs'
import { fileURLToPath } from 'node:url'
import { dirname, join, resolve } from 'node:path'
import * as esbuild from 'esbuild'

const __dirname = dirname(fileURLToPath(import.meta.url))
const ROOT = resolve(__dirname, '../..')

const THEME_CSS = `
:root, html.dark {
  --orca-background: #0f1117;
  --orca-foreground: #eceff4;
  --orca-card: #161922;
  --orca-card-foreground: #eceff4;
  --orca-popover: #1b1f2b;
  --orca-popover-foreground: #eceff4;
  --orca-primary: #3b82f6;
  --orca-primary-foreground: #ffffff;
  --orca-secondary: #222736;
  --orca-secondary-foreground: #e2e8f0;
  --orca-muted: #1e2330;
  --orca-muted-foreground: #94a3b8;
  --orca-accent: #273045;
  --orca-accent-foreground: #f8fafc;
  --orca-destructive: #ef4444;
  --orca-destructive-foreground: #ffffff;
  --orca-border: #2a3142;
  --orca-input: #333c52;
  --orca-ring: #60a5fa;
  --orca-radius: 7px;
  --orca-font-sans: system-ui, -apple-system, BlinkMacSystemFont, "Segoe UI", sans-serif;
  --orca-font-mono: ui-monospace, SFMono-Regular, Menlo, monospace;
}

html.light {
  --orca-background: #f8fafc;
  --orca-foreground: #0f172a;
  --orca-card: #ffffff;
  --orca-card-foreground: #0f172a;
  --orca-popover: #ffffff;
  --orca-popover-foreground: #0f172a;
  --orca-primary: #2563eb;
  --orca-primary-foreground: #ffffff;
  --orca-secondary: #f1f5f9;
  --orca-secondary-foreground: #1e293b;
  --orca-muted: #e2e8f0;
  --orca-muted-foreground: #475569;
  --orca-accent: #e2e8f0;
  --orca-accent-foreground: #0f172a;
  --orca-destructive: #dc2626;
  --orca-destructive-foreground: #ffffff;
  --orca-border: #cbd5e1;
  --orca-input: #cbd5e1;
  --orca-ring: #2563eb;
}
`

async function buildBoardBundle() {
  const result = await esbuild.build({
    entryPoints: [join(ROOT, 'src/board.ts')],
    bundle: true,
    format: 'esm',
    target: 'es2022',
    write: false
  })
  return result.outputFiles[0].text
}

export async function startHarnessServer(port = 0) {
  const bundleJs = await buildBoardBundle()
  const mockJs = readFileSync(join(__dirname, 'mock-orca.js'), 'utf8')

  const server = createServer((req, res) => {
    const url = new URL(req.url ?? '/', 'http://127.0.0.1')
    if (url.pathname === '/board.js') {
      res.writeHead(200, { 'content-type': 'application/javascript; charset=utf-8' })
      res.end(bundleJs)
      return
    }
    if (url.pathname === '/mock-orca.js') {
      res.writeHead(200, { 'content-type': 'application/javascript; charset=utf-8' })
      res.end(mockJs)
      return
    }
    const theme = url.searchParams.get('theme') === 'light' ? 'light' : 'dark'
    res.writeHead(200, { 'content-type': 'text/html; charset=utf-8' })
    res.end(`<!doctype html>
<html lang="pt-BR" class="${theme}">
<head>
  <meta charset="utf-8" />
  <meta name="viewport" content="width=device-width, initial-scale=1" />
  <title>Quadro do Planner — E2E</title>
  <style>${THEME_CSS}</style>
</head>
<body>
  <div id="root"></div>
  <script src="/mock-orca.js"></script>
  <script type="module" src="/board.js"></script>
</body>
</html>`)
  })

  await new Promise((resolveListen, rejectListen) => {
    server.once('error', rejectListen)
    server.listen(port, '127.0.0.1', () => resolveListen())
  })

  const addr = server.address()
  const actualPort = typeof addr === 'object' && addr ? addr.port : port
  return {
    url: `http://127.0.0.1:${actualPort}`,
    close: () =>
      new Promise((resolveClose) => {
        server.close(() => resolveClose())
        server.closeAllConnections?.()
      })
  }
}

if (process.argv[1] === fileURLToPath(import.meta.url)) {
  const port = Number(process.env.E2E_PORT ?? 43210)
  const srv = await startHarnessServer(port)
  console.log(`E2E harness listening at ${srv.url}`)
}
