import fs from 'node:fs'
import os from 'node:os'
import path from 'node:path'
import { fileURLToPath } from 'node:url'

const SCRIPT_DIR = path.dirname(fileURLToPath(import.meta.url))
const ROOT = path.resolve(SCRIPT_DIR, '..')
const ORCA_PLUGIN_DIR = path.join(os.homedir(), '.orca', 'plugins', 'ppt-review')

function copyNoBom(src, dst, transform) {
  let content = fs.readFileSync(src, 'utf8')
  if (transform) content = transform(content)
  fs.mkdirSync(path.dirname(dst), { recursive: true })
  fs.writeFileSync(dst, content, 'utf8')
}

// Strip explicit `.ts` suffixes in relative imports for Orca's tsconfig/bundler compatibility
const stripTsExt = (code) => code.replace(/(from\s+['"]\.\/[^'"]+)\.ts(['"])/g, '$1$2')

// Copy Orca plugin manifest & static files
copyNoBom(path.join(ROOT, 'orca-plugin', 'orca-plugin.json'), path.join(ORCA_PLUGIN_DIR, 'orca-plugin.json'))
copyNoBom(path.join(ROOT, 'orca-plugin', 'tsconfig.json'), path.join(ORCA_PLUGIN_DIR, 'tsconfig.json'))
copyNoBom(path.join(ROOT, 'orca-plugin', 'src', 'protocol.ts'), path.join(ORCA_PLUGIN_DIR, 'src', 'protocol.ts'))
copyNoBom(path.join(ROOT, 'orca-plugin', 'src', 'worker.test.ts'), path.join(ORCA_PLUGIN_DIR, 'src', 'worker.test.ts'))

const coreFiles = ['types.ts', 'store.ts', 'renderer.ts', 'history.ts', 'system.ts', 'service.ts']
for (const file of coreFiles) {
  copyNoBom(path.join(ROOT, 'core', file), path.join(ORCA_PLUGIN_DIR, 'src', file), stripTsExt)
}

const uiFiles = ['index.html', 'style.css', 'bridge.js', 'main.js']
for (const file of uiFiles) {
  copyNoBom(path.join(ROOT, 'ui', file), path.join(ORCA_PLUGIN_DIR, 'panel', file))
}

const orcaWorker = `import type { OrcaWorkerApi } from 'orca/worker'
import { resolveOfficeCliInfo } from './renderer'
import { PptReviewService } from './service'

let activeService: PptReviewService | null = null

export default function activate(orca: OrcaWorkerApi): void {
  const oc = resolveOfficeCliInfo()
  orca.log(\`PPT 审阅批注 worker 已启动（共享核心 · 零端口本地 IPC，officecli=\${oc.source}）\`)

  const service = new PptReviewService({
    storage: {
      get: (key) => orca.storage.get(key),
      set: (key, value) => orca.storage.set(key, value as any)
    },
    async getWorkspaceRoots() {
      let focusedPath: string | null = null
      let focusedName: string | null = null
      const roots: Array<{ path: string; name?: string }> = []
      const [ctx, list] = await Promise.all([
        orca.host.has('workspace.readContext') ? orca.host.call('workspace.readContext', {}) : Promise.resolve(null),
        orca.host.has('workspace.list') ? orca.host.call('workspace.list', {}) : Promise.resolve(null)
      ])
      if (list && Array.isArray(list.workspaces)) {
        const focused = ctx?.workspaceId ? list.workspaces.find((w) => w.id === ctx.workspaceId) : undefined
        if (focused?.path) {
          focusedPath = focused.path
          focusedName = focused.name || ctx?.displayName || null
          roots.push({ path: focused.path, name: focused.name })
        }
        for (const ws of list.workspaces) {
          if (!ws.path || ws.hostId?.startsWith('ssh:') || ws.hostId?.startsWith('runtime:')) continue
          if (focused && ws.id === focused.id) continue
          roots.push({ path: ws.path, name: ws.name })
        }
      }
      return { focusedPath, focusedName, roots }
    },
    emit(event, payload) {
      orca.panels.post(event as any, payload as any)
    },
    log(msg) {
      orca.log(msg)
    }
  })

  activeService = service

  const methods = [
    'workspace.decks',
    'deck.pick',
    'deck.open',
    'slide.image',
    'comments.add',
    'comments.update',
    'comments.delete',
    'comments.clearResolved',
    'comments.aiPrompt',
    'deck.reveal',
    'history.list',
    'history.slide',
    'history.restore',
    'history.delete',
    'settings.info',
    'settings.setEngine',
    'settings.clearCache',
    'settings.clearHistory',
    'settings.clearDeckHistory',
    'settings.clearRecent',
    'settings.mcpInstall',
    'settings.mcpUninstall',
    'settings.checkUpdate',
    'settings.openUrl',
    'settings.openPath'
  ] as const

  for (const method of methods) {
    orca.panels.handle(method as any, (input) => service.dispatch(method, input) as any)
  }
}

export function deactivate(): void {
  activeService?.dispose()
  activeService = null
}
`

fs.writeFileSync(path.join(ORCA_PLUGIN_DIR, 'src', 'worker.ts'), orcaWorker, 'utf8')
console.log(`Synced shared core + UI + Orca manifest -> ${ORCA_PLUGIN_DIR}`)
