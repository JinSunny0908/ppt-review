#!/usr/bin/env node
import { spawn } from 'node:child_process'
import fs from 'node:fs'
import path from 'node:path'
import readline from 'node:readline'
import { fileURLToPath } from 'node:url'
import { ensureDeckRendered, resolveOfficeCliInfo } from '../core/renderer.ts'
import { PptReviewService, createFileStorageAdapter } from '../core/service.ts'
import { buildAiPrompt, getCommentsPath, readCommentsDoc, setCommentsStatusInDoc } from '../core/store.ts'
import type { PromptScope, RenderEnginePreference } from '../core/types.ts'

const CLI_DIR = path.dirname(fileURLToPath(import.meta.url))
const ROOT_DIR = path.resolve(CLI_DIR, '..')
const UI_DIR = path.join(ROOT_DIR, 'ui')
const HOST_EXE = path.join(ROOT_DIR, 'host-win', 'dist', 'ppt-review-host.exe')

function printHelp(): void {
  console.log(`ppt-review — 严格 0 端口跨平台 PPT 视觉审阅 CLI（内嵌 officecli）

用法:
  ppt-review [open] [file.pptx] [--engine officecli|powerpoint-com] [--width 1180] [--height 780]
  ppt-review render <file.pptx> [--engine officecli|powerpoint-com] [--force] [--json]
  ppt-review comments <file.pptx> [--scope comments|notes|all] [--status open|resolved|all] [--slide <n>] [--json]
  ppt-review resolve <file.pptx> <id1> [id2...] [--reopen] [--json]
  ppt-review prompt <file.pptx> [--scope comments|notes|all] [--slide <n>] [--all]
  ppt-review doctor [--json]
  ppt-review mcp

说明:
  - 独立桌面窗口通过 Edge WebView2 虚拟主机映射 + stdin/stdout NDJSON 管道通信，不监听任何 TCP/UDP 端口。
  - 批注实时写入同目录 <文件名>.ppt-comments.json，支持 Codex / OpenCode / Antigravity / Orca / Claude Code 等任意 AI 平台读取。`)
}

function getFlag(args: string[], name: string): string | undefined {
  const idx = args.indexOf(name)
  if (idx >= 0 && idx + 1 < args.length) return args[idx + 1]
  return undefined
}

function hasFlag(args: string[], name: string): boolean {
  return args.includes(name)
}

function positionalArgs(args: string[], valueFlags: Set<string>): string[] {
  const out: string[] = []
  for (let i = 0; i < args.length; i++) {
    const a = args[i]
    if (valueFlags.has(a)) {
      i += 1
      continue
    }
    if (a.startsWith('--')) continue
    out.push(a)
  }
  return out
}

async function cmdOpen(args: string[]): Promise<void> {
  if (process.platform !== 'win32') {
    throw new Error('独立零端口 WebView2 桌面宿主当前仅支持 Windows')
  }
  if (!fs.existsSync(HOST_EXE)) {
    throw new Error(`未找到桌面宿主可执行文件: ${HOST_EXE}，请先运行 npm run build-host`)
  }

  const valueFlags = new Set(['--engine', '--width', '--height', '--auto-close-ms', '--cwd'])
  const pos = positionalArgs(args, valueFlags)
  const deckPath = pos[0] ? path.resolve(pos[0]) : null
  const cwdPath = getFlag(args, '--cwd') ? path.resolve(getFlag(args, '--cwd')!) : process.cwd()
  const engineFlag = getFlag(args, '--engine') as RenderEnginePreference | undefined
  const width = getFlag(args, '--width') || '1180'
  const height = getFlag(args, '--height') || '780'
  const autoCloseMs = getFlag(args, '--auto-close-ms')

  if (deckPath && !fs.existsSync(deckPath)) {
    throw new Error(`找不到目标 PPT 文件或目录: ${deckPath}`)
  }

  const title = deckPath ? `PPT 审阅批注 · ${path.basename(deckPath)}` : 'PPT 审阅批注 · 0 端口桌面版'
  const hostArgs = ['--ui-dir', UI_DIR, '--title', title, '--width', width, '--height', height]
  if (autoCloseMs) {
    hostArgs.push('--auto-close-ms', autoCloseMs)
  }

  const child = spawn(HOST_EXE, hostArgs, {
    stdio: ['pipe', 'pipe', 'inherit'],
    windowsHide: false
  })

  function sendToWebView(msg: unknown): void {
    if (!child.stdin.writable || child.killed) return
    child.stdin.write(JSON.stringify(msg) + '\n', 'utf8')
  }

  const storage = createFileStorageAdapter()
  if (engineFlag === 'officecli' || engineFlag === 'powerpoint-com') {
    await storage.set('preferredEngine', engineFlag)
  }

  const service = new PptReviewService(
    {
      storage,
      async getWorkspaceRoots() {
        const roots: Array<{ path: string; name?: string }> = []
        if (deckPath) {
          const deckDir = fs.statSync(deckPath).isDirectory() ? deckPath : path.dirname(deckPath)
          roots.push({ path: deckDir, name: path.basename(deckDir) })
        }
        if (!roots.some((r) => r.path.toLowerCase() === cwdPath.toLowerCase())) {
          roots.push({ path: cwdPath, name: path.basename(cwdPath) })
        }
        return {
          focusedPath: roots[0]?.path || cwdPath,
          focusedName: roots[0]?.name || path.basename(cwdPath),
          roots
        }
      },
      emit(event, payload) {
        sendToWebView({ type: 'event', event, payload })
      },
      log(msg) {
        console.error(`[ppt-review] ${msg}`)
      }
    },
    { initialDeckPath: deckPath }
  )

  const rl = readline.createInterface({ input: child.stdout, crlfDelay: Infinity })
  rl.on('line', (line) => {
    const trimmed = line.trim()
    if (!trimmed) return
    let msg: any
    try {
      msg = JSON.parse(trimmed)
    } catch {
      return
    }
    if (msg.type === 'req' && typeof msg.id === 'string' && typeof msg.name === 'string') {
      void service
        .dispatch(msg.name, msg.input)
        .then((output) => {
          sendToWebView({ type: 'res', id: msg.id, ok: true, output })
        })
        .catch((err: unknown) => {
          sendToWebView({
            type: 'res',
            id: msg.id,
            ok: false,
            error: err instanceof Error ? err.message : String(err)
          })
        })
    }
  })

  await new Promise<void>((resolve) => {
    child.on('exit', () => {
      rl.close()
      service.dispose()
      resolve()
    })
  })
}

async function cmdRender(args: string[]): Promise<void> {
  const pos = positionalArgs(args, new Set(['--engine']))
  if (!pos[0]) throw new Error('请指定要渲染的 .pptx 文件路径')
  const deckPath = path.resolve(pos[0])
  const engine = (getFlag(args, '--engine') as RenderEnginePreference | undefined) || 'officecli'
  const force = hasFlag(args, '--force')
  const asJson = hasFlag(args, '--json')

  const { cacheDir, cache, fromCache } = await ensureDeckRendered(deckPath, force, engine)
  const out = {
    deckPath,
    commentsPath: getCommentsPath(deckPath),
    cacheDir,
    renderer: cache.renderer,
    fromCache,
    slideCount: cache.slides.length,
    slideSize: cache.slideSize,
    slides: cache.slides.map((s) => ({
      index: s.index,
      title: s.title,
      shapeCount: s.shapes.length
    }))
  }
  if (asJson) {
    console.log(JSON.stringify(out, null, 2))
  } else {
    console.log(`渲染成功 (${out.renderer}${fromCache ? ', 命中缓存' : ''}): ${out.deckPath}`)
    console.log(`共 ${out.slideCount} 页 | 批注 JSON: ${out.commentsPath}`)
  }
}

function cmdComments(args: string[]): void {
  const pos = positionalArgs(args, new Set(['--status', '--slide', '--scope']))
  if (!pos[0]) throw new Error('请指定 .pptx 文件路径')
  const deckPath = path.resolve(pos[0])
  const status = getFlag(args, '--status') || 'open'
  const rawScope = getFlag(args, '--scope') || 'comments'
  const scope: PromptScope = rawScope === 'notes' || rawScope === 'all' ? rawScope : 'comments'
  const slideFilter = getFlag(args, '--slide') ? Number(getFlag(args, '--slide')) : null
  const asJson = hasFlag(args, '--json')

  const doc = readCommentsDoc(deckPath)
  const filteredComments =
    scope === 'notes'
      ? []
      : doc.comments.filter((c) => {
          if (status !== 'all' && c.status !== status) return false
          if (slideFilter && c.slide !== slideFilter) return false
          return true
        })
  const filteredNotes =
    scope === 'comments'
      ? []
      : (doc.notes || []).filter((n) => {
          if (status !== 'all' && n.status !== status) return false
          if (slideFilter && n.slide !== slideFilter) return false
          return true
        })

  if (asJson) {
    console.log(
      JSON.stringify(
        {
          deckPath: doc.deckPath,
          commentsPath: doc.commentsPath,
          scope,
          summary: doc.summary,
          notesSummary: doc.notesSummary,
          comments: filteredComments,
          notes: filteredNotes
        },
        null,
        2
      )
    )
    return
  }

  console.log(`PPT: ${doc.deckPath}`)
  console.log(
    `JSON: ${doc.commentsPath} (审阅批注: 待处理 ${doc.summary.open}/已解决 ${doc.summary.resolved} | 演讲者备注: 待处理 ${doc.notesSummary.open}/已解决 ${doc.notesSummary.resolved})`
  )
  if (filteredComments.length === 0 && filteredNotes.length === 0) {
    console.log('（无匹配条目）')
    return
  }
  for (const c of filteredComments) {
    const target = c.target ? ` | ${c.target.shapeName}` : ''
    console.log(`- [${c.id}] P${c.slide} [${c.category}] (${c.status})${target}: ${c.text}`)
  }
  for (const n of filteredNotes) {
    console.log(`- [${n.id}] P${n.slide} [演讲者备注] (${n.status}): ${n.text}`)
  }
}

function cmdResolve(args: string[]): void {
  const pos = positionalArgs(args, new Set())
  if (pos.length < 2) throw new Error('用法: ppt-review resolve <file.pptx> <id1> [id2...] [--reopen]')
  const deckPath = path.resolve(pos[0])
  const ids = pos.slice(1)
  const status = hasFlag(args, '--reopen') ? 'open' : 'resolved'
  const asJson = hasFlag(args, '--json')

  const doc = readCommentsDoc(deckPath)
  const res = setCommentsStatusInDoc(doc, ids, status)
  if (asJson) {
    console.log(
      JSON.stringify(
        {
          commentsPath: res.doc.commentsPath,
          updatedIds: res.updatedIds,
          status,
          summary: res.doc.summary
        },
        null,
        2
      )
    )
  } else {
    console.log(`已更新 ${res.updatedIds.length} 条批注为 ${status}: ${res.updatedIds.join(', ')}`)
  }
}

function cmdPrompt(args: string[]): void {
  const pos = positionalArgs(args, new Set(['--scope', '--slide']))
  if (!pos[0]) throw new Error('请指定 .pptx 文件路径')
  const deckPath = path.resolve(pos[0])
  const rawScope = getFlag(args, '--scope') || 'comments'
  const scope: PromptScope = rawScope === 'notes' || rawScope === 'all' ? rawScope : 'comments'
  const slideFilter = getFlag(args, '--slide') ? Number(getFlag(args, '--slide')) : null
  const doc = readCommentsDoc(deckPath)
  const { prompt } = buildAiPrompt(doc, {
    includeResolved: hasFlag(args, '--all'),
    scope,
    slide: slideFilter
  })
  console.log(prompt)
}

function cmdDoctor(args: string[]): void {
  const oc = resolveOfficeCliInfo()
  const hostExists = fs.existsSync(HOST_EXE)
  const mcpServerPath = path.join(ROOT_DIR, 'mcp', 'server.ts')
  const info = {
    rootDir: ROOT_DIR,
    zeroPort: true,
    officecli: oc,
    desktopHost: { path: HOST_EXE, ready: hostExists },
    mcpServer: { path: mcpServerPath, ready: fs.existsSync(mcpServerPath) },
    mcpConfigExample: {
      mcpServers: {
        'ppt-review': {
          command: 'ppt-review-mcp',
          args: []
        }
      }
    }
  }
  if (hasFlag(args, '--json')) {
    console.log(JSON.stringify(info, null, 2))
  } else {
    console.log('ppt-review 环境检查（严格 0 端口模式）')
    console.log(`- 安装目录: ${info.rootDir}`)
    console.log(`- 内嵌 officecli: ${oc.binary || '未找到'} (来源: ${oc.source})`)
    console.log(`- 0 端口桌面宿主: ${hostExists ? '就绪' : '缺失'} (${HOST_EXE})`)
    console.log(`- stdio MCP Server: ${info.mcpServer.ready ? '就绪' : '缺失'} (${mcpServerPath})`)
  }
}

async function main(): Promise<void> {
  const argv = process.argv.slice(2)
  if (argv.length === 0) {
    await cmdOpen([])
    return
  }
  const cmd = argv[0]
  if (cmd === '-h' || cmd === '--help' || cmd === 'help') {
    printHelp()
    return
  }
  if (cmd === 'open') {
    await cmdOpen(argv.slice(1))
    return
  }
  if (cmd === 'render') {
    await cmdRender(argv.slice(1))
    return
  }
  if (cmd === 'comments') {
    cmdComments(argv.slice(1))
    return
  }
  if (cmd === 'resolve') {
    cmdResolve(argv.slice(1))
    return
  }
  if (cmd === 'prompt') {
    cmdPrompt(argv.slice(1))
    return
  }
  if (cmd === 'doctor') {
    cmdDoctor(argv.slice(1))
    return
  }
  if (cmd === 'mcp') {
    await import('../mcp/server.ts')
    return
  }
  // Treat direct file path as `ppt-review open <file>`
  await cmdOpen(argv)
}

main().catch((err) => {
  console.error(err instanceof Error ? err.message : String(err))
  process.exit(1)
})
