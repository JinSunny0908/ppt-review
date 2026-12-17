import { execFile } from 'node:child_process'
import fs from 'node:fs'
import os from 'node:os'
import path from 'node:path'
import { fileURLToPath } from 'node:url'
import { promisify } from 'node:util'
import { computeDirStats, getHistoryRoot, listAllHistoryDecks, MAX_OLD_VERSIONS } from './history.ts'
import { getCacheRoot, resolveOfficeCliInfo } from './renderer.ts'

const execFileAsync = promisify(execFile)
const CORE_DIR = path.dirname(fileURLToPath(import.meta.url))
export const APP_ROOT_DIR = path.resolve(CORE_DIR, '..')

export const GITHUB_REPO = 'JinSunny0908/ppt-review'
export const GITHUB_URL = `https://github.com/${GITHUB_REPO}`
export const AUTHOR_NAME = 'JinSunny0908'
export const AUTHOR_URL = 'https://github.com/JinSunny0908'

export interface AppMetaInfo {
  name: string
  version: string
  author: string
  authorUrl: string
  license: string
  githubUrl: string
  releasesUrl: string
  maxOldVersions: number
  nodeVersion: string
  platform: string
  officeCliPath: string | null
  officeCliSource: 'env' | 'embedded' | 'system' | 'none'
}

export interface StoragePathsInfo {
  appDir: string
  cacheDir: string
  historyDir: string
  stateFile: string
  cliBinDir: string
  officeAddinDir: string
  orcaPluginDir: string
  officeCliPath: string | null
}

export interface IntegrationStatus {
  id: 'cli-shims' | 'codex' | 'antigravity' | 'opencode' | 'claude' | 'orca-plugin' | 'office-addin'
  name: string
  description: string
  configPath: string
  installed: boolean
  detected: boolean
  kind: 'mcp' | 'plugin'
}

export interface UpdateCheckResult {
  currentVersion: string
  latestVersion: string | null
  hasUpdate: boolean
  releaseUrl: string
  downloadUrl: string | null
  publishedAt: string | null
  releaseNotes: string
  checkedAt: string
  error?: string
}

export function getAppVersion(): string {
  try {
    const pkg = JSON.parse(fs.readFileSync(path.join(APP_ROOT_DIR, 'package.json'), 'utf8'))
    if (typeof pkg.version === 'string' && pkg.version.trim()) return pkg.version.trim()
  } catch {}
  return '0.4.0'
}

export function getStateFilePath(): string {
  return path.join(process.env.LOCALAPPDATA || path.join(os.homedir(), '.ppt-review'), 'ppt-review', 'state.json')
}

export function getOfficeAddinInstallDir(): string {
  return path.join(process.env.LOCALAPPDATA || path.join(os.homedir(), '.ppt-review'), 'ppt-review', 'office-addin')
}

export function getAppMetaInfo(): AppMetaInfo {
  const oc = resolveOfficeCliInfo()
  return {
    name: 'PPT 审阅批注 (ppt-review)',
    version: getAppVersion(),
    author: AUTHOR_NAME,
    authorUrl: AUTHOR_URL,
    license: 'MIT',
    githubUrl: GITHUB_URL,
    releasesUrl: `${GITHUB_URL}/releases`,
    maxOldVersions: MAX_OLD_VERSIONS,
    nodeVersion: process.version,
    platform: `${process.platform} (${process.arch})`,
    officeCliPath: oc.binary,
    officeCliSource: oc.source
  }
}

export function getStoragePathsInfo(homeOverride?: string): StoragePathsInfo {
  const home = homeOverride || os.homedir()
  const oc = resolveOfficeCliInfo()
  return {
    appDir: APP_ROOT_DIR,
    cacheDir: getCacheRoot(),
    historyDir: getHistoryRoot(),
    stateFile: getStateFilePath(),
    cliBinDir: path.join(home, '.local', 'bin'),
    officeAddinDir: getOfficeAddinInstallDir(),
    orcaPluginDir: path.join(home, '.orca', 'plugins', 'ppt-review'),
    officeCliPath: oc.binary
  }
}

export function getDataUsageInfo(recentCount: number): {
  cache: { bytes: number; files: number; dir: string }
  history: { bytes: number; files: number; dir: string; decks: ReturnType<typeof listAllHistoryDecks>; maxPerDeck: number }
  recentCount: number
} {
  const cacheDir = getCacheRoot()
  const historyDir = getHistoryRoot()
  const cacheStats = computeDirStats(cacheDir)
  const historyStats = computeDirStats(historyDir)
  return {
    cache: { ...cacheStats, dir: cacheDir },
    history: {
      ...historyStats,
      dir: historyDir,
      decks: listAllHistoryDecks(),
      maxPerDeck: MAX_OLD_VERSIONS
    },
    recentCount
  }
}

export function clearRenderCacheDir(): { removedEntries: number } {
  const cacheDir = getCacheRoot()
  if (!fs.existsSync(cacheDir)) return { removedEntries: 0 }
  let removed = 0
  for (const ent of fs.readdirSync(cacheDir, { withFileTypes: true })) {
    try {
      fs.rmSync(path.join(cacheDir, ent.name), { recursive: true, force: true })
      removed += 1
    } catch {}
  }
  return { removedEntries: removed }
}

function writeTextAtomic(filePath: string, content: string): void {
  fs.mkdirSync(path.dirname(filePath), { recursive: true })
  const tmp = `${filePath}.tmp-${process.pid}-${Date.now()}`
  fs.writeFileSync(tmp, content, 'utf8')
  try {
    fs.renameSync(tmp, filePath)
  } catch (err: any) {
    if (err && (err.code === 'EPERM' || err.code === 'EBUSY' || err.code === 'EACCES')) {
      fs.writeFileSync(filePath, content, 'utf8')
      try {
        fs.rmSync(tmp, { force: true })
      } catch {}
    } else {
      try {
        fs.rmSync(tmp, { force: true })
      } catch {}
      throw err
    }
  }
}

function readJsonFileSafe(filePath: string): Record<string, any> {
  if (!fs.existsSync(filePath)) return {}
  try {
    const raw = fs.readFileSync(filePath, 'utf8').replace(/^\uFEFF/, '').trim()
    if (!raw) return {}
    const parsed = JSON.parse(raw)
    return parsed && typeof parsed === 'object' && !Array.isArray(parsed) ? parsed : {}
  } catch {
    return {}
  }
}

function resolveAntigravityMcpPath(home: string): string {
  const preferred = path.join(home, '.gemini', 'config', 'mcp_config.json')
  if (fs.existsSync(preferred) || fs.existsSync(path.dirname(preferred))) return preferred
  return path.join(home, '.gemini', 'antigravity', 'mcp_config.json')
}

function getMcpCommandSpec(home: string): { command: string; args: string[] } {
  const mcpShim = path.join(home, '.local', 'bin', process.platform === 'win32' ? 'ppt-review-mcp.cmd' : 'ppt-review-mcp')
  if (fs.existsSync(mcpShim)) {
    return { command: 'ppt-review-mcp', args: [] }
  }
  return { command: 'node', args: [path.join(APP_ROOT_DIR, 'mcp', 'server.ts')] }
}

function hasCodexMcpSection(tomlText: string): boolean {
  return /^\s*\[mcp_servers\.(?:"ppt-review"|'ppt-review'|ppt-review)\]\s*$/m.test(tomlText)
}

function removeCodexMcpSection(tomlText: string): string {
  const lines = tomlText.split(/\r?\n/)
  const out: string[] = []
  let skipping = false
  for (const line of lines) {
    const trimmed = line.trim()
    if (/^\[/.test(trimmed)) {
      if (/^\[mcp_servers\.(?:"ppt-review"|'ppt-review'|ppt-review)(?:\.|\])/.test(trimmed)) {
        skipping = true
        continue
      }
      skipping = false
    }
    if (!skipping) out.push(line)
  }
  return out.join('\n').replace(/\n{3,}/g, '\n\n').trimEnd() + '\n'
}

export function getIntegrationsStatus(homeOverride?: string): IntegrationStatus[] {
  const home = homeOverride || os.homedir()
  const binDir = path.join(home, '.local', 'bin')
  const mcpShim = path.join(binDir, process.platform === 'win32' ? 'ppt-review-mcp.cmd' : 'ppt-review-mcp')
  const cliShim = path.join(binDir, process.platform === 'win32' ? 'ppt-review.cmd' : 'ppt-review')

  const codexPath = path.join(home, '.codex', 'config.toml')
  const codexExists = fs.existsSync(codexPath)
  const codexInstalled = codexExists && hasCodexMcpSection(fs.readFileSync(codexPath, 'utf8'))

  const agyPath = resolveAntigravityMcpPath(home)
  const agyJson = readJsonFileSafe(agyPath)
  const agyInstalled = Boolean(agyJson.mcpServers && agyJson.mcpServers['ppt-review'])

  const opencodePath = path.join(home, '.config', 'opencode', 'opencode.json')
  const opencodeJson = readJsonFileSafe(opencodePath)
  const opencodeInstalled = Boolean(opencodeJson.mcp && opencodeJson.mcp['ppt-review'])

  const claudePath = path.join(home, '.claude.json')
  const claudeJson = readJsonFileSafe(claudePath)
  const claudeInstalled = Boolean(claudeJson.mcpServers && claudeJson.mcpServers['ppt-review'])

  const orcaDir = path.join(home, '.orca', 'plugins', 'ppt-review')
  const orcaInstalled = fs.existsSync(path.join(orcaDir, 'orca-plugin.json'))

  const officeDir = getOfficeAddinInstallDir()
  const officeInstalled = fs.existsSync(path.join(officeDir, 'ppt-review-tray.exe'))

  return [
    {
      id: 'cli-shims',
      name: '全局 CLI 与 stdio MCP 命令',
      description: '注册 ppt-review / ppt-review-mcp 命令到 ~/.local/bin（各 AI 平台调用基础）',
      configPath: mcpShim,
      installed: fs.existsSync(mcpShim) && fs.existsSync(cliShim),
      detected: true,
      kind: 'mcp'
    },
    {
      id: 'codex',
      name: 'Codex CLI (MCP)',
      description: '在 Codex 配置中写入 [mcp_servers.ppt-review]（严格 0 端口 stdio）',
      configPath: codexPath,
      installed: codexInstalled,
      detected: fs.existsSync(path.dirname(codexPath)),
      kind: 'mcp'
    },
    {
      id: 'antigravity',
      name: 'Antigravity (MCP)',
      description: '在 Antigravity MCP 配置中注册 ppt-review 服务',
      configPath: agyPath,
      installed: agyInstalled,
      detected: fs.existsSync(path.join(home, '.gemini')),
      kind: 'mcp'
    },
    {
      id: 'opencode',
      name: 'OpenCode (MCP)',
      description: '在 OpenCode 配置中写入 local stdio MCP 服务',
      configPath: opencodePath,
      installed: opencodeInstalled,
      detected: fs.existsSync(path.dirname(opencodePath)),
      kind: 'mcp'
    },
    {
      id: 'claude',
      name: 'Claude Code (MCP)',
      description: '在 ~/.claude.json 的 mcpServers 中注册 ppt-review',
      configPath: claudePath,
      installed: claudeInstalled,
      detected: fs.existsSync(claudePath) || fs.existsSync(path.join(home, '.claude')),
      kind: 'mcp'
    },
    {
      id: 'orca-plugin',
      name: 'Orca 侧边栏插件',
      description: '同步最新核心与界面到 ~/.orca/plugins/ppt-review',
      configPath: orcaDir,
      installed: orcaInstalled,
      detected: fs.existsSync(path.join(home, '.orca')),
      kind: 'plugin'
    },
    {
      id: 'office-addin',
      name: '正版 PowerPoint 顶部菜单 + 托盘助手',
      description: '免管理员 HKCU 注册 PPT「AI 审阅」按钮（批注/备注分离）与后台托盘',
      configPath: officeDir,
      installed: officeInstalled,
      detected: process.platform === 'win32',
      kind: 'plugin'
    }
  ]
}

export async function installIntegration(
  id: IntegrationStatus['id'],
  homeOverride?: string
): Promise<{ ok: boolean; message: string; integrations: IntegrationStatus[] }> {
  const home = homeOverride || os.homedir()
  const binDir = path.join(home, '.local', 'bin')
  const cliEntry = path.join(APP_ROOT_DIR, 'cli', 'index.ts')
  const mcpEntry = path.join(APP_ROOT_DIR, 'mcp', 'server.ts')

  const ensureShims = () => {
    fs.mkdirSync(binDir, { recursive: true })
    if (process.platform === 'win32') {
      writeTextAtomic(path.join(binDir, 'ppt-review.cmd'), `@echo off\r\nnode "${cliEntry}" %*\r\n`)
      writeTextAtomic(path.join(binDir, 'ppt-review-mcp.cmd'), `@echo off\r\nnode "${mcpEntry}" %*\r\n`)
    } else {
      const cliSh = path.join(binDir, 'ppt-review')
      const mcpSh = path.join(binDir, 'ppt-review-mcp')
      writeTextAtomic(cliSh, `#!/usr/bin/env sh\nexec node "${cliEntry}" "$@"\n`)
      writeTextAtomic(mcpSh, `#!/usr/bin/env sh\nexec node "${mcpEntry}" "$@"\n`)
      try {
        fs.chmodSync(cliSh, 0o755)
        fs.chmodSync(mcpSh, 0o755)
      } catch {}
    }
  }

  let message = '安装完成'

  if (id === 'cli-shims') {
    ensureShims()
    message = `已写入全局 CLI / MCP 命令到 ${binDir}`
  } else if (id === 'codex') {
    ensureShims()
    const codexPath = path.join(home, '.codex', 'config.toml')
    const cur = fs.existsSync(codexPath) ? fs.readFileSync(codexPath, 'utf8') : ''
    const cleaned = hasCodexMcpSection(cur) ? removeCodexMcpSection(cur) : cur.trimEnd() + (cur.trim() ? '\n' : '')
    const spec = getMcpCommandSpec(home)
    const argsToml = spec.args.map((a) => JSON.stringify(a)).join(', ')
    const block = `\n[mcp_servers.ppt-review]\ncommand = ${JSON.stringify(spec.command)}\nargs = [${argsToml}]\n`
    writeTextAtomic(codexPath, (cleaned.trimEnd() ? cleaned.trimEnd() + '\n' : '') + block.trimStart())
    message = '已写入 Codex CLI MCP 配置（重启 Codex 会话生效）'
  } else if (id === 'antigravity') {
    ensureShims()
    const agyPath = resolveAntigravityMcpPath(home)
    const json = readJsonFileSafe(agyPath)
    if (!json.mcpServers || typeof json.mcpServers !== 'object') json.mcpServers = {}
    const spec = getMcpCommandSpec(home)
    json.mcpServers['ppt-review'] = { command: spec.command, args: spec.args }
    writeTextAtomic(agyPath, JSON.stringify(json, null, 2) + '\n')
    message = '已写入 Antigravity MCP 配置'
  } else if (id === 'opencode') {
    ensureShims()
    const ocPath = path.join(home, '.config', 'opencode', 'opencode.json')
    const json = readJsonFileSafe(ocPath)
    if (!json.mcp || typeof json.mcp !== 'object') json.mcp = {}
    const spec = getMcpCommandSpec(home)
    json.mcp['ppt-review'] = {
      type: 'local',
      command: [spec.command, ...spec.args],
      enabled: true
    }
    writeTextAtomic(ocPath, JSON.stringify(json, null, 2) + '\n')
    message = '已写入 OpenCode MCP 配置'
  } else if (id === 'claude') {
    ensureShims()
    const claudePath = path.join(home, '.claude.json')
    const json = readJsonFileSafe(claudePath)
    if (!json.mcpServers || typeof json.mcpServers !== 'object') json.mcpServers = {}
    const spec = getMcpCommandSpec(home)
    json.mcpServers['ppt-review'] = { command: spec.command, args: spec.args }
    writeTextAtomic(claudePath, JSON.stringify(json, null, 2) + '\n')
    message = '已写入 Claude Code MCP 配置'
  } else if (id === 'orca-plugin') {
    const syncScript = path.join(APP_ROOT_DIR, 'scripts', 'sync-orca-plugin.mjs')
    if (!fs.existsSync(syncScript)) throw new Error('找不到 Orca 插件同步脚本')
    await execFileAsync(process.execPath, [syncScript], {
      cwd: APP_ROOT_DIR,
      timeout: 20_000,
      windowsHide: true
    })
    message = '已同步最新版本到 ~/.orca/plugins/ppt-review'
  } else if (id === 'office-addin') {
    if (process.platform !== 'win32') throw new Error('正版 PowerPoint 插件仅支持 Windows')
    const script = path.join(APP_ROOT_DIR, 'office-addin', 'install.ps1')
    if (!fs.existsSync(script)) throw new Error('找不到 Office 插件安装脚本')
    await execFileAsync('powershell.exe', ['-NoProfile', '-ExecutionPolicy', 'Bypass', '-File', script], {
      cwd: APP_ROOT_DIR,
      timeout: 45_000,
      windowsHide: true
    })
    message = '已安装/更新正版 PowerPoint 顶部菜单插件（重启 PowerPoint 后生效）'
  } else {
    throw new Error(`未知集成项: ${id}`)
  }

  return { ok: true, message, integrations: getIntegrationsStatus(homeOverride) }
}

export async function uninstallIntegration(
  id: IntegrationStatus['id'],
  homeOverride?: string
): Promise<{ ok: boolean; message: string; integrations: IntegrationStatus[] }> {
  const home = homeOverride || os.homedir()
  const binDir = path.join(home, '.local', 'bin')
  let message = '已卸载'

  if (id === 'cli-shims') {
    for (const name of ['ppt-review.cmd', 'ppt-review-mcp.cmd', 'ppt-review', 'ppt-review-mcp']) {
      try {
        fs.rmSync(path.join(binDir, name), { force: true })
      } catch {}
    }
    message = '已移除 ~/.local/bin 中的 ppt-review / ppt-review-mcp 命令'
  } else if (id === 'codex') {
    const codexPath = path.join(home, '.codex', 'config.toml')
    if (fs.existsSync(codexPath)) {
      const cleaned = removeCodexMcpSection(fs.readFileSync(codexPath, 'utf8'))
      writeTextAtomic(codexPath, cleaned)
    }
    message = '已从 Codex CLI 配置移除 ppt-review MCP'
  } else if (id === 'antigravity') {
    const agyPath = resolveAntigravityMcpPath(home)
    if (fs.existsSync(agyPath)) {
      const json = readJsonFileSafe(agyPath)
      if (json.mcpServers && json.mcpServers['ppt-review']) {
        delete json.mcpServers['ppt-review']
        writeTextAtomic(agyPath, JSON.stringify(json, null, 2) + '\n')
      }
    }
    message = '已从 Antigravity 配置移除 ppt-review MCP'
  } else if (id === 'opencode') {
    const ocPath = path.join(home, '.config', 'opencode', 'opencode.json')
    if (fs.existsSync(ocPath)) {
      const json = readJsonFileSafe(ocPath)
      if (json.mcp && json.mcp['ppt-review']) {
        delete json.mcp['ppt-review']
        writeTextAtomic(ocPath, JSON.stringify(json, null, 2) + '\n')
      }
    }
    message = '已从 OpenCode 配置移除 ppt-review MCP'
  } else if (id === 'claude') {
    const claudePath = path.join(home, '.claude.json')
    if (fs.existsSync(claudePath)) {
      const json = readJsonFileSafe(claudePath)
      if (json.mcpServers && json.mcpServers['ppt-review']) {
        delete json.mcpServers['ppt-review']
        writeTextAtomic(claudePath, JSON.stringify(json, null, 2) + '\n')
      }
    }
    message = '已从 Claude Code 配置移除 ppt-review MCP'
  } else if (id === 'orca-plugin') {
    const orcaDir = path.join(home, '.orca', 'plugins', 'ppt-review')
    if (fs.existsSync(orcaDir)) {
      fs.rmSync(orcaDir, { recursive: true, force: true })
    }
    message = '已移除 Orca 侧边栏插件目录'
  } else if (id === 'office-addin') {
    if (process.platform !== 'win32') throw new Error('正版 PowerPoint 插件仅支持 Windows')
    const script = path.join(APP_ROOT_DIR, 'office-addin', 'uninstall.ps1')
    if (!fs.existsSync(script)) throw new Error('找不到 Office 插件卸载脚本')
    await execFileAsync('powershell.exe', ['-NoProfile', '-ExecutionPolicy', 'Bypass', '-File', script], {
      cwd: APP_ROOT_DIR,
      timeout: 30_000,
      windowsHide: true
    })
    message = '已卸载正版 PowerPoint 顶部菜单插件与托盘助手'
  } else {
    throw new Error(`未知集成项: ${id}`)
  }

  return { ok: true, message, integrations: getIntegrationsStatus(homeOverride) }
}

export function compareSemver(a: string, b: string): number {
  const parse = (v: string) =>
    v
      .replace(/^v/i, '')
      .split('-')[0]
      .split('.')
      .map((n) => parseInt(n, 10) || 0)
  const pa = parse(a)
  const pb = parse(b)
  for (let i = 0; i < Math.max(pa.length, pb.length, 3); i++) {
    const da = pa[i] || 0
    const db = pb[i] || 0
    if (da > db) return 1
    if (da < db) return -1
  }
  return 0
}

export async function checkForUpdates(): Promise<UpdateCheckResult> {
  const currentVersion = getAppVersion()
  const checkedAt = new Date().toISOString()
  try {
    const res = await fetch(`https://api.github.com/repos/${GITHUB_REPO}/releases/latest`, {
      headers: {
        Accept: 'application/vnd.github+json',
        'User-Agent': `ppt-review/${currentVersion}`
      },
      signal: AbortSignal.timeout(10_000)
    })
    if (!res.ok) {
      return {
        currentVersion,
        latestVersion: null,
        hasUpdate: false,
        releaseUrl: `${GITHUB_URL}/releases`,
        downloadUrl: null,
        publishedAt: null,
        releaseNotes: '',
        checkedAt,
        error: `GitHub API 返回状态 ${res.status}`
      }
    }
    const data = (await res.json()) as any
    const tag = typeof data.tag_name === 'string' ? data.tag_name : ''
    const latestVersion = tag.replace(/^v/i, '') || null
    const hasUpdate = Boolean(latestVersion && compareSemver(latestVersion, currentVersion) > 0)
    const exeAsset = Array.isArray(data.assets)
      ? data.assets.find((a: any) => typeof a?.name === 'string' && a.name.toLowerCase().endsWith('.exe'))
      : null
    return {
      currentVersion,
      latestVersion,
      hasUpdate,
      releaseUrl: typeof data.html_url === 'string' ? data.html_url : `${GITHUB_URL}/releases`,
      downloadUrl: exeAsset?.browser_download_url || null,
      publishedAt: typeof data.published_at === 'string' ? data.published_at : null,
      releaseNotes: typeof data.body === 'string' ? data.body.slice(0, 1200) : '',
      checkedAt
    }
  } catch (err: any) {
    return {
      currentVersion,
      latestVersion: null,
      hasUpdate: false,
      releaseUrl: `${GITHUB_URL}/releases`,
      downloadUrl: null,
      publishedAt: null,
      releaseNotes: '',
      checkedAt,
      error: err?.name === 'TimeoutError' ? '连接 GitHub 超时，请检查网络或代理设置' : String(err?.message || err)
    }
  }
}

export function openExternalUrl(url: string): boolean {
  const trimmed = String(url || '').trim()
  if (!/^https?:\/\//i.test(trimmed)) return false
  try {
    if (process.platform === 'win32') {
      execFile('cmd.exe', ['/c', 'start', '', trimmed], { windowsHide: true })
    } else if (process.platform === 'darwin') {
      execFile('open', [trimmed])
    } else {
      execFile('xdg-open', [trimmed])
    }
    return true
  } catch {
    return false
  }
}

export function openLocalFolder(targetPath: string): boolean {
  const resolved = path.resolve(String(targetPath || ''))
  let dirToOpen = resolved
  if (!fs.existsSync(dirToOpen)) {
    dirToOpen = path.dirname(dirToOpen)
  } else if (fs.statSync(dirToOpen).isFile()) {
    dirToOpen = path.dirname(dirToOpen)
  }
  if (!fs.existsSync(dirToOpen)) {
    try {
      fs.mkdirSync(dirToOpen, { recursive: true })
    } catch {
      return false
    }
  }
  try {
    if (process.platform === 'win32') {
      execFile('explorer.exe', [dirToOpen], { windowsHide: true })
    } else if (process.platform === 'darwin') {
      execFile('open', [dirToOpen])
    } else {
      execFile('xdg-open', [dirToOpen])
    }
    return true
  } catch {
    return false
  }
}
