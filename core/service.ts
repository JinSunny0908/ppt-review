import fs from 'node:fs'
import os from 'node:os'
import path from 'node:path'
import {
  clearAllHistory,
  clearDeckHistory,
  deleteDeckSnapshot,
  listDeckSnapshots,
  readSnapshotSlideContent,
  recordDeckSnapshot,
  restoreDeckFromSnapshot
} from './history.ts'
import {
  ensureDeckRendered,
  pickDeckNative,
  readSharedCss,
  readSlideImageDataUrl,
  readValidCache,
  resolveOfficeCliInfo,
  revealInExplorer,
  scanDecksInRoots,
  type RenderedDeckCache
} from './renderer.ts'
import {
  checkForUpdates,
  clearRenderCacheDir,
  getAppMetaInfo,
  getDataUsageInfo,
  getIntegrationsStatus,
  getStoragePathsInfo,
  installIntegration,
  openExternalUrl,
  openLocalFolder,
  uninstallIntegration
} from './system.ts'
import {
  addCommentToDoc,
  buildAiPrompt,
  clearResolvedFromDoc,
  deleteCommentFromDoc,
  getCommentsPath,
  hitTestShape,
  readCommentsDoc,
  setCommentsStatusInDoc,
  updateCommentInDoc
} from './store.ts'
import type {
  CommentCategory,
  CommentKind,
  CommentStatus,
  CommentTarget,
  DeckDiscoveryItem,
  DeckSnapshotSummary,
  OpenDeckResult,
  PptCommentsDocument,
  PromptScope,
  RenderEnginePreference,
  RestoreSourceRef,
  SlideImageResult,
  WorkspaceDecksResult
} from './types.ts'

export interface StorageAdapter {
  get(key: string): Promise<unknown>
  set(key: string, value: unknown): Promise<void>
}

export interface WorkspaceRoot {
  path: string
  name?: string
}

export interface ServiceHostAdapter {
  storage: StorageAdapter
  getWorkspaceRoots: () => Promise<{
    focusedPath: string | null
    focusedName: string | null
    roots: WorkspaceRoot[]
  }>
  emit: (event: string, payload: unknown) => void
  log?: (message: string) => void
}

const KEY_RECENT = 'recentDecks'
const KEY_LAST = 'lastDeckPath'
const KEY_ENGINE = 'preferredEngine'
const MAX_RECENT = 15

interface ActiveWatchers {
  deckPath: string
  deckWatcher: fs.FSWatcher | null
  jsonWatcher: fs.FSWatcher | null
  staleTimer: ReturnType<typeof setTimeout> | null
  jsonTimer: ReturnType<typeof setTimeout> | null
  lastKnownMtimeMs: number
}

function normalizeKey(p: string): string {
  return path.resolve(p).toLowerCase()
}

function normalizeEngine(val: unknown): RenderEnginePreference {
  if (val === 'officecli' || val === 'powerpoint-com' || val === 'auto') return val
  return 'officecli'
}

export function createFileStorageAdapter(filePath?: string): StorageAdapter {
  const target =
    filePath ||
    path.join(process.env.LOCALAPPDATA || path.join(os.homedir(), '.ppt-review'), 'ppt-review', 'state.json')

  function readAll(): Record<string, unknown> {
    if (!fs.existsSync(target)) return {}
    try {
      return JSON.parse(fs.readFileSync(target, 'utf8')) as Record<string, unknown>
    } catch {
      return {}
    }
  }

  function writeAll(data: Record<string, unknown>): void {
    fs.mkdirSync(path.dirname(target), { recursive: true })
    const serialized = JSON.stringify(data, null, 2) + '\n'
    const tmp = `${target}.tmp-${process.pid}-${Date.now()}`
    fs.writeFileSync(tmp, serialized, 'utf8')
    try {
      fs.renameSync(tmp, target)
    } catch (err: any) {
      if (err && (err.code === 'EPERM' || err.code === 'EBUSY' || err.code === 'EACCES')) {
        fs.writeFileSync(target, serialized, 'utf8')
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

  return {
    async get(key: string) {
      const data = readAll()
      return Object.prototype.hasOwnProperty.call(data, key) ? data[key] : null
    },
    async set(key: string, value: unknown) {
      const data = readAll()
      data[key] = value
      writeAll(data)
    }
  }
}

export class PptReviewService {
  private readonly host: ServiceHostAdapter
  private readonly loadedCache = new Map<string, { cacheDir: string; cache: RenderedDeckCache }>()
  private activeWatchers: ActiveWatchers | null = null
  private selfWriteUntil = 0
  private initialDeckPath: string | null = null

  constructor(host: ServiceHostAdapter, options?: { initialDeckPath?: string | null }) {
    this.host = host
    this.initialDeckPath = options?.initialDeckPath ? path.resolve(options.initialDeckPath) : null
  }

  private stopWatchers(): void {
    if (!this.activeWatchers) return
    if (this.activeWatchers.staleTimer) clearTimeout(this.activeWatchers.staleTimer)
    if (this.activeWatchers.jsonTimer) clearTimeout(this.activeWatchers.jsonTimer)
    try {
      this.activeWatchers.deckWatcher?.close()
    } catch {}
    try {
      this.activeWatchers.jsonWatcher?.close()
    } catch {}
    this.activeWatchers = null
  }

  private startWatchers(deckPath: string, initialMtimeMs: number): void {
    this.stopWatchers()
    const resolvedDeck = path.resolve(deckPath)
    const deckDir = path.dirname(resolvedDeck)
    const deckBase = path.basename(resolvedDeck).toLowerCase()
    const commentsPath = getCommentsPath(resolvedDeck)
    const commentsDir = path.dirname(commentsPath)
    const commentsBase = path.basename(commentsPath).toLowerCase()

    const state: ActiveWatchers = {
      deckPath: resolvedDeck,
      deckWatcher: null,
      jsonWatcher: null,
      staleTimer: null,
      jsonTimer: null,
      lastKnownMtimeMs: initialMtimeMs
    }

    try {
      if (fs.existsSync(deckDir)) {
        state.deckWatcher = fs.watch(deckDir, (_eventType, filename) => {
          if (filename && filename.toLowerCase() !== deckBase) return
          if (state.staleTimer) clearTimeout(state.staleTimer)
          state.staleTimer = setTimeout(() => {
            try {
              if (!fs.existsSync(resolvedDeck)) return
              const mtimeMs = Math.floor(fs.statSync(resolvedDeck).mtimeMs)
              if (mtimeMs !== state.lastKnownMtimeMs) {
                state.lastKnownMtimeMs = mtimeMs
                this.host.emit('deck.stale', { deckPath: resolvedDeck, mtimeMs })
              }
            } catch {}
          }, 450)
        })
        state.deckWatcher.on('error', () => {})
      }
    } catch {}

    try {
      if (fs.existsSync(commentsDir)) {
        state.jsonWatcher = fs.watch(commentsDir, (_eventType, filename) => {
          if (filename && filename.toLowerCase() !== commentsBase) return
          if (Date.now() < this.selfWriteUntil) return
          if (state.jsonTimer) clearTimeout(state.jsonTimer)
          state.jsonTimer = setTimeout(() => {
            if (Date.now() < this.selfWriteUntil) return
            const entry = this.loadedCache.get(normalizeKey(resolvedDeck))
            const slideCount = entry?.cache.slides.length || 0
            const slideSize = entry?.cache.slideSize || { width: 1280, height: 720, aspectRatio: '16:9' }
            const commentsDoc = readCommentsDoc(resolvedDeck, slideCount, slideSize)
            this.host.emit('comments.updated', { deckPath: resolvedDeck, commentsDoc })
          }, 350)
        })
        state.jsonWatcher.on('error', () => {})
      }
    } catch {}

    this.activeWatchers = state
  }

  private async getRecentDecks(): Promise<string[]> {
    try {
      const val = await this.host.storage.get(KEY_RECENT)
      if (Array.isArray(val)) {
        return val.filter((x): x is string => typeof x === 'string' && fs.existsSync(x))
      }
    } catch {}
    return []
  }

  private async getPreferredEngine(): Promise<RenderEnginePreference> {
    try {
      const val = await this.host.storage.get(KEY_ENGINE)
      if (val === 'officecli' || val === 'powerpoint-com' || val === 'auto') {
        return val
      }
    } catch {}
    return resolveOfficeCliInfo().binary ? 'officecli' : 'auto'
  }

  private async rememberDeck(deckPath: string, engine?: RenderEnginePreference): Promise<void> {
    try {
      const resolved = path.resolve(deckPath)
      const prev = await this.getRecentDecks()
      const next = [resolved, ...prev.filter((p) => normalizeKey(p) !== normalizeKey(resolved))].slice(0, MAX_RECENT)
      await this.host.storage.set(KEY_RECENT, next)
      await this.host.storage.set(KEY_LAST, resolved)
      if (engine) {
        await this.host.storage.set(KEY_ENGINE, engine)
      }
    } catch {}
  }

  private getOrLoadCache(
    deckPath: string,
    engine?: RenderEnginePreference
  ): { cacheDir: string; cache: RenderedDeckCache } {
    const key = normalizeKey(deckPath)
    const mem = this.loadedCache.get(key)
    if (mem) return mem
    const disk = readValidCache(deckPath, engine || 'auto')
    if (disk) {
      this.loadedCache.set(key, disk)
      return disk
    }
    throw new Error('当前演示文稿尚未渲染，请先重新打开或点击重渲染')
  }

  async listWorkspaceDecks(): Promise<WorkspaceDecksResult> {
    const oc = resolveOfficeCliInfo()
    let focusedPath: string | null = null
    let focusedName: string | null = null
    let roots: WorkspaceRoot[] = []

    try {
      const ws = await this.host.getWorkspaceRoots()
      focusedPath = ws.focusedPath
      focusedName = ws.focusedName
      roots = ws.roots
    } catch (err) {
      this.host.log?.(`读取工作区失败: ${String(err)}`)
    }

    const wsDecks = scanDecksInRoots(roots)
    const seen = new Set(wsDecks.map((d) => normalizeKey(d.path)))
    const recentPaths = await this.getRecentDecks()
    const recentDecks: DeckDiscoveryItem[] = []

    for (const p of recentPaths) {
      if (seen.has(normalizeKey(p))) continue
      seen.add(normalizeKey(p))
      let mtimeMs = 0
      try {
        mtimeMs = Math.floor(fs.statSync(p).mtimeMs)
      } catch {}
      recentDecks.push({
        path: p,
        name: path.basename(p),
        source: 'recent',
        mtimeMs
      })
    }

    let lastDeckPath: string | null = this.initialDeckPath
    if (!lastDeckPath) {
      try {
        const stored = await this.host.storage.get(KEY_LAST)
        if (typeof stored === 'string' && fs.existsSync(stored)) {
          lastDeckPath = stored
        }
      } catch {}
    }

    const preferredEngine = await this.getPreferredEngine()

    return {
      focusedWorkspacePath: focusedPath,
      focusedWorkspaceName: focusedName,
      initialDeckPath: this.initialDeckPath,
      lastDeckPath,
      preferredEngine,
      hasOfficeCli: Boolean(oc.binary),
      officeCliSource: oc.source,
      decks: [...wsDecks, ...recentDecks]
    }
  }

  async pickDeck(mode: 'file' | 'folder' = 'file'): Promise<{ path: string | null; cancelled: boolean }> {
    return pickDeckNative(mode)
  }

  async openDeck(input: {
    deckPath: string
    force?: boolean
    engine?: RenderEnginePreference
    watch?: boolean
  }): Promise<OpenDeckResult> {
    const rawPath = typeof input?.deckPath === 'string' ? input.deckPath.trim().replace(/^["']|["']$/g, '') : ''
    if (!rawPath) {
      throw new Error('请提供有效的 PPTX 文件路径')
    }
    const resolved = path.resolve(rawPath)
    const enginePref = input?.engine ? normalizeEngine(input.engine) : await this.getPreferredEngine()

    const { cacheDir, cache, fromCache } = await ensureDeckRendered(resolved, Boolean(input?.force), enginePref)
    this.loadedCache.set(normalizeKey(resolved), { cacheDir, cache })

    // Persist automatic version snapshot (deduplicated by file SHA-1; retains up to 5 old versions)
    let historySnapshots: DeckSnapshotSummary[] = []
    try {
      recordDeckSnapshot(resolved, cacheDir, cache)
      historySnapshots = listDeckSnapshots(resolved, false)
    } catch (err) {
      this.host.log?.(`保存历史快照失败（不影响正常预览）: ${String(err)}`)
    }

    const sharedCss = readSharedCss(cacheDir, cache)
    const commentsDoc = readCommentsDoc(resolved, cache.slides.length, cache.slideSize)
    await this.rememberDeck(resolved, input?.engine ? enginePref : undefined)
    if (input.watch !== false) {
      this.startWatchers(resolved, cache.mtimeMs)
    }

    return {
      deckPath: resolved,
      deckName: path.basename(resolved),
      commentsPath: commentsDoc.commentsPath,
      cacheDir,
      renderer: cache.renderer,
      contentFormat: cache.contentFormat,
      sharedCss,
      fromCache,
      slideCount: cache.slides.length,
      slideSize: cache.slideSize,
      slides: cache.slides,
      commentsDoc,
      mtimeMs: cache.mtimeMs,
      historySnapshots
    }
  }

  getSlideImage(input: {
    deckPath: string
    slideIndex: number
    kind?: 'full' | 'thumb'
    engine?: RenderEnginePreference
    chunkIndex?: number
  }): SlideImageResult {
    const deckPath = path.resolve(input.deckPath)
    const entry = this.getOrLoadCache(deckPath, input.engine)
    return readSlideImageDataUrl(
      entry.cacheDir,
      entry.cache,
      input.slideIndex,
      input.kind || 'full',
      typeof input.chunkIndex === 'number' ? input.chunkIndex : 0
    )
  }

  addComment(input: {
    deckPath: string
    slide: number
    kind: CommentKind
    x?: number
    y?: number
    w?: number
    h?: number
    category?: CommentCategory
    text: string
    target?: CommentTarget
    restoreFrom?: RestoreSourceRef
    source?: 'manual' | 'restore-from-history'
  }): { commentsDoc: PptCommentsDocument; addedId: string } {
    const deckPath = path.resolve(input.deckPath)
    const entry = this.loadedCache.get(normalizeKey(deckPath)) || readValidCache(deckPath)
    const slideCount = entry?.cache.slides.length || 1
    const slideSize = entry?.cache.slideSize || { width: 1280, height: 720, aspectRatio: '16:9' }

    let target = input.target
    if (!target && !input.restoreFrom && input.kind !== 'slide' && typeof input.x === 'number' && typeof input.y === 'number' && entry) {
      const slideMeta = entry.cache.slides.find((s) => s.index === input.slide)
      if (slideMeta) {
        target = hitTestShape(slideMeta.shapes, input.x, input.y, input.w, input.h)
      }
    }

    const current = readCommentsDoc(deckPath, slideCount, slideSize)
    this.selfWriteUntil = Date.now() + 900
    const { doc, added } = addCommentToDoc(current, {
      slide: input.slide,
      kind: input.kind,
      x: input.x,
      y: input.y,
      w: input.w,
      h: input.h,
      category: input.category,
      text: input.text,
      target,
      restoreFrom: input.restoreFrom,
      source: input.source
    })

    this.host.emit('comments.updated', { deckPath, commentsDoc: doc })
    return { commentsDoc: doc, addedId: added.id }
  }

  updateComment(input: {
    deckPath: string
    id: string
    text?: string
    category?: CommentCategory
    status?: CommentStatus
  }): { commentsDoc: PptCommentsDocument } {
    const deckPath = path.resolve(input.deckPath)
    const entry = this.loadedCache.get(normalizeKey(deckPath)) || readValidCache(deckPath)
    const current = readCommentsDoc(
      deckPath,
      entry?.cache.slides.length || 1,
      entry?.cache.slideSize || { width: 1280, height: 720, aspectRatio: '16:9' }
    )
    this.selfWriteUntil = Date.now() + 900
    const doc = updateCommentInDoc(current, {
      id: input.id,
      text: input.text,
      category: input.category,
      status: input.status
    })
    this.host.emit('comments.updated', { deckPath, commentsDoc: doc })
    return { commentsDoc: doc }
  }

  setCommentsStatus(input: {
    deckPath: string
    ids: string[]
    status: CommentStatus
  }): { commentsDoc: PptCommentsDocument; updatedIds: string[] } {
    const deckPath = path.resolve(input.deckPath)
    const entry = this.loadedCache.get(normalizeKey(deckPath)) || readValidCache(deckPath)
    const current = readCommentsDoc(
      deckPath,
      entry?.cache.slides.length || 0,
      entry?.cache.slideSize || { width: 1280, height: 720, aspectRatio: '16:9' }
    )
    this.selfWriteUntil = Date.now() + 900
    const res = setCommentsStatusInDoc(current, input.ids, input.status)
    this.host.emit('comments.updated', { deckPath, commentsDoc: res.doc })
    return { commentsDoc: res.doc, updatedIds: res.updatedIds }
  }

  deleteComment(input: { deckPath: string; id: string }): { commentsDoc: PptCommentsDocument } {
    const deckPath = path.resolve(input.deckPath)
    const entry = this.loadedCache.get(normalizeKey(deckPath)) || readValidCache(deckPath)
    const current = readCommentsDoc(
      deckPath,
      entry?.cache.slides.length || 1,
      entry?.cache.slideSize || { width: 1280, height: 720, aspectRatio: '16:9' }
    )
    this.selfWriteUntil = Date.now() + 900
    const doc = deleteCommentFromDoc(current, input.id)
    this.host.emit('comments.updated', { deckPath, commentsDoc: doc })
    return { commentsDoc: doc }
  }

  clearResolved(input: { deckPath: string }): { commentsDoc: PptCommentsDocument; removed: number } {
    const deckPath = path.resolve(input.deckPath)
    const entry = this.loadedCache.get(normalizeKey(deckPath)) || readValidCache(deckPath)
    const current = readCommentsDoc(
      deckPath,
      entry?.cache.slides.length || 1,
      entry?.cache.slideSize || { width: 1280, height: 720, aspectRatio: '16:9' }
    )
    this.selfWriteUntil = Date.now() + 900
    const { doc, removed } = clearResolvedFromDoc(current)
    this.host.emit('comments.updated', { deckPath, commentsDoc: doc })
    return { commentsDoc: doc, removed }
  }

  getAiPrompt(input: {
    deckPath: string
    includeResolved?: boolean
    scope?: PromptScope
    slide?: number | null
  }): {
    prompt: string
    openCount: number
    commentOpenCount: number
    noteOpenCount: number
    selectedCount: number
    commentsPath: string
  } {
    const deckPath = path.resolve(input.deckPath)
    const entry = this.loadedCache.get(normalizeKey(deckPath)) || readValidCache(deckPath)
    const current = readCommentsDoc(
      deckPath,
      entry?.cache.slides.length || 1,
      entry?.cache.slideSize || { width: 1280, height: 720, aspectRatio: '16:9' }
    )
    const scope: PromptScope = input.scope === 'notes' || input.scope === 'all' ? input.scope : 'comments'
    const res = buildAiPrompt(current, {
      includeResolved: Boolean(input.includeResolved),
      scope,
      slide: typeof input.slide === 'number' ? input.slide : null
    })
    return { ...res, commentsPath: current.commentsPath }
  }

  reveal(targetPath: string): { ok: boolean } {
    return { ok: revealInExplorer(targetPath) }
  }

  listHistory(deckPath: string): { snapshots: DeckSnapshotSummary[] } {
    return { snapshots: listDeckSnapshots(deckPath, false) }
  }

  getHistorySlide(input: {
    deckPath: string
    snapshotId: string
    slideIndex: number
    kind?: 'full' | 'thumb'
    chunkIndex?: number
  }): SlideImageResult {
    return readSnapshotSlideContent(
      input.deckPath,
      input.snapshotId,
      input.slideIndex,
      input.kind || 'full',
      typeof input.chunkIndex === 'number' ? input.chunkIndex : 0
    )
  }

  async restoreHistory(input: { deckPath: string; snapshotId: string }): Promise<{
    ok: boolean
    restoredId: string
    restoredLabel: string
    backupId: string | null
  }> {
    const resolved = path.resolve(input.deckPath)
    const cur = this.loadedCache.get(normalizeKey(resolved)) || readValidCache(resolved)
    const res = restoreDeckFromSnapshot(resolved, input.snapshotId, cur)
    return { ok: true, ...res }
  }

  deleteHistory(input: { deckPath: string; snapshotId: string }): { deleted: boolean; snapshots: DeckSnapshotSummary[] } {
    const res = deleteDeckSnapshot(input.deckPath, input.snapshotId)
    return { deleted: res.deleted, snapshots: listDeckSnapshots(input.deckPath, false) }
  }

  async getSettingsInfo(): Promise<{
    app: ReturnType<typeof getAppMetaInfo>
    paths: ReturnType<typeof getStoragePathsInfo>
    usage: ReturnType<typeof getDataUsageInfo>
    integrations: ReturnType<typeof getIntegrationsStatus>
    preferredEngine: RenderEnginePreference
  }> {
    const recent = await this.getRecentDecks()
    return {
      app: getAppMetaInfo(),
      paths: getStoragePathsInfo(),
      usage: getDataUsageInfo(recent.length),
      integrations: getIntegrationsStatus(),
      preferredEngine: await this.getPreferredEngine()
    }
  }

  async setPreferredEngine(engine: RenderEnginePreference): Promise<{ ok: boolean; preferredEngine: RenderEnginePreference }> {
    const normalized = normalizeEngine(engine)
    await this.host.storage.set(KEY_ENGINE, normalized)
    return { ok: true, preferredEngine: normalized }
  }

  async clearRecentDecks(): Promise<{ ok: boolean }> {
    await this.host.storage.set(KEY_RECENT, [])
    await this.host.storage.set(KEY_LAST, null)
    return { ok: true }
  }

  async dispatch(name: string, input: any): Promise<unknown> {
    switch (name) {
      case 'workspace.decks':
        return this.listWorkspaceDecks()
      case 'deck.pick':
        return this.pickDeck(input?.mode === 'folder' ? 'folder' : 'file')
      case 'deck.open':
        return this.openDeck(input || {})
      case 'slide.image':
        return this.getSlideImage(input)
      case 'comments.add':
        return this.addComment(input)
      case 'comments.update':
        return this.updateComment(input)
      case 'comments.delete':
        return this.deleteComment(input)
      case 'comments.clearResolved':
        return this.clearResolved(input)
      case 'comments.aiPrompt':
        return this.getAiPrompt(input)
      case 'deck.reveal':
        return this.reveal(input.targetPath)
      case 'history.list':
        return this.listHistory(input.deckPath)
      case 'history.slide':
        return this.getHistorySlide(input)
      case 'history.restore':
        return this.restoreHistory(input)
      case 'history.delete':
        return this.deleteHistory(input)
      case 'settings.info':
        return this.getSettingsInfo()
      case 'settings.setEngine':
        return this.setPreferredEngine(input?.engine)
      case 'settings.clearCache': {
        this.loadedCache.clear()
        const res = clearRenderCacheDir()
        return { ok: true, ...res }
      }
      case 'settings.clearHistory':
        return { ok: true, ...clearAllHistory() }
      case 'settings.clearDeckHistory':
        return { ok: true, ...clearDeckHistory(input.deckPath) }
      case 'settings.clearRecent':
        return this.clearRecentDecks()
      case 'settings.mcpInstall':
        return installIntegration(input.id)
      case 'settings.mcpUninstall':
        return uninstallIntegration(input.id)
      case 'settings.checkUpdate':
        return checkForUpdates()
      case 'settings.openUrl':
        return { ok: openExternalUrl(input?.url) }
      case 'settings.openPath':
        return { ok: openLocalFolder(input?.targetPath) }
      default:
        throw new Error(`未知方法: ${name}`)
    }
  }

  dispose(): void {
    this.stopWatchers()
    this.loadedCache.clear()
  }
}
