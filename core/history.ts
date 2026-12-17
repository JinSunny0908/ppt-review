import crypto from 'node:crypto'
import fs from 'node:fs'
import os from 'node:os'
import path from 'node:path'
import { readSharedCss, readSlideImageDataUrl, type RenderedDeckCache } from './renderer.ts'
import type { DeckSize, DeckSnapshotSummary, RendererKind, SlideImageResult, SlideMeta } from './types.ts'

export const MAX_OLD_VERSIONS = 5
const MAX_STORED_SLOTS = MAX_OLD_VERSIONS + 1 // current version + up to 5 older versions

interface StoredSnapshotEntry {
  id: string
  label: string
  savedAt: string
  mtimeMs: number
  size: number
  sha1: string
  slideCount: number
  slideSize: DeckSize
  renderer: RendererKind
  contentFormat: 'html' | 'image'
  sharedCssFile?: string
  slides: SlideMeta[]
}

interface DeckHistoryIndex {
  schemaVersion: 1
  deckPath: string
  deckName: string
  updatedAt: string
  snapshots: StoredSnapshotEntry[]
}

export function getHistoryRoot(): string {
  const base = process.env.LOCALAPPDATA || path.join(os.homedir(), '.ppt-review')
  return path.join(base, 'ppt-review', 'history')
}

export function getDeckHistoryDir(deckPath: string): string {
  const normalized = path.resolve(deckPath).toLowerCase()
  const hash = crypto.createHash('sha1').update(normalized).digest('hex').slice(0, 16)
  return path.join(getHistoryRoot(), hash)
}

export function computeFileSha1(filePath: string): string {
  const buf = fs.readFileSync(filePath)
  return crypto.createHash('sha1').update(buf).digest('hex')
}

function formatSnapshotLabel(date: Date): string {
  const pad = (n: number) => String(n).padStart(2, '0')
  return `${date.getFullYear()}-${pad(date.getMonth() + 1)}-${pad(date.getDate())} ${pad(date.getHours())}:${pad(date.getMinutes())}:${pad(date.getSeconds())}`
}

function writeJsonAtomic(targetPath: string, data: unknown): void {
  fs.mkdirSync(path.dirname(targetPath), { recursive: true })
  const raw = JSON.stringify(data, null, 2) + '\n'
  const tmp = `${targetPath}.tmp-${process.pid}-${Date.now()}`
  fs.writeFileSync(tmp, raw, 'utf8')
  try {
    fs.renameSync(tmp, targetPath)
  } catch (err: any) {
    if (err && (err.code === 'EPERM' || err.code === 'EBUSY' || err.code === 'EACCES')) {
      fs.writeFileSync(targetPath, raw, 'utf8')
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

function copyDirRecursive(srcDir: string, dstDir: string): void {
  if (!fs.existsSync(srcDir)) return
  fs.mkdirSync(dstDir, { recursive: true })
  const entries = fs.readdirSync(srcDir, { withFileTypes: true })
  for (const ent of entries) {
    const srcPath = path.join(srcDir, ent.name)
    const dstPath = path.join(dstDir, ent.name)
    if (ent.isDirectory()) {
      copyDirRecursive(srcPath, dstPath)
    } else if (ent.isFile()) {
      fs.copyFileSync(srcPath, dstPath)
    }
  }
}

function readHistoryIndex(deckPath: string): DeckHistoryIndex | null {
  const idxPath = path.join(getDeckHistoryDir(deckPath), 'index.json')
  if (!fs.existsSync(idxPath)) return null
  try {
    const parsed = JSON.parse(fs.readFileSync(idxPath, 'utf8')) as Partial<DeckHistoryIndex>
    if (!parsed || !Array.isArray(parsed.snapshots)) return null
    return {
      schemaVersion: 1,
      deckPath: typeof parsed.deckPath === 'string' ? parsed.deckPath : path.resolve(deckPath),
      deckName: typeof parsed.deckName === 'string' ? parsed.deckName : path.basename(deckPath),
      updatedAt: typeof parsed.updatedAt === 'string' ? parsed.updatedAt : new Date().toISOString(),
      snapshots: parsed.snapshots
    }
  } catch {
    return null
  }
}

function snapshotFolder(deckPath: string, snapshotId: string): string {
  return path.join(getDeckHistoryDir(deckPath), snapshotId)
}

function isSnapshotIntact(deckPath: string, entry: StoredSnapshotEntry): boolean {
  const dir = snapshotFolder(deckPath, entry.id)
  const pptx = path.join(dir, 'deck.pptx')
  return fs.existsSync(pptx) && fs.existsSync(path.join(dir, 'cache'))
}

function toRenderedCache(deckPath: string, entry: StoredSnapshotEntry): RenderedDeckCache {
  return {
    schemaVersion: 3,
    deckPath: path.resolve(deckPath),
    mtimeMs: entry.mtimeMs,
    size: entry.size,
    renderer: entry.renderer,
    contentFormat: entry.contentFormat,
    sharedCssFile: entry.sharedCssFile,
    slideSize: entry.slideSize,
    slides: entry.slides,
    renderedAt: entry.savedAt
  }
}

export function recordDeckSnapshot(
  deckPath: string,
  cacheDir: string,
  cache: RenderedDeckCache,
  customLabel?: string
): { snapshotId: string | null; sha1: string | null } {
  const resolved = path.resolve(deckPath)
  if (!fs.existsSync(resolved)) return { snapshotId: null, sha1: null }
  const stat = fs.statSync(resolved)
  if (stat.isDirectory()) return { snapshotId: null, sha1: null }

  const sha1 = computeFileSha1(resolved)
  const histDir = getDeckHistoryDir(resolved)
  const existing = readHistoryIndex(resolved)
  let snapshots: StoredSnapshotEntry[] = (existing?.snapshots || []).filter((s) => isSnapshotIntact(resolved, s))

  const matchedIdx = snapshots.findIndex((s) => s.sha1 === sha1)
  if (matchedIdx >= 0) {
    const matched = snapshots[matchedIdx]
    // Refresh cached render files if user switched renderer engine on same bytes
    if (matched.renderer !== cache.renderer || matched.contentFormat !== cache.contentFormat) {
      const snapCacheDir = path.join(snapshotFolder(resolved, matched.id), 'cache')
      fs.rmSync(snapCacheDir, { recursive: true, force: true })
      copyDirRecursive(cacheDir, snapCacheDir)
      matched.renderer = cache.renderer
      matched.contentFormat = cache.contentFormat
      matched.sharedCssFile = cache.sharedCssFile
      matched.slideCount = cache.slides.length
      matched.slideSize = cache.slideSize
      matched.slides = cache.slides
    }
    snapshots.splice(matchedIdx, 1)
    snapshots.unshift(matched)
    writeJsonAtomic(path.join(histDir, 'index.json'), {
      schemaVersion: 1,
      deckPath: resolved,
      deckName: path.basename(resolved),
      updatedAt: new Date().toISOString(),
      snapshots
    })
    return { snapshotId: matched.id, sha1 }
  }

  const now = new Date()
  const snapId = `v-${now.getTime()}-${sha1.slice(0, 8)}`
  const snapDir = snapshotFolder(resolved, snapId)
  const snapCacheDir = path.join(snapDir, 'cache')
  fs.mkdirSync(snapCacheDir, { recursive: true })

  // Save real binary .pptx backup + rendered visual cache
  fs.copyFileSync(resolved, path.join(snapDir, 'deck.pptx'))
  copyDirRecursive(cacheDir, snapCacheDir)

  const entry: StoredSnapshotEntry = {
    id: snapId,
    label: customLabel || formatSnapshotLabel(now),
    savedAt: now.toISOString(),
    mtimeMs: Math.floor(stat.mtimeMs),
    size: stat.size,
    sha1,
    slideCount: cache.slides.length,
    slideSize: cache.slideSize,
    renderer: cache.renderer,
    contentFormat: cache.contentFormat,
    sharedCssFile: cache.sharedCssFile,
    slides: cache.slides
  }

  snapshots.unshift(entry)

  // Retain current + at most MAX_OLD_VERSIONS (5) old versions
  if (snapshots.length > MAX_STORED_SLOTS) {
    const evicted = snapshots.slice(MAX_STORED_SLOTS)
    snapshots = snapshots.slice(0, MAX_STORED_SLOTS)
    for (const old of evicted) {
      try {
        fs.rmSync(snapshotFolder(resolved, old.id), { recursive: true, force: true })
      } catch {}
    }
  }

  writeJsonAtomic(path.join(histDir, 'index.json'), {
    schemaVersion: 1,
    deckPath: resolved,
    deckName: path.basename(resolved),
    updatedAt: now.toISOString(),
    snapshots
  })

  return { snapshotId: snapId, sha1 }
}

export function listDeckSnapshots(deckPath: string, includeCurrent = false): DeckSnapshotSummary[] {
  const resolved = path.resolve(deckPath)
  const idx = readHistoryIndex(resolved)
  if (!idx || idx.snapshots.length === 0) return []

  let currentSha1: string | null = null
  try {
    if (fs.existsSync(resolved) && fs.statSync(resolved).isFile()) {
      currentSha1 = computeFileSha1(resolved)
    }
  } catch {}

  const intact = idx.snapshots.filter((s) => isSnapshotIntact(resolved, s))
  const mapped: DeckSnapshotSummary[] = intact.map((s) => {
    const dir = snapshotFolder(resolved, s.id)
    const cacheDir = path.join(dir, 'cache')
    const sharedCss = s.contentFormat === 'html' ? readSharedCss(cacheDir, toRenderedCache(resolved, s)) : undefined
    return {
      id: s.id,
      label: s.label,
      savedAt: s.savedAt,
      mtimeMs: s.mtimeMs,
      size: s.size,
      sha1: s.sha1,
      slideCount: s.slideCount,
      slideSize: s.slideSize,
      renderer: s.renderer,
      contentFormat: s.contentFormat,
      ...(sharedCss ? { sharedCss } : {}),
      pptxPath: path.join(dir, 'deck.pptx'),
      isCurrent: Boolean(currentSha1 && s.sha1 === currentSha1),
      slides: s.slides
    }
  })

  if (includeCurrent) return mapped
  return mapped.filter((s) => !s.isCurrent).slice(0, MAX_OLD_VERSIONS)
}

export function readSnapshotSlideContent(
  deckPath: string,
  snapshotId: string,
  slideIndex: number,
  kind: 'full' | 'thumb' = 'full',
  chunkIndex = 0
): SlideImageResult {
  const resolved = path.resolve(deckPath)
  const idx = readHistoryIndex(resolved)
  const entry = idx?.snapshots.find((s) => s.id === snapshotId)
  if (!entry || !isSnapshotIntact(resolved, entry)) {
    throw new Error(`找不到历史版本快照 ${snapshotId}`)
  }
  const cacheDir = path.join(snapshotFolder(resolved, entry.id), 'cache')
  return readSlideImageDataUrl(cacheDir, toRenderedCache(resolved, entry), slideIndex, kind, chunkIndex)
}

export function restoreDeckFromSnapshot(
  deckPath: string,
  snapshotId: string,
  currentCache?: { cacheDir: string; cache: RenderedDeckCache } | null
): { restoredId: string; restoredLabel: string; backupId: string | null } {
  const resolved = path.resolve(deckPath)
  const idx = readHistoryIndex(resolved)
  const target = idx?.snapshots.find((s) => s.id === snapshotId)
  if (!target || !isSnapshotIntact(resolved, target)) {
    throw new Error(`找不到要恢复的历史版本快照：${snapshotId}`)
  }

  // Safety net: ensure current deck bytes are snapshotted before overwriting
  let backupId: string | null = null
  if (currentCache && fs.existsSync(resolved) && fs.statSync(resolved).isFile()) {
    const rec = recordDeckSnapshot(resolved, currentCache.cacheDir, currentCache.cache)
    backupId = rec.snapshotId
  }

  const srcPptx = path.join(snapshotFolder(resolved, target.id), 'deck.pptx')
  const tmpDest = `${resolved}.restore-tmp-${process.pid}-${Date.now()}`
  fs.copyFileSync(srcPptx, tmpDest)
  try {
    fs.renameSync(tmpDest, resolved)
  } catch (err: any) {
    try {
      fs.copyFileSync(srcPptx, resolved)
    } catch (copyErr: any) {
      try {
        fs.rmSync(tmpDest, { force: true })
      } catch {}
      throw new Error(
        `无法覆盖目标 PPT（请先在 PowerPoint 中关闭该文件再恢复）：${copyErr?.message || err?.message || copyErr}`
      )
    }
    try {
      fs.rmSync(tmpDest, { force: true })
    } catch {}
  }

  return {
    restoredId: target.id,
    restoredLabel: target.label,
    backupId
  }
}

export function deleteDeckSnapshot(deckPath: string, snapshotId: string): { deleted: boolean } {
  const resolved = path.resolve(deckPath)
  const histDir = getDeckHistoryDir(resolved)
  const idx = readHistoryIndex(resolved)
  if (!idx) return { deleted: false }
  const next = idx.snapshots.filter((s) => s.id !== snapshotId)
  const removed = next.length !== idx.snapshots.length
  try {
    fs.rmSync(snapshotFolder(resolved, snapshotId), { recursive: true, force: true })
  } catch {}
  if (removed) {
    writeJsonAtomic(path.join(histDir, 'index.json'), {
      ...idx,
      updatedAt: new Date().toISOString(),
      snapshots: next
    })
  }
  return { deleted: removed }
}

export function computeDirStats(dirPath: string): { bytes: number; files: number } {
  if (!fs.existsSync(dirPath)) return { bytes: 0, files: 0 }
  let bytes = 0
  let files = 0
  const stack = [dirPath]
  while (stack.length > 0) {
    const cur = stack.pop()!
    let entries: fs.Dirent[]
    try {
      entries = fs.readdirSync(cur, { withFileTypes: true })
    } catch {
      continue
    }
    for (const ent of entries) {
      const full = path.join(cur, ent.name)
      if (ent.isDirectory()) {
        stack.push(full)
      } else if (ent.isFile()) {
        files += 1
        try {
          bytes += fs.statSync(full).size
        } catch {}
      }
    }
  }
  return { bytes, files }
}

export interface HistoryDeckGroupSummary {
  deckPath: string
  deckName: string
  snapshotCount: number
  bytes: number
  latestSavedAt: string
}

export function listAllHistoryDecks(): HistoryDeckGroupSummary[] {
  const root = getHistoryRoot()
  if (!fs.existsSync(root)) return []
  const out: HistoryDeckGroupSummary[] = []
  let dirs: fs.Dirent[]
  try {
    dirs = fs.readdirSync(root, { withFileTypes: true })
  } catch {
    return []
  }
  for (const ent of dirs) {
    if (!ent.isDirectory()) continue
    const dir = path.join(root, ent.name)
    const idxFile = path.join(dir, 'index.json')
    if (!fs.existsSync(idxFile)) continue
    try {
      const parsed = JSON.parse(fs.readFileSync(idxFile, 'utf8')) as Partial<DeckHistoryIndex>
      const snaps = Array.isArray(parsed.snapshots) ? parsed.snapshots : []
      if (snaps.length === 0) continue
      const stats = computeDirStats(dir)
      out.push({
        deckPath: parsed.deckPath || dir,
        deckName: parsed.deckName || path.basename(parsed.deckPath || dir),
        snapshotCount: snaps.length,
        bytes: stats.bytes,
        latestSavedAt: snaps[0]?.savedAt || parsed.updatedAt || ''
      })
    } catch {}
  }
  return out.sort((a, b) => b.latestSavedAt.localeCompare(a.latestSavedAt))
}

export function clearDeckHistory(deckPath: string): { cleared: boolean } {
  const dir = getDeckHistoryDir(deckPath)
  if (!fs.existsSync(dir)) return { cleared: false }
  fs.rmSync(dir, { recursive: true, force: true })
  return { cleared: true }
}

export function clearAllHistory(): { removedDecks: number } {
  const root = getHistoryRoot()
  if (!fs.existsSync(root)) return { removedDecks: 0 }
  let removed = 0
  for (const ent of fs.readdirSync(root, { withFileTypes: true })) {
    const full = path.join(root, ent.name)
    try {
      fs.rmSync(full, { recursive: true, force: true })
      removed += 1
    } catch {}
  }
  return { removedDecks: removed }
}
