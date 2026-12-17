import fs from 'node:fs'
import path from 'node:path'
import type {
  CommentCategory,
  CommentKind,
  CommentStatus,
  CommentTarget,
  DeckSize,
  PptComment,
  PptCommentsDocument,
  SlideShapeBox
} from './types.ts'

const VALID_CATEGORIES = new Set<CommentCategory>(['文案', '排版', '视觉', '数据', '删减', '其他'])

export function getCommentsPath(deckPath: string): string {
  const resolved = path.resolve(deckPath)
  if (fs.existsSync(resolved) && fs.statSync(resolved).isDirectory()) {
    return path.join(resolved, 'ppt-comments.json')
  }
  const dir = path.dirname(resolved)
  const ext = path.extname(resolved)
  const base = ext ? path.basename(resolved, ext) : path.basename(resolved)
  return path.join(dir, `${base}.ppt-comments.json`)
}

export function computeSummary(comments: PptComment[]): { total: number; open: number; resolved: number } {
  let open = 0
  let resolved = 0
  for (const c of comments) {
    if (c.status === 'resolved') resolved += 1
    else open += 1
  }
  return { total: comments.length, open, resolved }
}

export function normalizeCategory(input?: string): CommentCategory {
  if (input && VALID_CATEGORIES.has(input as CommentCategory)) {
    return input as CommentCategory
  }
  return '其他'
}

export function roundPct(val: number): number {
  const clamped = Math.max(0, Math.min(100, val))
  return Math.round(clamped * 10) / 10
}

export function createEmptyDocument(
  deckPath: string,
  slideCount: number,
  slideSize: DeckSize
): PptCommentsDocument {
  const resolvedDeck = path.resolve(deckPath)
  return {
    schemaVersion: 1,
    deckPath: resolvedDeck,
    deckName: path.basename(resolvedDeck),
    commentsPath: getCommentsPath(resolvedDeck),
    slideCount,
    slideSize,
    updatedAt: new Date().toISOString(),
    summary: { total: 0, open: 0, resolved: 0 },
    comments: []
  }
}

export function readCommentsDoc(
  deckPath: string,
  slideCount = 0,
  slideSize: DeckSize = { width: 1280, height: 720, aspectRatio: '16:9' }
): PptCommentsDocument {
  const resolvedDeck = path.resolve(deckPath)
  const commentsPath = getCommentsPath(resolvedDeck)
  if (!fs.existsSync(commentsPath)) {
    return createEmptyDocument(resolvedDeck, slideCount, slideSize)
  }
  try {
    const raw = fs.readFileSync(commentsPath, 'utf8').replace(/^\uFEFF/, '')
    const parsed = JSON.parse(raw) as Partial<PptCommentsDocument>
    const comments: PptComment[] = Array.isArray(parsed.comments)
      ? parsed.comments
          .filter((item): item is PptComment => Boolean(item && typeof item === 'object' && typeof item.text === 'string'))
          .map((item, idx) => ({
            id: typeof item.id === 'string' && item.id.trim() ? item.id : `c-${String(idx + 1).padStart(3, '0')}`,
            slide: typeof item.slide === 'number' && item.slide >= 1 ? Math.floor(item.slide) : 1,
            kind: item.kind === 'box' || item.kind === 'slide' ? item.kind : 'pin',
            ...(typeof item.x === 'number' ? { x: roundPct(item.x) } : {}),
            ...(typeof item.y === 'number' ? { y: roundPct(item.y) } : {}),
            ...(typeof item.w === 'number' ? { w: roundPct(item.w) } : {}),
            ...(typeof item.h === 'number' ? { h: roundPct(item.h) } : {}),
            category: normalizeCategory(item.category),
            text: item.text,
            ...(item.target && typeof item.target === 'object' ? { target: item.target } : {}),
            ...(item.source === 'manual' || item.source === 'powerpoint-comment' || item.source === 'powerpoint-note'
              ? { source: item.source }
              : {}),
            ...(typeof item.author === 'string' && item.author.trim() ? { author: item.author.trim() } : {}),
            ...(typeof item.externalId === 'string' && item.externalId.trim() ? { externalId: item.externalId.trim() } : {}),
            status: item.status === 'resolved' ? 'resolved' : 'open',
            createdAt: typeof item.createdAt === 'string' ? item.createdAt : new Date().toISOString(),
            updatedAt: typeof item.updatedAt === 'string' ? item.updatedAt : new Date().toISOString()
          }))
      : []

    return {
      schemaVersion: 1,
      deckPath: resolvedDeck,
      deckName: path.basename(resolvedDeck),
      commentsPath,
      slideCount: slideCount > 0 ? slideCount : parsed.slideCount || 0,
      slideSize:
        slideSize.width > 0
          ? slideSize
          : parsed.slideSize || { width: 1280, height: 720, aspectRatio: '16:9' },
      updatedAt: typeof parsed.updatedAt === 'string' ? parsed.updatedAt : new Date().toISOString(),
      summary: computeSummary(comments),
      comments
    }
  } catch {
    return createEmptyDocument(resolvedDeck, slideCount, slideSize)
  }
}

export function writeCommentsDoc(doc: PptCommentsDocument): PptCommentsDocument {
  const next: PptCommentsDocument = {
    ...doc,
    schemaVersion: 1,
    commentsPath: getCommentsPath(doc.deckPath),
    updatedAt: new Date().toISOString(),
    summary: computeSummary(doc.comments)
  }
  const dir = path.dirname(next.commentsPath)
  fs.mkdirSync(dir, { recursive: true })
  const serialized = JSON.stringify(next, null, 2) + '\n'
  const tmpPath = `${next.commentsPath}.tmp-${process.pid}-${Date.now()}`
  fs.writeFileSync(tmpPath, serialized, 'utf8')
  try {
    fs.renameSync(tmpPath, next.commentsPath)
  } catch (err: any) {
    // On Windows, fs.watch / antivirus / Explorer can momentarily lock the target file during atomic rename.
    if (err && (err.code === 'EPERM' || err.code === 'EBUSY' || err.code === 'EACCES')) {
      fs.writeFileSync(next.commentsPath, serialized, 'utf8')
      try {
        fs.rmSync(tmpPath, { force: true })
      } catch {}
    } else {
      try {
        fs.rmSync(tmpPath, { force: true })
      } catch {}
      throw err
    }
  }
  return next
}

export function nextCommentId(comments: PptComment[]): string {
  let maxNum = 0
  for (const c of comments) {
    const m = /^c-(\d+)$/.exec(c.id)
    if (m) {
      const n = Number(m[1])
      if (n > maxNum) maxNum = n
    }
  }
  return `c-${String(maxNum + 1).padStart(3, '0')}`
}

export function hitTestShape(
  shapes: SlideShapeBox[],
  x: number,
  y: number,
  w?: number,
  h?: number
): CommentTarget | undefined {
  if (!shapes.length) return undefined

  const candidates: Array<{ shape: SlideShapeBox; score: number }> = []
  const isBox = typeof w === 'number' && typeof h === 'number' && w > 0.5 && h > 0.5

  for (const sh of shapes) {
    if (sh.w <= 0 || sh.h <= 0) continue
    if (isBox) {
      const ox = Math.max(0, Math.min(x + w!, sh.x + sh.w) - Math.max(x, sh.x))
      const oy = Math.max(0, Math.min(y + h!, sh.y + sh.h) - Math.max(y, sh.y))
      const overlap = ox * oy
      if (overlap > 0) {
        const area = sh.w * sh.h
        const textBonus = sh.text.trim() ? 1.5 : 1
        candidates.push({ shape: sh, score: (overlap / Math.max(area, 1)) * textBonus })
      }
    } else {
      const inside = x >= sh.x && x <= sh.x + sh.w && y >= sh.y && y <= sh.y + sh.h
      if (inside) {
        const area = Math.max(sh.w * sh.h, 1)
        const textBonus = sh.text.trim() ? 1000 : 1
        candidates.push({ shape: sh, score: textBonus / area })
      }
    }
  }

  if (!candidates.length) return undefined
  candidates.sort((a, b) => b.score - a.score)
  const best = candidates[0].shape
  const cleanedText = best.text.replace(/\s+/g, ' ').trim()
  return {
    shapeName: best.name,
    textSnippet: cleanedText.length > 80 ? `${cleanedText.slice(0, 80)}…` : cleanedText,
    box: { x: best.x, y: best.y, w: best.w, h: best.h }
  }
}

export function addCommentToDoc(
  doc: PptCommentsDocument,
  input: {
    slide: number
    kind: CommentKind
    x?: number
    y?: number
    w?: number
    h?: number
    category?: CommentCategory
    text: string
    target?: CommentTarget
  }
): { doc: PptCommentsDocument; added: PptComment } {
  const trimmed = input.text.trim()
  if (!trimmed) {
    throw new Error('批注内容不能为空')
  }
  const now = new Date().toISOString()
  const added: PptComment = {
    id: nextCommentId(doc.comments),
    slide: Math.max(1, Math.floor(input.slide)),
    kind: input.kind,
    ...(input.kind !== 'slide' && typeof input.x === 'number' ? { x: roundPct(input.x) } : {}),
    ...(input.kind !== 'slide' && typeof input.y === 'number' ? { y: roundPct(input.y) } : {}),
    ...(input.kind === 'box' && typeof input.w === 'number' ? { w: roundPct(input.w) } : {}),
    ...(input.kind === 'box' && typeof input.h === 'number' ? { h: roundPct(input.h) } : {}),
    category: normalizeCategory(input.category),
    text: trimmed,
    ...(input.target ? { target: input.target } : {}),
    status: 'open',
    createdAt: now,
    updatedAt: now
  }
  const nextDoc = writeCommentsDoc({
    ...doc,
    comments: [...doc.comments, added]
  })
  return { doc: nextDoc, added }
}

export function updateCommentInDoc(
  doc: PptCommentsDocument,
  input: {
    id: string
    text?: string
    category?: CommentCategory
    status?: CommentStatus
  }
): PptCommentsDocument {
  const idx = doc.comments.findIndex((c) => c.id === input.id)
  if (idx < 0) {
    throw new Error(`未找到批注 ${input.id}`)
  }
  const prev = doc.comments[idx]
  const nextText = typeof input.text === 'string' ? input.text.trim() : prev.text
  if (!nextText) {
    throw new Error('批注内容不能为空')
  }
  const updated: PptComment = {
    ...prev,
    text: nextText,
    category: input.category ? normalizeCategory(input.category) : prev.category,
    status: input.status === 'resolved' || input.status === 'open' ? input.status : prev.status,
    updatedAt: new Date().toISOString()
  }
  const comments = [...doc.comments]
  comments[idx] = updated
  return writeCommentsDoc({ ...doc, comments })
}

export function setCommentsStatusInDoc(
  doc: PptCommentsDocument,
  ids: string[],
  status: CommentStatus
): { doc: PptCommentsDocument; updatedIds: string[] } {
  const idSet = new Set(ids)
  const now = new Date().toISOString()
  const updatedIds: string[] = []
  const comments = doc.comments.map((c) => {
    if (idSet.has(c.id)) {
      updatedIds.push(c.id)
      return { ...c, status, updatedAt: now }
    }
    return c
  })
  return {
    doc: writeCommentsDoc({ ...doc, comments }),
    updatedIds
  }
}

export function deleteCommentFromDoc(doc: PptCommentsDocument, id: string): PptCommentsDocument {
  const comments = doc.comments.filter((c) => c.id !== id)
  return writeCommentsDoc({ ...doc, comments })
}

export function clearResolvedFromDoc(doc: PptCommentsDocument): { doc: PptCommentsDocument; removed: number } {
  const kept = doc.comments.filter((c) => c.status !== 'resolved')
  const removed = doc.comments.length - kept.length
  return {
    doc: writeCommentsDoc({ ...doc, comments: kept }),
    removed
  }
}

export function buildAiPrompt(doc: PptCommentsDocument, includeResolved = false): { prompt: string; openCount: number } {
  const items = includeResolved ? doc.comments : doc.comments.filter((c) => c.status === 'open')
  const openCount = doc.comments.filter((c) => c.status === 'open').length
  const sorted = [...items].sort((a, b) => a.slide - b.slide || a.id.localeCompare(b.id))

  const lines: string[] = [
    `请根据以下 PPT 审阅批注修改幻灯片：`,
    `- PPT 文件：${doc.deckPath}`,
    `- 批注 JSON：${doc.commentsPath}`,
    `- 共 ${sorted.length} 条${includeResolved ? '批注' : '待处理批注'}：`,
    ''
  ]

  if (sorted.length === 0) {
    lines.push('（当前没有待处理批注）')
  } else {
    for (const c of sorted) {
      const loc =
        c.kind === 'slide'
          ? '整页'
          : c.kind === 'box'
            ? `区域 (${c.x}%, ${c.y}%, 宽 ${c.w}%, 高 ${c.h}%)`
            : `坐标 (${c.x}%, ${c.y}%)`
      const targetInfo = c.target
        ? ` | 命中元素: ${c.target.shapeName}${c.target.textSnippet ? `「${c.target.textSnippet}」` : ''}`
        : ''
      const sourceTag =
        c.source === 'powerpoint-comment'
          ? ' [PPT批注]'
          : c.source === 'powerpoint-note'
            ? ' [PPT备注]'
            : ''
      const statusTag = c.status === 'resolved' ? ' [已解决]' : ''
      lines.push(`- [${c.id}] 第 ${c.slide} 页 [${c.category}]${sourceTag} ${loc}${targetInfo}${statusTag}：${c.text}`)
    }
  }

  lines.push('')
  lines.push('修改完成后，请保存 PPT，并将对应批注在 JSON 中标记为 `"status": "resolved"`（或调用 MCP 工具 `ppt_review_resolve`）。')

  return { prompt: lines.join('\n'), openCount }
}
