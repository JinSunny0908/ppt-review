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
  PptCommentsSummary,
  PptSpeakerNote,
  PromptScope,
  RestoreSourceRef,
  SlideShapeBox
} from './types.ts'

const VALID_CATEGORIES = new Set<CommentCategory>(['文案', '排版', '视觉', '数据', '删减', '恢复', '其他'])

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

export function computeSummary(items: Array<{ status: CommentStatus }>): PptCommentsSummary {
  let open = 0
  let resolved = 0
  for (const c of items) {
    if (c.status === 'resolved') resolved += 1
    else open += 1
  }
  return { total: items.length, open, resolved }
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
    notesSummary: { total: 0, open: 0, resolved: 0 },
    comments: [],
    notes: []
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
    const rawComments = Array.isArray(parsed.comments)
      ? parsed.comments.filter((item): item is PptComment => Boolean(item && typeof item === 'object' && typeof item.text === 'string'))
      : []

    const comments: PptComment[] = []
    const migratedNotes: PptSpeakerNote[] = []
    const seenNoteExtIds = new Set<string>()

    // Parse dedicated notes[] array first
    const rawNotes = Array.isArray(parsed.notes)
      ? parsed.notes.filter((item): item is PptSpeakerNote => Boolean(item && typeof item === 'object' && typeof item.text === 'string'))
      : []

    const notes: PptSpeakerNote[] = rawNotes.map((item, idx) => {
      const extId = typeof item.externalId === 'string' && item.externalId.trim() ? item.externalId.trim() : undefined
      if (extId) seenNoteExtIds.add(extId)
      return {
        id: typeof item.id === 'string' && item.id.trim() ? item.id : `n-${String(idx + 1).padStart(3, '0')}`,
        slide: typeof item.slide === 'number' && item.slide >= 1 ? Math.floor(item.slide) : 1,
        text: item.text,
        source: item.source === 'manual' ? 'manual' : 'powerpoint-note',
        ...(extId ? { externalId: extId } : {}),
        status: item.status === 'resolved' ? 'resolved' : 'open',
        createdAt: typeof item.createdAt === 'string' ? item.createdAt : new Date().toISOString(),
        updatedAt: typeof item.updatedAt === 'string' ? item.updatedAt : new Date().toISOString()
      }
    })

    // Separate comments[] and transparently migrate any legacy powerpoint-note items out of comments[]
    for (let idx = 0; idx < rawComments.length; idx++) {
      const item = rawComments[idx]
      if (item.source === 'powerpoint-note') {
        const slideNum = typeof item.slide === 'number' && item.slide >= 1 ? Math.floor(item.slide) : 1
        const extId =
          typeof item.externalId === 'string' && item.externalId.trim()
            ? item.externalId.trim()
            : `ppt-note-${slideNum}`
        if (!seenNoteExtIds.has(extId)) {
          seenNoteExtIds.add(extId)
          migratedNotes.push({
            id: `n-${String(notes.length + migratedNotes.length + 1).padStart(3, '0')}`,
            slide: slideNum,
            text: item.text,
            source: 'powerpoint-note',
            externalId: extId,
            status: item.status === 'resolved' ? 'resolved' : 'open',
            createdAt: typeof item.createdAt === 'string' ? item.createdAt : new Date().toISOString(),
            updatedAt: typeof item.updatedAt === 'string' ? item.updatedAt : new Date().toISOString()
          })
        }
        continue
      }

      comments.push({
        id: typeof item.id === 'string' && item.id.trim() ? item.id : `c-${String(comments.length + 1).padStart(3, '0')}`,
        slide: typeof item.slide === 'number' && item.slide >= 1 ? Math.floor(item.slide) : 1,
        kind: item.kind === 'box' || item.kind === 'slide' ? item.kind : 'pin',
        ...(typeof item.x === 'number' ? { x: roundPct(item.x) } : {}),
        ...(typeof item.y === 'number' ? { y: roundPct(item.y) } : {}),
        ...(typeof item.w === 'number' ? { w: roundPct(item.w) } : {}),
        ...(typeof item.h === 'number' ? { h: roundPct(item.h) } : {}),
        category: normalizeCategory(item.category),
        text: item.text,
        ...(item.target && typeof item.target === 'object' ? { target: item.target } : {}),
        ...(item.restoreFrom && typeof item.restoreFrom === 'object' ? { restoreFrom: item.restoreFrom } : {}),
        ...(item.source === 'manual' || item.source === 'powerpoint-comment' || item.source === 'restore-from-history'
          ? { source: item.source }
          : {}),
        ...(typeof item.author === 'string' && item.author.trim() ? { author: item.author.trim() } : {}),
        ...(typeof item.externalId === 'string' && item.externalId.trim() ? { externalId: item.externalId.trim() } : {}),
        status: item.status === 'resolved' ? 'resolved' : 'open',
        createdAt: typeof item.createdAt === 'string' ? item.createdAt : new Date().toISOString(),
        updatedAt: typeof item.updatedAt === 'string' ? item.updatedAt : new Date().toISOString()
      })
    }

    const allNotes = [...notes, ...migratedNotes].sort((a, b) => a.slide - b.slide || a.id.localeCompare(b.id))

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
      notesSummary: computeSummary(allNotes),
      comments,
      notes: allNotes
    }
  } catch {
    return createEmptyDocument(resolvedDeck, slideCount, slideSize)
  }
}

export function writeCommentsDoc(doc: PptCommentsDocument): PptCommentsDocument {
  const notes = Array.isArray(doc.notes) ? doc.notes : []
  const next: PptCommentsDocument = {
    ...doc,
    schemaVersion: 1,
    commentsPath: getCommentsPath(doc.deckPath),
    updatedAt: new Date().toISOString(),
    summary: computeSummary(doc.comments),
    notesSummary: computeSummary(notes),
    notes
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
    restoreFrom?: RestoreSourceRef
    source?: 'manual' | 'restore-from-history'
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
    category: normalizeCategory(input.category || (input.restoreFrom ? '恢复' : undefined)),
    text: trimmed,
    ...(input.target ? { target: input.target } : {}),
    ...(input.restoreFrom ? { restoreFrom: input.restoreFrom } : {}),
    ...(input.source ? { source: input.source } : input.restoreFrom ? { source: 'restore-from-history' } : {}),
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
  if (idx >= 0) {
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

  const notes = Array.isArray(doc.notes) ? doc.notes : []
  const noteIdx = notes.findIndex((n) => n.id === input.id)
  if (noteIdx >= 0) {
    const prev = notes[noteIdx]
    const nextText = typeof input.text === 'string' ? input.text.trim() : prev.text
    if (!nextText) {
      throw new Error('备注内容不能为空')
    }
    const updatedNote: PptSpeakerNote = {
      ...prev,
      text: nextText,
      status: input.status === 'resolved' || input.status === 'open' ? input.status : prev.status,
      updatedAt: new Date().toISOString()
    }
    const nextNotes = [...notes]
    nextNotes[noteIdx] = updatedNote
    return writeCommentsDoc({ ...doc, notes: nextNotes })
  }

  throw new Error(`未找到批注或备注 ${input.id}`)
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
  const notes = (Array.isArray(doc.notes) ? doc.notes : []).map((n) => {
    if (idSet.has(n.id)) {
      updatedIds.push(n.id)
      return { ...n, status, updatedAt: now }
    }
    return n
  })
  return {
    doc: writeCommentsDoc({ ...doc, comments, notes }),
    updatedIds
  }
}

export function deleteCommentFromDoc(doc: PptCommentsDocument, id: string): PptCommentsDocument {
  const comments = doc.comments.filter((c) => c.id !== id)
  const notes = (Array.isArray(doc.notes) ? doc.notes : []).filter((n) => n.id !== id)
  return writeCommentsDoc({ ...doc, comments, notes })
}

export function clearResolvedFromDoc(doc: PptCommentsDocument): { doc: PptCommentsDocument; removed: number } {
  const kept = doc.comments.filter((c) => c.status !== 'resolved')
  const removed = doc.comments.length - kept.length
  return {
    doc: writeCommentsDoc({ ...doc, comments: kept }),
    removed
  }
}

export interface BuildAiPromptOptions {
  includeResolved?: boolean
  scope?: PromptScope
  slide?: number | null
}

export function buildAiPrompt(
  doc: PptCommentsDocument,
  includeResolvedOrOpts: boolean | BuildAiPromptOptions = false
): { prompt: string; openCount: number; commentOpenCount: number; noteOpenCount: number; selectedCount: number } {
  const opts: BuildAiPromptOptions =
    typeof includeResolvedOrOpts === 'boolean'
      ? { includeResolved: includeResolvedOrOpts, scope: 'comments' }
      : { includeResolved: false, scope: 'comments', ...includeResolvedOrOpts }

  const includeResolved = Boolean(opts.includeResolved)
  const scope: PromptScope = opts.scope === 'notes' || opts.scope === 'all' ? opts.scope : 'comments'
  const slideFilter = typeof opts.slide === 'number' && opts.slide >= 1 ? Math.floor(opts.slide) : null

  const allComments = doc.comments || []
  const allNotes = Array.isArray(doc.notes) ? doc.notes : []

  const commentOpenCount = allComments.filter((c) => c.status === 'open').length
  const noteOpenCount = allNotes.filter((n) => n.status === 'open').length

  const selectedComments =
    scope === 'notes'
      ? []
      : allComments
          .filter((c) => (includeResolved || c.status === 'open') && (!slideFilter || c.slide === slideFilter))
          .sort((a, b) => a.slide - b.slide || a.id.localeCompare(b.id))

  const selectedNotes =
    scope === 'comments'
      ? []
      : allNotes
          .filter((n) => (includeResolved || n.status === 'open') && (!slideFilter || n.slide === slideFilter))
          .sort((a, b) => a.slide - b.slide || a.id.localeCompare(b.id))

  const selectedCount = selectedComments.length + selectedNotes.length
  const openCount =
    scope === 'notes'
      ? noteOpenCount
      : scope === 'all'
        ? commentOpenCount + noteOpenCount
        : commentOpenCount

  const scopeLabel =
    scope === 'notes'
      ? '演讲者备注'
      : scope === 'all'
        ? '审阅批注与演讲者备注'
        : '审阅批注（仅改批注，保留各页演讲者备注不动）'
  const slideHint = slideFilter ? `（仅限第 ${slideFilter} 页）` : ''

  const lines: string[] = [
    `请根据以下 PPT ${scopeLabel}${slideHint}修改幻灯片：`,
    `- PPT 文件：${doc.deckPath}`,
    `- 批注 JSON：${doc.commentsPath}`,
    `- 范围：${scopeLabel} · 共 ${selectedCount} 条${includeResolved ? '' : '待处理'}`,
    ''
  ]

  if (selectedCount === 0) {
    lines.push('（当前筛选范围内没有待处理条目）')
  } else {
    if (selectedComments.length > 0) {
      if (scope === 'all') lines.push(`### 审阅批注（${selectedComments.length} 条）`)
      for (const c of selectedComments) {
        const loc =
          c.kind === 'slide'
            ? '整页'
            : c.kind === 'box'
              ? `区域 (${c.x}%, ${c.y}%, 宽 ${c.w}%, 高 ${c.h}%)`
              : `坐标 (${c.x}%, ${c.y}%)`
        const targetInfo = c.target
          ? ` | 命中元素: ${c.target.shapeName}${c.target.textSnippet ? `「${c.target.textSnippet}」` : ''}`
          : ''
        const restoreInfo = c.restoreFrom
          ? ` | 恢复自旧版「${c.restoreFrom.snapshotLabel}」第 ${c.restoreFrom.sourceSlide} 页（备份 PPT: ${c.restoreFrom.snapshotPptxPath}${c.restoreFrom.shapeName ? ` · 原元素: ${c.restoreFrom.shapeName}${c.restoreFrom.textSnippet ? `「${c.restoreFrom.textSnippet}」` : ''}` : ''}）`
          : ''
        const sourceTag =
          c.source === 'powerpoint-comment'
            ? ' [PPT批注]'
            : c.source === 'restore-from-history'
              ? ' [恢复旧版模块]'
              : ''
        const statusTag = c.status === 'resolved' ? ' [已解决]' : ''
        lines.push(`- [${c.id}] 第 ${c.slide} 页 [${c.category}]${sourceTag} ${loc}${targetInfo}${restoreInfo}${statusTag}：${c.text}`)
      }
    }

    if (selectedNotes.length > 0) {
      if (selectedComments.length > 0) lines.push('')
      if (scope === 'all') lines.push(`### 演讲者备注（${selectedNotes.length} 条）`)
      for (const n of selectedNotes) {
        const statusTag = n.status === 'resolved' ? ' [已解决]' : ''
        lines.push(`- [${n.id}] 第 ${n.slide} 页 [演讲者备注]${statusTag}：${n.text}`)
      }
    }
  }

  lines.push('')
  if (scope === 'comments') {
    lines.push('注意：本次仅处理以上「审阅批注」，请勿改动各页原有的演讲者备注（Notes）。')
  }
  lines.push('修改完成后，请保存 PPT，并将对应条目在 JSON 中标记为 `"status": "resolved"`（或调用 MCP 工具 `ppt_review_resolve`）。')

  return { prompt: lines.join('\n'), openCount, commentOpenCount, noteOpenCount, selectedCount }
}
