#!/usr/bin/env node
import { spawn } from 'node:child_process'
import fs from 'node:fs'
import path from 'node:path'
import { fileURLToPath } from 'node:url'
import { listDeckSnapshots } from '../core/history.ts'
import { ensureDeckRendered, resolveOfficeCliInfo } from '../core/renderer.ts'
import {
  addCommentToDoc,
  buildAiPrompt,
  getCommentsPath,
  hitTestShape,
  readCommentsDoc,
  setCommentsStatusInDoc
} from '../core/store.ts'
import type { CommentCategory, CommentKind, CommentStatus, PromptScope, RenderEnginePreference } from '../core/types.ts'

const MCP_DIR = path.dirname(fileURLToPath(import.meta.url))
const ROOT_DIR = path.resolve(MCP_DIR, '..')
const CLI_ENTRY = path.join(ROOT_DIR, 'cli', 'index.ts')

const SERVER_INFO = {
  name: 'ppt-review-mcp',
  version: '0.4.0'
}

const PROTOCOL_VERSION = '2024-11-05'

const TOOLS = [
  {
    name: 'ppt_review_open',
    description:
      'Render a local .pptx (using embedded officecli) and open it in the zero-port standalone desktop review window so the user can visually click/box-select and write review comments into <deck>.ppt-comments.json.',
    inputSchema: {
      type: 'object',
      properties: {
        deckPath: { type: 'string', description: 'Absolute or relative path to the .pptx / .ppt file or slide image folder.' },
        engine: {
          type: 'string',
          enum: ['officecli', 'powerpoint-com', 'auto'],
          description: 'Render engine (default: officecli).'
        },
        launchWindow: {
          type: 'boolean',
          description: 'Whether to open the zero-port desktop review window (default: true).'
        }
      },
      required: ['deckPath']
    }
  },
  {
    name: 'ppt_review_list_comments',
    description:
      'Read review comments and/or speaker notes saved for a PPTX from its sibling .ppt-comments.json file. By default returns only review comments (scope="comments") so speaker notes are kept cleanly separated unless explicitly requested.',
    inputSchema: {
      type: 'object',
      properties: {
        deckPath: { type: 'string', description: 'Path to the .pptx file (or its .ppt-comments.json).' },
        scope: {
          type: 'string',
          enum: ['comments', 'notes', 'all'],
          description: 'Item kind to list: comments (default, review comments only), notes (speaker notes only), or all.'
        },
        status: {
          type: 'string',
          enum: ['open', 'resolved', 'all'],
          description: 'Filter by status (default: open).'
        },
        slide: {
          type: 'integer',
          minimum: 1,
          description: 'Optional 1-based slide number filter.'
        }
      },
      required: ['deckPath']
    }
  },
  {
    name: 'ppt_review_resolve',
    description:
      'Mark one or more review comments as resolved (or reopen them) in <deck>.ppt-comments.json after applying edits to the PPTX. Any open review window syncs automatically.',
    inputSchema: {
      type: 'object',
      properties: {
        deckPath: { type: 'string', description: 'Path to the .pptx file.' },
        ids: {
          type: 'array',
          items: { type: 'string' },
          description: 'Comment IDs to update, e.g. ["c-001", "c-002"].'
        },
        status: {
          type: 'string',
          enum: ['resolved', 'open'],
          description: 'Target status (default: resolved).'
        }
      },
      required: ['deckPath', 'ids']
    }
  },
  {
    name: 'ppt_review_add_comment',
    description:
      'Add a review comment (pin, box, or slide-level) to <deck>.ppt-comments.json. If x/y coordinates are given and the deck is cached, automatically detects the hit PPT shape/data-path.',
    inputSchema: {
      type: 'object',
      properties: {
        deckPath: { type: 'string', description: 'Path to the .pptx file.' },
        slide: { type: 'integer', minimum: 1, description: '1-based slide index.' },
        text: { type: 'string', description: 'Comment text / revision instruction.' },
        kind: { type: 'string', enum: ['pin', 'box', 'slide'], description: 'Annotation kind (default: slide).' },
        x: { type: 'number', description: 'X coordinate percentage (0-100) for pin/box.' },
        y: { type: 'number', description: 'Y coordinate percentage (0-100) for pin/box.' },
        w: { type: 'number', description: 'Width percentage (0-100) for box.' },
        h: { type: 'number', description: 'Height percentage (0-100) for box.' },
        category: {
          type: 'string',
          enum: ['文案', '排版', '视觉', '数据', '删减', '恢复', '其他'],
          description: 'Category label (default: 其他).'
        }
      },
      required: ['deckPath', 'slide', 'text']
    }
  },
  {
    name: 'ppt_review_render',
    description:
      'Render or re-render a .pptx deck via embedded officecli (or PowerPoint COM) and return slide titles, counts, and detected shape data-paths.',
    inputSchema: {
      type: 'object',
      properties: {
        deckPath: { type: 'string', description: 'Path to the .pptx file.' },
        engine: { type: 'string', enum: ['officecli', 'powerpoint-com', 'auto'] },
        force: { type: 'boolean', description: 'Bypass cache and force fresh render (default: false).' },
        includeShapes: { type: 'boolean', description: 'Include per-slide shape boxes and data-paths (default: false).' }
      },
      required: ['deckPath']
    }
  },
  {
    name: 'ppt_review_prompt',
    description:
      'Generate a concise, structured Chinese revision prompt for a PPTX deck. Defaults to scope="comments" (review comments only, leaving speaker notes untouched) unless scope="notes" or scope="all" is specified.',
    inputSchema: {
      type: 'object',
      properties: {
        deckPath: { type: 'string', description: 'Path to the .pptx file.' },
        scope: {
          type: 'string',
          enum: ['comments', 'notes', 'all'],
          description: 'What to include: comments (default), notes (speaker notes only), or all.'
        },
        slide: {
          type: 'integer',
          minimum: 1,
          description: 'Optional 1-based slide number filter.'
        },
        includeResolved: { type: 'boolean', description: 'Include resolved items too (default: false).' }
      },
      required: ['deckPath']
    }
  },
  {
    name: 'ppt_review_officecli_info',
    description:
      'Return the path and source of the embedded officecli binary bundled with ppt-review, so agents can invoke it directly to edit .pptx slides.',
    inputSchema: {
      type: 'object',
      properties: {}
    }
  },
  {
    name: 'ppt_review_list_snapshots',
    description:
      'List up to 5 saved historical .pptx version snapshots for a deck (with backup .pptx paths and slide counts) so AI can recover deleted modules/slides back into the current deck.',
    inputSchema: {
      type: 'object',
      properties: {
        deckPath: { type: 'string', description: 'Path to the current .pptx file.' }
      },
      required: ['deckPath']
    }
  }
]

function normalizeDeckArg(rawPath: string): string {
  const resolved = path.resolve(rawPath.trim().replace(/^["']|["']$/g, ''))
  if (resolved.toLowerCase().endsWith('.ppt-comments.json')) {
    const candidate = resolved.slice(0, -'.ppt-comments.json'.length) + '.pptx'
    if (fs.existsSync(candidate)) return candidate
  }
  return resolved
}

async function handleToolCall(name: string, args: Record<string, any> = {}): Promise<{ content: Array<{ type: 'text'; text: string }>; isError?: boolean }> {
  try {
    switch (name) {
      case 'ppt_review_open': {
        const deckPath = normalizeDeckArg(String(args.deckPath || ''))
        const engine = (args.engine as RenderEnginePreference) || 'officecli'
        const launchWindow = args.launchWindow !== false

        const { cache, fromCache } = await ensureDeckRendered(deckPath, false, engine)
        const doc = readCommentsDoc(deckPath, cache.slides.length, cache.slideSize)

        let windowLaunched = false
        if (launchWindow) {
          const child = spawn(process.execPath, [CLI_ENTRY, 'open', deckPath, '--engine', engine], {
            detached: true,
            stdio: 'ignore',
            windowsHide: false
          })
          child.unref()
          windowLaunched = true
        }

        const oc = resolveOfficeCliInfo()
        return {
          content: [
            {
              type: 'text',
              text: JSON.stringify(
                {
                  ok: true,
                  deckPath,
                  commentsPath: doc.commentsPath,
                  slideCount: cache.slides.length,
                  renderer: cache.renderer,
                  fromCache,
                  officeCliSource: oc.source,
                  windowLaunched,
                  zeroPort: true,
                  summary: doc.summary
                },
                null,
                2
              )
            }
          ]
        }
      }

      case 'ppt_review_list_comments': {
        const deckPath = normalizeDeckArg(String(args.deckPath || ''))
        const status = typeof args.status === 'string' ? args.status : 'open'
        const scope: PromptScope = args.scope === 'notes' || args.scope === 'all' ? args.scope : 'comments'
        const slideFilter = typeof args.slide === 'number' ? Math.floor(args.slide) : null
        const doc = readCommentsDoc(deckPath)
        const comments =
          scope === 'notes'
            ? []
            : doc.comments.filter((c) => {
                if (status !== 'all' && c.status !== status) return false
                if (slideFilter && c.slide !== slideFilter) return false
                return true
              })
        const notes =
          scope === 'comments'
            ? []
            : (doc.notes || []).filter((n) => {
                if (status !== 'all' && n.status !== status) return false
                if (slideFilter && n.slide !== slideFilter) return false
                return true
              })
        return {
          content: [
            {
              type: 'text',
              text: JSON.stringify(
                {
                  deckPath: doc.deckPath,
                  commentsPath: doc.commentsPath,
                  slideCount: doc.slideCount,
                  scope,
                  summary: doc.summary,
                  notesSummary: doc.notesSummary,
                  filteredCount: comments.length + notes.length,
                  comments,
                  ...(scope !== 'comments' ? { notes } : {})
                },
                null,
                2
              )
            }
          ]
        }
      }

      case 'ppt_review_resolve': {
        const deckPath = normalizeDeckArg(String(args.deckPath || ''))
        const ids = Array.isArray(args.ids) ? args.ids.map(String) : []
        const status: CommentStatus = args.status === 'open' ? 'open' : 'resolved'
        const doc = readCommentsDoc(deckPath)
        const res = setCommentsStatusInDoc(doc, ids, status)
        return {
          content: [
            {
              type: 'text',
              text: JSON.stringify(
                {
                  ok: true,
                  deckPath: res.doc.deckPath,
                  commentsPath: res.doc.commentsPath,
                  status,
                  updatedIds: res.updatedIds,
                  summary: res.doc.summary
                },
                null,
                2
              )
            }
          ]
        }
      }

      case 'ppt_review_add_comment': {
        const deckPath = normalizeDeckArg(String(args.deckPath || ''))
        const slide = Math.max(1, Math.floor(Number(args.slide || 1)))
        const kind: CommentKind = args.kind === 'pin' || args.kind === 'box' ? args.kind : 'slide'
        const text = String(args.text || '')
        const category = args.category as CommentCategory | undefined

        let slideCount = 0
        let slideSize = { width: 1280, height: 720, aspectRatio: '16:9' }
        let target = undefined
        if (fs.existsSync(deckPath)) {
          try {
            const rendered = await ensureDeckRendered(deckPath, false, 'officecli')
            slideCount = rendered.cache.slides.length
            slideSize = rendered.cache.slideSize
            if (kind !== 'slide' && typeof args.x === 'number' && typeof args.y === 'number') {
              const sMeta = rendered.cache.slides.find((s) => s.index === slide)
              if (sMeta) {
                target = hitTestShape(sMeta.shapes, args.x, args.y, args.w, args.h)
              }
            }
          } catch {}
        }

        const current = readCommentsDoc(deckPath, slideCount, slideSize)
        const { doc, added } = addCommentToDoc(current, {
          slide,
          kind,
          x: typeof args.x === 'number' ? args.x : undefined,
          y: typeof args.y === 'number' ? args.y : undefined,
          w: typeof args.w === 'number' ? args.w : undefined,
          h: typeof args.h === 'number' ? args.h : undefined,
          category,
          text,
          target
        })

        return {
          content: [
            {
              type: 'text',
              text: JSON.stringify(
                {
                  ok: true,
                  added,
                  commentsPath: doc.commentsPath,
                  summary: doc.summary
                },
                null,
                2
              )
            }
          ]
        }
      }

      case 'ppt_review_render': {
        const deckPath = normalizeDeckArg(String(args.deckPath || ''))
        const engine = (args.engine as RenderEnginePreference) || 'officecli'
        const force = Boolean(args.force)
        const includeShapes = Boolean(args.includeShapes)

        const { cacheDir, cache, fromCache } = await ensureDeckRendered(deckPath, force, engine)
        return {
          content: [
            {
              type: 'text',
              text: JSON.stringify(
                {
                  ok: true,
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
                    notes: s.notes,
                    shapeCount: s.shapes.length,
                    ...(includeShapes ? { shapes: s.shapes } : {})
                  }))
                },
                null,
                2
              )
            }
          ]
        }
      }

      case 'ppt_review_prompt': {
        const deckPath = normalizeDeckArg(String(args.deckPath || ''))
        const scope: PromptScope = args.scope === 'notes' || args.scope === 'all' ? args.scope : 'comments'
        const slideFilter = typeof args.slide === 'number' ? Math.floor(args.slide) : null
        const doc = readCommentsDoc(deckPath)
        const res = buildAiPrompt(doc, {
          includeResolved: Boolean(args.includeResolved),
          scope,
          slide: slideFilter
        })
        return {
          content: [
            {
              type: 'text',
              text: JSON.stringify(
                {
                  deckPath: doc.deckPath,
                  commentsPath: doc.commentsPath,
                  scope,
                  openCount: res.openCount,
                  commentOpenCount: res.commentOpenCount,
                  noteOpenCount: res.noteOpenCount,
                  selectedCount: res.selectedCount,
                  prompt: res.prompt
                },
                null,
                2
              )
            }
          ]
        }
      }

      case 'ppt_review_officecli_info': {
        const oc = resolveOfficeCliInfo()
        return {
          content: [
            {
              type: 'text',
              text: JSON.stringify(
                {
                  available: Boolean(oc.binary),
                  binary: oc.binary,
                  source: oc.source,
                  zeroPort: true
                },
                null,
                2
              )
            }
          ]
        }
      }

      case 'ppt_review_list_snapshots': {
        const deckPath = normalizeDeckArg(String(args.deckPath || ''))
        const snapshots = listDeckSnapshots(deckPath, false).map((s) => ({
          id: s.id,
          label: s.label,
          savedAt: s.savedAt,
          slideCount: s.slideCount,
          size: s.size,
          pptxPath: s.pptxPath
        }))
        return {
          content: [
            {
              type: 'text',
              text: JSON.stringify(
                {
                  deckPath,
                  count: snapshots.length,
                  maxOldVersions: 5,
                  snapshots
                },
                null,
                2
              )
            }
          ]
        }
      }

      default:
        return {
          isError: true,
          content: [{ type: 'text', text: `Unknown tool: ${name}` }]
        }
    }
  } catch (err) {
    return {
      isError: true,
      content: [{ type: 'text', text: err instanceof Error ? err.message : String(err) }]
    }
  }
}

// Transport framing mode auto-matches the client (NDJSON vs Content-Length)
let responseMode: 'ndjson' | 'content-length' = 'ndjson'

function writeMessage(payload: Record<string, unknown>): void {
  const json = JSON.stringify(payload)
  if (responseMode === 'content-length') {
    const bytes = Buffer.byteLength(json, 'utf8')
    process.stdout.write(`Content-Length: ${bytes}\r\n\r\n${json}`, 'utf8')
  } else {
    process.stdout.write(`${json}\n`, 'utf8')
  }
}

async function handleJsonRpc(msg: any): Promise<void> {
  if (!msg || typeof msg !== 'object') return
  const id = msg.id
  const method = msg.method

  // Notifications have no id
  if (id === undefined || id === null) {
    return
  }

  try {
    if (method === 'initialize') {
      const clientProto = typeof msg.params?.protocolVersion === 'string' ? msg.params.protocolVersion : PROTOCOL_VERSION
      writeMessage({
        jsonrpc: '2.0',
        id,
        result: {
          protocolVersion: clientProto,
          capabilities: {
            tools: {}
          },
          serverInfo: SERVER_INFO
        }
      })
      return
    }

    if (method === 'ping') {
      writeMessage({ jsonrpc: '2.0', id, result: {} })
      return
    }

    if (method === 'tools/list') {
      writeMessage({ jsonrpc: '2.0', id, result: { tools: TOOLS } })
      return
    }

    if (method === 'tools/call') {
      const toolName = String(msg.params?.name || '')
      const toolArgs = (msg.params?.arguments && typeof msg.params.arguments === 'object') ? msg.params.arguments : {}
      const result = await handleToolCall(toolName, toolArgs)
      writeMessage({ jsonrpc: '2.0', id, result })
      return
    }

    writeMessage({
      jsonrpc: '2.0',
      id,
      error: { code: -32601, message: `Method not found: ${String(method)}` }
    })
  } catch (err) {
    writeMessage({
      jsonrpc: '2.0',
      id,
      error: { code: -32603, message: err instanceof Error ? err.message : String(err) }
    })
  }
}

let buffer = Buffer.alloc(0)

function drainBuffer(): void {
  while (buffer.length > 0) {
    // Skip leading whitespace / newlines
    let start = 0
    while (start < buffer.length && (buffer[start] === 0x20 || buffer[start] === 0x09 || buffer[start] === 0x0d || buffer[start] === 0x0a)) {
      start += 1
    }
    if (start > 0) {
      buffer = buffer.subarray(start)
    }
    if (buffer.length === 0) return

    // Check if Content-Length framed
    const headPreview = buffer.subarray(0, Math.min(32, buffer.length)).toString('ascii')
    if (/^Content-Length:/i.test(headPreview)) {
      responseMode = 'content-length'
      const sepIdx = buffer.indexOf('\r\n\r\n')
      const altSepIdx = sepIdx >= 0 ? sepIdx : buffer.indexOf('\n\n')
      const sepLen = sepIdx >= 0 ? 4 : 2
      if (altSepIdx < 0) return
      const headers = buffer.subarray(0, altSepIdx).toString('ascii')
      const lenM = /Content-Length:\s*(\d+)/i.exec(headers)
      if (!lenM) {
        buffer = buffer.subarray(altSepIdx + sepLen)
        continue
      }
      const contentLen = Number(lenM[1])
      const bodyStart = altSepIdx + sepLen
      if (buffer.length < bodyStart + contentLen) return
      const bodyStr = buffer.subarray(bodyStart, bodyStart + contentLen).toString('utf8')
      buffer = buffer.subarray(bodyStart + contentLen)
      try {
        void handleJsonRpc(JSON.parse(bodyStr))
      } catch {}
      continue
    }

    // Otherwise NDJSON line-delimited
    const nlIdx = buffer.indexOf(0x0a)
    if (nlIdx < 0) return
    const line = buffer.subarray(0, nlIdx).toString('utf8').trim()
    buffer = buffer.subarray(nlIdx + 1)
    if (!line) continue
    try {
      void handleJsonRpc(JSON.parse(line))
    } catch {}
  }
}

process.stdin.on('data', (chunk: Buffer) => {
  buffer = Buffer.concat([buffer, chunk])
  drainBuffer()
})

process.stdin.on('end', () => {
  process.exit(0)
})
