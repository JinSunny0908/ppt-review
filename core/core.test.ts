import assert from 'node:assert/strict'
import fs from 'node:fs'
import os from 'node:os'
import path from 'node:path'
import test from 'node:test'
import { resolveOfficeCliInfo } from './renderer.ts'
import { PptReviewService, createFileStorageAdapter } from './service.ts'
import { hitTestShape } from './store.ts'

const TINY_PNG = Buffer.from(
  'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNk+A8AAQUBAScY42YAAAAASUVORK5CYII=',
  'base64'
)

test('resolveOfficeCliInfo returns a valid resolution object', () => {
  const oc = resolveOfficeCliInfo()
  assert.ok(['env', 'embedded', 'system', 'none'].includes(oc.source))
  if (oc.binary) {
    assert.ok(fs.existsSync(oc.binary))
  }
})

test('PptReviewService shared core handles deck open, comments CRUD, and AI prompt', async () => {
  const tmpDir = fs.mkdtempSync(path.join(os.tmpdir(), 'ppt-review-core-'))
  try {
    fs.writeFileSync(path.join(tmpDir, 'slide-01.png'), TINY_PNG)
    fs.writeFileSync(path.join(tmpDir, 'slide-02.png'), TINY_PNG)

    const emitted: Array<{ event: string; payload: unknown }> = []
    const service = new PptReviewService({
      storage: createFileStorageAdapter(path.join(tmpDir, 'state.json')),
      async getWorkspaceRoots() {
        return { focusedPath: tmpDir, focusedName: 'tmp', roots: [{ path: tmpDir, name: 'tmp' }] }
      },
      emit(event, payload) {
        emitted.push({ event, payload })
      }
    })

    const opened = await service.openDeck({ deckPath: tmpDir, watch: false })
    assert.equal(opened.slideCount, 2)
    assert.equal(opened.renderer, 'image-folder')

    const wsInfo = await service.listWorkspaceDecks()
    assert.equal(wsInfo.initialDeckPath, null)
    assert.equal(wsInfo.lastDeckPath, path.resolve(tmpDir))

    const added = service.addComment({
      deckPath: tmpDir,
      slide: 1,
      kind: 'pin',
      x: 50,
      y: 25,
      category: '排版',
      text: '字号放大'
    })
    assert.equal(added.addedId, 'c-001')

    const resolved = service.setCommentsStatus({ deckPath: tmpDir, ids: ['c-001'], status: 'resolved' })
    assert.deepEqual(resolved.updatedIds, ['c-001'])
    assert.equal(resolved.commentsDoc.summary.resolved, 1)

    const hit = hitTestShape(
      [{ name: '/slide[1]/shape[@id=16]', x: 5, y: 5, w: 90, h: 12, text: '标题' }],
      20,
      10
    )
    assert.equal(hit?.shapeName, '/slide[1]/shape[@id=16]')
    assert.ok(emitted.some((e) => e.event === 'comments.updated'))

    service.dispose()
  } finally {
    fs.rmSync(tmpDir, { recursive: true, force: true })
  }
})

test('PowerPoint COM renderer script preserves \\s+ regex escaping (no letter S stripping bug)', () => {
  const rendererSrc = fs.readFileSync(path.resolve(import.meta.dirname, 'renderer.ts'), 'utf8')
  assert.ok(
    rendererSrc.includes("-replace '\\\\s+', ' '"),
    'Expected double-escaped \\\\s+ inside TS template literal so PowerShell receives \\s+'
  )
  assert.ok(
    !rendererSrc.includes("-replace '\\s+', ' '"),
    'Single-escaped \\s+ in TS template literal turns into s+ and strips letters S/s!'
  )
})

test('store separates comments from speaker notes, migrates legacy notes, and defaults AI prompt to comments only', () => {
  const tmpDir = fs.mkdtempSync(path.join(os.tmpdir(), 'ppt-review-meta-'))
  try {
    const deckPath = path.join(tmpDir, 'demo.pptx')
    const jsonPath = path.join(tmpDir, 'demo.ppt-comments.json')
    fs.writeFileSync(
      jsonPath,
      JSON.stringify(
        {
          schemaVersion: 1,
          deckPath,
          deckName: 'demo.pptx',
          commentsPath: jsonPath,
          slideCount: 3,
          slideSize: { width: 1280, height: 720, aspectRatio: '16:9' },
          updatedAt: new Date().toISOString(),
          summary: { total: 2, open: 2, resolved: 0 },
          comments: [
            {
              id: 'c-001',
              slide: 1,
              kind: 'pin',
              x: 42.5,
              y: 18.2,
              category: '文案',
              text: '修改标题中的 USB 和 Poseidon',
              source: 'powerpoint-comment',
              author: 'Sunny',
              externalId: 'ppt-mc-1',
              status: 'open',
              createdAt: '2026-12-17T00:00:00.000Z',
              updatedAt: '2026-12-17T00:00:00.000Z'
            },
            {
              id: 'c-002',
              slide: 2,
              kind: 'slide',
              category: '其他',
              text: '数据来源：Nilson Report 第 1296 期（仅演讲参考）',
              source: 'powerpoint-note',
              externalId: 'ppt-note-2',
              status: 'open',
              createdAt: '2026-12-17T00:00:00.000Z',
              updatedAt: '2026-12-17T00:00:00.000Z'
            }
          ]
        },
        null,
        2
      ),
      'utf8'
    )

    const svc = new PptReviewService({
      storage: createFileStorageAdapter(path.join(tmpDir, 'state.json')),
      async getWorkspaceRoots() {
        return { focusedPath: tmpDir, focusedName: 'tmp', roots: [] }
      },
      emit() {}
    })

    // Default scope='comments': ONLY sends comments, excludes speaker notes!
    const commentsOnly = svc.getAiPrompt({ deckPath })
    assert.equal(commentsOnly.commentOpenCount, 1)
    assert.equal(commentsOnly.noteOpenCount, 1)
    assert.equal(commentsOnly.selectedCount, 1)
    assert.ok(commentsOnly.prompt.includes('[PPT批注]'))
    assert.ok(commentsOnly.prompt.includes('USB 和 Poseidon'))
    assert.ok(!commentsOnly.prompt.includes('Nilson Report'))
    assert.ok(commentsOnly.prompt.includes('请勿改动各页原有的演讲者备注'))

    // Explicit scope='notes': ONLY sends speaker notes!
    const notesOnly = svc.getAiPrompt({ deckPath, scope: 'notes' })
    assert.equal(notesOnly.selectedCount, 1)
    assert.ok(notesOnly.prompt.includes('Nilson Report'))
    assert.ok(!notesOnly.prompt.includes('USB 和 Poseidon'))

    // Explicit scope='all': includes BOTH separated cleanly!
    const both = svc.getAiPrompt({ deckPath, scope: 'all' })
    assert.equal(both.selectedCount, 2)
    assert.ok(both.prompt.includes('### 审阅批注'))
    assert.ok(both.prompt.includes('### 演讲者备注'))

    // Resolving migrated note n-001 works via setCommentsStatus!
    const res = svc.setCommentsStatus({ deckPath, ids: ['n-001'], status: 'resolved' })
    assert.deepEqual(res.updatedIds, ['n-001'])
    assert.equal(res.commentsDoc.notesSummary.resolved, 1)
    assert.equal(res.commentsDoc.summary.open, 1)

    svc.dispose()
  } finally {
    fs.rmSync(tmpDir, { recursive: true, force: true })
  }
})
