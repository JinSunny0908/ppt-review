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

test('store preserves PowerPoint companion metadata (source, author, externalId) and prompt tags', () => {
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
              text: '这页精简为 3 条要点',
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
    const { prompt, openCount } = svc.getAiPrompt({ deckPath })
    assert.equal(openCount, 2)
    assert.ok(prompt.includes('[PPT批注]'))
    assert.ok(prompt.includes('[PPT备注]'))
    assert.ok(prompt.includes('USB 和 Poseidon'))
    svc.dispose()
  } finally {
    fs.rmSync(tmpDir, { recursive: true, force: true })
  }
})
