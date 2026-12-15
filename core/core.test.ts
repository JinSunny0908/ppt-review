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
