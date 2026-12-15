import fs from 'node:fs'
import os from 'node:os'
import path from 'node:path'
import { assert, mockHost, mountWorker, test } from 'orca/testing'
import { buildAiPrompt, getCommentsPath, hitTestShape } from './store'
import * as main from './worker'

const TINY_PNG = Buffer.from(
  'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNk+A8AAQUBAScY42YAAAAASUVORK5CYII=',
  'base64'
)

test('hitTestShape prefers smaller text-bearing shape under cursor', () => {
  const shapes = [
    { name: 'Background', x: 0, y: 0, w: 100, h: 100, text: '' },
    { name: '/slide[1]/shape[@id=16]', x: 10, y: 8, w: 80, h: 15, text: 'Q4 Product Roadmap' },
    { name: '/slide[1]/shape[@id=17]', x: 10, y: 26, w: 60, h: 12, text: 'Zero-port review' }
  ]
  const hit = hitTestShape(shapes, 25, 14)
  assert.ok(hit)
  assert.equal(hit.shapeName, '/slide[1]/shape[@id=16]')
  assert.equal(hit.textSnippet, 'Q4 Product Roadmap')
})

test('worker opens an image folder deck, writes comments to local JSON, and builds AI prompt', async () => {
  const tmpDir = fs.mkdtempSync(path.join(os.tmpdir(), 'orca-ppt-review-test-'))
  try {
    fs.writeFileSync(path.join(tmpDir, 'slide-01.png'), TINY_PNG)
    fs.writeFileSync(path.join(tmpDir, 'slide-02.png'), TINY_PNG)

    const host = mockHost()
    const worker = await mountWorker(main, { host })

    const opened = await worker.request('deck.open', { deckPath: tmpDir })
    assert.equal(opened.slideCount, 2)
    assert.equal(opened.renderer, 'image-folder')

    const img = await worker.request('slide.image', {
      deckPath: tmpDir,
      slideIndex: 1,
      kind: 'full'
    })
    assert.ok(img.dataUrl?.startsWith('data:image/png;base64,'))

    const added = await worker.request('comments.add', {
      deckPath: tmpDir,
      slide: 1,
      kind: 'pin',
      x: 42.34,
      y: 18.76,
      category: '排版',
      text: '标题放大到 28pt'
    })
    assert.equal(added.addedId, 'c-001')
    assert.equal(added.commentsDoc.summary.open, 1)

    const jsonPath = getCommentsPath(tmpDir)
    assert.ok(fs.existsSync(jsonPath))
    const saved = JSON.parse(fs.readFileSync(jsonPath, 'utf8'))
    assert.equal(saved.comments.length, 1)
    assert.equal(saved.comments[0].x, 42.3)
    assert.equal(saved.comments[0].y, 18.8)

    const promptRes = await worker.request('comments.aiPrompt', { deckPath: tmpDir })
    assert.equal(promptRes.openCount, 1)
    assert.ok(promptRes.prompt.includes('标题放大到 28pt'))

    const resolved = await worker.request('comments.update', {
      deckPath: tmpDir,
      id: 'c-001',
      status: 'resolved'
    })
    assert.equal(resolved.commentsDoc.summary.open, 0)
    assert.equal(resolved.commentsDoc.summary.resolved, 1)

    const cleared = await worker.request('comments.clearResolved', { deckPath: tmpDir })
    assert.equal(cleared.removed, 1)
    assert.equal(cleared.commentsDoc.summary.total, 0)

    const fallbackPrompt = buildAiPrompt(cleared.commentsDoc)
    assert.equal(fallbackPrompt.openCount, 0)
    assert.deepEqual(worker.refusals, [])

    await worker.deactivate()
  } finally {
    fs.rmSync(tmpDir, { recursive: true, force: true })
  }
})
