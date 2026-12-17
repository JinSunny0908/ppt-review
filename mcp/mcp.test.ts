import assert from 'node:assert/strict'
import { spawn } from 'node:child_process'
import fs from 'node:fs'
import os from 'node:os'
import path from 'node:path'
import readline from 'node:readline'
import test from 'node:test'
import { fileURLToPath } from 'node:url'

const TEST_DIR = path.dirname(fileURLToPath(import.meta.url))
const SERVER_PATH = path.join(TEST_DIR, 'server.ts')

const TINY_PNG = Buffer.from(
  'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNk+A8AAQUBAScY42YAAAAASUVORK5CYII=',
  'base64'
)

test('stdio MCP server handles initialize, tools/list, officecli info, and comment lifecycle with 0 ports', async () => {
  const tmpDir = fs.mkdtempSync(path.join(os.tmpdir(), 'ppt-review-mcp-'))
  fs.writeFileSync(path.join(tmpDir, 'slide-01.png'), TINY_PNG)

  const child = spawn(process.execPath, [SERVER_PATH], {
    stdio: ['pipe', 'pipe', 'pipe']
  })

  const rl = readline.createInterface({ input: child.stdout, crlfDelay: Infinity })
  const pending = new Map<number, (msg: any) => void>()
  rl.on('line', (line) => {
    const trimmed = line.trim()
    if (!trimmed) return
    const parsed = JSON.parse(trimmed)
    const cb = pending.get(parsed.id)
    if (cb) {
      pending.delete(parsed.id)
      cb(parsed)
    }
  })

  let nextId = 1
  function rpc(method: string, params: Record<string, unknown> = {}): Promise<any> {
    const id = nextId++
    return new Promise((resolve, reject) => {
      const timer = setTimeout(() => reject(new Error(`Timeout on ${method}`)), 15_000)
      pending.set(id, (msg) => {
        clearTimeout(timer)
        resolve(msg)
      })
      child.stdin.write(JSON.stringify({ jsonrpc: '2.0', id, method, params }) + '\n', 'utf8')
    })
  }

  try {
    const init = await rpc('initialize', { protocolVersion: '2024-11-05', capabilities: {}, clientInfo: { name: 'test', version: '1.0' } })
    assert.equal(init.result.serverInfo.name, 'ppt-review-mcp')

    const toolsRes = await rpc('tools/list')
    const names = toolsRes.result.tools.map((t: any) => t.name)
    assert.ok(names.includes('ppt_review_open'))
    assert.ok(names.includes('ppt_review_list_comments'))
    assert.ok(names.includes('ppt_review_resolve'))
    assert.ok(names.includes('ppt_review_officecli_info'))
    assert.ok(names.includes('ppt_review_list_snapshots'))

    const snapRes = await rpc('tools/call', { name: 'ppt_review_list_snapshots', arguments: { deckPath: tmpDir } })
    const snapData = JSON.parse(snapRes.result.content[0].text)
    assert.equal(snapData.maxOldVersions, 5)
    assert.ok(Array.isArray(snapData.snapshots))

    const ocRes = await rpc('tools/call', { name: 'ppt_review_officecli_info', arguments: {} })
    const ocData = JSON.parse(ocRes.result.content[0].text)
    assert.equal(typeof ocData.available, 'boolean')
    assert.ok(['env', 'embedded', 'system', 'none'].includes(ocData.source))
    assert.equal(ocData.zeroPort, true)

    const addRes = await rpc('tools/call', {
      name: 'ppt_review_add_comment',
      arguments: { deckPath: tmpDir, slide: 1, kind: 'pin', x: 30, y: 40, category: '视觉', text: '配色改浅灰' }
    })
    const addData = JSON.parse(addRes.result.content[0].text)
    assert.equal(addData.ok, true)
    assert.equal(addData.added.id, 'c-001')

    const listRes = await rpc('tools/call', {
      name: 'ppt_review_list_comments',
      arguments: { deckPath: tmpDir, status: 'open' }
    })
    const listData = JSON.parse(listRes.result.content[0].text)
    assert.equal(listData.filteredCount, 1)
    assert.equal(listData.comments[0].text, '配色改浅灰')

    const resolveRes = await rpc('tools/call', {
      name: 'ppt_review_resolve',
      arguments: { deckPath: tmpDir, ids: ['c-001'] }
    })
    const resolveData = JSON.parse(resolveRes.result.content[0].text)
    assert.deepEqual(resolveData.updatedIds, ['c-001'])
    assert.equal(resolveData.summary.open, 0)
    assert.equal(resolveData.summary.resolved, 1)
  } finally {
    rl.close()
    child.stdin.end()
    child.kill()
    fs.rmSync(tmpDir, { recursive: true, force: true })
  }
})
