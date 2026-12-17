import { execFile } from 'node:child_process'
import crypto from 'node:crypto'
import fs from 'node:fs'
import os from 'node:os'
import path from 'node:path'
import { fileURLToPath } from 'node:url'
import { promisify } from 'node:util'
import type {
  DeckDiscoveryItem,
  DeckSize,
  RenderEnginePreference,
  RendererKind,
  SlideImageResult,
  SlideMeta,
  SlideShapeBox
} from './types.ts'

const execFileAsync = promisify(execFile)
const MODULE_DIR = path.dirname(fileURLToPath(import.meta.url))

const PPT_EXTENSIONS = new Set(['.pptx', '.ppt'])
const IMG_EXTENSIONS = new Set(['.png', '.jpg', '.jpeg', '.webp'])
const IGNORED_DIRS = new Set([
  'node_modules',
  '.git',
  '.orca',
  '.next',
  '.nuxt',
  'dist',
  'build',
  'out',
  'target',
  '__pycache__',
  '.venv',
  'venv',
  '$RECYCLE.BIN',
  'System Volume Information'
])

const HTML_CHUNK_CHARS = 150_000

export interface RenderedDeckCache {
  schemaVersion: 3
  deckPath: string
  mtimeMs: number
  size: number
  renderer: RendererKind
  contentFormat: 'html' | 'image'
  sharedCssFile?: string
  slideSize: DeckSize
  slides: SlideMeta[]
  renderedAt: string
}

export interface OfficeCliResolution {
  binary: string | null
  source: 'env' | 'embedded' | 'system' | 'none'
}

const inFlightRenders = new Map<string, Promise<{ cacheDir: string; cache: RenderedDeckCache; fromCache: boolean }>>()
let cachedOfficeCli: OfficeCliResolution | null = null

function toPsEncodedCommand(script: string): string {
  return Buffer.from(script, 'utf16le').toString('base64')
}

function psSingleQuote(value: string): string {
  return `'${value.replace(/'/g, "''")}'`
}

export function resolveOfficeCliInfo(): OfficeCliResolution {
  if (cachedOfficeCli) return cachedOfficeCli

  const binName = process.platform === 'win32' ? 'officecli.exe' : 'officecli'

  // 1. Explicit env override
  const envBin = process.env.PPT_REVIEW_OFFICECLI?.trim()
  if (envBin && fs.existsSync(envBin)) {
    cachedOfficeCli = { binary: envBin, source: 'env' }
    return cachedOfficeCli
  }

  // 2. Embedded vendor binary relative to shared core OR ~/.ppt-review/vendor/officecli
  const embeddedCandidates = [
    path.resolve(MODULE_DIR, '..', 'vendor', 'officecli', binName),
    path.join(os.homedir(), '.ppt-review', 'vendor', 'officecli', binName)
  ]
  for (const cand of embeddedCandidates) {
    if (fs.existsSync(cand)) {
      cachedOfficeCli = { binary: cand, source: 'embedded' }
      return cachedOfficeCli
    }
  }

  // 3. System default OfficeCLI install locations
  const systemCandidates: string[] = []
  if (process.platform === 'win32') {
    if (process.env.LOCALAPPDATA) {
      systemCandidates.push(path.join(process.env.LOCALAPPDATA, 'OfficeCLI', 'officecli.exe'))
    }
    if (process.env.USERPROFILE) {
      systemCandidates.push(path.join(process.env.USERPROFILE, 'AppData', 'Local', 'OfficeCLI', 'officecli.exe'))
    }
  } else {
    systemCandidates.push('/usr/local/bin/officecli', path.join(os.homedir(), '.local', 'bin', 'officecli'))
  }
  for (const cand of systemCandidates) {
    if (fs.existsSync(cand)) {
      cachedOfficeCli = { binary: cand, source: 'system' }
      return cachedOfficeCli
    }
  }

  // 4. PATH lookup
  const pathDirs = (process.env.PATH || '').split(path.delimiter).filter(Boolean)
  const names = process.platform === 'win32' ? ['officecli.exe', 'officecli.cmd'] : ['officecli']
  for (const dir of pathDirs) {
    for (const name of names) {
      const full = path.join(dir, name)
      if (fs.existsSync(full)) {
        cachedOfficeCli = { binary: full, source: 'system' }
        return cachedOfficeCli
      }
    }
  }

  cachedOfficeCli = { binary: null, source: 'none' }
  return cachedOfficeCli
}

export function resolveOfficeCliBinary(): string | null {
  return resolveOfficeCliInfo().binary
}

export function getCacheRoot(): string {
  const base = process.env.LOCALAPPDATA || os.tmpdir()
  return path.join(base, 'orca-ppt-review', 'cache')
}

export function getDeckCacheDir(deckPath: string, engineTag: string): string {
  const normalized = path.resolve(deckPath).toLowerCase()
  const hash = crypto.createHash('sha1').update(`${normalized}|${engineTag}`).digest('hex').slice(0, 16)
  return path.join(getCacheRoot(), `${hash}-${engineTag}`)
}

export function formatAspectRatio(width: number, height: number): string {
  if (!width || !height) return '16:9'
  const ratio = width / height
  if (Math.abs(ratio - 16 / 9) < 0.04) return '16:9'
  if (Math.abs(ratio - 4 / 3) < 0.04) return '4:3'
  if (Math.abs(ratio - 16 / 10) < 0.04) return '16:10'
  return `${Math.round(ratio * 100) / 100}:1`
}

function statDeckFingerprint(deckPath: string): { isDir: boolean; mtimeMs: number; size: number } {
  const stat = fs.statSync(deckPath)
  if (!stat.isDirectory()) {
    return { isDir: false, mtimeMs: Math.floor(stat.mtimeMs), size: stat.size }
  }
  const entries = fs
    .readdirSync(deckPath)
    .filter((f) => IMG_EXTENSIONS.has(path.extname(f).toLowerCase()))
    .sort()
  let maxMtime = Math.floor(stat.mtimeMs)
  let totalSize = 0
  for (const name of entries) {
    const s = fs.statSync(path.join(deckPath, name))
    if (s.mtimeMs > maxMtime) maxMtime = Math.floor(s.mtimeMs)
    totalSize += s.size
  }
  return { isDir: true, mtimeMs: maxMtime, size: totalSize }
}

function swapStagingDir(stagingDir: string, finalDir: string): void {
  fs.mkdirSync(path.dirname(finalDir), { recursive: true })
  const backupDir = `${finalDir}.old-${process.pid}-${Date.now()}`
  const hadFinal = fs.existsSync(finalDir)
  if (hadFinal) {
    try {
      fs.renameSync(finalDir, backupDir)
    } catch {
      fs.rmSync(finalDir, { recursive: true, force: true })
    }
  }
  try {
    fs.renameSync(stagingDir, finalDir)
  } catch (err) {
    if (hadFinal && fs.existsSync(backupDir) && !fs.existsSync(finalDir)) {
      try {
        fs.renameSync(backupDir, finalDir)
      } catch {}
    }
    throw err
  }
  if (fs.existsSync(backupDir)) {
    fs.rmSync(backupDir, { recursive: true, force: true })
  }
}

export function resolveEffectiveEngine(deckPath: string, pref: RenderEnginePreference = 'auto'): RendererKind {
  const resolved = path.resolve(deckPath)
  if (fs.existsSync(resolved) && fs.statSync(resolved).isDirectory()) {
    return 'image-folder'
  }
  const ext = path.extname(resolved).toLowerCase()
  if (ext === '.ppt') {
    return 'powerpoint-com'
  }
  if (pref === 'powerpoint-com') {
    return 'powerpoint-com'
  }
  if (pref === 'officecli') {
    if (!resolveOfficeCliBinary()) {
      throw new Error('未检测到 officecli 可执行文件，请检查 vendor/officecli 或切换为 PowerPoint 引擎')
    }
    return 'officecli-html'
  }
  return resolveOfficeCliBinary() ? 'officecli-html' : 'powerpoint-com'
}

export function readValidCache(
  deckPath: string,
  pref: RenderEnginePreference = 'auto'
): { cacheDir: string; cache: RenderedDeckCache } | null {
  const resolved = path.resolve(deckPath)
  if (!fs.existsSync(resolved)) return null
  const engine = resolveEffectiveEngine(resolved, pref)
  const fp = statDeckFingerprint(resolved)
  const cacheDir = getDeckCacheDir(resolved, engine)
  const manifestPath = path.join(cacheDir, 'manifest.json')
  if (!fs.existsSync(manifestPath)) return null
  try {
    const raw = fs.readFileSync(manifestPath, 'utf8')
    const parsed = JSON.parse(raw) as RenderedDeckCache
    if (
      parsed.schemaVersion !== 3 ||
      parsed.renderer !== engine ||
      parsed.mtimeMs !== fp.mtimeMs ||
      parsed.size !== fp.size ||
      !Array.isArray(parsed.slides) ||
      parsed.slides.length === 0
    ) {
      return null
    }
    if (parsed.sharedCssFile && !fs.existsSync(path.join(cacheDir, parsed.sharedCssFile))) {
      return null
    }
    for (const s of parsed.slides) {
      const mainFile = path.isAbsolute(s.file) ? s.file : path.join(cacheDir, s.file)
      if (!fs.existsSync(mainFile)) return null
      if (parsed.contentFormat === 'image' && s.thumbFile) {
        const thumbFile = path.isAbsolute(s.thumbFile) ? s.thumbFile : path.join(cacheDir, s.thumbFile)
        if (!fs.existsSync(thumbFile)) return null
      }
    }
    return { cacheDir, cache: parsed }
  } catch {
    return null
  }
}

export function readSharedCss(cacheDir: string, cache: RenderedDeckCache): string | undefined {
  if (!cache.sharedCssFile) return undefined
  const cssPath = path.join(cacheDir, cache.sharedCssFile)
  if (!fs.existsSync(cssPath)) return undefined
  return fs.readFileSync(cssPath, 'utf8')
}

function decodeHtmlEntities(input: string): string {
  return input
    .replace(/&nbsp;/gi, ' ')
    .replace(/&amp;/gi, '&')
    .replace(/&lt;/gi, '<')
    .replace(/&gt;/gi, '>')
    .replace(/&quot;/gi, '"')
    .replace(/&#39;|&apos;/gi, "'")
    .replace(/&#(\d+);/g, (_m, n) => String.fromCodePoint(Number(n)))
    .replace(/&#x([0-9a-f]+);/gi, (_m, h) => String.fromCodePoint(parseInt(h, 16)))
}

function stripTagsToText(html: string): string {
  return decodeHtmlEntities(
    html
      .replace(/<style[\s\S]*?<\/style>/gi, ' ')
      .replace(/<script[\s\S]*?<\/script>/gi, ' ')
      .replace(/<br\s*\/?>/gi, ' ')
      .replace(/<\/(div|p|tr|li)>/gi, ' ')
      .replace(/<[^>]+>/g, '')
  )
    .replace(/\s+/g, ' ')
    .trim()
}

function extractBalancedDiv(html: string, openIdx: number): { endIdx: number; content: string } | null {
  const tagRe = /<\/?div\b[^>]*>/gi
  tagRe.lastIndex = openIdx
  let depth = 0
  let match: RegExpExecArray | null
  while ((match = tagRe.exec(html)) !== null) {
    const token = match[0]
    if (token.startsWith('</')) {
      depth -= 1
      if (depth === 0) {
        return { endIdx: tagRe.lastIndex, content: html.slice(openIdx, tagRe.lastIndex) }
      }
    } else if (!token.endsWith('/>')) {
      depth += 1
    }
  }
  return null
}

function extractShapesFromOfficeCliSlideHtml(
  slideHtml: string,
  designWPt: number,
  designHPt: number
): SlideShapeBox[] {
  const shapes: SlideShapeBox[] = []
  const elRe = /<div\s+([^>]*\bclass="[^"]*\b(?:shape|picture|table-container)\b[^"]*"[^>]*)>/gi
  let match: RegExpExecArray | null
  let idx = 0

  while ((match = elRe.exec(slideHtml)) !== null) {
    idx += 1
    const attrs = match[1]
    const classM = /\bclass="([^"]*)"/i.exec(attrs)
    const styleM = /\bstyle="([^"]*)"/i.exec(attrs)
    if (!classM || !styleM) continue
    const classes = classM[1]
    const style = styleM[1]
    const pathM = /\bdata-path="([^"]*)"/i.exec(attrs)

    const leftM = /left\s*:\s*(-?[\d.]+)pt/i.exec(style)
    const topM = /top\s*:\s*(-?[\d.]+)pt/i.exec(style)
    const widthM = /width\s*:\s*([\d.]+)pt/i.exec(style)
    const heightM = /height\s*:\s*([\d.]+)pt/i.exec(style)
    if (!leftM || !topM || !widthM || !heightM) continue

    const left = parseFloat(leftM[1])
    const top = parseFloat(topM[1])
    const width = parseFloat(widthM[1])
    const height = parseFloat(heightM[1])
    if (width <= 0 || height <= 0) continue

    const x = Math.round(Math.max(0, Math.min(100, (left / designWPt) * 100)) * 10) / 10
    const y = Math.round(Math.max(0, Math.min(100, (top / designHPt) * 100)) * 10) / 10
    const w = Math.round(Math.max(0, Math.min(100, (width / designWPt) * 100)) * 10) / 10
    const h = Math.round(Math.max(0, Math.min(100, (height / designHPt) * 100)) * 10) / 10

    if (w >= 96 && h >= 96 && x <= 2 && y <= 2) continue

    const block = extractBalancedDiv(slideHtml, match.index)
    const text = block ? stripTagsToText(block.content) : ''
    const truncated = text.length > 140 ? `${text.slice(0, 140)}…` : text

    const fallbackName = classes.includes('table-container')
      ? `表格 ${idx}`
      : classes.includes('picture')
        ? `图片 ${idx}`
        : truncated
          ? `文本框 ${idx}`
          : `图形 ${idx}`

    shapes.push({ name: pathM ? pathM[1] : fallbackName, x, y, w, h, text: truncated })
  }

  return shapes
}

function buildShadowSafeOfficeCliCss(fullHtml: string): {
  css: string
  designWPt: number
  designHPt: number
} {
  const styleMatch = /<style>([\s\S]*?)<\/style>/i.exec(fullHtml)
  const rawCss = styleMatch ? styleMatch[1] : ''

  const wMatch = /--slide-design-w\s*:\s*([\d.]+)pt/i.exec(rawCss)
  const hMatch = /--slide-design-h\s*:\s*([\d.]+)pt/i.exec(rawCss)
  const designWPt = wMatch ? parseFloat(wMatch[1]) : 720
  const designHPt = hMatch ? parseFloat(hMatch[1]) : 540
  const aspect = Math.round((designWPt / designHPt) * 10000) / 10000

  const elemIdx = rawCss.indexOf('/* ===== Elements ===== */')
  const elementCss = elemIdx >= 0 ? rawCss.slice(elemIdx) : rawCss

  const css = `
:host {
  --slide-design-w: ${designWPt}pt;
  --slide-design-h: ${designHPt}pt;
  --slide-aspect: ${aspect};
  display: block;
  width: 100%;
  height: 100%;
  overflow: hidden;
  pointer-events: none;
}
* { margin: 0; padding: 0; box-sizing: border-box; }
.oc-scale-root {
  position: relative;
  width: 100%;
  height: 100%;
  overflow: hidden;
  background: #ffffff;
}
.slide {
  width: var(--slide-design-w);
  height: var(--slide-design-h);
  position: absolute;
  top: 0;
  left: 0;
  overflow: hidden;
  background: #ffffff;
  transform-origin: 0 0;
  box-shadow: none;
  border-radius: 0;
}
${elementCss}
`.trim()

  return { css, designWPt, designHPt }
}

async function renderWithOfficeCliHtml(
  deckPath: string,
  finalCacheDir: string,
  fp: { mtimeMs: number; size: number }
): Promise<RenderedDeckCache> {
  const bin = resolveOfficeCliBinary()
  if (!bin) {
    throw new Error('未找到 officecli，请切换为 PowerPoint 引擎或安装 officecli')
  }

  const stagingDir = `${finalCacheDir}.staging-${process.pid}-${Date.now()}`
  fs.mkdirSync(stagingDir, { recursive: true })
  const rawHtmlPath = path.join(stagingDir, 'deck-full.html')

  try {
    await execFileAsync(bin, ['view', deckPath, 'html', '-o', rawHtmlPath], {
      timeout: 90_000,
      windowsHide: true,
      maxBuffer: 8 * 1024 * 1024
    })

    if (!fs.existsSync(rawHtmlPath)) {
      throw new Error('officecli 未生成 HTML 预览文件')
    }

    const fullHtml = fs.readFileSync(rawHtmlPath, 'utf8')
    const { css, designWPt, designHPt } = buildShadowSafeOfficeCliCss(fullHtml)
    fs.writeFileSync(path.join(stagingDir, 'shared.css'), css, 'utf8')

    const containerRe = /<div\s+class="slide-container"\s+data-slide="(\d+)"[^>]*>/gi
    const matches: Array<{ index: number; pos: number }> = []
    let m: RegExpExecArray | null
    while ((m = containerRe.exec(fullHtml)) !== null) {
      matches.push({ index: Number(m[1]), pos: m.index })
    }

    if (matches.length === 0) {
      throw new Error('officecli 输出中未解析到任何幻灯片页面')
    }

    const slides: SlideMeta[] = []
    for (let i = 0; i < matches.length; i++) {
      const start = matches[i].pos
      const end = i + 1 < matches.length ? matches[i + 1].pos : fullHtml.length
      const slice = fullHtml.slice(start, end)
      const slideIdx = matches[i].index

      const slideOpen = slice.search(/<div\s+class="slide"(?=[\s>])/i)
      if (slideOpen < 0) continue
      const balanced = extractBalancedDiv(slice, slideOpen)
      if (!balanced) continue
      const slideHtml = balanced.content

      let notes = ''
      const notesOpen = slice.search(/<div\s+class="slide-notes-body"(?=[\s>])/i)
      if (notesOpen >= 0) {
        const notesBlock = extractBalancedDiv(slice, notesOpen)
        if (notesBlock) notes = stripTagsToText(notesBlock.content)
      }

      const shapes = extractShapesFromOfficeCliSlideHtml(slideHtml, designWPt, designHPt)
      const titleShape =
        shapes.find((sh) => sh.text.trim().length > 0 && sh.y < 38) ||
        shapes.find((sh) => sh.text.trim().length > 0)
      const rawTitle = titleShape ? titleShape.text.trim() : ''
      const title = rawTitle ? (rawTitle.length > 48 ? `${rawTitle.slice(0, 48)}…` : rawTitle) : `第 ${slideIdx} 页`

      const fileName = `slide-${String(slideIdx).padStart(3, '0')}.html`
      fs.writeFileSync(path.join(stagingDir, fileName), slideHtml, 'utf8')

      slides.push({
        index: slideIdx,
        title,
        notes,
        file: fileName,
        thumbFile: fileName,
        shapes
      })
    }

    if (slides.length === 0) {
      throw new Error('无法从 officecli HTML 中提取幻灯片内容')
    }

    fs.rmSync(rawHtmlPath, { force: true })

    const outW = Math.round((designWPt * 4) / 3)
    const outH = Math.round((designHPt * 4) / 3)

    const cache: RenderedDeckCache = {
      schemaVersion: 3,
      deckPath,
      mtimeMs: fp.mtimeMs,
      size: fp.size,
      renderer: 'officecli-html',
      contentFormat: 'html',
      sharedCssFile: 'shared.css',
      slideSize: {
        width: outW,
        height: outH,
        aspectRatio: formatAspectRatio(outW, outH),
        designWidthPt: designWPt,
        designHeightPt: designHPt
      },
      slides,
      renderedAt: new Date().toISOString()
    }

    fs.writeFileSync(path.join(stagingDir, 'manifest.json'), JSON.stringify(cache, null, 2), 'utf8')
    swapStagingDir(stagingDir, finalCacheDir)
    return cache
  } catch (err) {
    fs.rmSync(stagingDir, { recursive: true, force: true })
    throw err
  }
}

async function renderImageFolder(
  folderPath: string,
  finalCacheDir: string,
  fp: { mtimeMs: number; size: number }
): Promise<RenderedDeckCache> {
  const files = fs
    .readdirSync(folderPath)
    .filter((f) => IMG_EXTENSIONS.has(path.extname(f).toLowerCase()))
    .sort((a, b) => a.localeCompare(b, undefined, { numeric: true, sensitivity: 'base' }))

  if (files.length === 0) {
    throw new Error('该文件夹下没有找到 PNG/JPG/WebP 幻灯片图片')
  }

  const stagingDir = `${finalCacheDir}.staging-${process.pid}-${Date.now()}`
  fs.mkdirSync(stagingDir, { recursive: true })
  try {
    const slides: SlideMeta[] = files.map((file, i) => ({
      index: i + 1,
      title: path.basename(file, path.extname(file)),
      notes: '',
      file: path.join(folderPath, file),
      thumbFile: path.join(folderPath, file),
      shapes: []
    }))

    const cache: RenderedDeckCache = {
      schemaVersion: 3,
      deckPath: folderPath,
      mtimeMs: fp.mtimeMs,
      size: fp.size,
      renderer: 'image-folder',
      contentFormat: 'image',
      slideSize: { width: 1280, height: 720, aspectRatio: '16:9' },
      slides,
      renderedAt: new Date().toISOString()
    }
    fs.writeFileSync(path.join(stagingDir, 'manifest.json'), JSON.stringify(cache, null, 2), 'utf8')
    swapStagingDir(stagingDir, finalCacheDir)
    return cache
  } catch (err) {
    fs.rmSync(stagingDir, { recursive: true, force: true })
    throw err
  }
}

async function renderWithPowerPointCom(
  deckPath: string,
  finalCacheDir: string,
  fp: { mtimeMs: number; size: number }
): Promise<RenderedDeckCache> {
  const stagingDir = `${finalCacheDir}.staging-${process.pid}-${Date.now()}`
  fs.mkdirSync(stagingDir, { recursive: true })

  const tempCopy = path.join(stagingDir, `source${path.extname(deckPath) || '.pptx'}`)
  fs.copyFileSync(deckPath, tempCopy)
  const metaOutPath = path.join(stagingDir, 'com-meta.json')

  const psScript = `
$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.Drawing

$deckPath = ${psSingleQuote(tempCopy)}
$outDir = ${psSingleQuote(stagingDir)}
$metaPath = ${psSingleQuote(metaOutPath)}

$jpegCodec = [System.Drawing.Imaging.ImageCodecInfo]::GetImageEncoders() | Where-Object { $_.MimeType -eq 'image/jpeg' } | Select-Object -First 1
$encParamsFull = New-Object System.Drawing.Imaging.EncoderParameters(1)
$encParamsFull.Param[0] = New-Object System.Drawing.Imaging.EncoderParameter([System.Drawing.Imaging.Encoder]::Quality, [long]88)
$encParamsThumb = New-Object System.Drawing.Imaging.EncoderParameters(1)
$encParamsThumb.Param[0] = New-Object System.Drawing.Imaging.EncoderParameter([System.Drawing.Imaging.Encoder]::Quality, [long]78)

function Save-Thumb($srcPath, $thumbPath, $targetW) {
  $img = [System.Drawing.Image]::FromFile($srcPath)
  try {
    $targetH = [Math]::Max(1, [int][Math]::Round($img.Height * ($targetW / [double]$img.Width)))
    $bmp = New-Object System.Drawing.Bitmap($targetW, $targetH)
    try {
      $g = [System.Drawing.Graphics]::FromImage($bmp)
      try {
        $g.InterpolationMode = [System.Drawing.Drawing2D.InterpolationMode]::HighQualityBicubic
        $g.SmoothingMode = [System.Drawing.Drawing2D.SmoothingMode]::HighQuality
        $g.DrawImage($img, 0, 0, $targetW, $targetH)
      } finally { $g.Dispose() }
      $bmp.Save($thumbPath, $jpegCodec, $encParamsThumb)
    } finally { $bmp.Dispose() }
  } finally { $img.Dispose() }
}

function Shrink-IfLarge($pngPath, $jpgPath, $maxBytes) {
  $len = (Get-Item $pngPath).Length
  if ($len -le $maxBytes) {
    return (Split-Path $pngPath -Leaf)
  }
  $img = [System.Drawing.Image]::FromFile($pngPath)
  try {
    $img.Save($jpgPath, $jpegCodec, $encParamsFull)
  } finally {
    $img.Dispose()
  }
  Remove-Item $pngPath -Force -ErrorAction SilentlyContinue
  return (Split-Path $jpgPath -Leaf)
}

$wasRunning = @(Get-Process POWERPNT -ErrorAction SilentlyContinue).Count -gt 0
$ppt = $null
$pres = $null
try {
  $ppt = New-Object -ComObject PowerPoint.Application
  $pres = $ppt.Presentations.Open($deckPath, -1, 0, 0)
  $wPt = [double]$pres.PageSetup.SlideWidth
  $hPt = [double]$pres.PageSetup.SlideHeight
  if ($wPt -le 0) { $wPt = 960.0 }
  if ($hPt -le 0) { $hPt = 540.0 }
  $outW = 1280
  $outH = [Math]::Max(1, [int][Math]::Round($outW * $hPt / $wPt))

  $slides = New-Object System.Collections.ArrayList
  $count = $pres.Slides.Count
  for ($i = 1; $i -le $count; $i++) {
    $slide = $pres.Slides.Item($i)
    $pngName = ('slide-{0:D3}.png' -f $i)
    $jpgName = ('slide-{0:D3}.jpg' -f $i)
    $thumbName = ('thumb-{0:D3}.jpg' -f $i)
    $pngPath = Join-Path $outDir $pngName
    $jpgPath = Join-Path $outDir $jpgName
    $thumbPath = Join-Path $outDir $thumbName

    $slide.Export($pngPath, 'PNG', $outW, $outH)
    Save-Thumb $pngPath $thumbPath 280
    $finalFile = Shrink-IfLarge $pngPath $jpgPath 220000

    $title = ''
    try {
      if ($slide.Shapes.HasTitle -eq -1 -and $slide.Shapes.Title.HasTextFrame -eq -1 -and $slide.Shapes.Title.TextFrame.HasText -eq -1) {
        $title = ($slide.Shapes.Title.TextFrame.TextRange.Text -replace '\\s+', ' ').Trim()
      }
    } catch {}

    $notes = ''
    try {
      foreach ($ns in $slide.NotesPage.Shapes) {
        if ($ns.PlaceholderFormat.Type -eq 2 -and $ns.HasTextFrame -eq -1 -and $ns.TextFrame.HasText -eq -1) {
          $notes = ($ns.TextFrame.TextRange.Text -replace '\\r', "\`n").Trim()
          break
        }
      }
    } catch {}

    $shapes = New-Object System.Collections.ArrayList
    foreach ($sh in $slide.Shapes) {
      try {
        $txt = ''
        if ($sh.HasTextFrame -eq -1 -and $sh.TextFrame.HasText -eq -1) {
          $txt = ($sh.TextFrame.TextRange.Text -replace '\\s+', ' ').Trim()
          if ($txt.Length -gt 140) { $txt = $txt.Substring(0, 140) }
        }
        $sx = [Math]::Round([Math]::Max(0.0, [Math]::Min(100.0, ($sh.Left / $wPt) * 100.0)), 1)
        $sy = [Math]::Round([Math]::Max(0.0, [Math]::Min(100.0, ($sh.Top / $hPt) * 100.0)), 1)
        $sw = [Math]::Round([Math]::Max(0.0, [Math]::Min(100.0, ($sh.Width / $wPt) * 100.0)), 1)
        $shh = [Math]::Round([Math]::Max(0.0, [Math]::Min(100.0, ($sh.Height / $hPt) * 100.0)), 1)
        [void]$shapes.Add(@{
          name = [string]$sh.Name
          x = $sx
          y = $sy
          w = $sw
          h = $shh
          text = $txt
        })
      } catch {}
    }

    if (-not $title -and $shapes.Count -gt 0) {
      foreach ($shItem in $shapes) {
        if ($shItem.text) {
          $title = $shItem.text
          if ($title.Length -gt 48) { $title = $title.Substring(0, 48) }
          break
        }
      }
    }

    [void]$slides.Add(@{
      index = $i
      title = $title
      notes = $notes
      file = $finalFile
      thumbFile = $thumbName
      shapes = @($shapes)
    })
  }

  $payload = @{
    width = $outW
    height = $outH
    slides = @($slides)
  }
  $json = $payload | ConvertTo-Json -Depth 6
  [System.IO.File]::WriteAllText($metaPath, $json, (New-Object System.Text.UTF8Encoding($false)))
} finally {
  if ($pres -ne $null) {
    try { $pres.Close() } catch {}
    try { [System.Runtime.Interopservices.Marshal]::ReleaseComObject($pres) | Out-Null } catch {}
  }
  if ($ppt -ne $null) {
    try {
      if (-not $wasRunning -and $ppt.Presentations.Count -eq 0) { $ppt.Quit() }
    } catch {}
    try { [System.Runtime.Interopservices.Marshal]::ReleaseComObject($ppt) | Out-Null } catch {}
  }
  [GC]::Collect()
  [GC]::WaitForPendingFinalizers()
}
`

  try {
    await execFileAsync(
      'powershell.exe',
      ['-NoProfile', '-NonInteractive', '-STA', '-EncodedCommand', toPsEncodedCommand(psScript)],
      { timeout: 120_000, windowsHide: true, maxBuffer: 4 * 1024 * 1024 }
    )

    fs.rmSync(tempCopy, { force: true })

    if (!fs.existsSync(metaOutPath)) {
      throw new Error('PowerPoint 导出未生成元数据文件')
    }

    const raw = JSON.parse(fs.readFileSync(metaOutPath, 'utf8')) as {
      width: number
      height: number
      slides: Array<{
        index: number
        title?: string
        notes?: string
        file: string
        thumbFile: string
        shapes?: SlideShapeBox[]
      }>
    }

    const rawSlides = Array.isArray(raw.slides) ? raw.slides : raw.slides ? [raw.slides] : []
    if (rawSlides.length === 0) {
      throw new Error('该 PPT 中没有可渲染的幻灯片页面（如果正被 officecli 占用，请先执行 officecli close）')
    }

    const slides: SlideMeta[] = rawSlides.map((s) => ({
      index: s.index,
      title: s.title || `第 ${s.index} 页`,
      notes: s.notes || '',
      file: s.file,
      thumbFile: s.thumbFile || s.file,
      shapes: Array.isArray(s.shapes) ? s.shapes : s.shapes ? [s.shapes] : []
    }))

    const cache: RenderedDeckCache = {
      schemaVersion: 3,
      deckPath,
      mtimeMs: fp.mtimeMs,
      size: fp.size,
      renderer: 'powerpoint-com',
      contentFormat: 'image',
      slideSize: {
        width: raw.width || 1280,
        height: raw.height || 720,
        aspectRatio: formatAspectRatio(raw.width || 1280, raw.height || 720)
      },
      slides,
      renderedAt: new Date().toISOString()
    }

    fs.writeFileSync(path.join(stagingDir, 'manifest.json'), JSON.stringify(cache, null, 2), 'utf8')
    swapStagingDir(stagingDir, finalCacheDir)
    return cache
  } catch (err) {
    fs.rmSync(stagingDir, { recursive: true, force: true })
    throw err
  }
}

export async function ensureDeckRendered(
  deckPath: string,
  force = false,
  pref: RenderEnginePreference = 'auto'
): Promise<{ cacheDir: string; cache: RenderedDeckCache; fromCache: boolean }> {
  const resolved = path.resolve(deckPath)
  if (!fs.existsSync(resolved)) {
    throw new Error(`找不到文件或目录：${resolved}`)
  }

  const engine = resolveEffectiveEngine(resolved, pref)
  const lockKey = `${resolved.toLowerCase()}|${engine}`

  if (!force) {
    const existing = readValidCache(resolved, pref)
    if (existing) {
      return { ...existing, fromCache: true }
    }
  }

  const active = inFlightRenders.get(lockKey)
  if (active) {
    return active
  }

  const job = (async () => {
    const fp = statDeckFingerprint(resolved)
    const finalCacheDir = getDeckCacheDir(resolved, engine)

    if (engine === 'image-folder') {
      const cache = await renderImageFolder(resolved, finalCacheDir, fp)
      return { cacheDir: finalCacheDir, cache, fromCache: false }
    }

    const ext = path.extname(resolved).toLowerCase()
    if (!PPT_EXTENSIONS.has(ext)) {
      throw new Error(`不支持的文件格式 ${ext}，请选择 .pptx / .ppt 文件或包含幻灯片图片的目录`)
    }

    if (engine === 'officecli-html') {
      const cache = await renderWithOfficeCliHtml(resolved, finalCacheDir, fp)
      return { cacheDir: finalCacheDir, cache, fromCache: false }
    }

    if (process.platform === 'win32') {
      const cache = await renderWithPowerPointCom(resolved, finalCacheDir, fp)
      return { cacheDir: finalCacheDir, cache, fromCache: false }
    }

    throw new Error('当前环境未检测到可用的 PPT 渲染器（请检查内嵌 officecli 或 Microsoft PowerPoint）')
  })()

  inFlightRenders.set(lockKey, job)
  try {
    return await job
  } finally {
    if (inFlightRenders.get(lockKey) === job) {
      inFlightRenders.delete(lockKey)
    }
  }
}

export function readSlideImageDataUrl(
  cacheDir: string,
  cache: RenderedDeckCache,
  slideIndex: number,
  kind: 'full' | 'thumb' = 'full',
  chunkIndex = 0
): SlideImageResult {
  const slide = cache.slides.find((s) => s.index === slideIndex)
  if (!slide) {
    throw new Error(`未找到第 ${slideIndex} 页幻灯片`)
  }

  if (cache.contentFormat === 'html') {
    const htmlPath = path.isAbsolute(slide.file) ? slide.file : path.join(cacheDir, slide.file)
    if (!fs.existsSync(htmlPath)) {
      throw new Error(`第 ${slideIndex} 页 HTML 缓存已失效，请点击重渲染`)
    }
    const html = fs.readFileSync(htmlPath, 'utf8')
    const totalChunks = Math.max(1, Math.ceil(html.length / HTML_CHUNK_CHARS))
    const safeIdx = Math.max(0, Math.min(totalChunks - 1, Math.floor(chunkIndex)))
    const chunk = html.slice(safeIdx * HTML_CHUNK_CHARS, (safeIdx + 1) * HTML_CHUNK_CHARS)
    return {
      slideIndex,
      kind,
      format: 'html',
      htmlChunk: chunk,
      chunkIndex: safeIdx,
      totalChunks,
      mime: 'text/html',
      bytes: Buffer.byteLength(html, 'utf8')
    }
  }

  const rel = kind === 'thumb' ? slide.thumbFile : slide.file
  const imgPath = path.isAbsolute(rel) ? rel : path.join(cacheDir, rel)
  if (!fs.existsSync(imgPath)) {
    throw new Error(`第 ${slideIndex} 页图片缓存已失效，请点击重渲染`)
  }
  const buf = fs.readFileSync(imgPath)
  const ext = path.extname(imgPath).toLowerCase()
  const mime =
    ext === '.jpg' || ext === '.jpeg'
      ? 'image/jpeg'
      : ext === '.webp'
        ? 'image/webp'
        : 'image/png'
  return {
    slideIndex,
    kind,
    format: 'image',
    dataUrl: `data:${mime};base64,${buf.toString('base64')}`,
    mime,
    bytes: buf.length
  }
}

export function scanDecksInRoots(
  roots: Array<{ path: string; name?: string }>,
  maxDepth = 4,
  maxItems = 40
): DeckDiscoveryItem[] {
  const seen = new Set<string>()
  const results: DeckDiscoveryItem[] = []

  function walk(dir: string, rootPath: string, workspaceName: string | undefined, depth: number) {
    if (depth > maxDepth || results.length >= maxItems) return
    let entries: fs.Dirent[]
    try {
      entries = fs.readdirSync(dir, { withFileTypes: true })
    } catch {
      return
    }
    for (const entry of entries) {
      if (results.length >= maxItems) break
      if (entry.name.startsWith('~$')) continue
      const fullPath = path.join(dir, entry.name)
      if (entry.isDirectory()) {
        if (IGNORED_DIRS.has(entry.name) || entry.name.startsWith('.')) continue
        walk(fullPath, rootPath, workspaceName, depth + 1)
      } else if (entry.isFile()) {
        const ext = path.extname(entry.name).toLowerCase()
        if (!PPT_EXTENSIONS.has(ext)) continue
        const key = fullPath.toLowerCase()
        if (seen.has(key)) continue
        seen.add(key)
        let mtimeMs = 0
        try {
          mtimeMs = Math.floor(fs.statSync(fullPath).mtimeMs)
        } catch {}
        results.push({
          path: fullPath,
          name: entry.name,
          source: 'workspace',
          workspaceName,
          relativePath: path.relative(rootPath, fullPath),
          mtimeMs
        })
      }
    }
  }

  for (const root of roots) {
    if (!root.path || !fs.existsSync(root.path)) continue
    walk(root.path, root.path, root.name, 0)
  }

  results.sort((a, b) => (b.mtimeMs || 0) - (a.mtimeMs || 0))
  return results
}

export async function pickDeckNative(
  mode: 'file' | 'folder' = 'file'
): Promise<{ path: string | null; cancelled: boolean }> {
  if (process.platform !== 'win32') {
    return { path: null, cancelled: true }
  }
  const psScript =
    mode === 'folder'
      ? `
Add-Type -AssemblyName System.Windows.Forms
$owner = New-Object System.Windows.Forms.Form
$owner.TopMost = $true
$dlg = New-Object System.Windows.Forms.FolderBrowserDialog
$dlg.Description = '选择包含幻灯片图片的文件夹 (PNG/JPG)'
$res = $dlg.ShowDialog($owner)
$owner.Dispose()
if ($res -eq [System.Windows.Forms.DialogResult]::OK) {
  [Console]::OutputEncoding = [System.Text.Encoding]::UTF8
  Write-Output $dlg.SelectedPath
}
`
      : `
Add-Type -AssemblyName System.Windows.Forms
$owner = New-Object System.Windows.Forms.Form
$owner.TopMost = $true
$dlg = New-Object System.Windows.Forms.OpenFileDialog
$dlg.Title = '选择要审阅的 PowerPoint 文件'
$dlg.Filter = 'PowerPoint 演示文稿 (*.pptx;*.ppt)|*.pptx;*.ppt|所有文件 (*.*)|*.*'
$dlg.CheckFileExists = $true
$res = $dlg.ShowDialog($owner)
$owner.Dispose()
if ($res -eq [System.Windows.Forms.DialogResult]::OK) {
  [Console]::OutputEncoding = [System.Text.Encoding]::UTF8
  Write-Output $dlg.FileName
}
`
  const { stdout } = await execFileAsync(
    'powershell.exe',
    ['-NoProfile', '-NonInteractive', '-STA', '-EncodedCommand', toPsEncodedCommand(psScript)],
    { timeout: 120_000, windowsHide: true }
  )
  const picked = stdout.trim()
  if (!picked) {
    return { path: null, cancelled: true }
  }
  return { path: picked, cancelled: false }
}

export function revealInExplorer(targetPath: string): boolean {
  const resolved = path.resolve(targetPath)
  if (!fs.existsSync(resolved)) return false
  if (process.platform === 'win32') {
    execFile('explorer.exe', ['/select,', resolved], { windowsHide: true }, () => {})
    return true
  }
  return false
}
