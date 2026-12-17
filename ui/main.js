(() => {
  'use strict'

  const bridge = window.pptReviewBridge

  const AUTO_REFRESH_KEY = 'pptReview.autoRefresh'
  const AI_SCOPE_KEY = 'pptReview.aiScope'
  const SHOW_RESOLVED_KEY = 'pptReview.showResolved'
  const DENSITY_KEY = 'pptReview.density'

  function loadBoolPref(key, fallback) {
    try {
      const v = localStorage.getItem(key)
      return v === null ? fallback : v === '1'
    } catch {
      return fallback
    }
  }
  function loadStrPref(key, fallback) {
    try {
      const v = localStorage.getItem(key)
      return v || fallback
    } catch {
      return fallback
    }
  }
  function savePref(key, val) {
    try {
      localStorage.setItem(key, val)
    } catch {}
  }

  function applyDensity(density) {
    const mode = density === 'compact' ? 'compact' : 'comfortable'
    document.documentElement.classList.toggle('density-compact', mode === 'compact')
    savePref(DENSITY_KEY, mode)
    return mode
  }

  const state = {
    decks: [],
    deck: null,
    engine: 'officecli',
    hasOfficeCli: true,
    busy: false,
    openRequestSeq: 0,
    currentSlide: 1,
    zoomIndex: 0,
    zoomLevels: ['fit', 100, 150, 200],
    showResolved: loadBoolPref(SHOW_RESOLVED_KEY, true),
    autoRefresh: loadBoolPref(AUTO_REFRESH_KEY, true),
    density: loadStrPref(DENSITY_KEY, 'comfortable'),
    autoRefreshTimer: null,
    pendingAutoRefresh: false,
    compareMode: false,
    comparePeek: false,
    compareSplit: 50,
    restorePickMode: false,
    historySnapshots: [],
    selectedHistoryId: null,
    historyContentCache: new Map(),
    prevSnapshot: null,
    scope: 'current',
    aiScope: loadStrPref(AI_SCOPE_KEY, 'comments'),
    selectedCommentId: null,
    editingCommentId: null,
    stale: false,
    fullImages: new Map(),
    fullHtml: new Map(),
    thumbImages: new Map(),
    draft: null,
    category: '排版',
    drag: null,
    settingsOpen: false,
    settingsTab: 'guide',
    settingsData: null
  }

  const $ = (id) => document.getElementById(id)

  const el = {
    engineSelect: $('engine-select'),
    deckSelect: $('deck-select'),
    btnPickFile: $('btn-pick-file'),
    btnPickFolder: $('btn-pick-folder'),
    chkAutoRefresh: $('chk-auto-refresh'),
    btnRerender: $('btn-rerender'),
    staleDot: $('stale-dot'),
    btnOpenSettings: $('btn-open-settings'),
    jsonBar: $('json-bar'),
    jsonPathLabel: $('json-path-label'),
    btnCopyJsonPath: $('btn-copy-json-path'),
    btnRevealJson: $('btn-reveal-json'),
    aiScopeSelect: $('ai-scope-select'),
    btnCopyAi: $('btn-copy-ai'),
    aiOpenBadge: $('ai-open-badge'),
    emptyState: $('empty-state'),
    emptyDeckList: $('empty-deck-list'),
    btnEmptyPick: $('btn-empty-pick'),
    btnEmptyRescan: $('btn-empty-rescan'),
    loadingState: $('loading-state'),
    loadingText: $('loading-text'),
    btnLoadingPick: $('btn-loading-pick'),
    workspaceView: $('workspace-view'),
    btnPrev: $('btn-prev'),
    btnNext: $('btn-next'),
    slideCounter: $('slide-counter'),
    slideJumpInput: $('slide-jump-input'),
    historyControls: $('history-controls'),
    historySelect: $('history-select'),
    btnCompare: $('btn-compare'),
    btnRestorePick: $('btn-restore-pick'),
    restoreBanner: $('restore-banner'),
    restoreBannerText: $('restore-banner-text'),
    btnRestoreWholeSlide: $('btn-restore-whole-slide'),
    btnRestoreFullDeck: $('btn-restore-full-deck'),
    btnRestoreExit: $('btn-restore-exit'),
    btnAddSlideNote: $('btn-add-slide-note'),
    btnZoom: $('btn-zoom'),
    chkShowResolved: $('chk-show-resolved'),
    slideTitleLabel: $('slide-title-label'),
    stageScroll: $('stage-scroll'),
    stageCanvas: $('stage-canvas'),
    slideImg: $('slide-img'),
    slideHtmlHost: $('slide-html-host'),
    compareOverlay: $('compare-overlay'),
    comparePrevClip: $('compare-prev-clip'),
    prevSlideImg: $('prev-slide-img'),
    prevSlideHtmlHost: $('prev-slide-html-host'),
    compareDivider: $('compare-divider'),
    shapeHover: $('shape-hover'),
    shapeHoverLabel: $('shape-hover-label'),
    draftBox: $('draft-box'),
    draftPin: $('draft-pin'),
    markersLayer: $('markers-layer'),
    composer: $('composer'),
    composerLoc: $('composer-loc'),
    composerRestoreBadge: $('composer-restore-badge'),
    composerTarget: $('composer-target'),
    btnComposerClose: $('btn-composer-close'),
    btnComposerCancel: $('btn-composer-cancel'),
    categoryChips: $('category-chips'),
    quickPhrases: $('quick-phrases'),
    composerText: $('composer-text'),
    filmstrip: $('filmstrip'),
    tabCurrent: $('tab-current'),
    tabAll: $('tab-all'),
    tabNotes: $('tab-notes'),
    countCurrent: $('count-current'),
    countAll: $('count-all'),
    countNotes: $('count-notes'),
    btnClearResolved: $('btn-clear-resolved'),
    commentsList: $('comments-list'),
    settingsModal: $('settings-modal'),
    settingsNav: $('settings-nav'),
    btnCloseSettings: $('btn-close-settings'),
    settingsVerPill: $('settings-ver-pill'),
    prefThemeSeg: $('pref-theme-seg'),
    prefDensitySeg: $('pref-density-seg'),
    prefEngineSelect: $('pref-engine-select'),
    prefAiScopeSelect: $('pref-ai-scope-select'),
    prefAutoRefresh: $('pref-auto-refresh'),
    prefShowResolved: $('pref-show-resolved'),
    btnRefreshMcp: $('btn-refresh-mcp'),
    settingsMcpList: $('settings-mcp-list'),
    settingsMcpSnippet: $('settings-mcp-snippet'),
    btnCopyMcpSnippet: $('btn-copy-mcp-snippet'),
    btnRefreshData: $('btn-refresh-data'),
    usageCacheVal: $('usage-cache-val'),
    usageCacheSub: $('usage-cache-sub'),
    usageHistoryVal: $('usage-history-val'),
    usageHistorySub: $('usage-history-sub'),
    usageRecentVal: $('usage-recent-val'),
    usageRecentSub: $('usage-recent-sub'),
    btnClearCache: $('btn-clear-cache'),
    btnClearHistory: $('btn-clear-history'),
    btnClearRecent: $('btn-clear-recent'),
    settingsHistoryDecks: $('settings-history-decks'),
    settingsPathsList: $('settings-paths-list'),
    aboutVersion: $('about-version'),
    aboutAuthor: $('about-author'),
    aboutGithubUrl: $('about-github-url'),
    aboutEnv: $('about-env'),
    btnCheckUpdate: $('btn-check-update'),
    updateResultBox: $('update-result-box'),
    btnOpenAuthor: $('btn-open-author'),
    btnCopyGithub: $('btn-copy-github'),
    btnOpenGithub: $('btn-open-github'),
    toast: $('toast')
  }

  // Dedicated Shadow DOM for officecli HTML slides so slide CSS never leaks into panel UI
  const stageShadow = el.slideHtmlHost.attachShadow({ mode: 'open' })
  const stageStyleEl = document.createElement('style')
  const stageScaleRoot = document.createElement('div')
  stageScaleRoot.className = 'oc-scale-root'
  stageShadow.append(stageStyleEl, stageScaleRoot)

  // Dedicated Shadow DOM for Before/After comparison previous slide
  const prevStageShadow = el.prevSlideHtmlHost.attachShadow({ mode: 'open' })
  const prevStageStyleEl = document.createElement('style')
  const prevStageScaleRoot = document.createElement('div')
  prevStageScaleRoot.className = 'oc-scale-root'
  prevStageShadow.append(prevStageStyleEl, prevStageScaleRoot)

  if (el.chkAutoRefresh) {
    el.chkAutoRefresh.checked = state.autoRefresh
  }
  if (el.chkShowResolved) {
    el.chkShowResolved.checked = state.showResolved
  }
  if (el.aiScopeSelect) {
    el.aiScopeSelect.value = state.aiScope
  }
  applyDensity(state.density)

  function getDesignPixelWidth() {
    if (!state.deck) return 960
    const pt = state.deck.slideSize?.designWidthPt
    if (pt && pt > 0) return (pt * 4) / 3
    return state.deck.slideSize?.width || 960
  }

  function getDeckAspect() {
    if (!state.deck || !state.deck.slideSize) return 16 / 9
    const { width, height } = state.deck.slideSize
    if (width > 0 && height > 0) return width / height
    return 16 / 9
  }

  function updateStageHtmlScale() {
    if (state.deck && state.deck.contentFormat === 'html') {
      const slideEl = stageScaleRoot.querySelector('.slide')
      const hostW = el.slideHtmlHost.getBoundingClientRect().width
      if (slideEl && hostW > 0) {
        const scale = hostW / getDesignPixelWidth()
        slideEl.style.transform = `scale(${scale})`
      }
    }
    if (!el.compareOverlay.hidden) {
      const prevSlideEl = prevStageScaleRoot.querySelector('.slide')
      const prevW = el.prevSlideHtmlHost.getBoundingClientRect().width || el.stageCanvas.getBoundingClientRect().width
      const activeSnap = getSelectedHistorySnapshot()
      if (prevSlideEl && prevW > 0) {
        let prevDesignPx = getDesignPixelWidth()
        if (activeSnap && activeSnap.slideSize) {
          const pt = activeSnap.slideSize.designWidthPt
          prevDesignPx = pt && pt > 0 ? (pt * 4) / 3 : activeSnap.slideSize.width || prevDesignPx
        } else if (state.prevSnapshot && state.prevSnapshot.designPixelWidth) {
          prevDesignPx = state.prevSnapshot.designPixelWidth
        }
        prevSlideEl.style.transform = `scale(${prevW / prevDesignPx})`
      }
    }
  }

  function updateThumbScales() {
    if (!state.deck || state.deck.contentFormat !== 'html') return
    const designPx = getDesignPixelWidth()
    for (const host of el.filmstrip.querySelectorAll('.thumb-html-host')) {
      const w = host.getBoundingClientRect().width
      const slideEl = host.shadowRoot && host.shadowRoot.querySelector('.slide')
      if (w > 0 && slideEl) {
        slideEl.style.transform = `scale(${w / designPx})`
      }
    }
  }

  function layoutStage() {
    if (!state.deck) return
    const zoom = state.zoomLevels[state.zoomIndex]
    const aspect = getDeckAspect()
    const isWide = window.innerWidth >= 680

    if (zoom === 'fit') {
      el.stageScroll.classList.remove('is-zoomed')
      const cs = getComputedStyle(el.stageScroll)
      const padX = (parseFloat(cs.paddingLeft) || 0) + (parseFloat(cs.paddingRight) || 0)
      const padY = (parseFloat(cs.paddingTop) || 0) + (parseFloat(cs.paddingBottom) || 0)
      const availW = Math.max(120, el.stageScroll.clientWidth - padX - 2)
      let maxH
      if (isWide) {
        maxH = Math.max(160, el.stageScroll.clientHeight - padY - 2)
      } else {
        maxH = Math.max(180, Math.floor(window.innerHeight * 0.54) - padY)
      }
      const fitW = Math.floor(Math.min(availW, maxH * aspect))
      el.stageCanvas.style.width = `${Math.max(120, fitW)}px`
    } else {
      el.stageScroll.classList.add('is-zoomed')
      el.stageCanvas.style.width = `${zoom}%`
    }

    updateStageHtmlScale()
    updateThumbScales()
  }

  let layoutRaf = 0
  function scheduleLayout() {
    if (layoutRaf) return
    layoutRaf = requestAnimationFrame(() => {
      layoutRaf = 0
      layoutStage()
    })
  }

  const stageResizeObserver = new ResizeObserver(() => scheduleLayout())
  stageResizeObserver.observe(el.stageScroll)
  stageResizeObserver.observe(el.slideHtmlHost)
  stageResizeObserver.observe(el.filmstrip)
  window.addEventListener('resize', scheduleLayout)

  let thumbObserver = null

  let toastTimer = null
  function showToast(msg, ms = 2400) {
    el.toast.textContent = msg
    el.toast.hidden = false
    if (toastTimer) clearTimeout(toastTimer)
    toastTimer = setTimeout(() => {
      el.toast.hidden = true
    }, ms)
  }

  async function copyText(text) {
    try {
      await navigator.clipboard.writeText(text)
      return true
    } catch {
      const ta = document.createElement('textarea')
      ta.value = text
      ta.style.position = 'fixed'
      ta.style.opacity = '0'
      document.body.appendChild(ta)
      ta.select()
      const ok = document.execCommand('copy')
      ta.remove()
      return ok
    }
  }

  function round1(n) {
    return Math.round(Math.max(0, Math.min(100, n)) * 10) / 10
  }

  function currentSlideMeta() {
    if (!state.deck) return null
    return state.deck.slides.find((s) => s.index === state.currentSlide) || null
  }

  function hitTestLocal(shapes, x, y, w, h) {
    if (!Array.isArray(shapes) || shapes.length === 0) return null
    const isBox = typeof w === 'number' && typeof h === 'number' && w > 0.5 && h > 0.5
    let best = null
    let bestScore = -1
    for (const sh of shapes) {
      if (!sh || sh.w <= 0 || sh.h <= 0) continue
      if (isBox) {
        const ox = Math.max(0, Math.min(x + w, sh.x + sh.w) - Math.max(x, sh.x))
        const oy = Math.max(0, Math.min(y + h, sh.y + sh.h) - Math.max(y, sh.y))
        const overlap = ox * oy
        if (overlap > 0) {
          const score = (overlap / Math.max(sh.w * sh.h, 1)) * (sh.text ? 1.5 : 1)
          if (score > bestScore) {
            bestScore = score
            best = sh
          }
        }
      } else if (x >= sh.x && x <= sh.x + sh.w && y >= sh.y && y <= sh.y + sh.h) {
        const score = (sh.text ? 1000 : 1) / Math.max(sh.w * sh.h, 1)
        if (score > bestScore) {
          bestScore = score
          best = sh
        }
      }
    }
    if (!best) return null
    const snippet = (best.text || '').replace(/\s+/g, ' ').trim()
    return {
      shapeName: best.name,
      textSnippet: snippet.length > 80 ? `${snippet.slice(0, 80)}…` : snippet,
      box: { x: best.x, y: best.y, w: best.w, h: best.h }
    }
  }

  function setBusy(busy) {
    state.busy = busy
    el.engineSelect.disabled = busy
    el.btnRerender.disabled = busy || !state.deck
  }

  function setViewMode(mode, loadingMessage) {
    el.emptyState.hidden = mode !== 'empty'
    el.loadingState.hidden = mode !== 'loading'
    el.workspaceView.hidden = mode !== 'workspace'
    if (loadingMessage) el.loadingText.textContent = loadingMessage
  }

  function renderDeckSelector() {
    el.deckSelect.innerHTML = ''
    const placeholder = document.createElement('option')
    placeholder.value = ''
    placeholder.textContent =
      state.decks.length > 0 ? `选择工作区或最近 PPT (${state.decks.length})` : '当前工作区未发现 .pptx，点右侧「打开 PPT」选择文件'
    el.deckSelect.appendChild(placeholder)

    for (const d of state.decks) {
      const opt = document.createElement('option')
      opt.value = d.path
      const prefix = d.source === 'workspace' ? '📁 ' : '🕘 '
      const detail = d.relativePath || d.name
      opt.textContent = `${prefix}${detail}`
      if (state.deck && state.deck.deckPath.toLowerCase() === d.path.toLowerCase()) {
        opt.selected = true
      }
      el.deckSelect.appendChild(opt)
    }

    if (state.deck && !state.decks.some((d) => d.path.toLowerCase() === state.deck.deckPath.toLowerCase())) {
      const opt = document.createElement('option')
      opt.value = state.deck.deckPath
      opt.textContent = `📄 ${state.deck.deckName}`
      opt.selected = true
      el.deckSelect.appendChild(opt)
    }

    el.emptyDeckList.innerHTML = ''
    for (const d of state.decks.slice(0, 8)) {
      const btn = document.createElement('button')
      btn.type = 'button'
      btn.className = 'quick-deck-item'
      const name = document.createElement('span')
      name.className = 'quick-deck-name'
      name.textContent = `${d.source === 'workspace' ? '📁 ' : '🕘 '}${d.name}`
      const sub = document.createElement('span')
      sub.className = 'quick-deck-sub'
      sub.textContent = d.relativePath || d.path
      btn.append(name, sub)
      btn.addEventListener('click', () => void openDeck(d.path, false))
      el.emptyDeckList.appendChild(btn)
    }
  }

  function getSelectedAiScopeCount() {
    if (!state.deck || !state.deck.commentsDoc) return 0
    const doc = state.deck.commentsDoc
    const openComments = doc.summary ? doc.summary.open : 0
    const openNotes = doc.notesSummary
      ? doc.notesSummary.open
      : (doc.notes || []).filter((n) => n.status !== 'resolved').length
    if (state.aiScope === 'current') {
      return (doc.comments || []).filter((c) => c.slide === state.currentSlide && c.status !== 'resolved').length
    }
    if (state.aiScope === 'notes') return openNotes
    if (state.aiScope === 'all') return openComments + openNotes
    return openComments
  }

  function renderHeaderMeta() {
    if (!state.deck) {
      el.jsonBar.hidden = true
      el.btnRerender.disabled = true
      el.staleDot.hidden = true
      return
    }
    el.btnRerender.disabled = state.busy
    el.staleDot.hidden = !state.stale
    el.jsonBar.hidden = false
    el.jsonPathLabel.textContent = state.deck.commentsPath
    el.jsonPathLabel.title = state.deck.commentsPath
    el.aiOpenBadge.textContent = String(getSelectedAiScopeCount())
  }

  function renderSlideNav() {
    if (!state.deck) return
    const total = state.deck.slideCount
    el.slideCounter.textContent = `${state.currentSlide} / ${total}`
    el.btnPrev.disabled = state.currentSlide <= 1
    el.btnNext.disabled = state.currentSlide >= total
    const meta = currentSlideMeta()
    const engineTag = state.deck.renderer === 'officecli-html' ? 'officecli' : state.deck.renderer === 'powerpoint-com' ? 'PowerPoint' : '图集'
    el.slideTitleLabel.textContent =
      meta && meta.title && meta.title !== `第 ${meta.index} 页`
        ? `第 ${meta.index} 页 · ${meta.title} (${engineTag})`
        : `第 ${state.currentSlide} 页 (${engineTag})`
    const zoom = state.zoomLevels[state.zoomIndex]
    el.btnZoom.textContent = zoom === 'fit' ? '适配' : `${zoom}%`
    layoutStage()
    scheduleLayout()
  }

  function getSlideComments(slideIndex) {
    if (!state.deck) return []
    return state.deck.commentsDoc.comments.filter((c) => c.slide === slideIndex)
  }

  function getVisibleMarkers(slideIndex) {
    return getSlideComments(slideIndex).filter((c) => state.showResolved || c.status !== 'resolved')
  }

  function renderMarkers() {
    el.markersLayer.innerHTML = ''
    if (!state.deck) return
    const list = getVisibleMarkers(state.currentSlide)
    list.forEach((c, idx) => {
      const displayNum = idx + 1
      if (c.kind === 'slide') return
      if (c.kind === 'box' && typeof c.x === 'number' && typeof c.y === 'number') {
        const box = document.createElement('div')
        box.className = `marker-box${c.status === 'resolved' ? ' resolved' : ''}${state.selectedCommentId === c.id ? ' active' : ''}`
        box.style.left = `${c.x}%`
        box.style.top = `${c.y}%`
        box.style.width = `${c.w || 8}%`
        box.style.height = `${c.h || 8}%`
        box.title = `[${c.category}] ${c.text}`
        const badge = document.createElement('span')
        badge.className = 'marker-box-badge'
        badge.textContent = c.status === 'resolved' ? '✓' : String(displayNum)
        box.appendChild(badge)
        box.addEventListener('pointerdown', (e) => e.stopPropagation())
        box.addEventListener('click', (e) => {
          e.stopPropagation()
          selectComment(c.id)
        })
        el.markersLayer.appendChild(box)
      } else if (typeof c.x === 'number' && typeof c.y === 'number') {
        const pin = document.createElement('button')
        pin.type = 'button'
        pin.className = `marker-pin${c.status === 'resolved' ? ' resolved' : ''}${state.selectedCommentId === c.id ? ' active' : ''}`
        pin.style.left = `${c.x}%`
        pin.style.top = `${c.y}%`
        pin.textContent = c.status === 'resolved' ? '✓' : String(displayNum)
        pin.title = `[${c.category}] ${c.text}`
        pin.addEventListener('pointerdown', (e) => e.stopPropagation())
        pin.addEventListener('click', (e) => {
          e.stopPropagation()
          selectComment(c.id)
        })
        el.markersLayer.appendChild(pin)
      }
    })
  }

  function mountHtmlThumb(wrap, html) {
    if (!state.deck) return
    wrap.innerHTML = ''
    const host = document.createElement('div')
    host.className = 'thumb-html-host'
    const shadow = host.attachShadow({ mode: 'open' })
    const style = document.createElement('style')
    style.textContent = state.deck.sharedCss || ''
    const root = document.createElement('div')
    root.className = 'oc-scale-root'
    root.innerHTML = html
    const slideEl = root.querySelector('.slide')
    shadow.append(style, root)
    wrap.appendChild(host)
    if (slideEl) {
      const w = wrap.getBoundingClientRect().width || 88
      slideEl.style.transform = `scale(${w / getDesignPixelWidth()})`
    }
  }

  async function fetchSlideHtml(deckPath, slideIndex) {
    if (state.fullHtml.has(slideIndex)) return state.fullHtml.get(slideIndex)
    const first = await bridge.request('slide.image', {
      deckPath,
      slideIndex,
      kind: 'full',
      engine: state.engine,
      chunkIndex: 0
    })
    let combined = first.htmlChunk || ''
    const total = first.totalChunks || 1
    for (let idx = 1; idx < total; idx++) {
      if (!state.deck || state.deck.deckPath !== deckPath) return null
      const part = await bridge.request('slide.image', {
        deckPath,
        slideIndex,
        kind: 'full',
        engine: state.engine,
        chunkIndex: idx
      })
      combined += part.htmlChunk || ''
    }
    state.fullHtml.set(slideIndex, combined)
    return combined
  }

  function renderFilmstrip() {
    if (thumbObserver) {
      thumbObserver.disconnect()
      thumbObserver = null
    }
    el.filmstrip.innerHTML = ''
    if (!state.deck) return

    const openBySlide = new Map()
    for (const c of state.deck.commentsDoc.comments) {
      if (c.status !== 'resolved') {
        openBySlide.set(c.slide, (openBySlide.get(c.slide) || 0) + 1)
      }
    }

    const aspect =
      state.deck.slideSize && state.deck.slideSize.width && state.deck.slideSize.height
        ? `${state.deck.slideSize.width} / ${state.deck.slideSize.height}`
        : '16 / 9'

    const deckPath = state.deck.deckPath
    const isHtml = state.deck.contentFormat === 'html'

    thumbObserver = new IntersectionObserver(
      (entries) => {
        for (const entry of entries) {
          if (!entry.isIntersecting) continue
          const card = entry.target
          const idx = Number(card.dataset.slide)
          if (!idx || card.dataset.loaded === '1') continue
          card.dataset.loaded = '1'
          const wrap = card.querySelector('.thumb-img-wrap')
          if (!wrap) continue
          if (isHtml) {
            void fetchSlideHtml(deckPath, idx)
              .then((html) => {
                if (!html || !state.deck || state.deck.deckPath !== deckPath) return
                mountHtmlThumb(wrap, html)
              })
              .catch(() => {})
          } else {
            void bridge
              .request('slide.image', { deckPath, slideIndex: idx, kind: 'thumb', engine: state.engine })
              .then((res) => {
                if (!res.dataUrl || !state.deck || state.deck.deckPath !== deckPath) return
                state.thumbImages.set(idx, res.dataUrl)
                wrap.innerHTML = ''
                const img = document.createElement('img')
                img.className = 'thumb-img'
                img.src = res.dataUrl
                img.alt = `第 ${idx} 页缩略图`
                wrap.appendChild(img)
              })
              .catch(() => {})
          }
        }
      },
      { root: el.filmstrip, rootMargin: '120px' }
    )

    for (const s of state.deck.slides) {
      const card = document.createElement('button')
      card.type = 'button'
      card.className = `thumb-card${s.index === state.currentSlide ? ' active' : ''}`
      card.dataset.slide = String(s.index)
      card.title = `第 ${s.index} 页: ${s.title}`

      const wrap = document.createElement('div')
      wrap.className = 'thumb-img-wrap'
      wrap.style.aspectRatio = aspect

      if (isHtml && state.fullHtml.has(s.index)) {
        card.dataset.loaded = '1'
        mountHtmlThumb(wrap, state.fullHtml.get(s.index))
      } else if (!isHtml && state.thumbImages.has(s.index)) {
        card.dataset.loaded = '1'
        const img = document.createElement('img')
        img.className = 'thumb-img'
        img.src = state.thumbImages.get(s.index)
        img.alt = `第 ${s.index} 页缩略图`
        wrap.appendChild(img)
      } else {
        wrap.textContent = `#${s.index}`
      }
      card.appendChild(wrap)

      const num = document.createElement('span')
      num.className = 'thumb-num'
      num.textContent = String(s.index)
      card.appendChild(num)

      const count = openBySlide.get(s.index) || 0
      if (count > 0) {
        const badge = document.createElement('span')
        badge.className = 'thumb-badge'
        badge.textContent = String(count)
        card.appendChild(badge)
      }

      card.addEventListener('click', () => void goToSlide(s.index))
      el.filmstrip.appendChild(card)
      if (card.dataset.loaded !== '1') {
        thumbObserver.observe(card)
      }
    }
  }

  function getMergedDisplayNotes() {
    if (!state.deck) return []
    const synced = Array.isArray(state.deck.commentsDoc.notes) ? state.deck.commentsDoc.notes : []
    const syncedSlides = new Set(synced.map((n) => n.slide))
    const fallback = (state.deck.slides || [])
      .filter((s) => s.notes && s.notes.trim() && !syncedSlides.has(s.index))
      .map((s) => ({
        id: `slide-note-${s.index}`,
        slide: s.index,
        text: s.notes.trim(),
        source: 'rendered-note',
        status: 'open',
        readOnly: true
      }))
    return [...synced, ...fallback].sort((a, b) => a.slide - b.slide || String(a.id).localeCompare(String(b.id)))
  }

  function renderCommentsList() {
    if (!state.deck) return
    const all = state.deck.commentsDoc.comments || []
    const current = all.filter((c) => c.slide === state.currentSlide)
    const allNotes = getMergedDisplayNotes()
    el.countCurrent.textContent = String(current.length)
    el.countAll.textContent = String(all.length)
    if (el.countNotes) el.countNotes.textContent = String(allNotes.length)

    const resolvedCount = all.filter((c) => c.status === 'resolved').length
    el.btnClearResolved.hidden = state.scope === 'notes' || resolvedCount === 0
    el.btnClearResolved.textContent = `清理已解决 (${resolvedCount})`

    el.commentsList.innerHTML = ''

    if (state.scope === 'notes') {
      const visibleNotes = allNotes.filter((n) => state.showResolved || n.status !== 'resolved')
      if (visibleNotes.length === 0) {
        const empty = document.createElement('div')
        empty.className = 'comments-empty'
        empty.textContent = '当前演示文稿暂无演讲者备注（演讲者备注与审阅批注已完全分离，默认不会混入 AI 改稿指令）'
        el.commentsList.appendChild(empty)
        return
      }
      for (const n of visibleNotes) {
        const card = document.createElement('div')
        card.className = `comment-card${n.status === 'resolved' ? ' resolved' : ''}${n.slide === state.currentSlide ? ' active' : ''}`
        const head = document.createElement('div')
        head.className = 'comment-card-head'
        const num = document.createElement('span')
        num.className = 'comment-num'
        num.textContent = n.status === 'resolved' ? '✓' : '注'
        head.appendChild(num)

        const slideTag = document.createElement('span')
        slideTag.className = 'tag'
        slideTag.textContent = `P${n.slide}`
        head.appendChild(slideTag)

        const srcTag = document.createElement('span')
        srcTag.className = 'tag tag-source-note'
        srcTag.textContent = n.readOnly ? '幻灯片原备注' : 'PPT备注'
        head.appendChild(srcTag)

        if (!n.readOnly) {
          const idSpan = document.createElement('span')
          idSpan.className = 'comment-id'
          idSpan.textContent = n.id
          head.appendChild(idSpan)
        }
        card.appendChild(head)

        const body = document.createElement('div')
        body.className = 'comment-body'
        body.textContent = n.text
        card.appendChild(body)

        const actions = document.createElement('div')
        actions.className = 'comment-actions'

        if (!n.readOnly) {
          const btnToggle = document.createElement('button')
          btnToggle.type = 'button'
          btnToggle.className = 'btn btn-xs btn-ghost'
          btnToggle.textContent = n.status === 'resolved' ? '重新打开' : '标记已解决'
          btnToggle.addEventListener('click', (e) => {
            e.stopPropagation()
            void toggleCommentStatus(n)
          })
          actions.appendChild(btnToggle)
        }

        const btnCopy = document.createElement('button')
        btnCopy.type = 'button'
        btnCopy.className = 'btn btn-xs btn-ghost'
        btnCopy.textContent = '复制'
        btnCopy.addEventListener('click', async (e) => {
          e.stopPropagation()
          const ok = await copyText(n.text)
          showToast(ok ? `已复制第 ${n.slide} 页备注` : '复制失败')
        })
        actions.appendChild(btnCopy)
        card.appendChild(actions)

        card.addEventListener('click', () => {
          if (n.slide !== state.currentSlide) {
            void goToSlide(n.slide)
          }
        })
        el.commentsList.appendChild(card)
      }
      return
    }

    const list = (state.scope === 'current' ? current : [...all].sort((a, b) => a.slide - b.slide)).filter(
      (c) => state.showResolved || c.status !== 'resolved'
    )

    if (list.length === 0) {
      const empty = document.createElement('div')
      empty.className = 'comments-empty'
      empty.textContent =
        state.scope === 'current'
          ? '本页还没有审阅批注 —— 直接在上方幻灯片画面上单击打点或拖动框选即可添加'
          : '当前演示文稿暂无审阅批注'
      el.commentsList.appendChild(empty)
      return
    }

    const perSlideIndex = new Map()
    for (const c of all) {
      if (state.showResolved || c.status !== 'resolved') {
        const next = (perSlideIndex.get(c.slide) || 0) + 1
        perSlideIndex.set(c.slide, next)
        c._displayNum = next
      }
    }

    for (const c of list) {
      const card = document.createElement('div')
      card.className = `comment-card${c.status === 'resolved' ? ' resolved' : ''}${state.selectedCommentId === c.id ? ' active' : ''}`
      card.dataset.id = c.id

      const head = document.createElement('div')
      head.className = 'comment-card-head'

      const num = document.createElement('span')
      num.className = 'comment-num'
      num.textContent = c.status === 'resolved' ? '✓' : c.kind === 'slide' ? '页' : String(c._displayNum || '•')
      head.appendChild(num)

      if (state.scope === 'all') {
        const slideTag = document.createElement('span')
        slideTag.className = 'tag'
        slideTag.textContent = `P${c.slide}`
        head.appendChild(slideTag)
      }

      const catTag = document.createElement('span')
      catTag.className = 'tag tag-cat'
      catTag.textContent = c.category
      head.appendChild(catTag)

      if (c.source === 'powerpoint-comment') {
        const srcTag = document.createElement('span')
        srcTag.className = 'tag tag-source'
        srcTag.textContent = c.author ? `PPT批注·${c.author}` : 'PPT批注'
        head.appendChild(srcTag)
      } else if (c.source === 'powerpoint-note') {
        const srcTag = document.createElement('span')
        srcTag.className = 'tag tag-source-note'
        srcTag.textContent = 'PPT备注'
        head.appendChild(srcTag)
      } else if (c.source === 'restore-from-history' || c.restoreFrom) {
        const srcTag = document.createElement('span')
        srcTag.className = 'tag tag-source-restore'
        srcTag.textContent = '♻️ 恢复旧版'
        head.appendChild(srcTag)
      }

      const locTag = document.createElement('span')
      locTag.className = 'tag'
      locTag.textContent =
        c.kind === 'slide'
          ? '整页'
          : c.kind === 'box'
            ? `框 (${c.x}%, ${c.y}%)`
            : `(${c.x}%, ${c.y}%)`
      head.appendChild(locTag)

      const idSpan = document.createElement('span')
      idSpan.className = 'comment-id'
      idSpan.textContent = c.id
      head.appendChild(idSpan)
      card.appendChild(head)

      if (c.target && (c.target.shapeName || c.target.textSnippet)) {
        const tgt = document.createElement('div')
        tgt.className = 'comment-target'
        tgt.textContent = `🎯 ${c.target.shapeName}${c.target.textSnippet ? ` · "${c.target.textSnippet}"` : ''}`
        tgt.title = tgt.textContent
        card.appendChild(tgt)
      }

      if (c.restoreFrom) {
        const ref = document.createElement('div')
        ref.className = 'comment-restore-ref'
        const shapeDesc = c.restoreFrom.shapeName
          ? ` · 原元素 ${c.restoreFrom.shapeName}${c.restoreFrom.textSnippet ? `「${c.restoreFrom.textSnippet.slice(0, 36)}」` : ''}`
          : ''
        ref.textContent = `♻️ 来源：旧版「${c.restoreFrom.snapshotLabel}」第 ${c.restoreFrom.sourceSlide} 页${shapeDesc}`
        ref.title = c.restoreFrom.snapshotPptxPath || ref.textContent
        card.appendChild(ref)
      }

      if (state.editingCommentId === c.id) {
        const editWrap = document.createElement('div')
        editWrap.className = 'edit-area'
        const ta = document.createElement('textarea')
        ta.className = 'textarea'
        ta.rows = 2
        ta.value = c.text
        ta.addEventListener('click', (e) => e.stopPropagation())
        ta.addEventListener('keydown', (e) => {
          if ((e.ctrlKey || e.metaKey) && e.key === 'Enter') {
            e.preventDefault()
            void saveEdit(c.id, ta.value)
          } else if (e.key === 'Escape') {
            state.editingCommentId = null
            renderCommentsList()
          }
        })
        const btns = document.createElement('div')
        btns.className = 'comment-actions'
        const btnCancel = document.createElement('button')
        btnCancel.type = 'button'
        btnCancel.className = 'btn btn-xs btn-ghost'
        btnCancel.textContent = '取消'
        btnCancel.addEventListener('click', (e) => {
          e.stopPropagation()
          state.editingCommentId = null
          renderCommentsList()
        })
        const btnSave = document.createElement('button')
        btnSave.type = 'button'
        btnSave.className = 'btn btn-xs btn-primary'
        btnSave.textContent = '保存'
        btnSave.addEventListener('click', (e) => {
          e.stopPropagation()
          void saveEdit(c.id, ta.value)
        })
        btns.append(btnCancel, btnSave)
        editWrap.append(ta, btns)
        card.appendChild(editWrap)
        setTimeout(() => ta.focus(), 0)
      } else {
        const body = document.createElement('div')
        body.className = 'comment-body'
        body.textContent = c.text
        card.appendChild(body)

        const actions = document.createElement('div')
        actions.className = 'comment-actions'

        const btnToggle = document.createElement('button')
        btnToggle.type = 'button'
        btnToggle.className = 'btn btn-xs btn-ghost'
        btnToggle.textContent = c.status === 'resolved' ? '重新打开' : '标记已解决'
        btnToggle.addEventListener('click', (e) => {
          e.stopPropagation()
          void toggleCommentStatus(c)
        })

        const btnEdit = document.createElement('button')
        btnEdit.type = 'button'
        btnEdit.className = 'btn btn-xs btn-ghost'
        btnEdit.textContent = '编辑'
        btnEdit.addEventListener('click', (e) => {
          e.stopPropagation()
          state.editingCommentId = c.id
          renderCommentsList()
        })

        const btnDel = document.createElement('button')
        btnDel.type = 'button'
        btnDel.className = 'btn btn-xs btn-danger-ghost'
        btnDel.textContent = '删除'
        btnDel.addEventListener('click', (e) => {
          e.stopPropagation()
          void deleteComment(c.id)
        })

        actions.append(btnToggle, btnEdit, btnDel)
        card.appendChild(actions)
      }

      card.addEventListener('click', () => {
        if (c.slide !== state.currentSlide) {
          void goToSlide(c.slide).then(() => selectComment(c.id))
        } else {
          selectComment(c.id)
        }
      })

      el.commentsList.appendChild(card)
    }
  }

  function selectComment(id) {
    state.selectedCommentId = id
    renderMarkers()
    renderCommentsList()
    const card = el.commentsList.querySelector(`[data-id="${CSS.escape(id)}"]`)
    if (card) card.scrollIntoView({ block: 'nearest', behavior: 'smooth' })
  }

  function setComposerCategory(cat) {
    state.category = cat || '其他'
    for (const c of el.categoryChips.querySelectorAll('.chip')) {
      c.classList.toggle('active', c.dataset.cat === state.category)
    }
  }

  function openComposer(draft) {
    state.draft = draft
    el.composer.hidden = false
    el.draftPin.hidden = true
    el.draftBox.hidden = true

    const isRestore = Boolean(draft.restoreFrom)
    if (el.composerRestoreBadge) {
      el.composerRestoreBadge.hidden = !isRestore
      if (isRestore) {
        el.composerRestoreBadge.textContent = `♻️ 恢复自旧版 ${draft.restoreFrom.snapshotLabel}`
      }
    }

    if (draft.kind === 'slide') {
      el.composerLoc.textContent = isRestore
        ? `📄 恢复旧版第 ${state.currentSlide} 页 → 新版`
        : `📄 第 ${state.currentSlide} 页 · 整页批注`
    } else if (draft.kind === 'box') {
      el.composerLoc.textContent = `⬜ 区域 (${draft.x}%, ${draft.y}%, ${draft.w}%×${draft.h}%)`
      el.draftBox.style.left = `${draft.x}%`
      el.draftBox.style.top = `${draft.y}%`
      el.draftBox.style.width = `${draft.w}%`
      el.draftBox.style.height = `${draft.h}%`
      el.draftBox.hidden = false
    } else {
      el.composerLoc.textContent = `📍 打点 (${draft.x}%, ${draft.y}%)`
      el.draftPin.style.left = `${draft.x}%`
      el.draftPin.style.top = `${draft.y}%`
      el.draftPin.hidden = false
    }

    if (draft.target) {
      el.composerTarget.hidden = false
      el.composerTarget.textContent = `🎯 ${draft.target.shapeName}${draft.target.textSnippet ? ` · "${draft.target.textSnippet}"` : ''}`
    } else {
      el.composerTarget.hidden = true
    }

    if (isRestore) {
      setComposerCategory('恢复')
      el.composerText.value =
        draft.defaultText ||
        (draft.target && draft.target.shapeName
          ? `请将旧版 PPT 中的「${draft.target.shapeName}」模块原样保留并恢复到新版第 ${state.currentSlide} 页对应位置`
          : `请将旧版 PPT 圈选区域中的此模块原样保留并恢复到新版第 ${state.currentSlide} 页对应位置`)
    } else {
      el.composerText.value = draft.defaultText || ''
    }
    el.composer.scrollIntoView({ block: 'nearest', behavior: 'smooth' })
    el.composerText.focus()
    if (el.composerText.value) {
      const len = el.composerText.value.length
      el.composerText.setSelectionRange(len, len)
    }
  }

  function closeComposer() {
    state.draft = null
    el.composer.hidden = true
    el.draftPin.hidden = true
    el.draftBox.hidden = true
    if (state.pendingAutoRefresh && state.deck && !state.busy && state.autoRefresh) {
      state.pendingAutoRefresh = false
      void openDeck(state.deck.deckPath, true, { silent: true })
    }
  }

  function getSelectedHistorySnapshot() {
    if (!state.historySnapshots || state.historySnapshots.length === 0) return null
    const found = state.historySnapshots.find((s) => s.id === state.selectedHistoryId)
    return found || state.historySnapshots[0]
  }

  function hasPrevForSlide(slideIndex) {
    const diskSnap = getSelectedHistorySnapshot()
    if (diskSnap && state.deck) {
      return slideIndex >= 1 && slideIndex <= diskSnap.slideCount
    }
    const snap = state.prevSnapshot
    if (!snap || !state.deck) return false
    if (snap.deckPath.toLowerCase() !== state.deck.deckPath.toLowerCase()) return false
    if (snap.contentFormat === 'html') return snap.fullHtml.has(slideIndex)
    return snap.fullImages.has(slideIndex)
  }

  async function fetchHistorySlideContent(snap, slideIndex) {
    if (!state.deck || !snap) return null
    const key = `${snap.id}:${slideIndex}`
    if (state.historyContentCache.has(key)) return state.historyContentCache.get(key)

    const deckPath = state.deck.deckPath
    if (snap.contentFormat === 'html') {
      const first = await bridge.request('history.slide', {
        deckPath,
        snapshotId: snap.id,
        slideIndex,
        kind: 'full',
        chunkIndex: 0
      })
      const chunks = [first.htmlChunk || '']
      const total = first.totalChunks || 1
      for (let i = 1; i < total; i++) {
        const next = await bridge.request('history.slide', {
          deckPath,
          snapshotId: snap.id,
          slideIndex,
          kind: 'full',
          chunkIndex: i
        })
        chunks.push(next.htmlChunk || '')
      }
      const val = { format: 'html', html: chunks.join('') }
      state.historyContentCache.set(key, val)
      return val
    }

    const res = await bridge.request('history.slide', {
      deckPath,
      snapshotId: snap.id,
      slideIndex,
      kind: 'full'
    })
    const val = { format: 'image', dataUrl: res.dataUrl || '' }
    state.historyContentCache.set(key, val)
    return val
  }

  function renderHistoryControls() {
    const snaps = state.historySnapshots || []
    const hasMemoryPrev = Boolean(
      state.prevSnapshot && state.deck && state.prevSnapshot.deckPath.toLowerCase() === state.deck.deckPath.toLowerCase()
    )
    const show = Boolean(state.deck && (snaps.length > 0 || hasMemoryPrev))
    if (el.historyControls) el.historyControls.hidden = !show
    if (!show) {
      state.restorePickMode = false
      if (el.restoreBanner) el.restoreBanner.hidden = true
      el.stageCanvas.classList.remove('is-restore-pick')
      return
    }

    if (el.historySelect) {
      el.historySelect.innerHTML = ''
      if (snaps.length > 0) {
        snaps.forEach((s, i) => {
          const opt = document.createElement('option')
          opt.value = s.id
          const shortTime = s.label.length >= 16 ? s.label.slice(5, 16) : s.label
          opt.textContent = i === 0 ? `上一版 · ${shortTime}` : `旧版 #${i + 1} · ${shortTime}`
          if (s.id === state.selectedHistoryId) opt.selected = true
          el.historySelect.appendChild(opt)
        })
        el.historySelect.hidden = false
      } else {
        el.historySelect.hidden = true
      }
    }

    const activeSnap = getSelectedHistorySnapshot()
    if (el.btnRestorePick) {
      el.btnRestorePick.hidden = !activeSnap
      el.btnRestorePick.classList.toggle('active', Boolean(activeSnap && state.restorePickMode))
      el.btnRestorePick.textContent = state.restorePickMode ? '退出旧版' : '圈选恢复'
    }
    if (el.restoreBanner) {
      el.restoreBanner.hidden = !Boolean(activeSnap && state.restorePickMode)
      if (activeSnap && state.restorePickMode && el.restoreBannerText) {
        el.restoreBannerText.textContent = `正在查看旧版「${activeSnap.label}」(第 ${state.currentSlide}/${activeSnap.slideCount} 页) — 单击或拖框圈选被删内容保留回新版`
      }
    }
    el.stageCanvas.classList.toggle('is-restore-pick', Boolean(activeSnap && state.restorePickMode))
  }

  function applyCompareSplit(pct) {
    const clamped = Math.max(0, Math.min(100, pct))
    el.comparePrevClip.style.clipPath = `inset(0 ${100 - clamped}% 0 0)`
    el.compareDivider.style.left = `${clamped}%`
    el.compareDivider.setAttribute('aria-valuenow', String(Math.round(clamped)))
    const afterBadge = el.compareOverlay.querySelector('.compare-badge-after')
    const beforeBadge = el.compareOverlay.querySelector('.compare-badge-before')
    if (beforeBadge) beforeBadge.hidden = state.restorePickMode || clamped < 8
    if (afterBadge) afterBadge.hidden = state.restorePickMode || clamped > 92
  }

  function renderCompareOverlay() {
    renderHistoryControls()
    const avail = hasPrevForSlide(state.currentSlide)
    el.btnCompare.hidden = !avail
    el.btnCompare.classList.toggle('active', avail && state.compareMode && !state.restorePickMode)
    const active = avail && (state.restorePickMode || state.compareMode || state.comparePeek)
    el.compareOverlay.hidden = !active
    if (!active) return

    const diskSnap = getSelectedHistorySnapshot()
    if (diskSnap) {
      const key = `${diskSnap.id}:${state.currentSlide}`
      const cached = state.historyContentCache.get(key)
      if (!cached) {
        const targetSlide = state.currentSlide
        const targetSnapId = diskSnap.id
        void fetchHistorySlideContent(diskSnap, targetSlide)
          .then(() => {
            if (state.currentSlide === targetSlide && getSelectedHistorySnapshot()?.id === targetSnapId) {
              renderCompareOverlay()
            }
          })
          .catch((err) => {
            showToast(`加载历史版本第 ${targetSlide} 页失败：${err.message || err}`, 3200)
          })
        return
      }

      if (cached.format === 'html') {
        el.prevSlideImg.hidden = true
        el.prevSlideHtmlHost.hidden = false
        const aspect =
          diskSnap.slideSize && diskSnap.slideSize.width && diskSnap.slideSize.height
            ? `${diskSnap.slideSize.width} / ${diskSnap.slideSize.height}`
            : '16 / 9'
        el.prevSlideHtmlHost.style.aspectRatio = aspect
        prevStageStyleEl.textContent = diskSnap.sharedCss || ''
        prevStageScaleRoot.innerHTML = cached.html || ''
      } else {
        el.prevSlideHtmlHost.hidden = true
        el.prevSlideImg.hidden = false
        el.prevSlideImg.src = cached.dataUrl || ''
      }
    } else {
      const snap = state.prevSnapshot
      if (snap.contentFormat === 'html') {
        el.prevSlideImg.hidden = true
        el.prevSlideHtmlHost.hidden = false
        const aspect =
          state.deck && state.deck.slideSize && state.deck.slideSize.width && state.deck.slideSize.height
            ? `${state.deck.slideSize.width} / ${state.deck.slideSize.height}`
            : '16 / 9'
        el.prevSlideHtmlHost.style.aspectRatio = aspect
        prevStageStyleEl.textContent = snap.sharedCss || ''
        prevStageScaleRoot.innerHTML = snap.fullHtml.get(state.currentSlide) || ''
      } else {
        el.prevSlideHtmlHost.hidden = true
        el.prevSlideImg.hidden = false
        el.prevSlideImg.src = snap.fullImages.get(state.currentSlide) || ''
      }
    }

    const fullOldView = state.restorePickMode || (state.comparePeek && !state.compareMode)
    el.compareDivider.hidden = fullOldView
    applyCompareSplit(fullOldView ? 100 : state.compareSplit)
    updateStageHtmlScale()
  }

  function capturePrevSnapshot() {
    if (!state.deck) return
    if (state.fullHtml.size === 0 && state.fullImages.size === 0) return
    state.prevSnapshot = {
      deckPath: state.deck.deckPath,
      contentFormat: state.deck.contentFormat,
      sharedCss: state.deck.sharedCss || '',
      designPixelWidth: getDesignPixelWidth(),
      fullHtml: new Map(state.fullHtml),
      fullImages: new Map(state.fullImages),
      capturedAt: Date.now()
    }
  }

  function prefetchAdjacentSlides(centerSlide) {
    if (!state.deck) return
    const deckPath = state.deck.deckPath
    const total = state.deck.slideCount
    const isHtml = state.deck.contentFormat === 'html'
    const targets = [centerSlide + 1, centerSlide - 1, centerSlide + 2].filter(
      (n) => n >= 1 && n <= total && n !== centerSlide
    )
    for (const idx of targets) {
      if (isHtml) {
        if (!state.fullHtml.has(idx)) {
          void fetchSlideHtml(deckPath, idx).catch(() => {})
        }
      } else if (!state.fullImages.has(idx)) {
        void bridge
          .request('slide.image', { deckPath, slideIndex: idx, kind: 'full', engine: state.engine })
          .then((res) => {
            if (res.dataUrl && state.deck && state.deck.deckPath === deckPath) {
              state.fullImages.set(idx, res.dataUrl)
            }
          })
          .catch(() => {})
      }
    }
  }

  async function loadSlideContent(slideIndex) {
    if (!state.deck) return
    const deckPath = state.deck.deckPath

    if (state.deck.contentFormat === 'html') {
      el.slideImg.hidden = true
      el.slideHtmlHost.hidden = false
      const aspect =
        state.deck.slideSize && state.deck.slideSize.width && state.deck.slideSize.height
          ? `${state.deck.slideSize.width} / ${state.deck.slideSize.height}`
          : '16 / 9'
      el.slideHtmlHost.style.aspectRatio = aspect
      try {
        const html = await fetchSlideHtml(deckPath, slideIndex)
        if (!html || !state.deck || state.deck.deckPath !== deckPath || state.currentSlide !== slideIndex) return
        stageScaleRoot.innerHTML = html
        layoutStage()
        scheduleLayout()
      } catch (err) {
        showToast(`加载第 ${slideIndex} 页失败：${err.message || err}`, 3200)
      }
      return
    }

    el.slideHtmlHost.hidden = true
    el.slideImg.hidden = false
    const cached = state.fullImages.get(slideIndex)
    if (cached) {
      el.slideImg.src = cached
      return
    }
    try {
      const res = await bridge.request('slide.image', {
        deckPath,
        slideIndex,
        kind: 'full',
        engine: state.engine
      })
      if (res.dataUrl) {
        state.fullImages.set(slideIndex, res.dataUrl)
        if (state.currentSlide === slideIndex) {
          el.slideImg.src = res.dataUrl
        }
      }
    } catch (err) {
      showToast(`加载第 ${slideIndex} 页图片失败：${err.message || err}`, 3200)
    }
  }

  async function goToSlide(slideIndex) {
    if (!state.deck) return
    const clamped = Math.max(1, Math.min(state.deck.slideCount, slideIndex))
    state.currentSlide = clamped
    closeComposer()
    renderSlideNav()
    renderMarkers()
    // Update active thumb highlight without rebuilding the whole filmstrip
    for (const card of el.filmstrip.querySelectorAll('.thumb-card')) {
      card.classList.toggle('active', Number(card.dataset.slide) === clamped)
    }
    renderHeaderMeta()
    renderCommentsList()
    await loadSlideContent(clamped)
    if (state.currentSlide !== clamped) return
    renderCompareOverlay()
    prefetchAdjacentSlides(clamped)
    const activeThumb = el.filmstrip.querySelector('.thumb-card.active')
    if (activeThumb) activeThumb.scrollIntoView({ inline: 'nearest', block: 'nearest' })
  }

  async function openDeck(deckPath, force = false, options = {}) {
    const silent = Boolean(options.silent)
    if (!deckPath) return
    if (silent && state.busy) return
    const reqSeq = ++state.openRequestSeq
    const isSameDeck = Boolean(state.deck && state.deck.deckPath.toLowerCase() === deckPath.toLowerCase())

    if (force && isSameDeck) {
      capturePrevSnapshot()
    } else if (!isSameDeck) {
      state.prevSnapshot = null
      state.compareMode = false
      state.comparePeek = false
    }

    if (!silent) closeComposer()
    setBusy(true)
    const engineLabel = state.engine === 'officecli' ? 'officecli' : 'PowerPoint COM'
    if (silent) {
      el.btnRerender.classList.add('is-refreshing')
    } else {
      setViewMode('loading', force ? `正在用 ${engineLabel} 重新渲染幻灯片…` : `正在用 ${engineLabel} 加载并渲染幻灯片…`)
    }
    try {
      const result = await bridge.request(
        'deck.open',
        { deckPath, force, engine: state.engine },
        { timeoutMs: 120_000 }
      )
      if (reqSeq !== state.openRequestSeq) return
      state.deck = result
      state.stale = false
      state.fullImages.clear()
      state.fullHtml.clear()
      state.thumbImages.clear()
      state.historySnapshots = Array.isArray(result.historySnapshots) ? result.historySnapshots : []
      state.historyContentCache.clear()
      if (!isSameDeck) {
        state.selectedCommentId = null
        state.editingCommentId = null
        state.currentSlide = 1
        state.restorePickMode = false
        state.compareMode = false
        state.selectedHistoryId = state.historySnapshots[0] ? state.historySnapshots[0].id : null
      } else if (!state.historySnapshots.some((s) => s.id === state.selectedHistoryId)) {
        state.selectedHistoryId = state.historySnapshots[0] ? state.historySnapshots[0].id : null
      }
      if (result.renderer === 'officecli-html') {
        stageStyleEl.textContent = result.sharedCss || ''
        el.engineSelect.value = 'officecli'
      } else if (result.renderer === 'powerpoint-com') {
        el.engineSelect.value = 'powerpoint-com'
      }
      const targetSlide = Math.min(state.currentSlide || 1, result.slideCount)
      state.currentSlide = Math.max(1, targetSlide)

      setViewMode('workspace')
      renderDeckSelector()
      renderHeaderMeta()
      renderFilmstrip()
      await goToSlide(state.currentSlide)
      if (reqSeq !== state.openRequestSeq) return
      const tag = result.renderer === 'officecli-html' ? 'officecli' : result.renderer === 'powerpoint-com' ? 'PowerPoint' : '图集'
      if (silent) {
        showToast(
          hasPrevForSlide(state.currentSlide)
            ? 'PPT 已更新并自动刷新（可点「对比上一版」或按住空格看改前）'
            : `PPT 已更新并自动刷新 (${result.slideCount} 页)`
          , 3200
        )
      } else {
        showToast(
          result.fromCache
            ? `已从缓存秒开 ${result.deckName} (${result.slideCount} 页 · ${tag})`
            : force && hasPrevForSlide(state.currentSlide)
              ? `重渲染完成（可点「对比上一版」或按住空格查看改前）`
              : `渲染完成：${result.deckName} (${result.slideCount} 页 · ${tag})`
        )
      }
    } catch (err) {
      if (reqSeq !== state.openRequestSeq) return
      if (!silent) setViewMode(state.deck ? 'workspace' : 'empty')
      showToast(`渲染失败：${err.message || err}`, 4500)
    } finally {
      if (reqSeq === state.openRequestSeq) {
        el.btnRerender.classList.remove('is-refreshing')
        setBusy(false)
      }
    }
  }

  async function refreshWorkspaceDecks(autoOpenInitial = false) {
    try {
      const info = await bridge.request('workspace.decks')
      state.decks = info.decks || []
      state.hasOfficeCli = Boolean(info.hasOfficeCli)
      if (info.preferredEngine === 'powerpoint-com' || !state.hasOfficeCli) {
        state.engine = 'powerpoint-com'
      } else {
        state.engine = 'officecli'
      }
      el.engineSelect.value = state.engine
      const ocOpt = el.engineSelect.querySelector('option[value="officecli"]')
      if (ocOpt) ocOpt.disabled = !state.hasOfficeCli

      renderDeckSelector()
      if (autoOpenInitial && !state.deck && info.initialDeckPath) {
        await openDeck(info.initialDeckPath, false)
      }
    } catch (err) {
      showToast(`扫描工作区失败：${err.message || err}`, 3200)
    }
  }

  async function submitDraft(e) {
    e.preventDefault()
    if (!state.deck || !state.draft) return
    const text = el.composerText.value.trim()
    if (!text) {
      el.composerText.focus()
      return
    }
    const payload = {
      deckPath: state.deck.deckPath,
      slide: state.currentSlide,
      kind: state.draft.kind,
      category: state.category,
      text
    }
    if (typeof state.draft.x === 'number') payload.x = state.draft.x
    if (typeof state.draft.y === 'number') payload.y = state.draft.y
    if (typeof state.draft.w === 'number') payload.w = state.draft.w
    if (typeof state.draft.h === 'number') payload.h = state.draft.h
    if (state.draft.target) payload.target = state.draft.target
    if (state.draft.restoreFrom) {
      payload.restoreFrom = state.draft.restoreFrom
      payload.source = 'restore-from-history'
    }

    try {
      const res = await bridge.request('comments.add', payload)
      state.deck.commentsDoc = res.commentsDoc
      state.selectedCommentId = res.addedId
      const wasRestore = Boolean(state.draft.restoreFrom)
      closeComposer()
      renderHeaderMeta()
      renderMarkers()
      renderFilmstrip()
      renderCommentsList()
      showToast(
        wasRestore
          ? `已添加旧版恢复指令 ${res.addedId}（点「复制给 AI」即可让 AI 从备份 PPT 原样取回）`
          : `已写入批注 ${res.addedId} 到本地 JSON`,
        wasRestore ? 3400 : 2400
      )
    } catch (err) {
      console.error('[ppt-review] comments.add failed:', err)
      const detail = err && err.code ? `${err.code}: ${err.message || err}` : (err && err.message) || String(err)
      showToast(`保存批注失败：${detail}`, 4500)
    }
  }

  async function saveEdit(id, nextText) {
    if (!state.deck) return
    const trimmed = nextText.trim()
    if (!trimmed) return
    try {
      const res = await bridge.request('comments.update', {
        deckPath: state.deck.deckPath,
        id,
        text: trimmed
      })
      state.deck.commentsDoc = res.commentsDoc
      state.editingCommentId = null
      renderHeaderMeta()
      renderMarkers()
      renderCommentsList()
      showToast(`已更新批注 ${id}`)
    } catch (err) {
      showToast(`更新失败：${err.message || err}`, 3000)
    }
  }

  async function toggleCommentStatus(comment) {
    if (!state.deck) return
    const nextStatus = comment.status === 'resolved' ? 'open' : 'resolved'
    try {
      const res = await bridge.request('comments.update', {
        deckPath: state.deck.deckPath,
        id: comment.id,
        status: nextStatus
      })
      state.deck.commentsDoc = res.commentsDoc
      renderHeaderMeta()
      renderMarkers()
      renderFilmstrip()
      renderCommentsList()
    } catch (err) {
      showToast(`更新状态失败：${err.message || err}`, 3000)
    }
  }

  async function deleteComment(id) {
    if (!state.deck) return
    try {
      const res = await bridge.request('comments.delete', {
        deckPath: state.deck.deckPath,
        id
      })
      state.deck.commentsDoc = res.commentsDoc
      if (state.selectedCommentId === id) state.selectedCommentId = null
      renderHeaderMeta()
      renderMarkers()
      renderFilmstrip()
      renderCommentsList()
      showToast(`已删除批注 ${id}`)
    } catch (err) {
      showToast(`删除失败：${err.message || err}`, 3000)
    }
  }

  function clientToPct(clientX, clientY) {
    const rect = el.stageCanvas.getBoundingClientRect()
    const x = round1(((clientX - rect.left) / Math.max(rect.width, 1)) * 100)
    const y = round1(((clientY - rect.top) / Math.max(rect.height, 1)) * 100)
    return { x, y, rect }
  }

  el.stageCanvas.addEventListener('pointermove', (e) => {
    if (!state.deck) return
    const { x, y } = clientToPct(e.clientX, e.clientY)

    if (state.drag) {
      const dx = Math.abs(e.clientX - state.drag.startClientX)
      const dy = Math.abs(e.clientY - state.drag.startClientY)
      if (dx >= 8 || dy >= 8) {
        state.drag.isBox = true
        const left = Math.min(state.drag.startX, x)
        const top = Math.min(state.drag.startY, y)
        const width = round1(Math.abs(x - state.drag.startX))
        const height = round1(Math.abs(y - state.drag.startY))
        el.draftBox.style.left = `${left}%`
        el.draftBox.style.top = `${top}%`
        el.draftBox.style.width = `${width}%`
        el.draftBox.style.height = `${height}%`
        el.draftBox.hidden = false
        el.draftPin.hidden = true
      }
      return
    }

    const activeMeta = (() => {
      if (state.restorePickMode) {
        const snap = getSelectedHistorySnapshot()
        return snap ? (snap.slides || []).find((s) => s.index === state.currentSlide) || null : null
      }
      return currentSlideMeta()
    })()
    const hit = activeMeta ? hitTestLocal(activeMeta.shapes, x, y) : null
    if (hit) {
      el.shapeHover.style.left = `${hit.box.x}%`
      el.shapeHover.style.top = `${hit.box.y}%`
      el.shapeHover.style.width = `${hit.box.w}%`
      el.shapeHover.style.height = `${hit.box.h}%`
      const prefix = state.restorePickMode ? '♻️ 旧版: ' : ''
      el.shapeHoverLabel.textContent = hit.textSnippet ? `${prefix}${hit.shapeName}: ${hit.textSnippet}` : `${prefix}${hit.shapeName}`
      el.shapeHover.hidden = false
    } else {
      el.shapeHover.hidden = true
    }
  })

  el.stageCanvas.addEventListener('pointerleave', () => {
    el.shapeHover.hidden = true
  })

  el.stageCanvas.addEventListener('pointerdown', (e) => {
    if (e.button !== 0 || !state.deck) return
    const { x, y } = clientToPct(e.clientX, e.clientY)
    state.drag = {
      pointerId: e.pointerId,
      startClientX: e.clientX,
      startClientY: e.clientY,
      startX: x,
      startY: y,
      isBox: false
    }
    el.stageCanvas.setPointerCapture(e.pointerId)
  })

  el.stageCanvas.addEventListener('pointerup', (e) => {
    if (!state.drag || !state.deck) return
    const drag = state.drag
    state.drag = null
    try {
      el.stageCanvas.releasePointerCapture(e.pointerId)
    } catch {}

    const { x, y } = clientToPct(e.clientX, e.clientY)
    const activeSnap = state.restorePickMode ? getSelectedHistorySnapshot() : null
    const meta = activeSnap
      ? (activeSnap.slides || []).find((s) => s.index === state.currentSlide) || null
      : currentSlideMeta()
    const buildRestoreRef = (target) =>
      activeSnap
        ? {
            snapshotId: activeSnap.id,
            snapshotLabel: activeSnap.label,
            snapshotPptxPath: activeSnap.pptxPath,
            sourceSlide: state.currentSlide,
            ...(target?.shapeName ? { shapeName: target.shapeName } : {}),
            ...(target?.textSnippet ? { textSnippet: target.textSnippet } : {})
          }
        : undefined
    if (drag.isBox) {
      const bx = round1(Math.min(drag.startX, x))
      const by = round1(Math.min(drag.startY, y))
      const bw = round1(Math.abs(x - drag.startX))
      const bh = round1(Math.abs(y - drag.startY))
      const target = meta ? hitTestLocal(meta.shapes, bx, by, bw, bh) : null
      openComposer({ kind: 'box', x: bx, y: by, w: bw, h: bh, target, restoreFrom: buildRestoreRef(target) })
    } else {
      const target = meta ? hitTestLocal(meta.shapes, x, y) : null
      openComposer({ kind: 'pin', x, y, target, restoreFrom: buildRestoreRef(target) })
    }
  })

  el.engineSelect.addEventListener('change', () => {
    state.engine = el.engineSelect.value === 'powerpoint-com' ? 'powerpoint-com' : 'officecli'
    if (state.deck) {
      void openDeck(state.deck.deckPath, false)
    }
  })

  el.deckSelect.addEventListener('change', () => {
    const val = el.deckSelect.value
    if (val) void openDeck(val, false)
  })

  async function pickAndOpen(mode) {
    try {
      const res = await bridge.request('deck.pick', { mode }, { timeoutMs: 120_000 })
      if (!res.cancelled && res.path) {
        await openDeck(res.path, false)
        void refreshWorkspaceDecks(false)
      }
    } catch (err) {
      showToast(`打开文件选择器失败：${err.message || err}`, 3200)
    }
  }

  el.btnPickFile.addEventListener('click', () => void pickAndOpen('file'))
  el.btnEmptyPick.addEventListener('click', () => void pickAndOpen('file'))
  if (el.btnLoadingPick) {
    el.btnLoadingPick.addEventListener('click', () => void pickAndOpen('file'))
  }
  el.btnPickFolder.addEventListener('click', () => void pickAndOpen('folder'))
  el.btnEmptyRescan.addEventListener('click', () => void refreshWorkspaceDecks(false))
  el.btnRerender.addEventListener('click', () => {
    if (state.deck) void openDeck(state.deck.deckPath, true)
  })

  el.btnCopyJsonPath.addEventListener('click', async () => {
    if (!state.deck) return
    const ok = await copyText(state.deck.commentsPath)
    showToast(ok ? '已复制 JSON 文件路径' : '复制失败')
  })

  el.btnRevealJson.addEventListener('click', async () => {
    if (!state.deck) return
    const target = state.deck.commentsDoc.summary.total > 0 ? state.deck.commentsPath : state.deck.deckPath
    await bridge.request('deck.reveal', { targetPath: target })
  })

  if (el.aiScopeSelect) {
    el.aiScopeSelect.addEventListener('change', () => {
      state.aiScope = el.aiScopeSelect.value || 'comments'
      savePref(AI_SCOPE_KEY, state.aiScope)
      renderHeaderMeta()
    })
  }

  el.btnCopyAi.addEventListener('click', async () => {
    if (!state.deck) return
    try {
      const req = {
        deckPath: state.deck.deckPath,
        includeResolved: false,
        scope: state.aiScope === 'current' ? 'comments' : state.aiScope,
        ...(state.aiScope === 'current' ? { slide: state.currentSlide } : {})
      }
      const res = await bridge.request('comments.aiPrompt', req)
      const ok = await copyText(res.prompt)
      const label =
        state.aiScope === 'current'
          ? `第 ${state.currentSlide} 页批注`
          : state.aiScope === 'notes'
            ? '演讲者备注'
            : state.aiScope === 'all'
              ? '批注 + 备注'
              : '审阅批注（不含备注）'
      const cnt = typeof res.selectedCount === 'number' ? res.selectedCount : res.openCount
      showToast(ok ? `已复制给 AI：${label}（${cnt} 条）` : '复制失败', 2800)
    } catch (err) {
      showToast(`生成指令失败：${err.message || err}`, 3000)
    }
  })

  el.btnPrev.addEventListener('click', () => void goToSlide(state.currentSlide - 1))
  el.btnNext.addEventListener('click', () => void goToSlide(state.currentSlide + 1))

  // Click slide counter to jump directly to a page number
  function closeJumpInput() {
    el.slideJumpInput.hidden = true
    el.slideCounter.hidden = false
  }
  el.slideCounter.addEventListener('click', () => {
    if (!state.deck) return
    el.slideJumpInput.max = String(state.deck.slideCount)
    el.slideJumpInput.value = String(state.currentSlide)
    el.slideCounter.hidden = true
    el.slideJumpInput.hidden = false
    el.slideJumpInput.focus()
    el.slideJumpInput.select()
  })
  el.slideJumpInput.addEventListener('keydown', (e) => {
    if (e.key === 'Enter') {
      e.preventDefault()
      const num = parseInt(el.slideJumpInput.value, 10)
      closeJumpInput()
      if (!Number.isNaN(num)) void goToSlide(num)
    } else if (e.key === 'Escape') {
      e.preventDefault()
      closeJumpInput()
    }
  })
  el.slideJumpInput.addEventListener('blur', () => {
    if (!el.slideJumpInput.hidden) {
      const num = parseInt(el.slideJumpInput.value, 10)
      closeJumpInput()
      if (!Number.isNaN(num) && state.deck && num !== state.currentSlide) {
        void goToSlide(num)
      }
    }
  })

  // Auto-refresh toggle
  if (el.chkAutoRefresh) {
    el.chkAutoRefresh.addEventListener('change', () => {
      state.autoRefresh = el.chkAutoRefresh.checked
      try {
        localStorage.setItem(AUTO_REFRESH_KEY, state.autoRefresh ? '1' : '0')
      } catch {}
      showToast(state.autoRefresh ? '已开启自动刷新：PPT 保存后将自动静默更新' : '已关闭自动刷新：改稿后请手动点「重渲染」')
    })
  }

  // History version selector, Before/After Compare & Selective Restore Mode
  if (el.historySelect) {
    el.historySelect.addEventListener('change', () => {
      state.selectedHistoryId = el.historySelect.value || null
      renderCompareOverlay()
    })
  }

  el.btnCompare.addEventListener('click', () => {
    if (!hasPrevForSlide(state.currentSlide)) return
    state.restorePickMode = false
    state.compareMode = !state.compareMode
    renderCompareOverlay()
  })

  if (el.btnRestorePick) {
    el.btnRestorePick.addEventListener('click', () => {
      const snap = getSelectedHistorySnapshot()
      if (!snap) return
      state.restorePickMode = !state.restorePickMode
      if (state.restorePickMode) {
        state.compareMode = false
        showToast('已进入旧版画面：单击或拖框圈选要保留回新版 PPT 的模块', 3200)
      }
      renderCompareOverlay()
    })
  }

  if (el.btnRestoreExit) {
    el.btnRestoreExit.addEventListener('click', () => {
      state.restorePickMode = false
      renderCompareOverlay()
    })
  }

  if (el.btnRestoreWholeSlide) {
    el.btnRestoreWholeSlide.addEventListener('click', () => {
      const snap = getSelectedHistorySnapshot()
      if (!snap) return
      openComposer({
        kind: 'slide',
        defaultText: `请将旧版「${snap.label}」第 ${state.currentSlide} 页的完整模块内容保留并恢复到新版第 ${state.currentSlide} 页`,
        restoreFrom: {
          snapshotId: snap.id,
          snapshotLabel: snap.label,
          snapshotPptxPath: snap.pptxPath,
          sourceSlide: state.currentSlide
        }
      })
    })
  }

  if (el.btnRestoreFullDeck) {
    el.btnRestoreFullDeck.addEventListener('click', async () => {
      const snap = getSelectedHistorySnapshot()
      if (!snap || !state.deck) return
      const ok = window.confirm(
        `确认将整份 PPT 回滚到老版本「${snap.label}」吗？\n\n提示：系统会先自动备份当前版本，随时可以再切回来。`
      )
      if (!ok) return
      try {
        await bridge.request('history.restore', { deckPath: state.deck.deckPath, snapshotId: snap.id })
        state.restorePickMode = false
        state.compareMode = false
        showToast(`已回滚到「${snap.label}」，正在刷新幻灯片…`, 3000)
        await openDeck(state.deck.deckPath, true)
      } catch (err) {
        showToast(`回滚失败：${err.message || err}`, 4500)
      }
    })
  }

  let compareDragId = null
  el.compareDivider.addEventListener('pointerdown', (e) => {
    e.stopPropagation()
    e.preventDefault()
    compareDragId = e.pointerId
    el.compareDivider.classList.add('is-dragging')
    el.compareDivider.setPointerCapture(e.pointerId)
  })
  el.compareDivider.addEventListener('pointermove', (e) => {
    if (compareDragId !== e.pointerId) return
    e.stopPropagation()
    const rect = el.stageCanvas.getBoundingClientRect()
    const pct = ((e.clientX - rect.left) / Math.max(rect.width, 1)) * 100
    state.compareSplit = Math.max(0, Math.min(100, pct))
    applyCompareSplit(state.compareSplit)
  })
  function endCompareDrag(e) {
    if (compareDragId !== e.pointerId) return
    e.stopPropagation()
    compareDragId = null
    el.compareDivider.classList.remove('is-dragging')
    try {
      el.compareDivider.releasePointerCapture(e.pointerId)
    } catch {}
  }
  el.compareDivider.addEventListener('pointerup', endCompareDrag)
  el.compareDivider.addEventListener('pointercancel', endCompareDrag)
  el.compareDivider.addEventListener('keydown', (e) => {
    if (!state.compareMode) return
    if (e.key === 'ArrowLeft') {
      e.preventDefault()
      state.compareSplit = Math.max(0, state.compareSplit - 5)
      applyCompareSplit(state.compareSplit)
    } else if (e.key === 'ArrowRight') {
      e.preventDefault()
      state.compareSplit = Math.min(100, state.compareSplit + 5)
      applyCompareSplit(state.compareSplit)
    }
  })

  // Stage mouse wheel: fit-mode slide flip (debounced), Ctrl+wheel zoom, Alt+wheel flip when zoomed
  let wheelAccum = 0
  let wheelResetTimer = null
  let lastWheelNavAt = 0
  el.stageScroll.addEventListener(
    'wheel',
    (e) => {
      if (!state.deck || state.busy || state.drag) return

      // Ctrl/Cmd + wheel -> step zoom level
      if (e.ctrlKey || e.metaKey) {
        e.preventDefault()
        const now = Date.now()
        if (now - lastWheelNavAt < 140) return
        lastWheelNavAt = now
        const dir = e.deltaY > 0 ? -1 : 1
        const nextIdx = Math.max(0, Math.min(state.zoomLevels.length - 1, state.zoomIndex + dir))
        if (nextIdx !== state.zoomIndex) {
          state.zoomIndex = nextIdx
          renderSlideNav()
        }
        return
      }

      const zoom = state.zoomLevels[state.zoomIndex]
      const canFlipByWheel = zoom === 'fit' || e.altKey
      if (!canFlipByWheel) return
      if (!el.composer.hidden) return

      const rawDelta = Math.abs(e.deltaY) >= Math.abs(e.deltaX) ? e.deltaY : e.deltaX
      const scaled = e.deltaMode === 1 ? rawDelta * 32 : e.deltaMode === 2 ? rawDelta * 400 : rawDelta
      if (Math.abs(scaled) < 1) return

      e.preventDefault()
      wheelAccum += scaled
      if (wheelResetTimer) clearTimeout(wheelResetTimer)
      wheelResetTimer = setTimeout(() => {
        wheelAccum = 0
      }, 260)

      const now = Date.now()
      if (Math.abs(wheelAccum) >= 42 && now - lastWheelNavAt >= 180) {
        const dir = wheelAccum > 0 ? 1 : -1
        wheelAccum = 0
        lastWheelNavAt = now
        const next = state.currentSlide + dir
        if (next >= 1 && next <= state.deck.slideCount) {
          void goToSlide(next)
        }
      }
    },
    { passive: false }
  )

  // Filmstrip horizontal wheel scrolling & click-drag scrolling
  el.filmstrip.addEventListener(
    'wheel',
    (e) => {
      if (el.filmstrip.scrollWidth <= el.filmstrip.clientWidth) return
      const primary = Math.abs(e.deltaY) >= Math.abs(e.deltaX) ? e.deltaY : e.deltaX
      const scaled = e.deltaMode === 1 ? primary * 28 : e.deltaMode === 2 ? primary * 200 : primary
      if (scaled !== 0) {
        e.preventDefault()
        el.filmstrip.scrollLeft += scaled
      }
    },
    { passive: false }
  )

  let stripDrag = null
  let suppressStripClickUntil = 0
  el.filmstrip.addEventListener('pointerdown', (e) => {
    if (e.button !== 0) return
    stripDrag = {
      pointerId: e.pointerId,
      startX: e.clientX,
      startScrollLeft: el.filmstrip.scrollLeft,
      moved: false
    }
  })
  el.filmstrip.addEventListener('pointermove', (e) => {
    if (!stripDrag || stripDrag.pointerId !== e.pointerId) return
    const dx = e.clientX - stripDrag.startX
    if (!stripDrag.moved && Math.abs(dx) >= 6) {
      stripDrag.moved = true
      el.filmstrip.classList.add('is-dragging')
      try {
        el.filmstrip.setPointerCapture(e.pointerId)
      } catch {}
    }
    if (stripDrag.moved) {
      el.filmstrip.scrollLeft = stripDrag.startScrollLeft - dx
    }
  })
  function endStripDrag(e) {
    if (!stripDrag || stripDrag.pointerId !== e.pointerId) return
    const wasMoved = stripDrag.moved
    stripDrag = null
    el.filmstrip.classList.remove('is-dragging')
    if (wasMoved) {
      suppressStripClickUntil = Date.now() + 180
      try {
        el.filmstrip.releasePointerCapture(e.pointerId)
      } catch {}
    }
  }
  el.filmstrip.addEventListener('pointerup', endStripDrag)
  el.filmstrip.addEventListener('pointercancel', endStripDrag)
  el.filmstrip.addEventListener(
    'click',
    (e) => {
      if (Date.now() < suppressStripClickUntil) {
        e.preventDefault()
        e.stopPropagation()
      }
    },
    true
  )

  el.btnAddSlideNote.addEventListener('click', () => {
    openComposer({ kind: 'slide' })
  })

  el.btnZoom.addEventListener('click', () => {
    state.zoomIndex = (state.zoomIndex + 1) % state.zoomLevels.length
    renderSlideNav()
  })

  el.chkShowResolved.addEventListener('change', () => {
    state.showResolved = el.chkShowResolved.checked
    savePref(SHOW_RESOLVED_KEY, state.showResolved ? '1' : '0')
    renderMarkers()
    renderCommentsList()
  })

  el.categoryChips.addEventListener('click', (e) => {
    const btn = e.target.closest('.chip')
    if (!btn) return
    state.category = btn.dataset.cat || '其他'
    for (const c of el.categoryChips.querySelectorAll('.chip')) {
      c.classList.toggle('active', c === btn)
    }
  })

  if (el.quickPhrases) {
    el.quickPhrases.addEventListener('click', (e) => {
      const btn = e.target.closest('.quick-chip')
      if (!btn) return
      const cat = btn.dataset.cat
      const phrase = btn.dataset.phrase || ''
      if (cat) {
        state.category = cat
        for (const c of el.categoryChips.querySelectorAll('.chip')) {
          c.classList.toggle('active', c.dataset.cat === cat)
        }
      }
      if (phrase) {
        el.composerText.value = phrase
        el.composerText.focus()
        el.composerText.setSelectionRange(phrase.length, phrase.length)
      }
    })
  }

  el.composer.addEventListener('submit', submitDraft)
  el.btnComposerClose.addEventListener('click', closeComposer)
  el.btnComposerCancel.addEventListener('click', closeComposer)

  el.composerText.addEventListener('keydown', (e) => {
    if ((e.ctrlKey || e.metaKey) && e.key === 'Enter') {
      e.preventDefault()
      el.composer.requestSubmit()
    } else if (e.key === 'Escape') {
      e.preventDefault()
      closeComposer()
    }
  })

  function setListScope(nextScope) {
    state.scope = nextScope
    el.tabCurrent.classList.toggle('active', nextScope === 'current')
    el.tabAll.classList.toggle('active', nextScope === 'all')
    if (el.tabNotes) el.tabNotes.classList.toggle('active', nextScope === 'notes')
    renderCommentsList()
  }

  el.tabCurrent.addEventListener('click', () => setListScope('current'))
  el.tabAll.addEventListener('click', () => setListScope('all'))
  if (el.tabNotes) {
    el.tabNotes.addEventListener('click', () => setListScope('notes'))
  }

  el.btnClearResolved.addEventListener('click', async () => {
    if (!state.deck) return
    const res = await bridge.request('comments.clearResolved', { deckPath: state.deck.deckPath })
    state.deck.commentsDoc = res.commentsDoc
    renderHeaderMeta()
    renderMarkers()
    renderFilmstrip()
    renderCommentsList()
    showToast(`已清理 ${res.removed} 条已解决批注`)
  })

  document.addEventListener('keydown', (e) => {
    if (e.key === 'Escape' && state.settingsOpen) {
      e.preventDefault()
      closeSettings()
      return
    }
    if (state.settingsOpen) return
    const tag = (e.target && e.target.tagName) || ''
    if (tag === 'INPUT' || tag === 'TEXTAREA' || tag === 'SELECT') return
    if (!state.deck) return
    if (e.key === 'ArrowLeft' || e.key === 'ArrowUp' || e.key === 'PageUp') {
      e.preventDefault()
      void goToSlide(state.currentSlide - 1)
    } else if (e.key === 'ArrowRight' || e.key === 'ArrowDown' || e.key === 'PageDown') {
      e.preventDefault()
      void goToSlide(state.currentSlide + 1)
    } else if (e.key === 'Home') {
      e.preventDefault()
      void goToSlide(1)
    } else if (e.key === 'End') {
      e.preventDefault()
      void goToSlide(state.deck.slideCount)
    } else if (e.code === 'Space' && !e.repeat && hasPrevForSlide(state.currentSlide)) {
      e.preventDefault()
      state.comparePeek = true
      renderCompareOverlay()
    } else if (e.key === 'Escape') {
      if (state.settingsOpen) {
        closeSettings()
        return
      }
      if (state.restorePickMode) {
        state.restorePickMode = false
        renderCompareOverlay()
        return
      }
      if (state.compareMode) {
        state.compareMode = false
        renderCompareOverlay()
      }
      closeComposer()
    } else if (e.key === 'r' || e.key === 'R') {
      void openDeck(state.deck.deckPath, true)
    }
  })

  document.addEventListener('keyup', (e) => {
    if (e.code === 'Space' && state.comparePeek) {
      state.comparePeek = false
      renderCompareOverlay()
    }
  })

  bridge.on('deck.stale', (payload) => {
    if (state.deck && payload.deckPath.toLowerCase() === state.deck.deckPath.toLowerCase()) {
      state.stale = true
      renderHeaderMeta()
      if (state.autoRefresh) {
        if (state.autoRefreshTimer) clearTimeout(state.autoRefreshTimer)
        state.autoRefreshTimer = setTimeout(() => {
          state.autoRefreshTimer = null
          if (!state.deck || state.deck.deckPath.toLowerCase() !== payload.deckPath.toLowerCase()) return
          if (!el.composer.hidden) {
            state.pendingAutoRefresh = true
            showToast('检测到 PPT 已更新，保存或关闭当前批注后将自动刷新', 3000)
            return
          }
          if (!state.busy) {
            void openDeck(state.deck.deckPath, true, { silent: true })
          }
        }, 900)
      } else {
        showToast('检测到 PPT 文件已修改，点右上角「重渲染」即可查看最新画面', 3800)
      }
    }
  })

  bridge.on('comments.updated', (payload) => {
    if (state.deck && payload.deckPath.toLowerCase() === state.deck.deckPath.toLowerCase()) {
      state.deck.commentsDoc = payload.commentsDoc
      renderHeaderMeta()
      renderMarkers()
      renderFilmstrip()
      renderCommentsList()
    }
  })

  // ===== Settings Modal Controller =====
  function formatBytes(bytes) {
    const b = Number(bytes || 0)
    if (b < 1024) return `${b} B`
    if (b < 1024 * 1024) return `${(b / 1024).toFixed(1)} KB`
    return `${(b / (1024 * 1024)).toFixed(2)} MB`
  }

  function setSettingsTab(tab) {
    state.settingsTab = tab
    if (el.settingsNav) {
      for (const btn of el.settingsNav.querySelectorAll('.settings-nav-item')) {
        btn.classList.toggle('active', btn.dataset.tab === tab)
      }
    }
    for (const key of ['guide', 'ui', 'mcp', 'data', 'about']) {
      const panel = $(`settings-panel-${key}`)
      if (panel) panel.classList.toggle('active', key === tab)
    }
  }

  function syncSettingsUiControls() {
    const curTheme = window.pptReviewTheme ? window.pptReviewTheme.get() : 'system'
    if (el.prefThemeSeg) {
      for (const btn of el.prefThemeSeg.querySelectorAll('.seg-btn')) {
        btn.classList.toggle('active', btn.dataset.theme === curTheme)
      }
    }
    if (el.prefDensitySeg) {
      for (const btn of el.prefDensitySeg.querySelectorAll('.seg-btn')) {
        btn.classList.toggle('active', btn.dataset.density === state.density)
      }
    }
    if (el.prefEngineSelect) el.prefEngineSelect.value = state.engine
    if (el.prefAiScopeSelect) el.prefAiScopeSelect.value = state.aiScope
    if (el.prefAutoRefresh) el.prefAutoRefresh.checked = state.autoRefresh
    if (el.prefShowResolved) el.prefShowResolved.checked = state.showResolved
  }

  function renderIntegrationsList(list) {
    if (!el.settingsMcpList) return
    el.settingsMcpList.innerHTML = ''
    for (const item of list || []) {
      const row = document.createElement('div')
      row.className = 'integration-item'

      const main = document.createElement('div')
      main.className = 'integration-main'
      const titleRow = document.createElement('div')
      titleRow.className = 'integration-title-row'

      const dot = document.createElement('span')
      dot.className = `status-dot${item.installed ? ' installed' : ''}`
      const title = document.createElement('span')
      title.className = 'settings-row-title'
      title.textContent = item.name
      const pill = document.createElement('span')
      pill.className = `meta-pill${item.installed ? ' meta-pill-green' : ''}`
      pill.textContent = item.installed ? '已安装' : '未配置'
      titleRow.append(dot, title, pill)

      const desc = document.createElement('div')
      desc.className = 'settings-row-desc'
      desc.textContent = item.description

      const cfg = document.createElement('div')
      cfg.className = 'settings-row-desc mono-text'
      cfg.textContent = item.configPath

      main.append(titleRow, desc, cfg)

      const btns = document.createElement('div')
      btns.className = 'row-btns'

      const btnInstall = document.createElement('button')
      btnInstall.type = 'button'
      btnInstall.className = item.installed ? 'btn btn-xs' : 'btn btn-xs btn-primary'
      btnInstall.textContent = item.installed ? '重新同步' : '一键安装'
      btnInstall.addEventListener('click', async () => {
        btnInstall.disabled = true
        btnInstall.textContent = '处理中…'
        try {
          const res = await bridge.request('settings.mcpInstall', { id: item.id }, { timeoutMs: 60_000 })
          showToast(res.message || '安装完成', 3200)
          if (res.integrations) renderIntegrationsList(res.integrations)
        } catch (err) {
          showToast(`安装失败：${err.message || err}`, 4200)
          btnInstall.disabled = false
          btnInstall.textContent = item.installed ? '重新同步' : '一键安装'
        }
      })
      btns.appendChild(btnInstall)

      if (item.installed) {
        const btnUninst = document.createElement('button')
        btnUninst.type = 'button'
        btnUninst.className = 'btn btn-xs btn-danger-outline'
        btnUninst.textContent = '卸载'
        btnUninst.addEventListener('click', async () => {
          if (!window.confirm(`确认卸载「${item.name}」吗？`)) return
          btnUninst.disabled = true
          btnUninst.textContent = '卸载中…'
          try {
            const res = await bridge.request('settings.mcpUninstall', { id: item.id }, { timeoutMs: 40_000 })
            showToast(res.message || '已卸载', 3000)
            if (res.integrations) renderIntegrationsList(res.integrations)
          } catch (err) {
            showToast(`卸载失败：${err.message || err}`, 4000)
            btnUninst.disabled = false
            btnUninst.textContent = '卸载'
          }
        })
        btns.appendChild(btnUninst)
      }

      row.append(main, btns)
      el.settingsMcpList.appendChild(row)
    }
  }

  function renderDataAndPaths(data) {
    if (!data) return
    const u = data.usage || {}
    if (el.usageCacheVal) el.usageCacheVal.textContent = formatBytes(u.cache?.bytes || 0)
    if (el.usageCacheSub) el.usageCacheSub.textContent = `${u.cache?.files || 0} 个缓存文件，清理后下次按需重建`
    if (el.usageHistoryVal) el.usageHistoryVal.textContent = formatBytes(u.history?.bytes || 0)
    if (el.usageHistorySub) {
      const deckCount = (u.history?.decks || []).length
      el.usageHistorySub.textContent = `${deckCount} 份 PPT · 每份最多存 ${u.history?.maxPerDeck || 5} 版老版本`
    }
    if (el.usageRecentVal) el.usageRecentVal.textContent = `${u.recentCount || 0} 项`

    if (el.settingsHistoryDecks) {
      el.settingsHistoryDecks.innerHTML = ''
      const hDecks = u.history?.decks || []
      if (hDecks.length === 0) {
        const empty = document.createElement('div')
        empty.className = 'settings-loading'
        empty.textContent = '暂无已保存的历史版本快照（打开并修改 PPT 后会自动留存，最多 5 版）'
        el.settingsHistoryDecks.appendChild(empty)
      } else {
        for (const hd of hDecks) {
          const row = document.createElement('div')
          row.className = 'settings-row'
          const left = document.createElement('div')
          left.style.minWidth = '0'
          const t = document.createElement('div')
          t.className = 'settings-row-title'
          t.textContent = `${hd.deckName}（${hd.snapshotCount} 个快照 · ${formatBytes(hd.bytes)}）`
          const d = document.createElement('div')
          d.className = 'settings-row-desc mono-text'
          d.textContent = hd.deckPath
          left.append(t, d)

          const btnDel = document.createElement('button')
          btnDel.type = 'button'
          btnDel.className = 'btn btn-xs btn-danger-outline'
          btnDel.textContent = '清除此 PPT 快照'
          btnDel.addEventListener('click', async () => {
            if (!window.confirm(`确认清除「${hd.deckName}」的全部历史版本快照吗？（不会删除原 PPT 文件）`)) return
            await bridge.request('settings.clearDeckHistory', { deckPath: hd.deckPath })
            showToast(`已清除 ${hd.deckName} 的历史快照`)
            if (state.deck && state.deck.deckPath.toLowerCase() === hd.deckPath.toLowerCase()) {
              state.historySnapshots = []
              state.restorePickMode = false
              renderCompareOverlay()
            }
            void loadSettingsData()
          })
          row.append(left, btnDel)
          el.settingsHistoryDecks.appendChild(row)
        }
      }
    }

    if (el.settingsPathsList && data.paths) {
      el.settingsPathsList.innerHTML = ''
      const p = data.paths
      const rows = [
        { label: '程序安装目录', value: p.appDir },
        { label: '历史老版本快照目录（每份最多 5 版）', value: p.historyDir },
        { label: '幻灯片渲染缓存目录', value: p.cacheDir },
        { label: '配置文件 (state.json)', value: p.stateFile },
        { label: '正版 PowerPoint 插件目录', value: p.officeAddinDir },
        { label: 'Orca 侧边栏插件目录', value: p.orcaPluginDir },
        { label: '内嵌 / 系统 officecli 引擎', value: p.officeCliPath || '未检测到 officecli' }
      ]
      if (state.deck && state.deck.commentsPath) {
        rows.unshift({ label: '当前 PPT 批注 JSON', value: state.deck.commentsPath })
      }
      for (const r of rows) {
        const row = document.createElement('div')
        row.className = 'settings-row'
        const left = document.createElement('div')
        left.style.minWidth = '0'
        const t = document.createElement('div')
        t.className = 'settings-row-title'
        t.textContent = r.label
        const v = document.createElement('div')
        v.className = 'settings-row-desc mono-text'
        v.textContent = r.value
        left.append(t, v)

        const btns = document.createElement('div')
        btns.className = 'row-btns'
        if (r.value && !r.value.startsWith('未检测')) {
          const btnCopy = document.createElement('button')
          btnCopy.type = 'button'
          btnCopy.className = 'btn btn-xs btn-ghost'
          btnCopy.textContent = '复制'
          btnCopy.addEventListener('click', async () => {
            const ok = await copyText(r.value)
            showToast(ok ? '已复制路径' : '复制失败')
          })
          const btnOpen = document.createElement('button')
          btnOpen.type = 'button'
          btnOpen.className = 'btn btn-xs'
          btnOpen.textContent = '打开位置'
          btnOpen.addEventListener('click', () => {
            void bridge.request('settings.openPath', { targetPath: r.value })
          })
          btns.append(btnCopy, btnOpen)
        }
        row.append(left, btns)
        el.settingsPathsList.appendChild(row)
      }
    }
  }

  async function loadSettingsData() {
    try {
      const data = await bridge.request('settings.info')
      state.settingsData = data
      const app = data.app || {}
      const verText = `v${app.version || '0.4.0'}`
      if (el.settingsVerPill) el.settingsVerPill.textContent = verText
      if (el.aboutVersion) el.aboutVersion.textContent = verText
      if (el.aboutAuthor) el.aboutAuthor.textContent = `${app.author || 'JinSunny0908'} · ${app.license || 'MIT'} 开源协议`
      if (el.aboutGithubUrl) el.aboutGithubUrl.textContent = app.githubUrl || 'https://github.com/JinSunny0908/ppt-review'
      if (el.aboutEnv) {
        el.aboutEnv.textContent = `Node ${app.nodeVersion || '—'} · ${app.platform || '—'} · officecli (${app.officeCliSource || 'none'})`
      }
      if (el.settingsMcpSnippet) {
        el.settingsMcpSnippet.textContent = JSON.stringify(
          {
            mcpServers: {
              'ppt-review': {
                command: 'ppt-review-mcp',
                args: []
              }
            }
          },
          null,
          2
        )
      }
      renderIntegrationsList(data.integrations || [])
      renderDataAndPaths(data)
    } catch (err) {
      showToast(`加载设置信息失败：${err.message || err}`, 3500)
    }
  }

  function openSettings(tab = 'guide') {
    state.settingsOpen = true
    if (el.settingsModal) el.settingsModal.hidden = false
    setSettingsTab(tab)
    syncSettingsUiControls()
    void loadSettingsData()
  }

  function closeSettings() {
    state.settingsOpen = false
    if (el.settingsModal) el.settingsModal.hidden = true
  }

  if (el.btnOpenSettings) el.btnOpenSettings.addEventListener('click', () => openSettings(state.settingsTab || 'guide'))
  if (el.btnCloseSettings) el.btnCloseSettings.addEventListener('click', closeSettings)
  if (el.settingsModal) {
    el.settingsModal.addEventListener('click', (e) => {
      if (e.target === el.settingsModal) closeSettings()
    })
  }
  if (el.settingsNav) {
    el.settingsNav.addEventListener('click', (e) => {
      const btn = e.target.closest('.settings-nav-item')
      if (!btn || !btn.dataset.tab) return
      setSettingsTab(btn.dataset.tab)
    })
  }
  if (el.prefThemeSeg) {
    el.prefThemeSeg.addEventListener('click', (e) => {
      const btn = e.target.closest('.seg-btn')
      if (!btn || !btn.dataset.theme) return
      if (window.pptReviewTheme) window.pptReviewTheme.set(btn.dataset.theme)
      syncSettingsUiControls()
      showToast(`已切换外观：${btn.textContent}`)
    })
  }
  if (el.prefDensitySeg) {
    el.prefDensitySeg.addEventListener('click', (e) => {
      const btn = e.target.closest('.seg-btn')
      if (!btn || !btn.dataset.density) return
      state.density = applyDensity(btn.dataset.density)
      syncSettingsUiControls()
      scheduleLayout()
    })
  }
  if (el.prefEngineSelect) {
    el.prefEngineSelect.addEventListener('change', async () => {
      const next = el.prefEngineSelect.value === 'powerpoint-com' ? 'powerpoint-com' : 'officecli'
      state.engine = next
      el.engineSelect.value = next
      try {
        await bridge.request('settings.setEngine', { engine: next })
        showToast(`默认渲染引擎已设为 ${next === 'officecli' ? 'officecli' : 'PowerPoint COM'}`)
      } catch {}
    })
  }
  if (el.prefAiScopeSelect) {
    el.prefAiScopeSelect.addEventListener('change', () => {
      state.aiScope = el.prefAiScopeSelect.value || 'comments'
      savePref(AI_SCOPE_KEY, state.aiScope)
      if (el.aiScopeSelect) el.aiScopeSelect.value = state.aiScope
      renderHeaderMeta()
      showToast('已更新默认「复制给 AI」范围')
    })
  }
  if (el.prefAutoRefresh) {
    el.prefAutoRefresh.addEventListener('change', () => {
      state.autoRefresh = el.prefAutoRefresh.checked
      savePref(AUTO_REFRESH_KEY, state.autoRefresh ? '1' : '0')
      if (el.chkAutoRefresh) el.chkAutoRefresh.checked = state.autoRefresh
    })
  }
  if (el.prefShowResolved) {
    el.prefShowResolved.addEventListener('change', () => {
      state.showResolved = el.prefShowResolved.checked
      savePref(SHOW_RESOLVED_KEY, state.showResolved ? '1' : '0')
      if (el.chkShowResolved) el.chkShowResolved.checked = state.showResolved
      renderMarkers()
      renderCommentsList()
    })
  }
  if (el.btnRefreshMcp) el.btnRefreshMcp.addEventListener('click', () => void loadSettingsData())
  if (el.btnRefreshData) el.btnRefreshData.addEventListener('click', () => void loadSettingsData())
  if (el.btnCopyMcpSnippet) {
    el.btnCopyMcpSnippet.addEventListener('click', async () => {
      const ok = await copyText(el.settingsMcpSnippet ? el.settingsMcpSnippet.textContent : '')
      showToast(ok ? '已复制通用 stdio MCP 配置 JSON' : '复制失败')
    })
  }
  if (el.btnClearCache) {
    el.btnClearCache.addEventListener('click', async () => {
      if (!window.confirm('确认清理所有幻灯片渲染缓存吗？（不会删除 PPT、批注或历史快照，下次打开自动重建）')) return
      const res = await bridge.request('settings.clearCache')
      showToast(`已清理 ${res.removedEntries || 0} 个渲染缓存目录`)
      void loadSettingsData()
    })
  }
  if (el.btnClearHistory) {
    el.btnClearHistory.addEventListener('click', async () => {
      if (!window.confirm('确认清空全部 PPT 的历史老版本快照吗？（不会删除原 PPT 文件和批注 JSON）')) return
      const res = await bridge.request('settings.clearHistory')
      state.historySnapshots = []
      state.historyContentCache.clear()
      state.restorePickMode = false
      renderCompareOverlay()
      showToast(`已清空 ${res.removedDecks || 0} 份 PPT 的历史版本快照`)
      void loadSettingsData()
    })
  }
  if (el.btnClearRecent) {
    el.btnClearRecent.addEventListener('click', async () => {
      await bridge.request('settings.clearRecent')
      showToast('已清空最近打开记录')
      void refreshWorkspaceDecks(false)
      void loadSettingsData()
    })
  }
  if (el.btnOpenAuthor) {
    el.btnOpenAuthor.addEventListener('click', () => {
      const url = state.settingsData?.app?.authorUrl || 'https://github.com/JinSunny0908'
      void bridge.request('settings.openUrl', { url })
    })
  }
  if (el.btnOpenGithub) {
    el.btnOpenGithub.addEventListener('click', () => {
      const url = state.settingsData?.app?.githubUrl || 'https://github.com/JinSunny0908/ppt-review'
      void bridge.request('settings.openUrl', { url })
    })
  }
  if (el.btnCopyGithub) {
    el.btnCopyGithub.addEventListener('click', async () => {
      const url = state.settingsData?.app?.githubUrl || 'https://github.com/JinSunny0908/ppt-review'
      const ok = await copyText(url)
      showToast(ok ? '已复制 GitHub 仓库地址' : '复制失败')
    })
  }
  if (el.btnCheckUpdate) {
    el.btnCheckUpdate.addEventListener('click', async () => {
      el.btnCheckUpdate.disabled = true
      el.btnCheckUpdate.textContent = '检查中…'
      try {
        const res = await bridge.request('settings.checkUpdate', {}, { timeoutMs: 15_000 })
        if (el.updateResultBox) {
          el.updateResultBox.hidden = false
          el.updateResultBox.innerHTML = ''
          const head = document.createElement('div')
          head.className = 'settings-sec-head'
          const msg = document.createElement('strong')
          if (res.error) {
            msg.textContent = `检查更新失败：${res.error}`
          } else if (res.hasUpdate) {
            msg.textContent = `🎉 发现新版本 v${res.latestVersion}（当前 v${res.currentVersion}）`
          } else {
            msg.textContent = `✅ 当前已是最新版本 v${res.currentVersion}${res.latestVersion ? `（GitHub 最新 v${res.latestVersion}）` : ''}`
          }
          head.appendChild(msg)
          const btnGo = document.createElement('button')
          btnGo.type = 'button'
          btnGo.className = res.hasUpdate ? 'btn btn-xs btn-primary' : 'btn btn-xs'
          btnGo.textContent = res.hasUpdate ? '前往下载新版' : '查看 Releases'
          btnGo.addEventListener('click', () => {
            void bridge.request('settings.openUrl', { url: res.downloadUrl || res.releaseUrl })
          })
          head.appendChild(btnGo)
          el.updateResultBox.appendChild(head)

          if (res.releaseNotes) {
            const notes = document.createElement('div')
            notes.className = 'update-notes'
            notes.textContent = res.releaseNotes
            el.updateResultBox.appendChild(notes)
          }
        }
      } catch (err) {
        showToast(`检查更新失败：${err.message || err}`, 3500)
      } finally {
        el.btnCheckUpdate.disabled = false
        el.btnCheckUpdate.textContent = '检查更新'
      }
    })
  }

  bridge.onHostEvent('workspace.changed', () => {
    void refreshWorkspaceDecks(false)
  })

  void refreshWorkspaceDecks(true)
})()
