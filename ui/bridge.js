(() => {
  'use strict'

  function sanitizeJson(value) {
    if (value === undefined) return undefined
    return JSON.parse(JSON.stringify(value))
  }

  function createOrcaBridge() {
    return {
      host: 'orca',
      request(name, input, options) {
        const cleanInput = sanitizeJson(input)
        if (options !== undefined) {
          return window.orca.plugin.request(name, cleanInput, options)
        }
        if (cleanInput !== undefined) {
          return window.orca.plugin.request(name, cleanInput)
        }
        return window.orca.plugin.request(name)
      },
      on(event, handler) {
        return window.orca.plugin.on(event, handler)
      },
      onHostEvent(event, handler) {
        if (typeof window.orca.on === 'function') {
          return window.orca.on(event, handler)
        }
        return { dispose() {} }
      }
    }
  }

  const THEME_STORAGE_KEY = 'pptReview.theme'
  let themeMq = null

  function getSavedThemePref() {
    try {
      const v = localStorage.getItem(THEME_STORAGE_KEY)
      if (v === 'dark' || v === 'light' || v === 'system') return v
    } catch {}
    return 'system'
  }

  function applyThemePreference(pref) {
    const mode = pref === 'dark' || pref === 'light' ? pref : 'system'
    try {
      localStorage.setItem(THEME_STORAGE_KEY, mode)
    } catch {}
    if (!themeMq && window.matchMedia) {
      themeMq = window.matchMedia('(prefers-color-scheme: dark)')
      if (typeof themeMq.addEventListener === 'function') {
        themeMq.addEventListener('change', () => {
          if (getSavedThemePref() === 'system') applyThemePreference('system')
        })
      }
    }
    const dark = mode === 'dark' ? true : mode === 'light' ? false : Boolean(themeMq && themeMq.matches)
    document.documentElement.classList.toggle('dark', dark)
    document.documentElement.classList.toggle('light', !dark)
    return mode
  }

  function applyStandaloneTheme() {
    applyThemePreference(getSavedThemePref())
  }

  window.pptReviewTheme = {
    get: getSavedThemePref,
    set: applyThemePreference
  }

  function createWebView2Bridge() {
    applyStandaloneTheme()

    let nextId = 1
    const pending = new Map()
    const listeners = new Map()

    window.chrome.webview.addEventListener('message', (ev) => {
      let msg = ev.data
      if (typeof msg === 'string') {
        try {
          msg = JSON.parse(msg)
        } catch {
          return
        }
      }
      if (!msg || typeof msg !== 'object') return

      if (msg.type === 'res' && pending.has(msg.id)) {
        const entry = pending.get(msg.id)
        pending.delete(msg.id)
        clearTimeout(entry.timer)
        if (msg.ok) {
          entry.resolve(msg.output)
        } else {
          entry.reject(new Error(msg.error || '请求失败'))
        }
        return
      }

      if (msg.type === 'event' && typeof msg.event === 'string') {
        const set = listeners.get(msg.event)
        if (!set) return
        for (const fn of set) {
          try {
            fn(msg.payload)
          } catch {}
        }
      }
    })

    return {
      host: 'webview2',
      request(name, input, options) {
        return new Promise((resolve, reject) => {
          const id = `r-${nextId++}`
          const timeoutMs = (options && options.timeoutMs) || 30_000
          const timer = setTimeout(() => {
            pending.delete(id)
            reject(new Error(`请求超时 (${name})`))
          }, timeoutMs)
          pending.set(id, { resolve, reject, timer })
          window.chrome.webview.postMessage(
            JSON.stringify({ type: 'req', id, name, input: input === undefined ? null : input })
          )
        })
      },
      on(event, handler) {
        if (!listeners.has(event)) listeners.set(event, new Set())
        listeners.get(event).add(handler)
        return {
          dispose() {
            listeners.get(event)?.delete(handler)
          }
        }
      },
      onHostEvent() {
        return { dispose() {} }
      }
    }
  }

  function createUnavailableBridge() {
    applyStandaloneTheme()
    return {
      host: 'none',
      request() {
        return Promise.reject(new Error('未检测到 Orca 或桌面 WebView2 宿主通道'))
      },
      on() {
        return { dispose() {} }
      },
      onHostEvent() {
        return { dispose() {} }
      }
    }
  }

  if (typeof window.orca !== 'undefined' && window.orca && window.orca.plugin) {
    window.pptReviewBridge = createOrcaBridge()
  } else if (typeof window.chrome !== 'undefined' && window.chrome && window.chrome.webview) {
    window.pptReviewBridge = createWebView2Bridge()
  } else {
    window.pptReviewBridge = createUnavailableBridge()
  }
})()
