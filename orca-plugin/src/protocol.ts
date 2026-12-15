import type {
  CommentCategory,
  CommentKind,
  CommentStatus,
  CommentTarget,
  DeckDiscoveryItem,
  OpenDeckResult,
  PptCommentsDocument,
  RenderEnginePreference,
  SlideImageResult
} from './types'

export {}

declare module 'orca' {
  interface PluginRequests {
    'workspace.decks': {
      output: {
        focusedWorkspacePath: string | null
        focusedWorkspaceName: string | null
        lastDeckPath: string | null
        preferredEngine: RenderEnginePreference
        hasOfficeCli: boolean
        officeCliSource: 'env' | 'embedded' | 'system' | 'none'
        decks: DeckDiscoveryItem[]
      }
    }
    'deck.pick': {
      input?: { mode?: 'file' | 'folder' }
      output: { path: string | null; cancelled: boolean }
    }
    'deck.open': {
      input: { deckPath: string; force?: boolean; engine?: RenderEnginePreference }
      output: OpenDeckResult
    }
    'slide.image': {
      input: {
        deckPath: string
        slideIndex: number
        kind?: 'full' | 'thumb'
        engine?: RenderEnginePreference
        chunkIndex?: number
      }
      output: SlideImageResult
    }
    'comments.add': {
      input: {
        deckPath: string
        slide: number
        kind: CommentKind
        x?: number
        y?: number
        w?: number
        h?: number
        category?: CommentCategory
        text: string
        target?: CommentTarget
      }
      output: { commentsDoc: PptCommentsDocument; addedId: string }
    }
    'comments.update': {
      input: {
        deckPath: string
        id: string
        text?: string
        category?: CommentCategory
        status?: CommentStatus
      }
      output: { commentsDoc: PptCommentsDocument }
    }
    'comments.delete': {
      input: { deckPath: string; id: string }
      output: { commentsDoc: PptCommentsDocument }
    }
    'comments.clearResolved': {
      input: { deckPath: string }
      output: { commentsDoc: PptCommentsDocument; removed: number }
    }
    'comments.aiPrompt': {
      input: { deckPath: string; includeResolved?: boolean }
      output: { prompt: string; openCount: number; commentsPath: string }
    }
    'deck.reveal': {
      input: { targetPath: string }
      output: { ok: boolean }
    }
  }

  interface PluginPanelEvents {
    'deck.stale': { deckPath: string; mtimeMs: number }
    'comments.updated': { deckPath: string; commentsDoc: PptCommentsDocument }
    'workspace.decksChanged': { focusedWorkspacePath: string | null }
  }
}
