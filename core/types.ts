export type CommentKind = 'pin' | 'box' | 'slide'
export type CommentStatus = 'open' | 'resolved'
export type CommentCategory = '文案' | '排版' | '视觉' | '数据' | '删减' | '恢复' | '其他'
export type CommentSource = 'manual' | 'powerpoint-comment' | 'powerpoint-note' | 'restore-from-history'
export type PromptScope = 'comments' | 'notes' | 'all'
export type RenderEnginePreference = 'auto' | 'officecli' | 'powerpoint-com'
export type RendererKind = 'officecli-html' | 'powerpoint-com' | 'image-folder'
export type ThemePreference = 'system' | 'dark' | 'light'

export interface RestoreSourceRef {
  snapshotId: string
  snapshotLabel: string
  snapshotPptxPath: string
  sourceSlide: number
  shapeName?: string
  textSnippet?: string
}

export interface DeckSnapshotSummary {
  id: string
  label: string
  savedAt: string
  mtimeMs: number
  size: number
  sha1: string
  slideCount: number
  slideSize: DeckSize
  renderer: RendererKind
  contentFormat: 'html' | 'image'
  sharedCss?: string
  pptxPath: string
  isCurrent: boolean
  slides: SlideMeta[]
}

export interface SlideShapeBox {
  name: string
  x: number
  y: number
  w: number
  h: number
  text: string
}

export interface SlideMeta {
  index: number
  title: string
  notes: string
  file: string
  thumbFile: string
  shapes: SlideShapeBox[]
}

export interface DeckSize {
  width: number
  height: number
  aspectRatio: string
  designWidthPt?: number
  designHeightPt?: number
}

export interface CommentTarget {
  shapeName: string
  textSnippet: string
  box: {
    x: number
    y: number
    w: number
    h: number
  }
}

export interface PptComment {
  id: string
  slide: number
  kind: CommentKind
  x?: number
  y?: number
  w?: number
  h?: number
  category: CommentCategory
  text: string
  target?: CommentTarget
  restoreFrom?: RestoreSourceRef
  source?: CommentSource
  author?: string
  externalId?: string
  status: CommentStatus
  createdAt: string
  updatedAt: string
}

export interface PptSpeakerNote {
  id: string
  slide: number
  text: string
  source: 'powerpoint-note' | 'manual'
  externalId?: string
  status: CommentStatus
  createdAt: string
  updatedAt: string
}

export interface PptCommentsSummary {
  total: number
  open: number
  resolved: number
}

export interface PptCommentsDocument {
  schemaVersion: 1
  deckPath: string
  deckName: string
  commentsPath: string
  slideCount: number
  slideSize: DeckSize
  updatedAt: string
  summary: PptCommentsSummary
  notesSummary: PptCommentsSummary
  comments: PptComment[]
  notes: PptSpeakerNote[]
}

export interface DeckDiscoveryItem {
  path: string
  name: string
  source: 'workspace' | 'recent'
  workspaceName?: string
  relativePath?: string
  mtimeMs?: number
}

export interface OpenDeckResult {
  deckPath: string
  deckName: string
  commentsPath: string
  cacheDir: string
  renderer: RendererKind
  contentFormat: 'html' | 'image'
  sharedCss?: string
  fromCache: boolean
  slideCount: number
  slideSize: DeckSize
  slides: SlideMeta[]
  commentsDoc: PptCommentsDocument
  mtimeMs: number
  historySnapshots?: DeckSnapshotSummary[]
}

export interface SlideImageResult {
  slideIndex: number
  kind: 'full' | 'thumb'
  format: 'html' | 'image'
  dataUrl?: string
  htmlChunk?: string
  chunkIndex?: number
  totalChunks?: number
  mime: string
  bytes: number
}

export interface WorkspaceDecksResult {
  focusedWorkspacePath: string | null
  focusedWorkspaceName: string | null
  initialDeckPath: string | null
  lastDeckPath: string | null
  preferredEngine: RenderEnginePreference
  hasOfficeCli: boolean
  officeCliSource: 'env' | 'embedded' | 'system' | 'none'
  decks: DeckDiscoveryItem[]
}
