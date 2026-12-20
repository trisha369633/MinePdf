import { useCallback, useEffect, useRef, useState } from 'react'
import { createPortal } from 'react-dom'
import {
  ArrowDown,
  ArrowLeft,
  ArrowRight,
  Bookmark,
  BookmarkCheck,
  Check,
  ChevronLeft,
  ChevronRight,
  Circle,
  Copy,
  Download,
  Eye,
  EyeOff,
  FileText,
  GripVertical,
  Hand,
  Highlighter,
  Maximize,
  MessageSquareText,
  Minimize,
  MoreHorizontal,
  PanelLeft,
  Pen,
  Redo2,
  RotateCw,
  Search,
  Smile,
  Square,
  StickyNote,
  Strikethrough,
  Trash2,
  Underline,
  Undo2,
  X,
  ZoomIn,
  ZoomOut,
  Eraser,
} from 'lucide-react'
import type { LucideIcon } from 'lucide-react'
import { renderAsync } from 'docx-preview'
import {
  GlobalWorkerOptions,
  getDocument,
  RenderingCancelledException,
  TextLayer,
} from 'pdfjs-dist'
import type { PDFDocumentProxy, PDFPageProxy, RenderTask } from 'pdfjs-dist'
import pdfWorkerUrl from 'pdfjs-dist/build/pdf.worker.min.mjs?url'
import {
  loadPresentation,
  renderSlideToElement,
  renderSlideThumbnail,
} from 'pptx-viewer'
import type { LoadedPresentation, Slide } from 'pptx-viewer'
import {
  getAnnotationsForDocument,
  getDocumentBlob,
  getReadingProgress,
  replaceAnnotationsForContent,
  saveReadingProgress,
} from '../storage'
import type { AnnotationKind, AnnotationRecord, DocumentRecord } from '../storage'
import AnnotationLayer from './AnnotationLayer'
import {
  contentIdFor,
  initialToolSettings,
  isReaderAnnotation,
  pageNumberFromContentId,
} from './types'
import { useClickOutside } from '../hooks/useClickOutside'
import { MusicControl } from '../components/MusicControl'
import { ThemeSwitcher, type Theme } from '../components/ThemeSwitcher'
import type {
  AnnotationGeometry,
  ReaderAnnotation,
  ReaderPoint,
  ReaderTool,
  ToolSettings,
} from './types'
import './reader.css'

GlobalWorkerOptions.workerSrc = pdfWorkerUrl

type ReaderPopover = 'more' | 'tools' | 'settings' | 'search' | 'bookmarks' | 'stickers' | null
type StickerCategory = 'emoji' | 'stickers'
type SaveState = 'loading' | 'saved' | 'saving' | 'failed'
type SearchHit = { contentId: string; excerpt: string }
type DockEdge = 'top' | 'bottom' | 'left' | 'right'
type DockOrientation = 'horizontal' | 'vertical'
type DockState = {
  left: number
  top: number
  edge: DockEdge
  orientation: DockOrientation
}
type NoteDraft = {
  contentId: string
  kind: 'text-note' | 'sticky-note'
  x: number
  y: number
  annotation?: ReaderAnnotation
}
type SelectionDraft = {
  contentId: string
  text: string
  rects: Array<{ x: number; y: number; width: number; height: number }>
}
type ReaderProps = {
  document: DocumentRecord
  theme: Theme
  onClose: () => void
  onDownload: (document: DocumentRecord) => void
  onRename: (document: DocumentRecord, baseName: string) => Promise<DocumentRecord>
  onThemeChange: (theme: Theme) => void
}

const palette = [
  '#f5cc39',
  '#6ca9e9',
  '#63ba84',
  '#f08c9b',
  '#f19a55',
  '#a77ce5',
  '#df5c5c',
  '#1c2028',
  '#ffffff',
]

function dockEdgeForPosition(left: number, top: number, width: number, height: number): DockEdge {
  const viewportWidth = window.innerWidth
  const viewportHeight = window.innerHeight
  const centerX = left + width / 2
  const centerY = top + height / 2
  if (centerX <= viewportWidth * 0.2) return 'left'
  if (centerX >= viewportWidth * 0.8) return 'right'
  return centerY < viewportHeight / 2 ? 'top' : 'bottom'
}

function orientationForEdge(edge: DockEdge): DockOrientation {
  return edge === 'left' || edge === 'right' ? 'vertical' : 'horizontal'
}

function readDockState(): DockState | null {
  try {
    const stored = localStorage.getItem('minepdf-reader-dock-position')
    if (!stored) return null
    const parsed = JSON.parse(stored) as Partial<DockState>
    if (typeof parsed.left === 'number' && typeof parsed.top === 'number') {
      const edge = parsed.edge === 'top' || parsed.edge === 'bottom' ||
        parsed.edge === 'left' || parsed.edge === 'right'
        ? parsed.edge
        : dockEdgeForPosition(parsed.left, parsed.top, 360, 44)
      return {
        left: parsed.left,
        top: parsed.top,
        edge,
        orientation: parsed.orientation === 'vertical' || parsed.orientation === 'horizontal'
          ? parsed.orientation
          : orientationForEdge(edge),
      }
    }
  } catch (error) {
    console.error('Could not read the saved reader dock position.', error)
  }
  return null
}

function clampDockState(state: DockState, width: number, height: number): DockState {
  const margin = 8
  return {
    ...state,
    left: Math.min(window.innerWidth - width - margin, Math.max(margin, state.left)),
    top: Math.min(window.innerHeight - height - margin, Math.max(margin, state.top)),
  }
}

function snapDockState(
  edge: DockEdge,
  left: number,
  top: number,
  width: number,
  height: number,
): DockState {
  const margin = 8
  const maxLeft = Math.max(margin, window.innerWidth - width - margin)
  const maxTop = Math.max(margin, window.innerHeight - height - margin)
  const centerX = left + width / 2
  const centerY = top + height / 2
  const snappedLeft = edge === 'left'
    ? margin
    : edge === 'right'
      ? maxLeft
      : Math.min(maxLeft, Math.max(margin, centerX - width / 2))
  const snappedTop = edge === 'top'
    ? margin
    : edge === 'bottom'
      ? maxTop
      : Math.min(maxTop, Math.max(margin, centerY - height / 2))
  return {
    left: snappedLeft,
    top: snappedTop,
    edge,
    orientation: orientationForEdge(edge),
  }
}

const tools: Array<{ id: ReaderTool; label: string; icon: LucideIcon }> = [
  { id: 'hand', label: 'Hand / select', icon: Hand },
  { id: 'highlighter', label: 'Highlighter', icon: Highlighter },
  { id: 'pencil', label: 'Pencil', icon: Pen },
  { id: 'eraser', label: 'Eraser', icon: Eraser },
]

const emojiItems = [
  { symbol: '⭐', label: 'Star' },
  { symbol: '❤️', label: 'Heart' },
  { symbol: '🔥', label: 'Fire' },
  { symbol: '✅', label: 'Check' },
  { symbol: '❌', label: 'Cross' },
  { symbol: '💡', label: 'Idea' },
  { symbol: '📌', label: 'Pin' },
  { symbol: '⚠️', label: 'Important' },
  { symbol: '❓', label: 'Question' },
  { symbol: '🎯', label: 'Focus' },
  { symbol: '📚', label: 'Study' },
  { symbol: '✨', label: 'Sparkles' },
]

const stickerItems = [
  { symbol: '➡️', label: 'Right arrow' },
  { symbol: '⬅️', label: 'Left arrow' },
  { symbol: '⬆️', label: 'Up arrow' },
  { symbol: '⬇️', label: 'Down arrow' },
  { symbol: '↪️', label: 'Curved arrow' },
  { symbol: '👍', label: 'Thumbs up' },
  { symbol: '❤️', label: 'Love reaction' },
  { symbol: '😆', label: 'Laugh reaction' },
  { symbol: '😮', label: 'Wow reaction' },
  { symbol: '😢', label: 'Sad reaction' },
  { symbol: '✅', label: 'Check badge' },
  { symbol: '❌', label: 'Cross badge' },
  { symbol: '🌟', label: 'Star tag' },
  { symbol: '🟨', label: 'Highlight tag' },
]

const secondaryTools: Array<{ id: ReaderTool; label: string; icon: LucideIcon }> = [
  { id: 'underline', label: 'Underline', icon: Underline },
  { id: 'strikethrough', label: 'Strikethrough', icon: Strikethrough },
  { id: 'text-note', label: 'Text note', icon: MessageSquareText },
  { id: 'sticky-note', label: 'Sticky note', icon: StickyNote },
  { id: 'rectangle', label: 'Rectangle', icon: Square },
  { id: 'ellipse', label: 'Circle', icon: Circle },
  { id: 'arrow', label: 'Arrow', icon: ArrowRight },
  { id: 'line', label: 'Straight line', icon: ArrowDown },
]

function readToolSettings(): ToolSettings {
  try {
    const stored: unknown = JSON.parse(localStorage.getItem('minepdf-reader-tools') ?? 'null')
    if (!stored || typeof stored !== 'object') return initialToolSettings
    const value = stored as Partial<ToolSettings>
    return {
      color: typeof value.color === 'string' ? value.color : initialToolSettings.color,
      thickness: typeof value.thickness === 'number' ? Math.min(20, Math.max(1, value.thickness)) : initialToolSettings.thickness,
      highlighterThickness: typeof value.highlighterThickness === 'number'
        ? Math.min(24, Math.max(4, value.highlighterThickness))
        : initialToolSettings.highlighterThickness,
      opacity: typeof value.opacity === 'number' ? Math.min(0.9, Math.max(0.1, value.opacity)) : initialToolSettings.opacity,
      eraserSize: typeof value.eraserSize === 'number' ? Math.min(80, Math.max(8, value.eraserSize)) : initialToolSettings.eraserSize,
      fingerDrawing: value.fingerDrawing !== false,
    }
  } catch (error) {
    console.error('Could not read saved annotation tool settings.', error)
    return initialToolSettings
  }
}

function asReaderAnnotation(annotation: AnnotationRecord): ReaderAnnotation | null {
  return isReaderAnnotation(annotation) ? annotation : null
}

function getContentId(document: DocumentRecord, pageNumber: number) {
  return contentIdFor(document.fileType, pageNumber)
}

function extractPptxText(value: unknown, seen = new WeakSet<object>()): string[] {
  if (typeof value === 'string') return [value]
  if (typeof value !== 'object' || value === null || seen.has(value)) return []
  seen.add(value)
  if (Array.isArray(value)) return value.flatMap((item) => extractPptxText(item, seen))
  if (value instanceof Map) return [...value.values()].flatMap((item) => extractPptxText(item, seen))
  return Object.values(value).flatMap((item) => extractPptxText(item, seen))
}

function formatKind(document: DocumentRecord) {
  if (document.fileType === 'image') return 'Image'
  if (document.fileType === 'pptx') return 'PowerPoint'
  if (document.fileType === 'docx') return 'Word document'
  return 'PDF'
}

function documentBaseName(document: DocumentRecord) {
  return document.displayName.slice(0, -document.extension.length)
}

function makeAnnotation(
  document: DocumentRecord,
  contentId: string,
  kind: AnnotationKind,
  payload: AnnotationGeometry,
  existing?: ReaderAnnotation,
): ReaderAnnotation {
  const now = Date.now()
  return {
    id: existing?.id ?? crypto.randomUUID(),
    documentId: document.id,
    documentType: document.fileType,
    contentId,
    kind,
    payload: { ...payload },
    createdAt: existing?.createdAt ?? now,
    updatedAt: now,
  }
}

function PDFPage({
  page,
  pageNumber,
  zoom,
  rotation,
  contentId,
  annotations,
  tool,
  settings,
  showAnnotations,
  searchQuery,
  onCommit,
  onRemove,
  onCreateNote,
  onEditNote,
  onError,
}: {
  page: PDFPageProxy
  pageNumber: number
  zoom: number
  rotation: number
  contentId: string
  annotations: ReaderAnnotation[]
  tool: ReaderTool
  settings: ToolSettings
  showAnnotations: boolean
  searchQuery: string
  onCommit: (
    kind: AnnotationKind,
    payload: AnnotationGeometry,
    existing?: ReaderAnnotation,
    targetContentId?: string,
  ) => void
  onRemove: (id: string) => void
  onCreateNote: (point: ReaderPoint, kind: 'text-note' | 'sticky-note') => void
  onEditNote: (annotation: ReaderAnnotation) => void
  onError: (message: string) => void
}) {
  const canvasRef = useRef<HTMLCanvasElement>(null)
  const textLayerRef = useRef<HTMLDivElement>(null)
  const [dimensions, setDimensions] = useState<{ width: number; height: number } | null>(null)

  useEffect(() => {
    let active = true
    let renderTask: RenderTask | null = null
    let textLayer: TextLayer | null = null
    const canvas = canvasRef.current
    const textContainer = textLayerRef.current
    if (!canvas || !textContainer) return

    textContainer.replaceChildren()
    const viewport = page.getViewport({ scale: zoom, rotation })
    const pixelRatio = Math.min(window.devicePixelRatio || 1, 2)
    canvas.width = Math.ceil(viewport.width * pixelRatio)
    canvas.height = Math.ceil(viewport.height * pixelRatio)
    canvas.style.width = `${viewport.width}px`
    canvas.style.height = `${viewport.height}px`
    setDimensions({ width: viewport.width, height: viewport.height })

    const renderPage = async () => {
      try {
        renderTask = page.render({
          canvas,
          viewport,
          transform: pixelRatio === 1 ? undefined : [pixelRatio, 0, 0, pixelRatio, 0, 0],
          background: '#ffffff',
        })
        const renderPromise = renderTask.promise
        void renderPromise.catch(() => undefined)
        const textContent = await page.getTextContent()
        if (!active) return
        textLayer = new TextLayer({
          textContentSource: textContent,
          container: textContainer,
          viewport,
        })
        await Promise.all([renderPromise, textLayer.render()])
        if (searchQuery.trim()) {
          const query = searchQuery.trim().toLocaleLowerCase()
          for (const span of textContainer.querySelectorAll('span')) {
            if (span.textContent?.toLocaleLowerCase().includes(query)) {
              span.classList.add('reader-search-hit')
            }
          }
        }
      } catch (error) {
        if (active && !(error instanceof RenderingCancelledException)) {
          console.error(`Could not render PDF page ${pageNumber}.`, error)
          onError(`Could not render PDF page ${pageNumber}.`)
        }
      }
    }

    void renderPage()
    return () => {
      active = false
      renderTask?.cancel()
      textLayer?.cancel()
      textContainer.replaceChildren()
    }
  }, [onError, page, pageNumber, rotation, searchQuery, zoom])

  return (
    <div
      className="reader-pdf-sheet"
      style={dimensions ? { width: dimensions.width, height: dimensions.height } : undefined}
    >
      <canvas ref={canvasRef} aria-label={`PDF page ${pageNumber}`} />
      <div className="textLayer reader-pdf-text-layer" ref={textLayerRef} />
      {dimensions && (
        <AnnotationLayer
          contentId={contentId}
          annotations={annotations}
          tool={tool}
          settings={settings}
          showAnnotations={showAnnotations}
          onCommit={onCommit}
          onRemove={onRemove}
          onCreateNote={onCreateNote}
          onEditNote={onEditNote}
        />
      )}
    </div>
  )
}

function PPTXPage({
  presentation,
  pageNumber,
  zoom,
  contentId,
  annotations,
  tool,
  settings,
  showAnnotations,
  onCommit,
  onRemove,
  onCreateNote,
  onEditNote,
  onError,
}: {
  presentation: LoadedPresentation
  pageNumber: number
  zoom: number
  contentId: string
  annotations: ReaderAnnotation[]
  tool: ReaderTool
  settings: ToolSettings
  showAnnotations: boolean
  onCommit: (
    kind: AnnotationKind,
    payload: AnnotationGeometry,
    existing?: ReaderAnnotation,
    targetContentId?: string,
  ) => void
  onRemove: (id: string) => void
  onCreateNote: (point: ReaderPoint, kind: 'text-note' | 'sticky-note') => void
  onEditNote: (annotation: ReaderAnnotation) => void
  onError: (message: string) => void
}) {
  const mountRef = useRef<HTMLDivElement>(null)
  const width = Math.round(presentation.slideSize.width * zoom)
  const height = Math.round(presentation.slideSize.height * zoom)

  useEffect(() => {
    const mount = mountRef.current
    if (!mount) return
    try {
      renderSlideToElement(presentation, pageNumber - 1, mount, { width, height })
    } catch (error) {
      console.error(`Could not render PowerPoint slide ${pageNumber}.`, error)
      onError(`Could not render slide ${pageNumber}.`)
    }
    return () => mount.replaceChildren()
  }, [height, onError, pageNumber, presentation, width])

  return (
    <div
      className="reader-pptx-page reader-page-item"
      data-reader-content-id={contentId}
      data-reader-page-number={pageNumber}
      data-page-number={pageNumber}
      style={{ width, height }}
    >
      <div className="reader-pptx-slide" ref={mountRef} />
      <AnnotationLayer
        contentId={contentId}
        annotations={annotations}
        tool={tool}
        settings={settings}
        showAnnotations={showAnnotations}
        onCommit={onCommit}
        onRemove={onRemove}
        onCreateNote={onCreateNote}
        onEditNote={onEditNote}
      />
    </div>
  )
}

function PDFThumbnail({
  document,
  pageNumber,
  pdf,
  active,
  onClick,
}: {
  document: DocumentRecord
  pageNumber: number
  pdf: PDFDocumentProxy
  active: boolean
  onClick: () => void
}) {
  const buttonRef = useRef<HTMLButtonElement>(null)
  const canvasRef = useRef<HTMLCanvasElement>(null)
  const [loaded, setLoaded] = useState(false)

  useEffect(() => {
    const button = buttonRef.current
    const canvas = canvasRef.current
    if (!button || !canvas || loaded) return
    let activeRequest = true
    let renderTask: RenderTask | null = null
    const renderThumbnail = async () => {
      try {
        const page = await pdf.getPage(pageNumber)
        if (!activeRequest) return
        const viewport = page.getViewport({ scale: 0.17 })
        canvas.width = Math.ceil(viewport.width)
        canvas.height = Math.ceil(viewport.height)
        renderTask = page.render({ canvas, viewport, background: '#ffffff' })
        await renderTask.promise
        if (activeRequest) setLoaded(true)
      } catch (error) {
        if (activeRequest && !(error instanceof RenderingCancelledException)) {
          console.error(`Could not create the thumbnail for page ${pageNumber}.`, error)
        }
      }
    }
    const observer = new IntersectionObserver((entries) => {
      if (entries.some((entry) => entry.isIntersecting)) {
        void renderThumbnail()
        observer.disconnect()
      }
    }, { rootMargin: '120px' })
    observer.observe(button)
    return () => {
      activeRequest = false
      observer.disconnect()
      renderTask?.cancel()
    }
  }, [document.id, loaded, pageNumber, pdf])

  return (
    <button
      ref={buttonRef}
      className={`reader-thumbnail ${active ? 'active' : ''}`}
      onClick={onClick}
      aria-current={active ? 'page' : undefined}
      aria-label={`Go to page ${pageNumber}`}
    >
      <span className="reader-thumbnail-art">
        <canvas ref={canvasRef} />
        {!loaded && <FileText size={22} aria-hidden="true" />}
      </span>
      <span>Page {pageNumber}</span>
    </button>
  )
}

function PptxThumbnail({
  slide,
  index,
  presentation,
  active,
  onClick,
}: {
  slide: Slide
  index: number
  presentation: LoadedPresentation
  active: boolean
  onClick: () => void
}) {
  const wrapperRef = useRef<HTMLSpanElement>(null)

  useEffect(() => {
    const wrapper = wrapperRef.current
    if (!wrapper || wrapper.childElementCount) return
    let active = true
    const render = () => {
      if (!active || wrapper.childElementCount) return
      wrapper.append(renderSlideThumbnail(slide, presentation.slideSize, 170))
    }
    const observer = new IntersectionObserver((entries) => {
      if (entries.some((entry) => entry.isIntersecting)) {
        render()
        observer.disconnect()
      }
    }, { rootMargin: '120px' })
    observer.observe(wrapper)
    return () => {
      active = false
      observer.disconnect()
      wrapper.replaceChildren()
    }
  }, [index, presentation, slide])

  return (
    <button
      className={`reader-thumbnail ${active ? 'active' : ''}`}
      onClick={onClick}
      aria-current={active ? 'page' : undefined}
      aria-label={`Go to slide ${index + 1}`}
    >
      <span className="reader-thumbnail-art" ref={wrapperRef} />
      <span>Slide {index + 1}</span>
    </button>
  )
}

export default function DocumentReader({
  document: initialDocument,
  theme,
  onClose,
  onDownload,
  onRename,
  onThemeChange,
}: ReaderProps) {
  const document = initialDocument
  const [blob, setBlob] = useState<Blob | null>(null)
  const [pdf, setPdf] = useState<PDFDocumentProxy | null>(null)
  const [pdfPages, setPdfPages] = useState<PDFPageProxy[]>([])
  const [pptx, setPptx] = useState<LoadedPresentation | null>(null)
  const [docxPages, setDocxPages] = useState<HTMLElement[]>([])
  const [imageUrl, setImageUrl] = useState('')
  const [imageSize, setImageSize] = useState({ width: 0, height: 0 })
  const [isLoading, setIsLoading] = useState(true)
  const [loadError, setLoadError] = useState('')
  const [renderError, setRenderError] = useState('')
  const [pageNumber, setPageNumber] = useState(1)
  const [zoom, setZoom] = useState(1)
  const [rotation, setRotation] = useState(0)
  const [bookmarks, setBookmarks] = useState<string[]>([])
  const [annotationsByPage, setAnnotationsByPage] = useState<Record<string, ReaderAnnotation[]>>({})
  const [saveState, setSaveState] = useState<SaveState>('loading')
  const [settings, setSettings] = useState<ToolSettings>(readToolSettings)
  const [tool, setTool] = useState<ReaderTool>('hand')
  const [showAnnotations, setShowAnnotations] = useState(true)
  const [thumbnailsOpen, setThumbnailsOpen] = useState(false)
  const [openPopover, setOpenPopover] = useState<ReaderPopover>(null)
  const [stickerCategory, setStickerCategory] = useState<StickerCategory>('emoji')
  const [searchQuery, setSearchQuery] = useState('')
  const [searchHits, setSearchHits] = useState<SearchHit[]>([])
  const [searchIndex, setSearchIndex] = useState(0)
  const [searchMessage, setSearchMessage] = useState('')
  const [isSearching, setIsSearching] = useState(false)
  const [selection, setSelection] = useState<SelectionDraft | null>(null)
  const [noteEditor, setNoteEditor] = useState<NoteDraft | null>(null)
  const [noteTitle, setNoteTitle] = useState('')
  const [noteText, setNoteText] = useState('')
  const [noteColor, setNoteColor] = useState('#fff3b0')
  const [clearConfirmation, setClearConfirmation] = useState(false)
  const [focusMode, setFocusMode] = useState(false)
  const [renameMode, setRenameMode] = useState(false)
  const [renameDraft, setRenameDraft] = useState('')
  const [isFullscreen, setIsFullscreen] = useState(false)
  const [headerHidden, setHeaderHidden] = useState(false)
  const [dockState, setDockState] = useState<DockState | null>(readDockState)
  const [progressReady, setProgressReady] = useState(false)
  const [historyAvailability, setHistoryAvailability] = useState({
    contentId: '',
    canUndo: false,
    canRedo: false,
  })
  const [stageWidth, setStageWidth] = useState(0)
  const [stageHeight, setStageHeight] = useState(0)
  const readerRef = useRef<HTMLDivElement>(null)
  const readerPopoverRef = useClickOutside<HTMLDivElement>(
    'reader-popovers',
    openPopover !== null,
    () => setOpenPopover(null),
    (target) => target instanceof Element && Boolean(
      target.closest(
        '.reader-menu-anchor, .reader-tool-button, .reader-search-panel, .reader-bookmark-panel, .reader-sticker-popover',
      ),
    ),
  )
  const setReaderRootRef = useCallback((element: HTMLDivElement | null) => {
    readerRef.current = element
    readerPopoverRef.current = element
  }, [readerPopoverRef])
  const stageRef = useRef<HTMLDivElement>(null)
  const dockRef = useRef<HTMLDivElement>(null)
  const docxMountRef = useRef<HTMLDivElement>(null)
  const fileInputRef = useRef<HTMLInputElement>(null)
  const annotationRef = useRef<Record<string, ReaderAnnotation[]>>({})
  const imageUrlRef = useRef('')
  const pointerMapRef = useRef(new Map<number, { x: number; y: number }>())
  const pinchRef = useRef<{
    distance: number
    midpoint: { x: number; y: number }
    zoom: number
    liveZoom: number
    scrollLeft: number
    scrollTop: number
    wrapper: HTMLElement
  } | null>(null)
  const panRef = useRef<{
    pointerId: number
    x: number
    y: number
    scrollLeft: number
    scrollTop: number
  } | null>(null)
  const dragRef = useRef<{ pointerId: number; offsetX: number; offsetY: number } | null>(null)
  const lastScrollTopRef = useRef(0)
  const historyReadyRef = useRef(false)
  const skipHistoryRef = useRef(false)
  const zoomRef = useRef(zoom)
  const historyRef = useRef<{ past: Map<string, ReaderAnnotation[][]>; future: Map<string, ReaderAnnotation[][]> }>({
    past: new Map(),
    future: new Map(),
  })
  const saveVersionRef = useRef(0)

  useEffect(() => {
    const clamp = () => {
      const dock = dockRef.current
      if (!dock) return
      const bounds = dock.getBoundingClientRect()
      setDockState((current) => {
        if (!current) return null
        const next = clampDockState(current, bounds.width, bounds.height)
        return next.left === current.left && next.top === current.top ? current : next
      })
    }
    window.addEventListener('resize', clamp)
    return () => window.removeEventListener('resize', clamp)
  }, [])

  useEffect(() => {
    const dock = dockRef.current
    if (!dock || !dockState) return
    const bounds = dock.getBoundingClientRect()
    const next = clampDockState(dockState, bounds.width, bounds.height)
    if (next.left !== dockState.left || next.top !== dockState.top) {
      setDockState(next)
    }
  }, [dockState])
  const updateZoom = useCallback((value: number) => {
    zoomRef.current = value
    setZoom(value)
  }, [])

  const pageCount = pdf?.numPages ?? pptx?.slides.length ?? (document.fileType === 'docx' ? docxPages.length : 1)
  const contentId = getContentId(document, pageNumber)
  const isBookmarked = bookmarks.includes(contentId)
  const canUndo = historyAvailability.contentId === contentId && historyAvailability.canUndo
  const canRedo = historyAvailability.contentId === contentId && historyAvailability.canRedo

  const syncHistoryAvailability = useCallback((targetContentId: string) => {
    setHistoryAvailability({
      contentId: targetContentId,
      canUndo: (historyRef.current.past.get(targetContentId)?.length ?? 0) > 0,
      canRedo: (historyRef.current.future.get(targetContentId)?.length ?? 0) > 0,
    })
  }, [])
  const setPageFromObservation = useCallback((page: number) => {
    setPageNumber(page)
    syncHistoryAvailability(getContentId(document, page))
  }, [document, syncHistoryAvailability])

  const reportRenderError = useCallback((message: string) => {
    setRenderError(message)
  }, [])
  const togglePopover = (name: Exclude<ReaderPopover, null>) => {
    setOpenPopover((current) => current === name ? null : name)
  }
  const activateTool = (nextTool: ReaderTool) => {
    if (tool === nextTool && (nextTool === 'pencil' || nextTool === 'highlighter' || nextTool === 'eraser')) {
      togglePopover('settings')
      return
    }
    setTool(nextTool)
    setOpenPopover(null)
  }

  useEffect(() => {
    let active = true

    Promise.all([
      getDocumentBlob(initialDocument.id),
      getReadingProgress(initialDocument.id),
      getAnnotationsForDocument(initialDocument.id),
    ])
      .then(([savedBlob, progress, savedAnnotations]) => {
        if (!active) return
        if (savedBlob.size !== initialDocument.size) {
          throw new Error('The saved original file is incomplete or corrupted.')
        }
        if (initialDocument.fileType === 'image') {
          imageUrlRef.current = URL.createObjectURL(savedBlob)
          setImageUrl(imageUrlRef.current)
        }
        const grouped: Record<string, ReaderAnnotation[]> = {}
        for (const stored of savedAnnotations) {
          const annotation = asReaderAnnotation(stored)
          if (annotation) grouped[annotation.contentId] = [...(grouped[annotation.contentId] ?? []), annotation]
        }
        annotationRef.current = grouped
        setAnnotationsByPage(grouped)
        setBlob(savedBlob)
        setPageNumber(pageNumberFromContentId(progress?.contentId))
        updateZoom(Math.min(3, Math.max(0.5, progress?.zoom ?? 1)))
        setRotation(progress?.rotation ?? 0)
        setBookmarks(progress?.bookmarks ?? [])
        setSaveState('saved')
        setProgressReady(true)
      })
      .catch((error: unknown) => {
        if (!active) return
        console.error('Could not load the saved document for reading.', error)
        setLoadError(error instanceof Error ? error.message : 'Could not open this document.')
      })
      .finally(() => {
        if (active) setIsLoading(false)
      })

    return () => {
      active = false
    }
  }, [initialDocument.fileType, initialDocument.id, initialDocument.size, updateZoom])

  useEffect(() => {
    if (!blob || document.fileType !== 'pdf') return
    let active = true
    let loadingTask: ReturnType<typeof getDocument> | null = null
    void blob.arrayBuffer().then((data) => {
      if (!active) return
      loadingTask = getDocument({ data })
      return loadingTask.promise
        .then(async (loadedPdf) => {
          const pages = await Promise.all(
            Array.from({ length: loadedPdf.numPages }, (_, index) => loadedPdf.getPage(index + 1)),
          )
          if (active) {
            setPdf(loadedPdf)
            setPdfPages(pages)
          }
        })
        .catch((error: unknown) => {
          if (!active) return
          console.error('Could not parse the saved document as a PDF.', error)
          setLoadError('This PDF could not be opened. It may be damaged or protected.')
        })
    }).catch((error: unknown) => {
      if (!active) return
      console.error('Could not read the saved PDF data from local storage.', error)
      setLoadError('The saved PDF data could not be read.')
    })
    return () => {
      active = false
      if (loadingTask) void loadingTask.destroy()
    }
  }, [blob, document.fileType])

  useEffect(() => {
    if (!blob || document.fileType !== 'pptx') return
    let active = true
    let loaded: LoadedPresentation | null = null
    void blob.arrayBuffer()
      .then((data) => loadPresentation(data))
      .then((presentation) => {
        if (!active) {
          presentation.cleanup()
          return
        }
        loaded = presentation
        setPptx(presentation)
      })
      .catch((error: unknown) => {
        if (!active) return
        console.error('Could not parse the saved document as a PowerPoint presentation.', error)
        setLoadError('This PowerPoint file could not be opened. It may use unsupported or damaged content.')
      })
    return () => {
      active = false
      loaded?.cleanup()
    }
  }, [blob, document.fileType])

  useEffect(() => {
    const container = docxMountRef.current
    if (!blob || document.fileType !== 'docx' || !container) return
    let active = true
    container.replaceChildren()
    renderAsync(blob, container, container, {
      className: 'reader-docx',
      breakPages: true,
      ignoreLastRenderedPageBreak: false,
      useBase64URL: true,
      renderHeaders: true,
      renderFooters: true,
    })
      .then(() => {
        if (!active) return
        const wrapper = container.querySelector('.docx-wrapper')
        const pageElements = Array.from(
          container.querySelectorAll<HTMLElement>('.docx-wrapper > .docx, .docx-wrapper > section'),
        )
        const pages = pageElements.length
          ? pageElements
          : [wrapper instanceof HTMLElement ? wrapper : container]
        pages.forEach((page, index) => {
          page.classList.add('reader-docx-page', 'reader-page-item')
          page.dataset.readerContentId = contentIdFor(document.fileType, index + 1)
          page.dataset.readerPageNumber = String(index + 1)
          page.dataset.pageNumber = String(index + 1)
        })
        setDocxPages(pages)
      })
      .catch((error: unknown) => {
        if (!active) return
        console.error('Could not render the saved document as a Word document.', error)
        setLoadError('This Word document could not be rendered. Its original file is unchanged.')
      })
    return () => {
      active = false
      container.replaceChildren()
    }
  }, [blob, document.fileType])

  useEffect(() => () => {
    if (imageUrlRef.current) URL.revokeObjectURL(imageUrlRef.current)
  }, [])

  useEffect(() => {
    const observer = new ResizeObserver((entries) => {
      const bounds = entries[0]?.contentRect
      if (bounds) {
        setStageWidth(bounds.width)
        setStageHeight(bounds.height)
      }
    })
    if (stageRef.current) observer.observe(stageRef.current)
    return () => observer.disconnect()
  }, [])

  useEffect(() => {
    const routeState = window.history.state as
      | { minepdf?: true; readerDocument?: DocumentRecord; readerOverlay?: boolean }
      | null
    if (!historyReadyRef.current) {
      historyReadyRef.current = true
      window.history.replaceState(
        { ...routeState, minepdf: true, readerDocument: document, readerOverlay: false },
        '',
        window.location.href,
      )
      return
    }
    if (skipHistoryRef.current) {
      skipHistoryRef.current = false
      return
    }
    if (openPopover) {
      window.history.pushState(
        { ...routeState, minepdf: true, readerDocument: document, readerOverlay: true },
        '',
        window.location.href,
      )
    } else if (routeState?.readerOverlay) {
      window.history.replaceState(
        { ...routeState, minepdf: true, readerDocument: document, readerOverlay: false },
        '',
        window.location.href,
      )
    }
  }, [document, openPopover])

  useEffect(() => {
    const handlePopState = () => {
      skipHistoryRef.current = true
      setOpenPopover(null)
    }
    window.addEventListener('popstate', handlePopState)
    return () => window.removeEventListener('popstate', handlePopState)
  }, [])

  useEffect(() => {
    const stage = stageRef.current
    if (!stage) return
    const handleScroll = () => {
      const delta = stage.scrollTop - lastScrollTopRef.current
      if (delta > 8) setHeaderHidden(true)
      else if (delta < -8 || stage.scrollTop <= 10) setHeaderHidden(false)
      lastScrollTopRef.current = stage.scrollTop
    }
    lastScrollTopRef.current = stage.scrollTop
    stage.addEventListener('scroll', handleScroll, { passive: true })
    return () => stage.removeEventListener('scroll', handleScroll)
  }, [])

  useEffect(() => {
    const shell = readerRef.current
    const stage = stageRef.current
    if (!shell || !stage || document.fileType !== 'pdf') return

    const setClampedZoom = (value: number) => {
      const next = Math.min(3, Math.max(0.5, value))
      updateZoom(next)
      return next
    }
    const onWheel = (event: WheelEvent) => {
      if (!event.ctrlKey) return
      event.preventDefault()
      if (!stage.contains(event.target as Node)) return
      updateZoom(Math.min(3, Math.max(0.5, zoomRef.current * Math.exp(-event.deltaY * 0.002))))
    }
    const distanceBetween = (
      left: { x: number; y: number },
      right: { x: number; y: number },
    ) => Math.hypot(left.x - right.x, left.y - right.y)
    const midpointBetween = (
      left: { x: number; y: number },
      right: { x: number; y: number },
    ) => ({ x: (left.x + right.x) / 2, y: (left.y + right.y) / 2 })
    const activePageWrapper = () =>
      stage.querySelector<HTMLElement>(
        `.reader-page-item[data-reader-page-number="${pageNumber}"]`,
      )
    const onPointerDown = (event: PointerEvent) => {
      if (event.pointerType !== 'touch') return
      event.preventDefault()
      pointerMapRef.current.set(event.pointerId, { x: event.clientX, y: event.clientY })
      if (pointerMapRef.current.size === 1 && tool === 'hand') {
        panRef.current = {
          pointerId: event.pointerId,
          x: event.clientX,
          y: event.clientY,
          scrollLeft: stage.scrollLeft,
          scrollTop: stage.scrollTop,
        }
      }
      if (pointerMapRef.current.size === 2) {
        panRef.current = null
        window.dispatchEvent(new Event('reader-cancel-ink'))
        const [left, right] = Array.from(pointerMapRef.current.values())
        const wrapper = activePageWrapper()
        if (!wrapper) return
        pinchRef.current = {
          distance: distanceBetween(left, right),
          midpoint: midpointBetween(left, right),
          zoom: zoomRef.current,
          liveZoom: zoomRef.current,
          scrollLeft: stage.scrollLeft,
          scrollTop: stage.scrollTop,
          wrapper,
        }
        wrapper.style.willChange = 'transform'
        wrapper.style.transformOrigin = '0 0'
      }
    }
    const onPointerMove = (event: PointerEvent) => {
      if (event.pointerType !== 'touch') return
      const previous = pointerMapRef.current.get(event.pointerId)
      if (!previous) return
      event.preventDefault()
      pointerMapRef.current.set(event.pointerId, { x: event.clientX, y: event.clientY })
      const pan = panRef.current
      if (pointerMapRef.current.size === 1 && pan?.pointerId === event.pointerId) {
        stage.scrollLeft = pan.scrollLeft - (event.clientX - pan.x)
        stage.scrollTop = pan.scrollTop - (event.clientY - pan.y)
        return
      }
      if (pointerMapRef.current.size >= 2) {
        const pinch = pinchRef.current
        if (!pinch) return
        const [left, right] = Array.from(pointerMapRef.current.values())
        const midpoint = midpointBetween(left, right)
        const liveZoom = Math.min(
          3,
          Math.max(
            0.5,
            pinch.zoom * distanceBetween(left, right) / Math.max(1, pinch.distance),
          ),
        )
        pinch.liveZoom = liveZoom
        const scale = liveZoom / pinch.zoom
        const deltaX = midpoint.x - pinch.midpoint.x
        const deltaY = midpoint.y - pinch.midpoint.y
        pinch.wrapper.style.transform =
          `translate3d(${deltaX}px, ${deltaY}px, 0) scale(${scale})`
        stage.scrollLeft = pinch.scrollLeft - deltaX
        stage.scrollTop = pinch.scrollTop - deltaY
      }
    }
    const finishPointer = (event: PointerEvent) => {
      if (event.pointerType !== 'touch') return
      pointerMapRef.current.delete(event.pointerId)
      if (panRef.current?.pointerId === event.pointerId) panRef.current = null
      if (pointerMapRef.current.size < 2 && pinchRef.current) {
        const pinch = pinchRef.current
        const targetZoom = pinch.liveZoom
        pinch.wrapper.style.removeProperty('will-change')
        pinch.wrapper.style.removeProperty('transform-origin')
        window.requestAnimationFrame(() => {
          updateZoom(targetZoom)
          pinch.wrapper.style.removeProperty('transform')
        })
        pinchRef.current = null
      }
    }
    let gestureZoom = zoomRef.current
    const onGestureStart = (event: Event) => {
      event.preventDefault()
      gestureZoom = zoomRef.current
    }
    const onGestureChange = (event: Event) => {
      event.preventDefault()
      const scale = (event as Event & { scale?: number }).scale
      if (typeof scale === 'number') setClampedZoom(gestureZoom * scale)
    }

    shell.addEventListener('wheel', onWheel, { passive: false, capture: true })
    stage.addEventListener('pointerdown', onPointerDown, { passive: false, capture: true })
    stage.addEventListener('pointermove', onPointerMove, { passive: false, capture: true })
    stage.addEventListener('pointerup', finishPointer, { capture: true })
    stage.addEventListener('pointercancel', finishPointer, { capture: true })
    shell.addEventListener('gesturestart', onGestureStart, { passive: false })
    shell.addEventListener('gesturechange', onGestureChange, { passive: false })
    return () => {
      shell.removeEventListener('wheel', onWheel, true)
      stage.removeEventListener('pointerdown', onPointerDown, true)
      stage.removeEventListener('pointermove', onPointerMove, true)
      stage.removeEventListener('pointerup', finishPointer, true)
      stage.removeEventListener('pointercancel', finishPointer, true)
      shell.removeEventListener('gesturestart', onGestureStart)
      shell.removeEventListener('gesturechange', onGestureChange)
    }
  }, [document.fileType, pageNumber, tool, updateZoom])

  useEffect(() => {
    if (!['pdf', 'pptx', 'docx'].includes(document.fileType)) return
    const root = stageRef.current
    if (!root) return
    let updateFrame = 0
    const observer = new IntersectionObserver((entries) => {
      const visible = entries
        .filter((entry) => entry.isIntersecting)
        .sort((left, right) => {
          const rootBounds = root.getBoundingClientRect()
          const center = rootBounds.top + rootBounds.height / 2
          return Math.abs(left.boundingClientRect.top + left.boundingClientRect.height / 2 - center) -
            Math.abs(right.boundingClientRect.top + right.boundingClientRect.height / 2 - center)
        })[0]
      const target = visible?.target
      if (!(target instanceof HTMLElement)) return
      const number = Number(target.dataset.readerPageNumber)
      if (number > 0 && number !== pageNumber) {
        window.cancelAnimationFrame(updateFrame)
        updateFrame = window.requestAnimationFrame(() => setPageFromObservation(number))
      }
    }, { root, threshold: [0.2, 0.35, 0.55] })
    for (const page of root.querySelectorAll('.reader-page-item')) observer.observe(page)
    return () => {
      observer.disconnect()
      window.cancelAnimationFrame(updateFrame)
    }
  }, [document.fileType, pageNumber, pdfPages, pptx, docxPages, setPageFromObservation])

  useEffect(() => {
    try {
      localStorage.setItem('minepdf-reader-tools', JSON.stringify(settings))
    } catch (error) {
      console.error('Could not save annotation tool settings.', error)
    }
  }, [settings])

  useEffect(() => {
    if (!progressReady || isLoading || !blob) return
    const timeout = window.setTimeout(() => {
      const version = ++saveVersionRef.current
      setSaveState('saving')
      saveReadingProgress(
        document.id,
        contentId,
        pageNumber,
        bookmarks,
        zoom,
        rotation,
      )
        .then(() => {
          if (version === saveVersionRef.current) setSaveState('saved')
        })
        .catch((error: unknown) => {
          console.error('Could not save reading progress.', error)
          if (version === saveVersionRef.current) setSaveState('failed')
        })
    }, 450)
    return () => window.clearTimeout(timeout)
  }, [blob, bookmarks, contentId, document.id, isLoading, pageNumber, progressReady, rotation, zoom])

  useEffect(() => {
    const onFullscreenChange = () => setIsFullscreen(Boolean(window.document.fullscreenElement))
    window.document.addEventListener('fullscreenchange', onFullscreenChange)
    return () => window.document.removeEventListener('fullscreenchange', onFullscreenChange)
  }, [])

  const persistAnnotations = useCallback(async (targetContentId: string, next: ReaderAnnotation[]) => {
    const version = ++saveVersionRef.current
    setSaveState('saving')
    try {
      await replaceAnnotationsForContent(document.id, targetContentId, next)
      if (version === saveVersionRef.current) setSaveState('saved')
    } catch (error) {
      console.error('Could not save document annotations.', error)
      if (version === saveVersionRef.current) setSaveState('failed')
    }
  }, [document.id])

  const setAnnotationsForPage = useCallback((
    targetContentId: string,
    next: ReaderAnnotation[],
    addHistory: boolean,
  ) => {
    const current = annotationRef.current[targetContentId] ?? []
    if (addHistory) {
      const past = historyRef.current.past.get(targetContentId) ?? []
      historyRef.current.past.set(targetContentId, [...past.slice(-49), current])
      historyRef.current.future.set(targetContentId, [])
    }
    const updated = { ...annotationRef.current, [targetContentId]: next }
    annotationRef.current = updated
    setAnnotationsByPage(updated)
    if (targetContentId === contentId) syncHistoryAvailability(targetContentId)
    void persistAnnotations(targetContentId, next)
  }, [contentId, persistAnnotations, syncHistoryAvailability])

  const commitAnnotation = useCallback((
    targetContentId: string,
    kind: AnnotationKind,
    payload: AnnotationGeometry,
    existing?: ReaderAnnotation,
  ) => {
    if (existing && existing.contentId !== targetContentId) {
      const source = annotationRef.current[existing.contentId] ?? []
      const destination = annotationRef.current[targetContentId] ?? []
      const annotation = makeAnnotation(document, targetContentId, kind, payload, existing)
      setAnnotationsForPage(
        existing.contentId,
        source.filter((item) => item.id !== existing.id),
        true,
      )
      setAnnotationsForPage(
        targetContentId,
        [...destination.filter((item) => item.id !== existing.id), annotation],
        true,
      )
      return
    }
    const current = annotationRef.current[targetContentId] ?? []
    const annotation = makeAnnotation(document, targetContentId, kind, payload, existing)
    const next = existing
      ? current.map((item) => item.id === existing.id ? annotation : item)
      : [...current, annotation]
    setAnnotationsForPage(targetContentId, next, true)
  }, [document, setAnnotationsForPage])

  const removeAnnotation = useCallback((targetContentId: string, id: string) => {
    const current = annotationRef.current[targetContentId] ?? []
    const next = current.filter((annotation) => annotation.id !== id)
    if (next.length !== current.length) setAnnotationsForPage(targetContentId, next, true)
  }, [setAnnotationsForPage])

  const undo = useCallback(() => {
    const past = historyRef.current.past.get(contentId) ?? []
    if (!past.length) return
    const previous = past[past.length - 1]
    const current = annotationRef.current[contentId] ?? []
    historyRef.current.past.set(contentId, past.slice(0, -1))
    historyRef.current.future.set(contentId, [current, ...(historyRef.current.future.get(contentId) ?? [])])
    setAnnotationsForPage(contentId, previous, false)
  }, [contentId, setAnnotationsForPage])

  const redo = useCallback(() => {
    const future = historyRef.current.future.get(contentId) ?? []
    if (!future.length) return
    const next = future[0]
    const current = annotationRef.current[contentId] ?? []
    historyRef.current.future.set(contentId, future.slice(1))
    historyRef.current.past.set(contentId, [...(historyRef.current.past.get(contentId) ?? []), current])
    setAnnotationsForPage(contentId, next, false)
  }, [contentId, setAnnotationsForPage])

  const clearCurrentAnnotations = () => {
    setClearConfirmation(false)
    setAnnotationsForPage(contentId, [], true)
  }

  const startNote = (
    targetContentId: string,
    point: ReaderPoint,
    kind: 'text-note' | 'sticky-note',
    annotation?: ReaderAnnotation,
  ) => {
    setNoteEditor({ contentId: targetContentId, kind, x: point.x, y: point.y, annotation })
    setNoteTitle(annotation?.payload.title ?? '')
    setNoteText(annotation?.payload.text ?? '')
    setNoteColor(typeof annotation?.payload.color === 'string' ? annotation.payload.color : '#fff3b0')
    setTool('hand')
  }

  const saveNote = (event: React.FormEvent<HTMLFormElement>) => {
    event.preventDefault()
    if (!noteEditor || !noteTitle.trim() || !noteText.trim()) return
    const payload: AnnotationGeometry = {
      x: noteEditor.x,
      y: noteEditor.y,
      title: noteTitle.trim(),
      text: noteText.trim(),
      color: noteColor,
      width: typeof noteEditor.annotation?.payload.width === 'number'
        ? noteEditor.annotation.payload.width
        : noteEditor.kind === 'sticky-note' ? 0.27 : 0.2,
      height: typeof noteEditor.annotation?.payload.height === 'number'
        ? noteEditor.annotation.payload.height
        : noteEditor.kind === 'sticky-note' ? 0.16 : 0.12,
    }
    commitAnnotation(noteEditor.contentId, noteEditor.kind, payload, noteEditor.annotation)
    setNoteEditor(null)
  }

  const onTextSelect = useCallback(() => {
    const activeSelection = window.getSelection()
    const text = activeSelection?.toString().trim()
    if (!activeSelection || !text || activeSelection.rangeCount === 0) return
    const range = activeSelection.getRangeAt(0)
    const anchor = activeSelection.anchorNode
    const page = anchor instanceof HTMLElement
      ? anchor.closest<HTMLElement>('[data-reader-content-id]')
      : anchor?.parentElement?.closest<HTMLElement>('[data-reader-content-id]')
    if (!page || !readerRef.current?.contains(page)) return
    const bounds = page.getBoundingClientRect()
    const rects = Array.from(range.getClientRects())
      .filter((rect) => rect.width > 0 && rect.height > 0)
      .map((rect) => ({
        x: Math.max(0, (rect.left - bounds.left) / bounds.width),
        y: Math.max(0, (rect.top - bounds.top) / bounds.height),
        width: Math.min(1, rect.width / bounds.width),
        height: Math.min(1, rect.height / bounds.height),
      }))
    if (!rects.length) return
    setSelection({ contentId: page.dataset.readerContentId ?? contentId, text, rects })
  }, [contentId])

  useEffect(() => {
    const handler = () => onTextSelect()
    window.document.addEventListener('mouseup', handler)
    window.document.addEventListener('touchend', handler)
    return () => {
      window.document.removeEventListener('mouseup', handler)
      window.document.removeEventListener('touchend', handler)
    }
  }, [onTextSelect])

  const addSelectionAnnotation = (kind: 'highlighter' | 'underline' | 'strikethrough') => {
    if (!selection) return
    commitAnnotation(selection.contentId, kind, {
      rects: selection.rects,
      text: selection.text,
      color: settings.color,
      thickness: settings.thickness,
      opacity: kind === 'highlighter' ? 0.35 : 1,
    })
    setSelection(null)
    window.getSelection()?.removeAllRanges()
  }

  const goToPage = useCallback((nextPage: number) => {
    const boundedPage = Math.min(pageCount || 1, Math.max(1, nextPage))
    setPageNumber(boundedPage)
    syncHistoryAvailability(getContentId(document, boundedPage))
    setSelection(null)
    stageRef.current
      ?.querySelector<HTMLElement>(`[data-reader-page-number="${boundedPage}"]`)
      ?.scrollIntoView({ block: 'start', behavior: 'smooth' })
  }, [document, pageCount, syncHistoryAvailability])

  const toggleBookmark = (targetContentId = contentId) => {
    setBookmarks((current) =>
      current.includes(targetContentId)
        ? current.filter((bookmark) => bookmark !== targetContentId)
        : [...current, targetContentId].sort((a, b) => pageNumberFromContentId(a) - pageNumberFromContentId(b)),
    )
  }

  const adjustZoom = useCallback((amount: number) => {
    updateZoom(Math.min(3, Math.max(0.5, Number((zoomRef.current + amount).toFixed(2)))))
  }, [updateZoom])

  const fitWidth = () => {
    const pageWidth = document.fileType === 'pdf'
      ? pdfPages[pageNumber - 1]?.getViewport({ scale: 1, rotation }).width ?? 0
      : document.fileType === 'pptx'
        ? pptx?.slideSize.width ?? 0
        : document.fileType === 'image'
          ? imageSize.width
          : 816
    if (pageWidth > 0 && stageWidth > 40) {
      updateZoom(Math.min(2.5, Math.max(0.5, (stageWidth - 48) / pageWidth)))
    }
  }

  const fitPage = () => {
    const pageWidth = document.fileType === 'pdf'
      ? pdfPages[pageNumber - 1]?.getViewport({ scale: 1, rotation }).width ?? 0
      : document.fileType === 'pptx'
        ? pptx?.slideSize.width ?? 0
        : document.fileType === 'image'
          ? imageSize.width
          : 816
    const pageHeight = document.fileType === 'pdf'
      ? pdfPages[pageNumber - 1]?.getViewport({ scale: 1, rotation }).height ?? 0
      : document.fileType === 'pptx'
        ? pptx?.slideSize.height ?? 0
        : document.fileType === 'image'
          ? imageSize.height
          : 1056
    if (pageWidth > 0 && pageHeight > 0 && stageWidth > 40 && stageHeight > 40) {
      updateZoom(Math.min(2.5, Math.max(0.5, Math.min((stageWidth - 48) / pageWidth, (stageHeight - 48) / pageHeight))))
    }
  }

  const runSearch = async (event: React.FormEvent<HTMLFormElement>) => {
    event.preventDefault()
    const query = searchQuery.trim().toLocaleLowerCase()
    setSearchHits([])
    setSearchMessage('')
    setSearchIndex(0)
    if (!query) return
    if (document.fileType === 'image') {
      setSearchMessage('Image search requires a local OCR engine, which is not enabled.')
      return
    }
    setIsSearching(true)
    try {
      const hits: SearchHit[] = []
      if (document.fileType === 'pdf' && pdf) {
        for (let index = 1; index <= pdf.numPages; index += 1) {
          const page = await pdf.getPage(index)
          const content = await page.getTextContent()
          const text = content.items
            .map((item) => ('str' in item ? item.str : ''))
            .join(' ')
          if (text.toLocaleLowerCase().includes(query)) {
            const matchIndex = text.toLocaleLowerCase().indexOf(query)
            hits.push({
              contentId: getContentId(document, index),
              excerpt: text.slice(Math.max(0, matchIndex - 48), matchIndex + query.length + 72).trim(),
            })
          }
        }
      } else if (document.fileType === 'pptx' && pptx) {
        pptx.slides.forEach((slide, index) => {
          const text = extractPptxText(slide.elements).join(' ').replace(/\s+/g, ' ').trim()
          if (text.toLocaleLowerCase().includes(query)) {
            const matchIndex = text.toLocaleLowerCase().indexOf(query)
            hits.push({
              contentId: getContentId(document, index + 1),
              excerpt: text.slice(Math.max(0, matchIndex - 48), matchIndex + query.length + 72).trim(),
            })
          }
        })
      } else if (document.fileType === 'docx') {
        docxPages.forEach((page, index) => {
          const text = page.textContent?.replace(/\s+/g, ' ').trim() ?? ''
          if (text.toLocaleLowerCase().includes(query)) {
            const matchIndex = text.toLocaleLowerCase().indexOf(query)
            hits.push({
              contentId: getContentId(document, index + 1),
              excerpt: text.slice(Math.max(0, matchIndex - 48), matchIndex + query.length + 72).trim(),
            })
          }
        })
      }
      setSearchHits(hits)
      setSearchMessage(hits.length ? '' : 'No matches found.')
      if (hits.length) goToPage(pageNumberFromContentId(hits[0].contentId))
    } catch (error) {
      console.error('Could not search this document.', error)
      setSearchMessage('Search could not complete for this document.')
    } finally {
      setIsSearching(false)
    }
  }

  const stepSearch = (step: number) => {
    if (!searchHits.length) return
    const next = (searchIndex + step + searchHits.length) % searchHits.length
    setSearchIndex(next)
    goToPage(pageNumberFromContentId(searchHits[next].contentId))
  }

  const copySelection = async () => {
    if (!selection) return
    try {
      await navigator.clipboard.writeText(selection.text)
      setSelection(null)
      window.getSelection()?.removeAllRanges()
    } catch (error) {
      console.error('Could not copy the selected text.', error)
      setRenderError('Clipboard access is unavailable. Select and copy the text directly.')
    }
  }

  const exportBackup = () => {
    const backup = {
      format: 'minepdf-annotations',
      version: 1,
      document: {
        id: document.id,
        originalFilename: document.originalFilename,
        fileType: document.fileType,
        size: document.size,
      },
      exportedAt: new Date().toISOString(),
      annotations: Object.values(annotationRef.current).flat(),
      progress: { contentId, bookmarks, zoom, rotation },
    }
    const url = URL.createObjectURL(new Blob([JSON.stringify(backup, null, 2)], { type: 'application/json' }))
    const link = window.document.createElement('a')
    link.href = url
    link.download = `${documentBaseName(document)}-minepdf-annotations.json`
    link.click()
    window.setTimeout(() => URL.revokeObjectURL(url), 1000)
    setOpenPopover(null)
  }

  const restoreBackup = async (file: File | undefined) => {
    if (!file) return
    try {
      const value: unknown = JSON.parse(await file.text())
      if (!value || typeof value !== 'object') throw new Error('The selected backup is not valid JSON.')
      const backup = value as { format?: unknown; document?: { id?: unknown }; annotations?: unknown }
      if (backup.format !== 'minepdf-annotations' || backup.document?.id !== document.id || !Array.isArray(backup.annotations)) {
        throw new Error('This backup does not belong to the currently open document.')
      }
      const grouped = new Map<string, ReaderAnnotation[]>()
      for (const raw of backup.annotations) {
        if (!raw || typeof raw !== 'object') continue
        const annotation = raw as AnnotationRecord
        if (annotation.documentId !== document.id || typeof annotation.contentId !== 'string' || !asReaderAnnotation(annotation)) continue
        grouped.set(annotation.contentId, [...(grouped.get(annotation.contentId) ?? []), annotation])
      }
      const next = { ...annotationRef.current }
      for (const [targetContentId, items] of grouped) {
        await replaceAnnotationsForContent(document.id, targetContentId, items)
        next[targetContentId] = items
      }
      annotationRef.current = next
      setAnnotationsByPage(next)
      setSaveState('saved')
      setOpenPopover(null)
    } catch (error) {
      console.error('Could not restore the annotation backup.', error)
      setRenderError(error instanceof Error ? error.message : 'Could not restore this backup.')
    } finally {
      if (fileInputRef.current) fileInputRef.current.value = ''
    }
  }

  const renameDocument = async (event: React.FormEvent<HTMLFormElement>) => {
    event.preventDefault()
    try {
      await onRename(document, renameDraft)
      setRenameMode(false)
    } catch (error) {
      console.error('Could not rename this document.', error)
      setRenderError(error instanceof Error ? error.message : 'Could not rename this document.')
    }
  }

  const toggleFullscreen = async () => {
    try {
      if (window.document.fullscreenElement) await window.document.exitFullscreen()
      else await readerRef.current?.requestFullscreen()
    } catch (error) {
      console.error('Could not toggle fullscreen mode.', error)
      setRenderError('Fullscreen mode is unavailable in this browser.')
    }
  }

  const openNoteFor = useCallback((
    targetContentId: string,
    point: ReaderPoint,
    kind: 'text-note' | 'sticky-note',
    annotation?: ReaderAnnotation,
  ) => {
    startNote(targetContentId, point, kind, annotation)
  }, [])

  useEffect(() => {
    const handleKeyDown = (event: KeyboardEvent) => {
      if (event.key === 'Escape') {
        if (openPopover) setOpenPopover(null)
        else if (noteEditor) setNoteEditor(null)
        else if (clearConfirmation) setClearConfirmation(false)
        else if (window.document.fullscreenElement) void window.document.exitFullscreen()
        else onClose()
        return
      }
      const target = event.target
      if (target instanceof HTMLElement && ['INPUT', 'TEXTAREA', 'SELECT'].includes(target.tagName)) return
      if ((event.metaKey || event.ctrlKey) && event.key.toLowerCase() === 'z') {
        event.preventDefault()
        if (event.shiftKey) redo()
        else undo()
      } else if ((event.metaKey || event.ctrlKey) && event.key.toLowerCase() === 'y') {
        event.preventDefault()
        redo()
      } else if (event.key === 'ArrowLeft') {
        goToPage(pageNumber - 1)
      } else if (event.key === 'ArrowRight') {
        goToPage(pageNumber + 1)
      } else if (event.key === '+' || event.key === '=') {
        adjustZoom(0.1)
      } else if (event.key === '-') {
        adjustZoom(-0.1)
      } else if (event.key.toLowerCase() === 'h') {
        setTool('highlighter')
        setOpenPopover(null)
      } else if (event.key.toLowerCase() === 'p') {
        setTool('pencil')
        setOpenPopover(null)
      } else if (event.key.toLowerCase() === 'e') {
        setTool('eraser')
      }
    }
    window.document.addEventListener('keydown', handleKeyDown)
    return () => window.document.removeEventListener('keydown', handleKeyDown)
  }, [adjustZoom, clearConfirmation, goToPage, noteEditor, onClose, openPopover, pageNumber, redo, undo])

  const renderAnnotationLayer = (targetContentId: string) => (
    <AnnotationLayer
      key={targetContentId}
      contentId={targetContentId}
      annotations={annotationsByPage[targetContentId] ?? []}
      tool={tool}
      settings={settings}
      showAnnotations={showAnnotations}
      onCommit={(kind, payload, existing, dropTargetContentId) =>
        commitAnnotation(dropTargetContentId ?? targetContentId, kind, payload, existing)}
      onRemove={(id) => removeAnnotation(targetContentId, id)}
      onCreateNote={(point, kind) => openNoteFor(targetContentId, point, kind)}
      onEditNote={(annotation) => openNoteFor(
        targetContentId,
        {
          x: typeof annotation.payload.x === 'number' ? annotation.payload.x : 0,
          y: typeof annotation.payload.y === 'number' ? annotation.payload.y : 0,
          pressure: 0.5,
        },
        annotation.kind === 'text-note' ? 'text-note' : 'sticky-note',
        annotation,
      )}
    />
  )

  const visibleBookmarks = bookmarks
    .map((bookmark) => ({ id: bookmark, page: pageNumberFromContentId(bookmark) }))
    .sort((left, right) => left.page - right.page)
  const renderToolSettings = () => (
    <div className="reader-settings-popover">
      <strong>{tool === 'eraser' ? 'Eraser settings' : 'Tool settings'}</strong>
      {tool !== 'eraser' && (
        <>
          <span className="reader-setting-label">Colour</span>
          <div className="reader-color-palette">
            {palette.map((color) => (
              <button key={color} className={settings.color === color ? 'selected' : ''} style={{ backgroundColor: color }} onClick={() => setSettings((current) => ({ ...current, color }))} aria-label={`Use ${color}`} aria-pressed={settings.color === color} />
            ))}
            <label className="reader-custom-color" title="Custom colour">
              <input type="color" value={settings.color} onChange={(event) => setSettings((current) => ({ ...current, color: event.target.value }))} aria-label="Choose custom colour" />
              <span>+</span>
            </label>
          </div>
          <label className="reader-range-setting">{tool === 'highlighter' ? 'Highlighter thickness' : 'Pen thickness'} <span>{tool === 'highlighter' ? settings.highlighterThickness : settings.thickness}px</span>
            <input
              type="range"
              min={tool === 'highlighter' ? 4 : 1}
              max={tool === 'highlighter' ? 24 : 20}
              value={tool === 'highlighter' ? settings.highlighterThickness : settings.thickness}
              onChange={(event) => {
                const thickness = Number(event.target.value)
                setSettings((current) => tool === 'highlighter'
                  ? { ...current, highlighterThickness: thickness }
                  : { ...current, thickness })
              }}
            />
          </label>
        </>
      )}
      {tool === 'eraser' && (
        <label className="reader-range-setting">Eraser size <span>{settings.eraserSize}px</span>
          <input type="range" min="8" max="80" value={settings.eraserSize} onChange={(event) => setSettings((current) => ({ ...current, eraserSize: Number(event.target.value) }))} />
        </label>
      )}
      {tool !== 'eraser' && (
        <label className="reader-finger-mode">
          <input type="checkbox" checked={settings.fingerDrawing} onChange={(event) => setSettings((current) => ({ ...current, fingerDrawing: event.target.checked }))} />
          Allow finger drawing
        </label>
      )}
    </div>
  )
  const placeSticker = (symbol: string) => {
    const stage = stageRef.current
    const page = stage?.querySelector<HTMLElement>(
      `.reader-page-item[data-reader-page-number="${pageNumber}"]`,
    )
    let x = 0.45
    let y = 0.4
    if (stage && page) {
      const stageBounds = stage.getBoundingClientRect()
      const pageBounds = page.getBoundingClientRect()
      const visibleCenterX = stage.scrollLeft + stage.clientWidth / 2
      const visibleCenterY = stage.scrollTop + stage.clientHeight / 2
      const pageLeft = pageBounds.left - stageBounds.left + stage.scrollLeft
      const pageTop = pageBounds.top - stageBounds.top + stage.scrollTop
      x = Math.min(0.9, Math.max(0, (visibleCenterX - pageLeft) / pageBounds.width - 0.05))
      y = Math.min(0.9, Math.max(0, (visibleCenterY - pageTop) / pageBounds.height - 0.05))
    }
    commitAnnotation(contentId, 'sticker', {
      x,
      y,
      width: 0.1,
      height: 0.1,
      sticker: symbol,
    })
    setTool('hand')
    setOpenPopover(null)
  }
  const startDockDrag = (event: React.PointerEvent<HTMLButtonElement>) => {
    const dock = dockRef.current
    if (!dock) return
    const bounds = dock.getBoundingClientRect()
    dragRef.current = {
      pointerId: event.pointerId,
      offsetX: event.clientX - bounds.left,
      offsetY: event.clientY - bounds.top,
    }
    event.currentTarget.setPointerCapture(event.pointerId)
  }
  const moveDock = (event: React.PointerEvent<HTMLButtonElement>) => {
    const drag = dragRef.current
    const dock = dockRef.current
    if (!drag || drag.pointerId !== event.pointerId || !dock) return
    const bounds = dock.getBoundingClientRect()
    const left = Math.min(
      window.innerWidth - bounds.width - 8,
      Math.max(8, event.clientX - drag.offsetX),
    )
    const top = Math.min(
      window.innerHeight - bounds.height - 8,
      Math.max(8, event.clientY - drag.offsetY),
    )
    const edge = dockEdgeForPosition(left, top, bounds.width, bounds.height)
    setDockState({
      left,
      top,
      edge,
      orientation: orientationForEdge(edge),
    })
  }
  const finishDockDrag = (event: React.PointerEvent<HTMLButtonElement>) => {
    if (dragRef.current?.pointerId !== event.pointerId) return
    dragRef.current = null
    event.currentTarget.releasePointerCapture(event.pointerId)
    const dock = dockRef.current
    if (dock) {
      const bounds = dock.getBoundingClientRect()
      const edge = dockEdgeForPosition(bounds.left, bounds.top, bounds.width, bounds.height)
      const snapped = snapDockState(edge, bounds.left, bounds.top, bounds.width, bounds.height)
      setDockState(snapped)
      try {
        localStorage.setItem(
          'minepdf-reader-dock-position',
          JSON.stringify(snapped),
        )
      } catch (error) {
        console.error('Could not save the reader dock position.', error)
      }
    }
  }
  const renderStickerPicker = () => {
    const items = stickerCategory === 'emoji' ? emojiItems : stickerItems
    return (
      <div className="reader-sticker-popover">
        <strong>Add a sticker</strong>
        <div className="reader-sticker-tabs" role="tablist" aria-label="Sticker categories">
          <button role="tab" aria-selected={stickerCategory === 'emoji'} onClick={() => setStickerCategory('emoji')}>Emojis</button>
          <button role="tab" aria-selected={stickerCategory === 'stickers'} onClick={() => setStickerCategory('stickers')}>Stickers</button>
        </div>
        <div className="reader-sticker-grid">
          {items.map(({ symbol, label }) => (
            <button key={`${label}-${symbol}`} title={`Add ${label}`} aria-label={`Add ${label}`} onClick={() => placeSticker(symbol)}>
              <span aria-hidden="true">{symbol}</span>
              <small>{label}</small>
            </button>
          ))}
        </div>
      </div>
    )
  }

  return (
    <div
      className={`app-shell reader-shell ${focusMode ? 'reader-focus-mode' : ''} ${headerHidden ? 'reader-header-hidden' : ''}`}
      data-theme={theme}
      data-save-state={saveState}
      ref={setReaderRootRef}
    >
      <header className="reader-header">
        <button
          className="reader-back-button"
          onClick={() => openPopover ? setOpenPopover(null) : onClose()}
          title="Back to Library"
        >
          <ArrowLeft size={18} /><span>Library</span>
        </button>
        <div className="reader-document-title">
          {renameMode ? (
            <form className="reader-rename-form" onSubmit={(event) => void renameDocument(event)}>
              <input
                autoFocus
                value={renameDraft}
                onChange={(event) => setRenameDraft(event.target.value)}
                aria-label="Rename document"
              />
              <span>{document.extension}</span>
              <button type="submit" aria-label="Save document name"><Check size={16} /></button>
              <button type="button" aria-label="Cancel rename" onClick={() => setRenameMode(false)}><X size={15} /></button>
            </form>
          ) : (
            <button
              className="reader-document-name"
              onClick={() => {
                setRenameDraft(document.displayName.slice(0, -document.extension.length))
                setRenameMode(true)
              }}
              title="Rename document"
            >
              <strong>{document.displayName}</strong>
            </button>
          )}
        </div>
        <div className="reader-header-actions">
          <div className="reader-page-controls reader-header-page-controls">
            <button className="reader-icon-button" onClick={() => goToPage(pageNumber - 1)} disabled={pageNumber <= 1} aria-label="Previous page or slide" title="Previous page / slide"><ChevronLeft size={17} /></button>
            <label>
              <input
                type="number"
                min="1"
                max={Math.max(1, pageCount)}
                value={pageNumber}
                onChange={(event) => goToPage(Number(event.target.value))}
                aria-label={document.fileType === 'pptx' ? 'Slide number' : 'Page number'}
              />
              <span>/ {pageCount || '—'}</span>
            </label>
            <button className="reader-icon-button" onClick={() => goToPage(pageNumber + 1)} disabled={pageNumber >= pageCount} aria-label="Next page or slide" title="Next page / slide"><ChevronRight size={17} /></button>
          </div>
          <button className="reader-icon-button" onClick={undo} disabled={!canUndo} aria-label="Undo" title="Undo (⌘/Ctrl+Z)"><Undo2 size={17} /></button>
          <button className="reader-icon-button" onClick={redo} disabled={!canRedo} aria-label="Redo" title="Redo (⌘/Ctrl+Shift+Z)"><Redo2 size={17} /></button>
          <ThemeSwitcher
            menuId="reader-header-theme"
            theme={theme}
            onThemeChange={onThemeChange}
            buttonClassName="reader-icon-button reader-theme-control"
          />
          <MusicControl menuId="reader-header-music" buttonClassName="reader-icon-button" />
          <div className="reader-menu-anchor">
            <button className="reader-icon-button" onClick={() => togglePopover('more')} aria-label="More reader options" aria-expanded={openPopover === 'more'}><MoreHorizontal size={19} /></button>
            {openPopover === 'more' && (
              <div className="reader-more-menu">
                <button onClick={() => setOpenPopover('search')}><Search size={15} /> Search document</button>
                <button onClick={() => { toggleBookmark(); setOpenPopover(null) }}>{isBookmarked ? <BookmarkCheck size={15} /> : <Bookmark size={15} />}{isBookmarked ? 'Remove bookmark' : 'Bookmark page'}</button>
                <button onClick={() => setOpenPopover('bookmarks')}><Bookmark size={15} /> Bookmarks ({bookmarks.length})</button>
                <button onClick={() => { setShowAnnotations((visible) => !visible); setOpenPopover(null) }}>{showAnnotations ? <EyeOff size={15} /> : <Eye size={15} />}{showAnnotations ? 'Hide annotations' : 'Show annotations'}</button>
                <button onClick={() => { setFocusMode((active) => !active); setOpenPopover(null) }}>{focusMode ? <Minimize size={15} /> : <Maximize size={15} />}{focusMode ? 'Exit focus mode' : 'Focus mode'}</button>
                <button onClick={() => { setThumbnailsOpen((open) => !open); setOpenPopover(null) }}><PanelLeft size={15} /> {thumbnailsOpen ? 'Hide page thumbnails' : 'Page thumbnails'}</button>
                <button onClick={() => { fitWidth(); setOpenPopover(null) }}>Fit width</button>
                <button onClick={() => { fitPage(); setOpenPopover(null) }}>Fit page</button>
                <button onClick={() => { toggleFullscreen(); setOpenPopover(null) }}>{isFullscreen ? <Minimize size={15} /> : <Maximize size={15} />} {isFullscreen ? 'Exit fullscreen' : 'Fullscreen'}</button>
                <button onClick={() => { setClearConfirmation(true); setOpenPopover(null) }}><Trash2 size={15} /> Clear page annotations</button>
                <div className="reader-more-tools" aria-label="Additional tools">
                  {secondaryTools.map(({ id, label, icon: Icon }) => (
                    <button key={id} className={tool === id ? 'active' : ''} onClick={() => { setTool(id); setOpenPopover(null) }} title={label} aria-label={label}>
                      <Icon size={16} />
                    </button>
                  ))}
                </div>
                <button onClick={exportBackup}><Download size={15} /> Export annotation backup</button>
                <button onClick={() => { fileInputRef.current?.click(); setOpenPopover(null) }}><ArrowDown size={15} /> Restore annotation backup</button>
                {document.fileType === 'image' && <button onClick={() => { setRotation((value) => (value + 90) % 360); setOpenPopover(null) }}><RotateCw size={15} /> Rotate image</button>}
              </div>
            )}
          </div>
        </div>
      </header>

      <div
        className={`reader-toolbar dock-${dockState?.orientation ?? 'horizontal'} dock-edge-${dockState?.edge ?? 'bottom'}`}
        ref={dockRef}
        data-dock-edge={dockState?.edge ?? 'bottom'}
        data-dock-orientation={dockState?.orientation ?? 'horizontal'}
        style={dockState ? {
          left: dockState.left,
          top: dockState.top,
          bottom: 'auto',
          transform: 'none',
        } : undefined}
      >
        <button
          type="button"
          className="reader-dock-handle"
          aria-label="Drag reader tool dock"
          onPointerDown={startDockDrag}
          onPointerMove={moveDock}
          onPointerUp={finishDockDrag}
          onPointerCancel={finishDockDrag}
        >
          <GripVertical size={15} />
        </button>
        <button className="reader-icon-button reader-thumb-toggle" onClick={() => setThumbnailsOpen((open) => !open)} aria-label={thumbnailsOpen ? 'Hide page thumbnails' : 'Show page thumbnails'} aria-pressed={thumbnailsOpen} title="Page thumbnails"><PanelLeft size={17} /></button>
        <div className="reader-tool-group" aria-label="Annotation tools">
          {tools.map(({ id, label, icon: Icon }) => (
            <button
              key={id}
              className={`reader-tool-button ${tool === id ? 'active' : ''}`}
              onClick={() => activateTool(id)}
              aria-label={label}
              aria-pressed={tool === id}
              title={label}
            >
              <Icon size={17} />
            </button>
          ))}
          <div className="reader-menu-anchor">
            <button className={`reader-tool-button ${openPopover === 'tools' ? 'active' : ''}`} onClick={() => togglePopover('tools')} aria-label="More annotation tools" aria-expanded={openPopover === 'tools'} title="More tools">
              <MoreHorizontal size={17} />
            </button>
            {openPopover === 'tools' && (
              <div className="reader-tools-menu">
                {secondaryTools.map(({ id, label, icon: Icon }) => (
                  <button
                    key={id}
                    className={tool === id ? 'active' : ''}
                    onClick={() => { setTool(id); setOpenPopover(null) }}
                    aria-label={label}
                    aria-pressed={tool === id}
                  >
                    <Icon size={16} /><span>{label}</span>
                  </button>
                ))}
              </div>
            )}
          </div>
          <div className="reader-menu-anchor reader-tool-settings-anchor">
            {openPopover === 'settings' && renderToolSettings()}
          </div>
          <div className="reader-menu-anchor">
            <button
              className={`reader-tool-button ${openPopover === 'stickers' ? 'active' : ''}`}
              onClick={() => togglePopover('stickers')}
              aria-label="Stickers and emojis"
              aria-expanded={openPopover === 'stickers'}
              title="Stickers and emojis"
            >
              <Smile size={17} />
            </button>
            {openPopover === 'stickers' && renderStickerPicker()}
          </div>
        </div>

        <div className="reader-zoom-controls" aria-label="Zoom controls">
          <button className="reader-icon-button" onClick={() => adjustZoom(-0.1)} aria-label="Zoom out" title="Zoom out"><ZoomOut size={17} /></button>
          <span>{Math.round(zoom * 100)}%</span>
          <button className="reader-icon-button" onClick={() => adjustZoom(0.1)} aria-label="Zoom in" title="Zoom in"><ZoomIn size={17} /></button>
          <button className="reader-fit-button" onClick={fitWidth}>Fit width</button>
          <button className="reader-fit-button reader-fit-page" onClick={fitPage}>Fit page</button>
          <button className="reader-fit-button reader-actual-size" onClick={() => updateZoom(1)}>100%</button>
        </div>

      </div>

      {openPopover === 'search' && (
        <section className="reader-search-panel reader-menu-anchor" aria-label="Search document">
          <form onSubmit={(event) => void runSearch(event)}>
            <Search size={16} aria-hidden="true" />
            <input autoFocus value={searchQuery} onChange={(event) => setSearchQuery(event.target.value)} placeholder={`Search ${document.fileType === 'image' ? 'document' : formatKind(document).toLowerCase()}`} aria-label="Search document text" />
            <button className="reader-search-submit" type="submit" disabled={isSearching}>{isSearching ? 'Searching…' : 'Search'}</button>
          </form>
          {searchMessage && <span className="reader-search-message">{searchMessage}</span>}
          {searchHits.length > 0 && (
            <div className="reader-search-results">
              <span>{searchIndex + 1} of {searchHits.length} results</span>
              <button onClick={() => stepSearch(-1)} aria-label="Previous search result"><ChevronLeft size={16} /></button>
              <button onClick={() => stepSearch(1)} aria-label="Next search result"><ChevronRight size={16} /></button>
              <button className="reader-search-close" onClick={() => setOpenPopover(null)} aria-label="Close document search"><X size={16} /></button>
            </div>
          )}
        </section>
      )}

      {openPopover === 'bookmarks' && (
        <section className="reader-bookmark-panel" aria-label="Bookmarks">
          <div><strong>Bookmarks</strong><button onClick={() => setOpenPopover(null)} aria-label="Close bookmarks"><X size={15} /></button></div>
          {visibleBookmarks.length ? visibleBookmarks.map((bookmark) => (
            <button key={bookmark.id} onClick={() => { goToPage(bookmark.page); setOpenPopover(null) }}>
              <Bookmark size={14} /><span>{document.fileType === 'pptx' ? 'Slide' : 'Page'} {bookmark.page}</span>
            </button>
          )) : <p>No bookmarks yet.</p>}
        </section>
      )}

      <div className="reader-content-row">
        {thumbnailsOpen && (
          <aside className="reader-thumbnails" aria-label="Page thumbnails">
            <div className="reader-thumbnails-heading">
              <strong>{document.fileType === 'pptx' ? 'Slides' : 'Pages'}</strong>
              <button onClick={() => setThumbnailsOpen(false)} aria-label="Hide thumbnails"><X size={15} /></button>
            </div>
            <div className="reader-thumbnail-list">
              {pdf && Array.from({ length: pdf.numPages }, (_, index) => (
                <PDFThumbnail
                  key={`${document.id}-pdf-thumb-${index + 1}`}
                  document={document}
                  pageNumber={index + 1}
                  pdf={pdf}
                  active={pageNumber === index + 1}
                  onClick={() => goToPage(index + 1)}
                />
              ))}
              {pptx?.slides.map((slide, index) => (
                <PptxThumbnail
                  key={`${document.id}-pptx-thumb-${index + 1}`}
                  slide={slide}
                  index={index}
                  presentation={pptx}
                  active={pageNumber === index + 1}
                  onClick={() => goToPage(index + 1)}
                />
              ))}
              {document.fileType === 'docx' && docxPages.map((page, index) => (
                <button
                  className={`reader-thumbnail reader-docx-thumbnail ${pageNumber === index + 1 ? 'active' : ''}`}
                  key={`docx-thumb-${index}`}
                  onClick={() => goToPage(index + 1)}
                  aria-current={pageNumber === index + 1 ? 'page' : undefined}
                >
                  <span className="reader-thumbnail-art"><FileText size={23} /><small>{page.textContent?.slice(0, 130) || 'Word page'}</small></span>
                  <span>Page {index + 1}</span>
                </button>
              ))}
              {document.fileType === 'image' && <span className="reader-thumbnail-empty">Single image</span>}
            </div>
          </aside>
        )}

        <main className="reader-stage" ref={stageRef} aria-label="Document reading area">
          {isLoading && <div className="reader-loading" role="status">Opening your document locally…</div>}
          {!isLoading && loadError && (
            <div className="reader-error-state" role="alert">
              <FileText size={30} />
              <h2>Could not open document</h2>
              <p>{loadError}</p>
              <button className="reader-secondary-button" onClick={() => onDownload(document)}><Download size={15} /> Export original</button>
            </div>
          )}
          {!isLoading && !loadError && document.fileType === 'pdf' && pdf && (
            <div className="reader-pdf-pages">
              {pdfPages.map((page, index) => {
                const pageContentId = getContentId(document, index + 1)
                return (
                  <div
                    className="reader-pdf-page-wrap reader-page-item"
                    data-reader-content-id={pageContentId}
                    data-reader-page-number={index + 1}
                    data-page-number={index + 1}
                    key={`${document.id}-pdf-page-${index + 1}`}
                  >
                    <PDFPage
                      page={page}
                      pageNumber={index + 1}
                      zoom={zoom}
                      rotation={rotation}
                      contentId={pageContentId}
                      annotations={annotationsByPage[pageContentId] ?? []}
                      tool={tool}
                      settings={settings}
                      showAnnotations={showAnnotations}
                      searchQuery={searchQuery}
                      onCommit={(kind, payload, existing, dropTargetContentId) =>
                        commitAnnotation(dropTargetContentId ?? pageContentId, kind, payload, existing)}
                      onRemove={(id) => removeAnnotation(pageContentId, id)}
                      onCreateNote={(point, kind) => openNoteFor(pageContentId, point, kind)}
                      onEditNote={(annotation) => openNoteFor(pageContentId, {
                        x: typeof annotation.payload.x === 'number' ? annotation.payload.x : 0,
                        y: typeof annotation.payload.y === 'number' ? annotation.payload.y : 0,
                        pressure: 0.5,
                      }, annotation.kind === 'text-note' ? 'text-note' : 'sticky-note', annotation)}
                      onError={reportRenderError}
                    />
                  </div>
                )
              })}
              {!pdfPages.length && <div className="reader-loading">Preparing PDF pages…</div>}
            </div>
          )}
          {!isLoading && !loadError && document.fileType === 'pptx' && pptx && (
            <div className="reader-pptx-pages">
              {pptx.slides.map((_, index) => {
                const pageContentId = getContentId(document, index + 1)
                return (
                  <PPTXPage
                    key={`${document.id}-pptx-page-${index + 1}`}
                    presentation={pptx}
                    pageNumber={index + 1}
                    zoom={zoom}
                    contentId={pageContentId}
                    annotations={annotationsByPage[pageContentId] ?? []}
                    tool={tool}
                    settings={settings}
                    showAnnotations={showAnnotations}
                    onCommit={(kind, payload, existing, dropTargetContentId) =>
                      commitAnnotation(dropTargetContentId ?? pageContentId, kind, payload, existing)}
                    onRemove={(id) => removeAnnotation(pageContentId, id)}
                    onCreateNote={(point, kind) => openNoteFor(pageContentId, point, kind)}
                    onEditNote={(annotation) => openNoteFor(pageContentId, {
                      x: typeof annotation.payload.x === 'number' ? annotation.payload.x : 0,
                      y: typeof annotation.payload.y === 'number' ? annotation.payload.y : 0,
                      pressure: 0.5,
                    }, annotation.kind === 'text-note' ? 'text-note' : 'sticky-note', annotation)}
                    onError={reportRenderError}
                  />
                )
              })}
            </div>
          )}
          {!isLoading && !loadError && document.fileType === 'docx' && (
            <div className="reader-docx-scroll">
              <div className="reader-docx-mount" ref={docxMountRef} style={{ zoom: `${zoom * 100}%` }} />
              {docxPages.map((page, index) => createPortal(
                renderAnnotationLayer(getContentId(document, index + 1)),
                page,
                `${document.id}-docx-page-${index + 1}`,
              ))}
              {!docxPages.length && <div className="reader-loading">Preparing Word document…</div>}
            </div>
          )}
          {!isLoading && !loadError && document.fileType === 'image' && imageUrl && (
            <div className="reader-image-scroll">
              <div
                className="reader-image-frame"
                style={{
                  width: imageSize.width ? imageSize.width * zoom : undefined,
                  height: imageSize.height ? imageSize.height * zoom : undefined,
                  transform: `rotate(${rotation}deg)`,
                }}
              >
                <img
                  src={imageUrl}
                  alt={document.displayName}
                  onLoad={(event) => setImageSize({
                    width: event.currentTarget.naturalWidth,
                    height: event.currentTarget.naturalHeight,
                  })}
                />
                {imageSize.width > 0 && renderAnnotationLayer(contentId)}
              </div>
            </div>
          )}
          {renderError && (
            <div className="reader-inline-error" role="status">
              <span>{renderError}</span>
              <button onClick={() => setRenderError('')} aria-label="Dismiss message"><X size={14} /></button>
            </div>
          )}
          {selection && (
            <div className="reader-selection-actions" role="toolbar" aria-label="Selected text actions">
              <span title={selection.text}>{selection.text.slice(0, 42)}{selection.text.length > 42 ? '…' : ''}</span>
              <button onClick={() => addSelectionAnnotation('highlighter')} title="Highlight selected text"><Highlighter size={15} /></button>
              <button onClick={() => addSelectionAnnotation('underline')} title="Underline selected text"><Underline size={15} /></button>
              <button onClick={() => addSelectionAnnotation('strikethrough')} title="Strikethrough selected text"><Strikethrough size={15} /></button>
              <button onClick={() => void copySelection()} title="Copy selected text"><Copy size={15} /></button>
              <button onClick={() => setSelection(null)} aria-label="Dismiss selected text actions"><X size={14} /></button>
            </div>
          )}
        </main>
      </div>

      <input
        className="reader-hidden-input"
        ref={fileInputRef}
        type="file"
        accept="application/json,.json"
        onChange={(event) => void restoreBackup(event.target.files?.[0])}
        aria-label="Restore annotation backup"
      />

      {noteEditor && (
        <div className="reader-dialog-backdrop" onMouseDown={() => setNoteEditor(null)}>
          <form className="reader-note-editor" onSubmit={saveNote} onMouseDown={(event) => event.stopPropagation()}>
            <div className="reader-dialog-heading">
              <div><span className="reader-dialog-eyebrow">{noteEditor.kind === 'sticky-note' ? 'STICKY NOTE' : 'TEXT NOTE'}</span><h2>{noteEditor.annotation ? 'Edit note' : 'Add a note'}</h2></div>
              <button type="button" onClick={() => setNoteEditor(null)} aria-label="Close note editor"><X size={17} /></button>
            </div>
            <label>Title<input autoFocus maxLength={70} value={noteTitle} onChange={(event) => setNoteTitle(event.target.value)} placeholder="Note title" required /></label>
            <label>Note<textarea value={noteText} onChange={(event) => setNoteText(event.target.value)} maxLength={1500} rows={5} placeholder="Write a thought or reminder…" required /></label>
            <label className="reader-note-color">Note colour<input type="color" value={noteColor} onChange={(event) => setNoteColor(event.target.value)} /></label>
            <div className="reader-dialog-actions">
              {noteEditor.annotation && <button type="button" className="reader-danger-button" onClick={() => { removeAnnotation(noteEditor.contentId, noteEditor.annotation!.id); setNoteEditor(null) }}><Trash2 size={15} /> Delete note</button>}
              <button type="button" className="reader-secondary-button" onClick={() => setNoteEditor(null)}>Cancel</button>
              <button type="submit" className="reader-primary-button"><Check size={15} /> Save note</button>
            </div>
          </form>
        </div>
      )}

      {clearConfirmation && (
        <div className="reader-dialog-backdrop" onMouseDown={() => setClearConfirmation(false)}>
          <section className="reader-note-editor reader-confirm-clear" role="alertdialog" aria-modal="true" aria-labelledby="clear-title" onMouseDown={(event) => event.stopPropagation()}>
            <h2 id="clear-title">Clear annotations on this {document.fileType === 'pptx' ? 'slide' : 'page'}?</h2>
            <p>This only removes MinePdf annotations from the current page. Your original document is unchanged.</p>
            <div className="reader-dialog-actions">
              <button className="reader-secondary-button" onClick={() => setClearConfirmation(false)}>Cancel</button>
              <button className="reader-danger-button" onClick={clearCurrentAnnotations}><Trash2 size={15} /> Clear page</button>
            </div>
          </section>
        </div>
      )}
    </div>
  )
}
