import { useCallback, useEffect, useLayoutEffect, useRef, useState } from 'react'
import type { CSSProperties } from 'react'
import { createPortal } from 'react-dom'
import { PDFDocument as PDFLibDocument, StandardFonts, degrees, rgb } from 'pdf-lib'
import {
  ArrowDown,
  ArrowLeft,
  ArrowRight,
  Lasso,
  Pointer,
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
  Minimize2,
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
type SearchHit = { contentId: string; excerpt: string; pageMatchIndex: number }
type DockEdge = 'top' | 'bottom' | 'left' | 'right'
type DockOrientation = 'horizontal' | 'vertical'
type DockState = {
  left: number
  top: number
  edge: DockEdge
  orientation: DockOrientation
}
const DOCK_COLLAPSED_STORAGE_KEY = 'minepdf-reader-dock-collapsed'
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
  initialPage?: number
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
  if (centerX <= viewportWidth * 0.22) return 'left'
  if (centerX >= viewportWidth * 0.78) return 'right'
  return centerY < viewportHeight / 2 ? 'top' : 'bottom'
}

function dockEdgeForPointer(clientX: number, clientY: number): DockEdge {
  if (clientX <= window.innerWidth * 0.22) return 'left'
  if (clientX >= window.innerWidth * 0.78) return 'right'
  return clientY < window.innerHeight / 2 ? 'top' : 'bottom'
}

function orientationForEdge(edge: DockEdge): DockOrientation {
  return edge === 'left' || edge === 'right' ? 'vertical' : 'horizontal'
}

function readDockState(): DockState | null {
  try {
    const stored = localStorage.getItem('minepdf-reader-dock-position')
    if (!stored) return null
    const parsed = JSON.parse(stored) as Partial<DockState>
    if (typeof parsed.left === 'number' && Number.isFinite(parsed.left) &&
        typeof parsed.top === 'number' && Number.isFinite(parsed.top)) {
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
  return defaultDockState(360, 44, 44)
}

function readDockCollapsed(): boolean {
  try {
    return localStorage.getItem(DOCK_COLLAPSED_STORAGE_KEY) === 'true'
  } catch (error) {
    console.error('Could not read the saved reader dock state.', error)
    return false
  }
}

function defaultDockState(width: number, height: number, headerHeight: number): DockState {
  const margin = 8
  const maxLeft = Math.max(margin, window.innerWidth - width - margin)
  const maxTop = Math.max(headerHeight + margin, window.innerHeight - height - margin)
  return {
    left: Math.max(margin, Math.min(maxLeft, (window.innerWidth - width) / 2)),
    top: maxTop,
    edge: 'bottom',
    orientation: 'horizontal',
  }
}

function readerHeaderHeight(reader: HTMLElement | null): number {
  if (!reader || reader.classList.contains('reader-header-hidden')) return 0
  return reader.querySelector<HTMLElement>('.reader-header')?.getBoundingClientRect().height ?? 44
}

function snapDockState(
  edge: DockEdge,
  left: number,
  top: number,
  width: number,
  height: number,
  headerHeight: number,
): DockState {
  const margin = 8
  const minTop = headerHeight + margin
  const maxLeft = Math.max(margin, window.innerWidth - width - margin)
  const maxTop = Math.max(minTop, window.innerHeight - height - margin)
  const centerX = left + width / 2
  const centerY = top + height / 2
  const snappedLeft = edge === 'left'
    ? margin
    : edge === 'right'
      ? maxLeft
      : Math.min(maxLeft, Math.max(margin, centerX - width / 2))
  const snappedTop = edge === 'top'
    ? minTop
    : edge === 'bottom'
      ? maxTop
      : Math.min(maxTop, Math.max(minTop, centerY - height / 2))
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
  { id: 'lasso', label: 'Lasso select', icon: Lasso },
  { id: 'laser', label: 'Laser pointer', icon: Pointer },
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
      straightLineHighlighter: value.straightLineHighlighter === true,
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
  activeSearchHit,
  onCommit,
  onCommitMany,
  onRemove,
  onRemoveMany,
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
  activeSearchHit: SearchHit | null
  onCommit: (
    kind: AnnotationKind,
    payload: AnnotationGeometry,
    existing?: ReaderAnnotation,
    targetContentId?: string,
  ) => void
  onCommitMany: (updates: Array<{ annotation: ReaderAnnotation; payload: AnnotationGeometry }>) => void
  onRemove: (id: string) => void
  onRemoveMany: (ids: string[]) => void
  onCreateNote: (point: ReaderPoint, kind: 'text-note' | 'sticky-note') => void
  onEditNote: (annotation: ReaderAnnotation) => void
  onError: (message: string) => void
}) {
  const canvasRef = useRef<HTMLCanvasElement>(null)
  const textLayerRef = useRef<HTMLDivElement>(null)
  const [dimensions, setDimensions] = useState<{ width: number; height: number } | null>(null)
  const dimensionsRef = useRef<{ width: number; height: number } | null>(null)

  useEffect(() => {
    let active = true
    let renderTask: RenderTask | null = null
    let textLayer: TextLayer | null = null
    const canvas = canvasRef.current
    const textContainer = textLayerRef.current
    if (!canvas || !textContainer) return

    const viewport = page.getViewport({ scale: zoom, rotation })
    const pixelRatio = Math.min(window.devicePixelRatio || 1, 2)
    const previousDimensions = dimensionsRef.current
    canvas.style.width = `${viewport.width}px`
    canvas.style.height = `${viewport.height}px`
    setDimensions({ width: viewport.width, height: viewport.height })
    if (previousDimensions) {
      textContainer.style.transform =
        `scale(${viewport.width / previousDimensions.width}, ${viewport.height / previousDimensions.height})`
    }

    const renderPage = async () => {
      const stagingCanvas = window.document.createElement('canvas')
      const stagingTextContainer = window.document.createElement('div')
      stagingCanvas.width = Math.ceil(viewport.width * pixelRatio)
      stagingCanvas.height = Math.ceil(viewport.height * pixelRatio)
      try {
        renderTask = page.render({
          canvas: stagingCanvas,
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
          container: stagingTextContainer,
          viewport,
        })
        await Promise.all([renderPromise, textLayer.render()])
        if (!active) return
        if (searchQuery.trim()) {
          const query = searchQuery.trim().toLocaleLowerCase()
          let pageMatchIndex = 0
          for (const span of stagingTextContainer.querySelectorAll('span')) {
            const text = span.textContent ?? ''
            const lowerText = text.toLocaleLowerCase()
            if (!lowerText.includes(query)) continue
            const fragment = window.document.createDocumentFragment()
            let cursor = 0
            while (cursor < text.length) {
              const matchStart = lowerText.indexOf(query, cursor)
              if (matchStart < 0) {
                fragment.append(text.slice(cursor))
                break
              }
              fragment.append(text.slice(cursor, matchStart))
              const mark = window.document.createElement('mark')
              mark.className = 'reader-search-hit'
              mark.dataset.searchMatchIndex = String(pageMatchIndex)
              mark.textContent = text.slice(matchStart, matchStart + query.length)
              if (
                activeSearchHit?.contentId === contentId &&
                activeSearchHit.pageMatchIndex === pageMatchIndex
              ) {
                mark.classList.add('reader-search-hit-active')
              }
              fragment.append(mark)
              cursor = matchStart + query.length
              pageMatchIndex += 1
            }
            span.replaceChildren(fragment)
          }
        }
        canvas.width = stagingCanvas.width
        canvas.height = stagingCanvas.height
        canvas.style.width = `${viewport.width}px`
        canvas.style.height = `${viewport.height}px`
        const context = canvas.getContext('2d')
        if (!context) throw new Error('Could not access the PDF canvas context.')
        context.drawImage(stagingCanvas, 0, 0)
        textContainer.replaceChildren(...stagingTextContainer.childNodes)
        textContainer.style.removeProperty('transform')
        dimensionsRef.current = { width: viewport.width, height: viewport.height }
      } catch (error) {
        if (active && !(error instanceof RenderingCancelledException)) {
          console.error(`Could not render PDF page ${pageNumber}.`, error)
          onError(`Could not render PDF page ${pageNumber}.`)
        }
      }
    }

    const renderTimeout = window.setTimeout(() => void renderPage(), 90)
    return () => {
      active = false
      window.clearTimeout(renderTimeout)
      renderTask?.cancel()
      textLayer?.cancel()
    }
  }, [activeSearchHit, contentId, onError, page, pageNumber, rotation, searchQuery, zoom])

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
          onCommitMany={onCommitMany}
          onRemove={onRemove}
          onRemoveMany={onRemoveMany}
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
  initialPage = 1,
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
  const [pageNumber, setPageNumber] = useState(() => Math.max(1, initialPage))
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
  const [isExporting, setIsExporting] = useState(false)
  const [headerHidden, setHeaderHidden] = useState(false)
  const [dockState, setDockState] = useState<DockState>(() =>
    readDockState() ?? defaultDockState(360, 44, 44))
  const [dockCollapsed, setDockCollapsed] = useState(readDockCollapsed)
  const [headerHeight, setHeaderHeight] = useState(44)
  const [toolsMenuPosition, setToolsMenuPosition] = useState({
    left: 0,
    top: 0,
    bottom: null as number | null,
    maxHeight: 0,
  })
  const toolsMenuRef = useRef<HTMLDivElement>(null)
  const [progressReady, setProgressReady] = useState(false)
  const [historyAvailability, setHistoryAvailability] = useState({
    contentId: '',
    canUndo: false,
    canRedo: false,
  })
  const [stageWidth, setStageWidth] = useState(0)
  const [stageHeight, setStageHeight] = useState(0)
  const readerRef = useRef<HTMLDivElement>(null)
  const clearSearch = () => {
    setSearchQuery('')
    setSearchHits([])
    setSearchIndex(0)
    setSearchMessage('')
  }
  const readerPopoverRef = useClickOutside<HTMLDivElement>(
    'reader-popovers',
    openPopover !== null,
    () => {
      setOpenPopover(null)
      clearSearch()
    },
    (target) => target instanceof Element && Boolean(
      target.closest(
        '.reader-menu-anchor, .reader-tool-button, .reader-search-panel, .reader-bookmark-panel, .reader-sticker-popover, .reader-tools-menu-fixed, .reader-toolbar-popover-fixed',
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
    initialDistance: number
    initialMidpoint: { x: number; y: number }
    lastMidpoint: { x: number; y: number }
    mode: 'pending' | 'pan' | 'pinch'
    anchorOrigin: { x: number; y: number }
    anchorPage: HTMLElement
    wrapperBounds: DOMRect
    wrapperWidth: number
    viewportWidth: number
    zoom: number
    liveZoom: number
    wrapper: HTMLElement
  } | null>(null)
  const dragRef = useRef<{
    pointerId: number
    offsetX: number
    offsetY: number
    startX: number
    startY: number
    width: number
    height: number
    dx: number
    dy: number
    moved: boolean
  } | null>(null)
  const dockDragFrameRef = useRef<number | null>(null)
  const suppressDockClickRef = useRef(false)
  const [isDockDragging, setIsDockDragging] = useState(false)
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
    setHeaderHeight(readerHeaderHeight(readerRef.current))
  }, [headerHidden])

  useEffect(() => {
    const clamp = () => {
      const dock = dockRef.current
      if (!dock) return
      const bounds = dock.getBoundingClientRect()
      setDockState((current) => {
        const next = snapDockState(
          current.edge,
          current.left,
          current.top,
          bounds.width,
          bounds.height,
          readerHeaderHeight(readerRef.current),
        )
        return next.left === current.left && next.top === current.top &&
          next.orientation === current.orientation ? current : next
      })
    }
    window.addEventListener('resize', clamp)
    return () => window.removeEventListener('resize', clamp)
  }, [dockCollapsed])

  useEffect(() => {
    try {
      localStorage.setItem(DOCK_COLLAPSED_STORAGE_KEY, String(dockCollapsed))
    } catch (error) {
      console.error('Could not save the reader dock state.', error)
    }
  }, [dockCollapsed])

  useEffect(() => () => {
    if (dockDragFrameRef.current !== null) {
      window.cancelAnimationFrame(dockDragFrameRef.current)
    }
  }, [])

  useLayoutEffect(() => {
    const dock = dockRef.current
    if (!dock) return
    const bounds = dock.getBoundingClientRect()
    const next = snapDockState(
      dockState.edge,
      dockState.left,
      dockState.top,
      bounds.width,
      bounds.height,
      readerHeaderHeight(readerRef.current),
    )
    if (next.left !== dockState.left || next.top !== dockState.top ||
        next.orientation !== dockState.orientation) {
      setDockState(next)
    }
  }, [dockState, dockCollapsed])
  const updateZoom = useCallback((value: number) => {
    zoomRef.current = value
    setZoom(value)
  }, [])

  const pageCount = pdf?.numPages ?? pptx?.slides.length ?? (document.fileType === 'docx' ? docxPages.length : 1)

  useEffect(() => {
    if (!pageCount || document.fileType === 'image') return
    window.dispatchEvent(new CustomEvent('minepdf-reading-progress', {
      detail: {
        fileId: document.id,
        title: document.displayName,
        folderId: document.folderId,
        lastPage: pageNumber,
        totalPages: pageCount,
        lastOpenedAt: Date.now(),
      },
    }))
  }, [document.displayName, document.fileType, document.folderId, document.id, pageCount, pageNumber])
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
    if (openPopover === 'search' && name !== 'search') clearSearch()
    setOpenPopover((current) => current === name ? null : name)
  }
  const openFixedPopover = (
    name: Exclude<ReaderPopover, null>,
    event: React.MouseEvent<HTMLButtonElement>,
    menuWidth: number,
  ) => {
    const bounds = event.currentTarget.getBoundingClientRect()
    const edge = dockState?.edge ?? 'bottom'
    const gap = 12
    const safeMargin = 16
    const minTop = headerHeight + safeMargin
    const dockRect = dockRef.current?.getBoundingClientRect()
    const left = edge === 'left'
      ? bounds.right + gap
      : edge === 'right'
        ? bounds.left - menuWidth - gap
        : bounds.right - menuWidth
    const top = edge === 'top' ? bounds.bottom + gap : bounds.top
    const bottom = edge === 'bottom' && dockRect
      ? window.innerHeight - dockRect.top + gap
      : null
    const maxHeight = edge === 'bottom' && dockRect
      ? Math.max(120, dockRect.top - headerHeight - 24)
      : Math.max(120, window.innerHeight - minTop - 32)
    setToolsMenuPosition({
      left: Math.max(12, Math.min(left, window.innerWidth - menuWidth - 12)),
      top: Math.max(minTop, Math.min(top, window.innerHeight - safeMargin)),
      bottom,
      maxHeight,
    })
    setOpenPopover((current) => current === name ? null : name)
  }

  useLayoutEffect(() => {
    if (openPopover !== 'tools' && openPopover !== 'settings' && openPopover !== 'stickers') return
    const popover = toolsMenuRef.current
    if (!popover) return
    const popoverHeight = popover.getBoundingClientRect().height
    const safeMargin = 16
    const minTop = headerHeight + safeMargin
    const maxTop = Math.max(minTop, window.innerHeight - popoverHeight - safeMargin)
    setToolsMenuPosition((current) => ({
      ...current,
      top: Math.max(minTop, Math.min(current.top, maxTop)),
    }))
  }, [headerHeight, openPopover])

  const activateTool = (nextTool: ReaderTool, event?: React.MouseEvent<HTMLButtonElement>) => {
    if (tool === nextTool && (nextTool === 'pencil' || nextTool === 'highlighter' || nextTool === 'eraser')) {
      if (event) openFixedPopover('settings', event, 240)
      else togglePopover('settings')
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
        updateZoom(Math.min(4, Math.max(0.4, progress?.zoom ?? 1)))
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
    const pointers = pointerMapRef.current
    pinchRef.current = null
    pointers.clear()

    const setClampedZoom = (value: number) => {
      const next = Math.min(4, Math.max(0.4, value))
      updateZoom(next)
      return next
    }
    const onWheel = (event: WheelEvent) => {
      if (!event.ctrlKey && !event.metaKey) return
      event.preventDefault()
      event.stopPropagation()
      setClampedZoom(zoomRef.current * (1 - event.deltaY * 0.0025))
    }
    const distanceBetween = (
      left: { x: number; y: number },
      right: { x: number; y: number },
    ) => Math.hypot(left.x - right.x, left.y - right.y)
    const midpointBetween = (
      left: { x: number; y: number },
      right: { x: number; y: number },
    ) => ({ x: (left.x + right.x) / 2, y: (left.y + right.y) / 2 })
    const clampPanX = (panX: number, scaledWidth: number, viewportWidth: number) => {
      if (scaledWidth <= viewportWidth) return 0
      const maxPan = (scaledWidth - viewportWidth) / 2
      return Math.max(-maxPan, Math.min(maxPan, panX))
    }
    let pinchFrame = 0
    let activePinchWrapper: HTMLElement | null = null
    const updatePinchTransform = () => {
      const pinch = pinchRef.current
      if (!pinch || pointers.size < 2) return
      const [left, right] = Array.from(pointers.values())
      const midpoint = midpointBetween(left, right)
      const distance = distanceBetween(left, right)
      const distanceDelta = Math.abs(distance - pinch.initialDistance)
      const midMove = Math.hypot(
        midpoint.x - pinch.initialMidpoint.x,
        midpoint.y - pinch.initialMidpoint.y,
      )
      if (pinch.mode === 'pending') {
        if (distanceDelta >= 18) {
          pinch.mode = 'pinch'
        } else if (midMove > 2) {
          pinch.mode = 'pan'
        } else {
          return
        }
      }
      if (pinch.mode === 'pan') {
        const deltaX = midpoint.x - pinch.lastMidpoint.x
        const deltaY = midpoint.y - pinch.lastMidpoint.y
        stage.scrollLeft -= deltaX
        stage.scrollTop -= deltaY
        pinch.lastMidpoint = midpoint
        return
      }
      pinch.liveZoom = Math.min(4, Math.max(0.4, pinch.zoom * distance / Math.max(1, pinch.initialDistance)))
      const scale = pinch.liveZoom / pinch.zoom
      const centerX = pinch.wrapperBounds.left + pinch.wrapperWidth / 2
      const panX = clampPanX(
        midpoint.x - centerX - (pinch.initialMidpoint.x - centerX) * scale,
        pinch.wrapperWidth * scale,
        pinch.viewportWidth,
      )
      const panY = midpoint.y - pinch.wrapperBounds.top -
        (pinch.initialMidpoint.y - pinch.wrapperBounds.top) * scale
      pinch.wrapper.style.transform = `translate3d(${panX}px, ${panY}px, 0) scale(${scale})`
    }
    const onPointerDown = (event: PointerEvent) => {
      if (event.pointerType !== 'touch') return
      pointers.set(event.pointerId, { x: event.clientX, y: event.clientY })
      if (pointers.size === 2) {
        event.preventDefault()
        window.dispatchEvent(new Event('reader-cancel-ink'))
        const [left, right] = Array.from(pointers.values())
        const wrapper = stage.querySelector<HTMLElement>('.reader-pdf-pages')
        if (!wrapper) return
        const midpoint = midpointBetween(left, right)
        const bounds = wrapper.getBoundingClientRect()
        const pages = Array.from(stage.querySelectorAll<HTMLElement>('.reader-pdf-page-wrap'))
        const anchorPage = pages.find((page) => {
          const pageBounds = page.getBoundingClientRect()
          return midpoint.x >= pageBounds.left && midpoint.x <= pageBounds.right &&
            midpoint.y >= pageBounds.top && midpoint.y <= pageBounds.bottom
        }) ?? pages.reduce<HTMLElement | null>((nearest, page) => {
          if (!nearest) return page
          const bounds = page.getBoundingClientRect()
          const nearestBounds = nearest.getBoundingClientRect()
          const distanceToBounds = (rect: DOMRect) =>
            Math.hypot(
              Math.max(rect.left - midpoint.x, 0, midpoint.x - rect.right),
              Math.max(rect.top - midpoint.y, 0, midpoint.y - rect.bottom),
            )
          return distanceToBounds(bounds) < distanceToBounds(nearestBounds) ? page : nearest
        }, null)
        if (!anchorPage) return
        const anchorBounds = anchorPage.getBoundingClientRect()
        pinchRef.current = {
          initialDistance: distanceBetween(left, right),
          initialMidpoint: midpoint,
          lastMidpoint: midpoint,
          mode: 'pending',
          anchorOrigin: {
            x: midpoint.x - anchorBounds.left,
            y: midpoint.y - anchorBounds.top,
          },
          anchorPage,
          wrapperBounds: bounds,
          wrapperWidth: wrapper.offsetWidth,
          viewportWidth: stage.clientWidth,
          zoom: zoomRef.current,
          liveZoom: zoomRef.current,
          wrapper,
        }
        activePinchWrapper = wrapper
        wrapper.style.willChange = 'transform'
        wrapper.style.transformOrigin = '50% 0px'
      }
    }
    const onPointerMove = (event: PointerEvent) => {
      if (event.pointerType !== 'touch') return
      const previous = pointers.get(event.pointerId)
      if (!previous) return
      pointers.set(event.pointerId, { x: event.clientX, y: event.clientY })
      if (pointers.size >= 2) {
        event.preventDefault()
        if (pinchFrame) return
        pinchFrame = window.requestAnimationFrame(() => {
          pinchFrame = 0
          updatePinchTransform()
        })
      }
    }
    const finishPointer = (event: PointerEvent) => {
      if (event.pointerType !== 'touch') return
      pointers.set(event.pointerId, { x: event.clientX, y: event.clientY })
      const pinch = pinchRef.current
      const [left, right] = Array.from(pointers.values())
      const finalMidpoint = pinch && left && right ? midpointBetween(left, right) : null
      if (pinch && pointers.size >= 2) {
        window.cancelAnimationFrame(pinchFrame)
        pinchFrame = 0
        updatePinchTransform()
      }
      pointers.delete(event.pointerId)
      if (pointers.size < 2 && pinch) {
        if (pinch.mode === 'pinch') {
          const targetZoom = pinch.liveZoom
          window.requestAnimationFrame(() => {
            updateZoom(targetZoom)
            window.requestAnimationFrame(() => {
              pinch.wrapper.style.removeProperty('transform')
              pinch.wrapper.style.removeProperty('will-change')
              pinch.wrapper.style.removeProperty('transform-origin')
              window.requestAnimationFrame(() => {
                const bounds = pinch.anchorPage.getBoundingClientRect()
                const anchor = finalMidpoint ?? pinch.initialMidpoint
                const factor = targetZoom / pinch.zoom
                const anchorLeft = bounds.left + pinch.anchorOrigin.x * factor
                const anchorTop = bounds.top + pinch.anchorOrigin.y * factor
                if (pinch.wrapperWidth * factor <= pinch.viewportWidth) {
                  stage.scrollLeft = 0
                } else {
                  stage.scrollLeft += anchorLeft - anchor.x
                }
                stage.scrollTop += anchorTop - anchor.y
              })
            })
          })
        } else {
          pinch.wrapper.style.removeProperty('transform')
          pinch.wrapper.style.removeProperty('will-change')
          pinch.wrapper.style.removeProperty('transform-origin')
        }
        activePinchWrapper = null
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
      if (pointers.size >= 2) return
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
      window.cancelAnimationFrame(pinchFrame)
      if (activePinchWrapper) {
        activePinchWrapper.style.removeProperty('transform')
        activePinchWrapper.style.removeProperty('will-change')
        activePinchWrapper.style.removeProperty('transform-origin')
      }
      pointers.clear()
      shell.removeEventListener('wheel', onWheel, true)
      stage.removeEventListener('pointerdown', onPointerDown, true)
      stage.removeEventListener('pointermove', onPointerMove, true)
      stage.removeEventListener('pointerup', finishPointer, true)
      stage.removeEventListener('pointercancel', finishPointer, true)
      shell.removeEventListener('gesturestart', onGestureStart)
      shell.removeEventListener('gesturechange', onGestureChange)
    }
  }, [document.fileType, updateZoom])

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

  const removeAnnotationsMany = useCallback((targetContentId: string, ids: string[]) => {
    const current = annotationRef.current[targetContentId] ?? []
    const selected = new Set(ids)
    const next = current.filter((annotation) => !selected.has(annotation.id))
    setAnnotationsForPage(targetContentId, next, true)
  }, [setAnnotationsForPage])

  const commitAnnotationMany = useCallback((
    targetContentId: string,
    updates: Array<{ annotation: ReaderAnnotation; payload: AnnotationGeometry }>,
  ) => {
    const current = annotationRef.current[targetContentId] ?? []
    const next = current.map((annotation) => {
      const update = updates.find((item) => item.annotation.id === annotation.id)
      return update
        ? { ...annotation, payload: update.payload, updatedAt: Date.now() }
        : annotation
    })
    setAnnotationsForPage(targetContentId, next, true)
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
    const clearSelection = () => setSelection(null)
    window.document.addEventListener('mouseup', handler)
    window.document.addEventListener('touchend', handler)
    window.addEventListener('reader-clear-text-selection', clearSelection)
    return () => {
      window.document.removeEventListener('mouseup', handler)
      window.document.removeEventListener('touchend', handler)
      window.removeEventListener('reader-clear-text-selection', clearSelection)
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
    updateZoom(Math.min(4, Math.max(0.4, Number((zoomRef.current + amount).toFixed(2)))))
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
      updateZoom(Math.min(2.5, Math.max(0.4, (stageWidth - 48) / pageWidth)))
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
      updateZoom(Math.min(2.5, Math.max(0.4, Math.min((stageWidth - 48) / pageWidth, (stageHeight - 48) / pageHeight))))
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
          const lowerText = text.toLocaleLowerCase()
          let matchIndex = lowerText.indexOf(query)
          let pageMatchIndex = 0
          while (matchIndex >= 0) {
            hits.push({
              contentId: getContentId(document, index),
              excerpt: text.slice(Math.max(0, matchIndex - 48), matchIndex + query.length + 72).trim(),
              pageMatchIndex,
            })
            pageMatchIndex += 1
            matchIndex = lowerText.indexOf(query, matchIndex + query.length)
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
              pageMatchIndex: 0,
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
              pageMatchIndex: 0,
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

  useEffect(() => {
    if (!searchHits.length || !searchQuery.trim()) return
    const activeHit = searchHits[searchIndex]
    if (!activeHit) return
    const timeout = window.setTimeout(() => {
      const mark = readerRef.current?.querySelector<HTMLElement>(
        `[data-reader-content-id="${activeHit.contentId}"] mark[data-search-match-index="${activeHit.pageMatchIndex}"].reader-search-hit-active`,
      )
      mark?.scrollIntoView({ behavior: 'smooth', block: 'center', inline: 'center' })
    }, 120)
    return () => window.clearTimeout(timeout)
  }, [pageNumber, searchHits, searchIndex, searchQuery])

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

  const exportAnnotatedPdf = async () => {
    if (isExporting || document.fileType !== 'pdf' || !blob) return
    setIsExporting(true)
    setOpenPopover(null)
    try {
      const pdfDocument = await PDFLibDocument.load(await blob.arrayBuffer())
      const font = await pdfDocument.embedFont(StandardFonts.Helvetica)
      const annotations = Object.values(annotationRef.current).flat()
      const parseColor = (value: unknown, fallback = '#000000') => {
        const hex = typeof value === 'string' ? value : fallback
        const normalized = hex.replace('#', '')
        const full = normalized.length === 3
          ? normalized.split('').map((character) => character + character).join('')
          : normalized.padEnd(6, '0').slice(0, 6)
        return rgb(
          parseInt(full.slice(0, 2), 16) / 255,
          parseInt(full.slice(2, 4), 16) / 255,
          parseInt(full.slice(4, 6), 16) / 255,
        )
      }
      const annotationsByPage = new Map<number, ReaderAnnotation[]>()
      for (const annotation of annotations) {
        const pageNumber = pageNumberFromContentId(annotation.contentId)
        const pageAnnotations = annotationsByPage.get(pageNumber) ?? []
        pageAnnotations.push(annotation)
        annotationsByPage.set(pageNumber, pageAnnotations)
      }
      for (const [pageNumber, pageAnnotations] of annotationsByPage) {
        const page = pdfDocument.getPage(pageNumber - 1)
        const { width, height } = page.getSize()
        for (const annotation of pageAnnotations) {
          const payload = annotation.payload
          const x = typeof payload.x === 'number' ? payload.x : 0
          const y = typeof payload.y === 'number' ? payload.y : 0
          const annotationWidth = typeof payload.width === 'number' ? payload.width : 0.1
          const annotationHeight = typeof payload.height === 'number' ? payload.height : 0.1
          const color = parseColor(payload.color)
          if (annotation.kind === 'pencil' || annotation.kind === 'highlighter') {
            const points = Array.isArray(payload.points)
              ? payload.points.filter((point): point is ReaderPoint =>
                  Boolean(point && typeof point === 'object' && typeof point.x === 'number' && typeof point.y === 'number'))
              : []
            const normalizedThickness = payload.normalizedThickness === true
            const thickness = typeof payload.thickness === 'number'
              ? normalizedThickness ? payload.thickness * width : payload.thickness
              : 2
            for (let index = 1; index < points.length; index += 1) {
              const from = points[index - 1]
              const to = points[index]
              page.drawLine({
                start: { x: from.x * width, y: height - from.y * height },
                end: { x: to.x * width, y: height - to.y * height },
                thickness,
                color,
                opacity: annotation.kind === 'highlighter'
                  ? typeof payload.opacity === 'number' ? payload.opacity : 0.35
                  : typeof payload.opacity === 'number' ? payload.opacity : 1,
              })
            }
          } else if (
            annotation.kind === 'rectangle' ||
            annotation.kind === 'ellipse' ||
            annotation.kind === 'arrow' ||
            annotation.kind === 'line'
          ) {
            const shapeThickness = typeof payload.thickness === 'number'
              ? payload.normalizedThickness ? payload.thickness * width : payload.thickness
              : 2
            const shapeColor = parseColor(payload.color)
            const shapeX = x * width
            const shapeY = height - (y + annotationHeight) * height
            const shapeWidth = annotationWidth * width
            const shapeHeight = annotationHeight * height
            if (annotation.kind === 'rectangle') {
              page.drawRectangle({
                x: shapeX,
                y: shapeY,
                width: shapeWidth,
                height: shapeHeight,
                borderColor: shapeColor,
                borderWidth: shapeThickness,
              })
            } else if (annotation.kind === 'ellipse') {
              page.drawEllipse({
                x: shapeX + shapeWidth / 2,
                y: shapeY + shapeHeight / 2,
                xScale: Math.abs(shapeWidth / 2),
                yScale: Math.abs(shapeHeight / 2),
                borderColor: shapeColor,
                borderWidth: shapeThickness,
              })
            } else {
              const points = Array.isArray(payload.points)
                ? payload.points.filter((point): point is ReaderPoint =>
                    Boolean(point && typeof point === 'object' && typeof point.x === 'number' && typeof point.y === 'number'))
                : []
              if (points.length > 1) {
                const from = points[0]
                const to = points.at(-1)!
                const start = { x: from.x * width, y: height - from.y * height }
                const end = { x: to.x * width, y: height - to.y * height }
                page.drawLine({
                  start,
                  end,
                  thickness: shapeThickness,
                  color: shapeColor,
                })
                if (annotation.kind === 'arrow') {
                  const angle = Math.atan2(end.y - start.y, end.x - start.x)
                  const head = 10 + shapeThickness
                  page.drawLine({
                    start: end,
                    end: {
                      x: end.x - head * Math.cos(angle - Math.PI / 6),
                      y: end.y - head * Math.sin(angle - Math.PI / 6),
                    },
                    thickness: shapeThickness,
                    color: shapeColor,
                  })
                  page.drawLine({
                    start: end,
                    end: {
                      x: end.x - head * Math.cos(angle + Math.PI / 6),
                      y: end.y - head * Math.sin(angle + Math.PI / 6),
                    },
                    thickness: shapeThickness,
                    color: shapeColor,
                  })
                }
              }
            }
          } else if (annotation.kind === 'sticker') {
            const canvas = window.document.createElement('canvas')
            const scale = 3
            canvas.width = Math.max(1, Math.round(annotationWidth * width * scale))
            canvas.height = Math.max(1, Math.round(annotationHeight * height * scale))
            const context = canvas.getContext('2d')
            if (context) {
              context.scale(scale, scale)
              context.textAlign = 'center'
              context.textBaseline = 'middle'
              context.font = `${Math.floor(Math.min(canvas.width / scale, canvas.height / scale) * 0.68)}px sans-serif`
              context.fillText(typeof payload.sticker === 'string' ? payload.sticker : '⭐', canvas.width / scale / 2, canvas.height / scale / 2)
              const png = await new Promise<Uint8Array>((resolve, reject) => {
                canvas.toBlob(async (blobValue) => {
                  if (!blobValue) return reject(new Error('Could not render the sticker.'))
                  resolve(new Uint8Array(await blobValue.arrayBuffer()))
                }, 'image/png')
              })
              const image = await pdfDocument.embedPng(png)
              const imageWidth = annotationWidth * width
              const imageHeight = annotationHeight * height
              const centerX = x * width + imageWidth / 2
              const centerY = height - (y + annotationHeight) * height + imageHeight / 2
              const stickerRotation = typeof payload.rotation === 'number'
                ? ((payload.rotation % 360) + 360) % 360
                : 0
              const angle = -stickerRotation * Math.PI / 180
              const imageX = centerX - (imageWidth / 2 * Math.cos(angle) - imageHeight / 2 * Math.sin(angle))
              const imageY = centerY - (imageWidth / 2 * Math.sin(angle) + imageHeight / 2 * Math.cos(angle))
              page.drawImage(image, {
                x: imageX,
                y: imageY,
                width: imageWidth,
                height: imageHeight,
                rotate: degrees(-stickerRotation),
              })
            }
          } else if (annotation.kind === 'sticky-note' || annotation.kind === 'text-note') {
            const boxWidth = annotationWidth * width
            const boxHeight = annotationHeight * height
            const boxX = x * width
            const boxY = height - (y + annotationHeight) * height
            page.drawRectangle({
              x: boxX,
              y: boxY,
              width: boxWidth,
              height: boxHeight,
              color: parseColor(payload.color, '#fff3b0'),
              borderColor: rgb(0.55, 0.45, 0.25),
              borderWidth: 0.7,
              opacity: 0.92,
            })
            const text = typeof payload.text === 'string' ? payload.text : ''
            const fontSize = Math.max(7, Math.min(12, boxHeight / 8))
            const maxCharacters = Math.max(1, Math.floor(boxWidth / (fontSize * 0.55)))
            const lines = text.split(/\s+/).reduce<string[]>((current, word) => {
              const last = current.at(-1)
              if (!last || `${last} ${word}`.length > maxCharacters) current.push(word)
              else current[current.length - 1] = `${last} ${word}`
              return current
            }, [])
            lines.slice(0, Math.floor(boxHeight / (fontSize * 1.35))).forEach((line, index) => {
              page.drawText(line, {
                x: boxX + 5,
                y: boxY + boxHeight - 8 - index * fontSize * 1.35,
                size: fontSize,
                font,
                color: rgb(0.16, 0.16, 0.16),
              })
            })
          }
        }
      }
      const bytes = await pdfDocument.save()
      const pdfBytes = bytes.buffer.slice(bytes.byteOffset, bytes.byteOffset + bytes.byteLength) as ArrayBuffer
      const url = URL.createObjectURL(new Blob([pdfBytes], { type: 'application/pdf' }))
      const link = window.document.createElement('a')
      link.href = url
      link.download = `${documentBaseName(document)}-annotated.pdf`
      link.click()
      window.setTimeout(() => URL.revokeObjectURL(url), 1000)
    } catch (error) {
      console.error('Could not export the annotated PDF.', error)
      setRenderError(error instanceof Error ? error.message : 'Could not export this PDF.')
    } finally {
      setIsExporting(false)
    }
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
      if ((event.metaKey || event.ctrlKey) && document.fileType === 'pdf') {
        if (event.key === '+' || event.key === '=' || event.key === '-' || event.key === '_') {
          event.preventDefault()
          event.stopPropagation()
          adjustZoom(event.key === '-' || event.key === '_' ? -0.1 : 0.1)
          return
        }
        if (event.key === '0') {
          event.preventDefault()
          event.stopPropagation()
          updateZoom(1)
          return
        }
      }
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
  }, [adjustZoom, clearConfirmation, document.fileType, goToPage, noteEditor, onClose, openPopover, pageNumber, redo, undo, updateZoom])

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
      onCommitMany={(updates) => commitAnnotationMany(targetContentId, updates)}
      onRemove={(id) => removeAnnotation(targetContentId, id)}
      onRemoveMany={(ids) => removeAnnotationsMany(targetContentId, ids)}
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
    <div
      ref={toolsMenuRef}
      className="reader-settings-popover reader-toolbar-popover-fixed"
      data-theme={theme}
      style={{
        left: toolsMenuPosition.left,
        top: toolsMenuPosition.bottom === null ? toolsMenuPosition.top : 'auto',
        bottom: toolsMenuPosition.bottom ?? 'auto',
        maxHeight: toolsMenuPosition.maxHeight,
      }}
    >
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
          <label className="reader-finger-mode">
            <input
              type="checkbox"
              checked={settings.straightLineHighlighter}
              onChange={(event) => setSettings((current) => ({
                ...current,
                straightLineHighlighter: event.target.checked,
              }))}
            />
            Straight Line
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
    if (!stage) {
      setRenderError('Could not find the PDF page to place this sticker.')
      return
    }
    const stageBounds = stage.getBoundingClientRect()
    const centerX = stageBounds.left + stage.clientLeft + stage.clientWidth / 2
    const centerY = stageBounds.top + stage.clientTop + stage.clientHeight / 2
    const page = Array.from(stage.querySelectorAll<HTMLElement>(
      '.reader-page-item[data-reader-page-number]',
    )).map((element) => {
      const bounds = element.getBoundingClientRect()
      return {
        element,
        bounds,
        distance: Math.hypot(
          bounds.left + bounds.width / 2 - centerX,
          bounds.top + bounds.height / 2 - centerY,
        ),
      }
    }).sort((left, right) => left.distance - right.distance)[0]
    const pageNumber = Number(page?.element.dataset.readerPageNumber)
    const targetContentId = page?.element.dataset.readerContentId
    const pageBounds = page?.bounds
    if (!page || !targetContentId || !Number.isInteger(pageNumber) || pageNumber < 1 || !pageBounds?.width || !pageBounds.height) {
      setRenderError('Could not find the visible PDF page to place this sticker.')
      return
    }
    const width = 0.1
    const height = 0.1
    const x = Math.min(
      1 - width,
      Math.max(0, (centerX - pageBounds.left) / pageBounds.width - width / 2),
    )
    const y = Math.min(
      1 - height,
      Math.max(0, (centerY - pageBounds.top) / pageBounds.height - height / 2),
    )
    setPageFromObservation(pageNumber)
    commitAnnotation(targetContentId, 'sticker', {
      x,
      y,
      width,
      height,
      rotation: 0,
      sticker: symbol,
    })
    setTool('hand')
    setOpenPopover(null)
  }
  const startDockDrag = (event: React.PointerEvent<HTMLButtonElement>) => {
    event.stopPropagation()
    if (openPopover) setOpenPopover(null)
    const dock = dockRef.current
    if (!dock) return
    const bounds = dock.getBoundingClientRect()
    dock.style.left = '0px'
    dock.style.top = '0px'
    dock.style.bottom = 'auto'
    dock.style.transform = `translate3d(${dockState.left}px, ${dockState.top}px, 0)`
    dragRef.current = {
      pointerId: event.pointerId,
      offsetX: event.clientX - bounds.left,
      offsetY: event.clientY - bounds.top,
      startX: event.clientX,
      startY: event.clientY,
      width: bounds.width,
      height: bounds.height,
      dx: dockState.left,
      dy: dockState.top,
      moved: false,
    }
    event.currentTarget.setPointerCapture(event.pointerId)
  }
  const moveDock = (event: React.PointerEvent<HTMLButtonElement>) => {
    const drag = dragRef.current
    const dock = dockRef.current
    if (!drag || drag.pointerId !== event.pointerId || !dock) return
    if (!drag.moved) {
      if (Math.hypot(event.clientX - drag.startX, event.clientY - drag.startY) <= 6) return
      drag.moved = true
      dock.classList.add('reader-dock-dragging')
      dock.style.transition = 'none'
      dock.style.willChange = 'transform'
      dock.style.backdropFilter = 'none'
      setIsDockDragging(true)
    }
    event.preventDefault()
    const margin = 8
    const minX = margin
    const maxX = Math.max(minX, window.innerWidth - drag.width - margin)
    const minY = headerHeight + margin
    const maxY = Math.max(minY, window.innerHeight - drag.height - margin)
    drag.dx = Math.max(minX, Math.min(maxX, event.clientX - drag.offsetX))
    drag.dy = Math.max(minY, Math.min(maxY, event.clientY - drag.offsetY))
    if (dockDragFrameRef.current === null) {
      dockDragFrameRef.current = window.requestAnimationFrame(() => {
        dockDragFrameRef.current = null
        const current = dragRef.current
        if (!current || !dockRef.current) return
        dockRef.current.style.transform = `translate3d(${current.dx}px, ${current.dy}px, 0)`
      })
    }
  }
  const finishDockDrag = (event: React.PointerEvent<HTMLButtonElement>) => {
    const captureTarget = event.currentTarget
    const drag = dragRef.current
    if (drag?.pointerId !== event.pointerId) return
    if (dockDragFrameRef.current !== null) {
      window.cancelAnimationFrame(dockDragFrameRef.current)
      dockDragFrameRef.current = null
    }
    try {
      const dock = dockRef.current
      if (dock && drag.moved) {
        const margin = 8
        const minY = headerHeight + margin
        const maxX = Math.max(margin, window.innerWidth - drag.width - margin)
        const maxY = Math.max(minY, window.innerHeight - drag.height - margin)
        if (event.type !== 'pointercancel') {
          drag.dx = Math.max(margin, Math.min(maxX, event.clientX - drag.offsetX))
          drag.dy = Math.max(minY, Math.min(maxY, event.clientY - drag.offsetY))
        }
        dock.style.transform = `translate3d(${drag.dx}px, ${drag.dy}px, 0)`
        dock.getBoundingClientRect()
        const edge = event.type === 'pointercancel'
          ? dockState?.edge ?? dockEdgeForPosition(
              drag.dx,
              drag.dy,
              drag.width,
              drag.height,
            )
          : dockEdgeForPointer(event.clientX, event.clientY)
        const orientation = orientationForEdge(edge)
        dock.classList.toggle('dock-vertical', orientation === 'vertical')
        dock.classList.toggle('dock-horizontal', orientation === 'horizontal')
        const targetBounds = dock.getBoundingClientRect()
        const snapped = snapDockState(
          edge,
          drag.dx,
          drag.dy,
          targetBounds.width,
          targetBounds.height,
          readerHeaderHeight(readerRef.current),
        )
        setDockState(snapped)
        dock.classList.remove('reader-dock-dragging')
        dock.dataset.dragging = 'false'
        dock.style.transition = ''
        dock.style.transform = `translate3d(${snapped.left}px, ${snapped.top}px, 0)`
        suppressDockClickRef.current = true
        window.setTimeout(() => {
          suppressDockClickRef.current = false
        }, 0)
        try {
          localStorage.setItem(
            'minepdf-reader-dock-position',
            JSON.stringify(snapped),
          )
        } catch (error) {
          console.error('Could not save the reader dock position.', error)
        }
      }
    } finally {
      if (dockDragFrameRef.current !== null) {
        window.cancelAnimationFrame(dockDragFrameRef.current)
        dockDragFrameRef.current = null
      }
      dragRef.current = null
      const dock = dockRef.current
      if (dock) {
        dock.style.willChange = ''
        dock.style.backdropFilter = ''
        dock.classList.remove('reader-dock-dragging')
        dock.dataset.dragging = 'false'
        dock.style.transition = ''
      }
      setIsDockDragging(false)
      if (captureTarget.hasPointerCapture(event.pointerId)) {
        captureTarget.releasePointerCapture(event.pointerId)
      }
    }
  }
  const renderStickerPicker = () => {
    const items = stickerCategory === 'emoji' ? emojiItems : stickerItems
    return (
      <div className="reader-sticker-picker-content">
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

  const activeSecondaryTool = secondaryTools.find((item) => item.id === tool)
  const hasActiveSecondaryTool = Boolean(activeSecondaryTool)

  const openToolsMenu = (event: React.MouseEvent<HTMLButtonElement>) =>
    openFixedPopover('tools', event, 210)
  const activeDockTool = tools.find(({ id }) => id === tool) ??
    secondaryTools.find(({ id }) => id === tool)
  const ActiveToolIcon = activeDockTool?.icon ?? Hand

  return (
    <div
      className={`app-shell reader-shell ${focusMode ? 'reader-focus-mode' : ''} ${headerHidden ? 'reader-header-hidden' : ''}`}
      data-theme={theme}
      data-save-state={saveState}
      ref={setReaderRootRef}
    >
      <header className="reader-header">
        <button
          type="button"
          className="reader-back-button"
          onClick={onClose}
          title="Back"
          aria-label="Back"
        >
          <span>Back</span><ArrowLeft size={18} />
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
                <button onClick={() => void exportAnnotatedPdf()} disabled={isExporting}>
                  <Download size={15} /> {isExporting ? 'Exporting PDF…' : 'Export Annotated PDF'}
                </button>
                <button onClick={() => { fileInputRef.current?.click(); setOpenPopover(null) }}><ArrowDown size={15} /> Restore annotation backup</button>
                {document.fileType === 'image' && <button onClick={() => { setRotation((value) => (value + 90) % 360); setOpenPopover(null) }}><RotateCw size={15} /> Rotate image</button>}
              </div>
            )}
          </div>
        </div>
      </header>

      <div
        className={`reader-toolbar dock-${dockState?.orientation ?? 'horizontal'} dock-edge-${dockState?.edge ?? 'bottom'}${dockCollapsed ? ' dock-collapsed' : ''}`}
        data-dragging={isDockDragging}
        ref={dockRef}
        data-dock-edge={dockState?.edge ?? 'bottom'}
        data-dock-orientation={dockState?.orientation ?? 'horizontal'}
        style={dockState ? ({
          left: 0,
          top: 0,
          bottom: 'auto',
          transform: `translate3d(${dockState.left}px, ${dockState.top}px, 0)`,
          '--reader-header-height': `${headerHeight}px`,
        } as CSSProperties) : undefined}
      >
        {dockCollapsed ? (
          <button
            type="button"
            className="reader-dock-collapsed-button"
            aria-label={`Expand reader tools; active tool: ${activeDockTool?.label ?? 'Hand'}`}
            aria-expanded={false}
            title="Expand reader tools"
            onPointerDown={startDockDrag}
            onPointerMove={moveDock}
            onPointerUp={finishDockDrag}
            onPointerCancel={finishDockDrag}
            onClick={() => {
              if (suppressDockClickRef.current) {
                suppressDockClickRef.current = false
                return
              }
              setDockCollapsed(false)
            }}
          >
            <ActiveToolIcon size={19} />
          </button>
        ) : (
          <>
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
              onClick={(event) => activateTool(id, event)}
              aria-label={label}
              aria-pressed={tool === id}
              title={label}
            >
              <Icon size={17} />
            </button>
          ))}
          <div className="reader-menu-anchor">
            <button
              className={`reader-tool-button ${openPopover === 'tools' ? 'active' : ''} ${hasActiveSecondaryTool ? 'reader-secondary-tool-active' : ''}`}
              onClick={openToolsMenu}
              aria-label="More annotation tools"
              aria-expanded={openPopover === 'tools'}
              title="More tools"
            >
              <MoreHorizontal size={17} />
            </button>
            {openPopover === 'tools' && createPortal(
              <div
                ref={toolsMenuRef}
                className="reader-tools-menu reader-tools-menu-fixed"
                data-theme={theme}
                style={{
                  left: toolsMenuPosition.left,
                  top: toolsMenuPosition.bottom === null ? toolsMenuPosition.top : 'auto',
                  bottom: toolsMenuPosition.bottom ?? 'auto',
                  maxHeight: toolsMenuPosition.maxHeight,
                }}
              >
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
              </div>,
              window.document.body,
            )}
          </div>
          <div className="reader-menu-anchor reader-tool-settings-anchor" />
          {openPopover === 'settings' && createPortal(
            renderToolSettings(),
            window.document.body,
          )}
          <div className="reader-menu-anchor">
            <button
              className={`reader-tool-button ${openPopover === 'stickers' ? 'active' : ''}`}
              onClick={(event) => openFixedPopover('stickers', event, 282)}
              aria-label="Stickers and emojis"
              aria-expanded={openPopover === 'stickers'}
              title="Stickers and emojis"
            >
              <Smile size={17} />
            </button>
            {openPopover === 'stickers' && createPortal(
              <div
                ref={toolsMenuRef}
                className="reader-sticker-popover reader-toolbar-popover-fixed"
                data-theme={theme}
                style={{
                  left: toolsMenuPosition.left,
                  top: toolsMenuPosition.bottom === null ? toolsMenuPosition.top : 'auto',
                  bottom: toolsMenuPosition.bottom ?? 'auto',
                  maxHeight: toolsMenuPosition.maxHeight,
                }}
              >
                {renderStickerPicker()}
              </div>,
              window.document.body,
            )}
          </div>
        </div>

        <div className="reader-zoom-controls" aria-label="Zoom controls">
          <button className="reader-icon-button" onClick={() => adjustZoom(-0.1)} aria-label="Zoom out" title="Zoom out"><ZoomOut size={17} /></button>
          <span>{Math.round(zoom * 100)}%</span>
          <button className="reader-icon-button" onClick={() => adjustZoom(0.1)} aria-label="Zoom in" title="Zoom in"><ZoomIn size={17} /></button>
          <button className="reader-fit-button" onClick={fitWidth} title="Fit width" aria-label="Fit width">
            <span className="reader-fit-full">Fit width</span><span className="reader-fit-short">FW</span>
          </button>
          <button className="reader-fit-button reader-fit-page" onClick={fitPage} title="Fit page" aria-label="Fit page">
            <span className="reader-fit-full">Fit page</span><span className="reader-fit-short">FP</span>
          </button>
          <button className="reader-fit-button reader-actual-size" onClick={() => updateZoom(1)} title="100%" aria-label="100%">
            <span className="reader-fit-full">100%</span><span className="reader-fit-short">100</span>
          </button>
        </div>
            <button
              type="button"
              className="reader-icon-button reader-dock-collapse"
              onClick={() => {
                setOpenPopover(null)
                setDockCollapsed(true)
              }}
              aria-expanded={true}
              aria-label="Collapse reader tools"
              title="Collapse toolbar"
            >
              <Minimize2 size={16} />
            </button>
          </>
        )}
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
              <button
                className="reader-search-close"
                onClick={() => {
                  setOpenPopover(null)
                  setSearchQuery('')
                  setSearchHits([])
                  setSearchIndex(0)
                  setSearchMessage('')
                }}
                aria-label="Close document search"
              >
                <X size={16} />
              </button>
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
                      activeSearchHit={searchHits[searchIndex] ?? null}
                      onCommit={(kind, payload, existing, dropTargetContentId) =>
                        commitAnnotation(dropTargetContentId ?? pageContentId, kind, payload, existing)}
                      onCommitMany={(updates) => commitAnnotationMany(pageContentId, updates)}
                      onRemove={(id) => removeAnnotation(pageContentId, id)}
                      onRemoveMany={(ids) => removeAnnotationsMany(pageContentId, ids)}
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
