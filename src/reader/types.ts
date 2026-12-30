import type { AnnotationKind, AnnotationRecord, DocumentKind } from '../storage'

export type ReaderTool =
  | 'hand'
  | 'highlighter'
  | 'pencil'
  | 'eraser'
  | 'underline'
  | 'strikethrough'
  | 'text-note'
  | 'sticky-note'
  | 'rectangle'
  | 'ellipse'
  | 'arrow'
  | 'line'
  | 'lasso'
  | 'laser'
  | 'sticker'

export type ReaderPoint = {
  x: number
  y: number
  pressure: number
}

export type AnnotationGeometry = {
  points?: ReaderPoint[]
  x?: number
  y?: number
  width?: number
  height?: number
  rotation?: number
  rects?: Array<{ x: number; y: number; width: number; height: number }>
  color?: string
  thickness?: number
  normalizedThickness?: boolean
  opacity?: number
  sticker?: string
  title?: string
  text?: string
}

export type ReaderAnnotation = AnnotationRecord & {
  documentType: DocumentKind
  kind: AnnotationKind
  payload: AnnotationGeometry
}

export type ToolSettings = {
  color: string
  thickness: number
  highlighterThickness: number
  opacity: number
  eraserSize: number
  fingerDrawing: boolean
  straightLineHighlighter: boolean
}

export const initialToolSettings: ToolSettings = {
  color: '#f5cc39',
  thickness: 3,
  highlighterThickness: 14,
  opacity: 0.36,
  eraserSize: 24,
  fingerDrawing: true,
  straightLineHighlighter: false,
}

export function contentIdFor(kind: DocumentKind, pageNumber: number) {
  const prefix = kind === 'image' ? 'image' : kind
  return `${prefix}:${pageNumber}`
}

export function pageNumberFromContentId(contentId: string | undefined) {
  if (!contentId) return 1
  const pageNumber = Number(contentId.split(':').at(-1))
  return Number.isInteger(pageNumber) && pageNumber > 0 ? pageNumber : 1
}

export function isReaderAnnotation(value: AnnotationRecord): value is ReaderAnnotation {
  const payload = value.payload
  if (!payload || typeof payload !== 'object') return false
  return typeof value.id === 'string' &&
    typeof value.documentId === 'string' &&
    typeof value.contentId === 'string' &&
    typeof value.documentType === 'string' &&
    typeof value.kind === 'string'
}
