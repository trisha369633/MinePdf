import { useCallback, useEffect, useRef, useState } from 'react'
import { createPortal } from 'react-dom'
import { RotateCw, X } from 'lucide-react'
import type { AnnotationKind } from '../storage'
import type { AnnotationGeometry, ReaderAnnotation, ReaderPoint, ReaderTool, ToolSettings } from './types'

type Props = {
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
  onCommitMany?: (updates: Array<{ annotation: ReaderAnnotation; payload: AnnotationGeometry }>) => void
  onRemove: (id: string) => void
  onRemoveMany?: (ids: string[]) => void
  onCreateNote: (point: ReaderPoint, kind: 'text-note' | 'sticky-note') => void
  onEditNote: (annotation: ReaderAnnotation) => void
}

type ActiveGesture = {
  pointerId: number
  start: ReaderPoint
  points: ReaderPoint[]
}

type LassoSelection = {
  ids: string[]
  bounds: { left: number; top: number; width: number; height: number }
}

type CanvasSize = {
  width: number
  height: number
  pixelRatio: number
}

type ResizeHandle = 'top-left' | 'top-right' | 'bottom-left' | 'bottom-right'

type TransformGesture = {
  pointerId: number
  annotation: ReaderAnnotation
  sourcePage: HTMLElement | null
  mode: 'move' | 'resize' | 'rotate'
  handle: ResizeHandle | null
  aspectRatio: number
  rotation: number
  liveRotation: number
  lastAngle: number
  center: { x: number; y: number }
  captureTarget: HTMLElement
  startClientX: number
  startClientY: number
  grabOffsetX: number
  grabOffsetY: number
  startRect: { left: number; top: number; width: number; height: number }
  x: number
  y: number
  width: number
  height: number
}

type TransformPreview = Pick<TransformGesture, 'x' | 'y' | 'width' | 'height'> & {
  annotationId: string
  fixed?: { left: number; top: number; width: number; height: number }
  targetContentId?: string
}

type TransformResult = {
  x: number
  y: number
  width: number
  height: number
  rotation: number
  targetContentId?: string
}

const LASER_FADE_DURATION = 2400

function findPageAtPoint(sourcePage: HTMLElement | null, clientX: number, clientY: number) {
  const stage = sourcePage?.closest<HTMLElement>('.reader-stage')
  if (!stage) return null
  for (const page of stage.querySelectorAll<HTMLElement>('.reader-page-item[data-page-number]')) {
    const bounds = page.getBoundingClientRect()
    if (
      clientX >= bounds.left &&
      clientX <= bounds.right &&
      clientY >= bounds.top &&
      clientY <= bounds.bottom
    ) {
      const targetContentId = page.dataset.readerContentId
      if (targetContentId) return { bounds, targetContentId }
    }
  }
  return null
}

function isPoint(value: unknown): value is ReaderPoint {
  if (!value || typeof value !== 'object') return false
  const point = value as Record<string, unknown>
  return typeof point.x === 'number' && typeof point.y === 'number'
}

function readPoints(annotation: ReaderAnnotation) {
  const points = annotation.payload.points
  return Array.isArray(points) ? points.filter(isPoint) : []
}

function isCanvasAnnotationTool(
  tool: ReaderTool,
): tool is 'highlighter' | 'pencil' | 'underline' | 'strikethrough' | 'rectangle' | 'ellipse' | 'arrow' | 'line' | 'lasso' | 'laser' {
  return tool === 'highlighter' ||
    tool === 'pencil' ||
    tool === 'underline' ||
    tool === 'strikethrough' ||
    tool === 'rectangle' ||
    tool === 'ellipse' ||
    tool === 'arrow' ||
    tool === 'line' ||
    tool === 'lasso' ||
    tool === 'laser'
}

function annotationBounds(annotation: ReaderAnnotation): {
  left: number
  top: number
  right: number
  bottom: number
} | null {
  const payload = annotation.payload
  if (typeof payload.x === 'number' && typeof payload.y === 'number' &&
      typeof payload.width === 'number' && typeof payload.height === 'number') {
    return {
      left: payload.x,
      top: payload.y,
      right: payload.x + payload.width,
      bottom: payload.y + payload.height,
    }
  }
  const points = readPoints(annotation)
  if (!points.length) return null
  const xs = points.map((point) => point.x)
  const ys = points.map((point) => point.y)
  return {
    left: Math.min(...xs),
    top: Math.min(...ys),
    right: Math.max(...xs),
    bottom: Math.max(...ys),
  }
}

function pointInsideLoop(point: ReaderPoint, loop: ReaderPoint[]) {
  let inside = false
  for (let index = 0, previous = loop.length - 1; index < loop.length; previous = index++) {
    const current = loop[index]
    const before = loop[previous]
    const intersects = current.y > point.y !== before.y > point.y &&
      point.x < (before.x - current.x) * (point.y - current.y) /
        (before.y - current.y || 0.000001) + current.x
    if (intersects) inside = !inside
  }
  return inside
}

function pointAt(event: React.PointerEvent<HTMLCanvasElement>): ReaderPoint {
  const bounds = event.currentTarget.getBoundingClientRect()
  return {
    x: Math.min(1, Math.max(0, (event.clientX - bounds.left) / bounds.width)),
    y: Math.min(1, Math.max(0, (event.clientY - bounds.top) / bounds.height)),
    pressure: event.pressure > 0 ? event.pressure : 0.5,
  }
}

function hitAnnotation(
  annotation: ReaderAnnotation,
  point: ReaderPoint,
  width: number,
  height: number,
  radius: number,
) {
  const payload = annotation.payload
  const targetX = point.x * width
  const targetY = point.y * height
  if (Array.isArray(payload.rects) && payload.rects.length) {
    return payload.rects.some((rect) => {
      const left = rect.x * width
      const top = rect.y * height
      const right = left + rect.width * width
      const bottom = top + rect.height * height
      return targetX >= left - radius && targetX <= right + radius &&
        targetY >= top - radius && targetY <= bottom + radius
    })
  }

  const x = payload.x
  const y = payload.y
  const annotationWidth = payload.width
  const annotationHeight = payload.height
  const hasBounds = typeof x === 'number' && typeof y === 'number' &&
    typeof annotationWidth === 'number' && typeof annotationHeight === 'number'
  if (
    hasBounds &&
    (annotation.kind === 'rectangle' ||
      annotation.kind === 'ellipse' ||
      annotation.kind === 'text-note' ||
      annotation.kind === 'sticky-note' ||
      annotation.kind === 'sticker')
  ) {
    const left = x * width
    const top = y * height
    const right = (x + annotationWidth) * width
    const bottom = (y + annotationHeight) * height
    return targetX >= left - radius && targetX <= right + radius &&
      targetY >= top - radius && targetY <= bottom + radius
  }

  const points = readPoints(annotation)
  const toPixels = (item: ReaderPoint) => ({ x: item.x * width, y: item.y * height })

  if (points.length) {
    const target = { x: targetX, y: targetY }
    if (points.length === 1) {
      const sample = toPixels(points[0])
      return Math.hypot(target.x - sample.x, target.y - sample.y) <= radius
    }
    for (let index = 1; index < points.length; index += 1) {
      const from = toPixels(points[index - 1])
      const to = toPixels(points[index])
      const deltaX = to.x - from.x
      const deltaY = to.y - from.y
      const lengthSquared = deltaX * deltaX + deltaY * deltaY
      const amount = lengthSquared
        ? Math.min(1, Math.max(0, ((target.x - from.x) * deltaX + (target.y - from.y) * deltaY) / lengthSquared))
        : 0
      const closestX = from.x + amount * deltaX
      const closestY = from.y + amount * deltaY
      if (Math.hypot(target.x - closestX, target.y - closestY) <= radius) return true
    }
    return false
  }

  if (!hasBounds) return false
  const left = x * width
  const top = y * height
  const right = (x + annotationWidth) * width
  const bottom = (y + annotationHeight) * height
  return targetX >= left - radius && targetX <= right + radius &&
    targetY >= top - radius && targetY <= bottom + radius
}

function cursorForTool(tool: ReaderTool, color: string, eraserSize: number) {
  const svgCursor = (svg: string, x: number, y: number) =>
    `url("data:image/svg+xml,${encodeURIComponent(svg)}") ${x} ${y}, default`
  if (tool === 'pencil') {
    const svg = `<svg xmlns="http://www.w3.org/2000/svg" width="32" height="32" viewBox="0 0 32 32"><path d="m6 24 13-17 6 6-13 17H6z" fill="${color}" stroke="#24384b" stroke-width="1.5"/><path d="m6 24 6 6-6 1z" fill="#fff" stroke="#24384b" stroke-width="1.2"/></svg>`
    return svgCursor(svg, 7, 25)
  }
  if (tool === 'highlighter') {
    const svg = `<svg xmlns="http://www.w3.org/2000/svg" width="34" height="34" viewBox="0 0 34 34"><path d="m6 22 13-15 9 8-13 15H8z" fill="${color}" stroke="#24384b" stroke-width="1.6"/><path d="m8 22 10 8H8z" fill="#f8f6e8" stroke="#24384b" stroke-width="1.2"/><path d="m18 9 8 7" stroke="#24384b" stroke-width="1.2"/></svg>`
    return svgCursor(svg, 8, 25)
  }
  if (tool === 'eraser') {
    const size = Math.min(80, Math.max(12, Math.round(eraserSize)))
    const inset = Math.max(1, size * 0.06)
    const radius = size / 2 - inset
    const svg = `<svg xmlns="http://www.w3.org/2000/svg" width="${size}" height="${size}" viewBox="0 0 ${size} ${size}"><circle cx="${size / 2}" cy="${size / 2}" r="${radius}" fill="rgba(255,255,255,.28)" stroke="#29445f" stroke-width="${Math.max(1, size * 0.035)}"/></svg>`
    return svgCursor(svg, size / 2, size / 2)
  }
  return tool === 'hand' ? 'grab' : 'default'
}

function drawPath(context: CanvasRenderingContext2D, points: ReaderPoint[], width: number, height: number) {
  if (!points.length) return
  context.beginPath()
  if (points.length === 1) {
    context.arc(points[0].x * width, points[0].y * height, Math.max(1, context.lineWidth / 2), 0, Math.PI * 2)
    context.fill()
    return
  }
  context.moveTo(points[0].x * width, points[0].y * height)
  for (const point of points.slice(1)) context.lineTo(point.x * width, point.y * height)
  context.stroke()
}

function drawAnnotation(
  context: CanvasRenderingContext2D,
  annotation: ReaderAnnotation,
  width: number,
  height: number,
) {
  const payload = annotation.payload
  context.save()
  context.strokeStyle = typeof payload.color === 'string' ? payload.color : '#f5cc39'
  context.fillStyle = context.strokeStyle
  context.lineWidth = typeof payload.thickness === 'number'
    ? payload.normalizedThickness ? payload.thickness * width : payload.thickness
    : 3
  context.lineCap = 'round'
  context.lineJoin = 'round'
  context.globalAlpha = annotation.kind === 'highlighter'
    ? 0.35
    : typeof payload.opacity === 'number' ? payload.opacity : 1
  context.globalCompositeOperation = annotation.kind === 'highlighter' ? 'multiply' : 'source-over'

  if (['highlighter', 'pencil', 'underline', 'strikethrough'].includes(annotation.kind)) {
    const rects = Array.isArray(payload.rects) ? payload.rects : []
    if (rects.length) {
      for (const rect of rects) {
        const x = rect.x * width
        const y = rect.y * height
        const rectWidth = rect.width * width
        const rectHeight = rect.height * height
        if (annotation.kind === 'highlighter') context.fillRect(x, y, rectWidth, rectHeight)
        else {
          context.beginPath()
          const lineY = annotation.kind === 'underline' ? y + rectHeight : y + rectHeight / 2
          context.moveTo(x, lineY)
          context.lineTo(x + rectWidth, lineY)
          context.stroke()
        }
      }
    } else {
      drawPath(context, readPoints(annotation), width, height)
    }
  } else if (annotation.kind === 'rectangle') {
    context.strokeRect(
      (payload.x ?? 0) * width,
      (payload.y ?? 0) * height,
      (payload.width ?? 0) * width,
      (payload.height ?? 0) * height,
    )
  } else if (annotation.kind === 'ellipse') {
    const x = (payload.x ?? 0) * width
    const y = (payload.y ?? 0) * height
    const ellipseWidth = (payload.width ?? 0) * width
    const ellipseHeight = (payload.height ?? 0) * height
    context.beginPath()
    context.ellipse(
      x + ellipseWidth / 2,
      y + ellipseHeight / 2,
      Math.abs(ellipseWidth / 2),
      Math.abs(ellipseHeight / 2),
      0,
      0,
      Math.PI * 2,
    )
    context.stroke()
  } else if (annotation.kind === 'arrow' || annotation.kind === 'line') {
    const points = readPoints(annotation)
    drawPath(context, points, width, height)
    if (annotation.kind === 'arrow' && points.length > 1) {
      const from = points[points.length - 2]
      const to = points[points.length - 1]
      const angle = Math.atan2((to.y - from.y) * height, (to.x - from.x) * width)
      const x = to.x * width
      const y = to.y * height
      const headLength = 10 + context.lineWidth
      context.beginPath()
      context.moveTo(x, y)
      context.lineTo(
        x - headLength * Math.cos(angle - Math.PI / 6),
        y - headLength * Math.sin(angle - Math.PI / 6),
      )
      context.moveTo(x, y)
      context.lineTo(
        x - headLength * Math.cos(angle + Math.PI / 6),
        y - headLength * Math.sin(angle + Math.PI / 6),
      )
      context.stroke()
    }
  }
  context.restore()
}

export default function AnnotationLayer({
  contentId,
  annotations,
  tool,
  settings,
  showAnnotations,
  onCommit,
  onCommitMany,
  onRemove,
  onRemoveMany,
  onCreateNote,
  onEditNote,
}: Props) {
  const canvasRef = useRef<HTMLCanvasElement>(null)
  const gestureRef = useRef<ActiveGesture | null>(null)
  const touchPointersRef = useRef(new Set<number>())
  const erasedRef = useRef<Set<string>>(new Set())
  const transformRef = useRef<TransformGesture | null>(null)
  const autoScrollFrameRef = useRef<number | null>(null)
  const dragClientYRef = useRef<number | null>(null)
  const dragDeltaRef = useRef({ x: 0, y: 0 })
  const dragFrameRef = useRef<number | null>(null)
  const dragPreviewRef = useRef<HTMLElement>(null)
  const dragViewerRef = useRef<HTMLElement>(null)
  const selectedAnnotationRef = useRef<HTMLElement>(null)
  const stickerSymbolRef = useRef<HTMLDivElement>(null)
  const transformMovedRef = useRef(false)
  const transformPreviewFrameRef = useRef<number | null>(null)
  const stickerPreviewRef = useRef<TransformResult | null>(null)
  const liveFrameRef = useRef<number | null>(null)
  const lassoGroupRef = useRef<HTMLDivElement>(null)
  const lassoDragFrameRef = useRef<number | null>(null)
  const lassoDragRef = useRef<{ pointerId: number; startX: number; startY: number; dx: number; dy: number } | null>(null)
  const [lassoSelection, setLassoSelection] = useState<LassoSelection | null>(null)
  const [transformPreview, setTransformPreview] = useState<TransformPreview | null>(null)
  const [selection, setSelection] = useState<{ annotationId: string; contentId: string } | null>(null)
  const [canvasSize, setCanvasSize] = useState<CanvasSize>({ width: 0, height: 0, pixelRatio: 1 })
  const selectedAnnotationId = showAnnotations && tool === 'hand' && selection?.contentId === contentId
    ? selection.annotationId
    : null
  const selectAnnotation = (annotationId: string) => setSelection({ annotationId, contentId })
  const clearSelection = () => setSelection(null)
  const inputActive = tool !== 'hand'
  const drawingThickness = tool === 'highlighter'
    ? settings.highlighterThickness
    : settings.thickness

  const autoScrollDuringDrag = () => {
    autoScrollFrameRef.current = null
    const current = transformRef.current
    const pointerY = dragClientYRef.current
    const stage = current?.sourcePage?.closest<HTMLElement>('.reader-stage')
    if (!current || current.mode !== 'move' || pointerY === null || !stage) return

    const bounds = stage.getBoundingClientRect()
    const edgeSize = 68
    const topProximity = Math.max(0, edgeSize - (pointerY - bounds.top))
    const bottomProximity = Math.max(0, edgeSize - (bounds.bottom - pointerY))
    const delta = topProximity
      ? -Math.max(1, Math.round(topProximity / edgeSize * 8))
      : bottomProximity
        ? Math.max(1, Math.round(bottomProximity / edgeSize * 8))
        : 0
    const previousScrollTop = stage.scrollTop
    if (delta) stage.scrollTop += delta
    if (stage.scrollTop !== previousScrollTop) {
      autoScrollFrameRef.current = window.requestAnimationFrame(autoScrollDuringDrag)
    }
  }

  const stopAutoScroll = () => {
    dragClientYRef.current = null
    if (autoScrollFrameRef.current !== null) {
      window.cancelAnimationFrame(autoScrollFrameRef.current)
      autoScrollFrameRef.current = null
    }
  }

  const setViewerDragState = (active: boolean) => {
    if (active) {
      dragViewerRef.current = canvasRef.current?.closest<HTMLElement>('.reader-stage') ?? null
    }
    dragViewerRef.current?.classList.toggle('reader-dragging-annotation', active)
    if (!active) dragViewerRef.current = null
  }

  useEffect(() => () => {
    if (autoScrollFrameRef.current !== null) {
      window.cancelAnimationFrame(autoScrollFrameRef.current)
    }
    if (dragFrameRef.current !== null) {
      window.cancelAnimationFrame(dragFrameRef.current)
    }
    if (transformPreviewFrameRef.current !== null) {
      window.cancelAnimationFrame(transformPreviewFrameRef.current)
    }
  }, [])

  useEffect(() => {
    if (!selectedAnnotationId) return
    const handlePointerDown = (event: PointerEvent) => {
      if (!(event.target instanceof Node) || !selectedAnnotationRef.current?.contains(event.target)) {
        setSelection(null)
      }
    }
    document.addEventListener('pointerdown', handlePointerDown, true)
    return () => document.removeEventListener('pointerdown', handlePointerDown, true)
  }, [selectedAnnotationId])

  useEffect(() => {
    const canvas = canvasRef.current
    if (!canvas) return
    const resize = () => {
      const bounds = canvas.getBoundingClientRect()
      const pixelRatio = window.devicePixelRatio || 1
      const backingWidth = Math.max(1, Math.round(bounds.width * pixelRatio))
      const backingHeight = Math.max(1, Math.round(bounds.height * pixelRatio))
      if (canvas.width !== backingWidth) canvas.width = backingWidth
      if (canvas.height !== backingHeight) canvas.height = backingHeight
      setCanvasSize({ width: bounds.width, height: bounds.height, pixelRatio })
    }
    const observer = new ResizeObserver(resize)
    observer.observe(canvas)
    resize()
    return () => observer.disconnect()
  }, [])

  const renderCanvas = useCallback((activeGesture: ActiveGesture | null = null, laserOpacity = 1) => {
    const canvas = canvasRef.current
    const context = canvas?.getContext('2d')
    if (!canvas || !context || !canvasSize.width || !canvasSize.height) return

    context.setTransform(canvasSize.pixelRatio, 0, 0, canvasSize.pixelRatio, 0, 0)
    context.clearRect(0, 0, canvasSize.width, canvasSize.height)
    if (showAnnotations) {
      for (const annotation of annotations) {
        drawAnnotation(context, annotation, canvasSize.width, canvasSize.height)
      }
    }
    if (activeGesture && isCanvasAnnotationTool(tool)) {
      if (tool === 'laser') {
        const pulse = 0.88 + Math.sin(Date.now() / 120) * 0.12
        context.save()
        context.globalAlpha = pulse * laserOpacity
        context.strokeStyle = '#ff2ad4'
        context.shadowColor = '#ff2ad4'
        context.shadowBlur = 18
        context.lineWidth = 9
        context.lineCap = 'round'
        context.beginPath()
        activeGesture.points.forEach((point, index) => {
          const x = point.x * canvasSize.width
          const y = point.y * canvasSize.height
          if (index === 0) context.moveTo(x, y)
          else context.lineTo(x, y)
        })
        context.stroke()
        context.shadowBlur = 0
        context.globalAlpha = pulse * laserOpacity
        context.strokeStyle = '#ffffff'
        context.lineWidth = 2.4
        context.beginPath()
        activeGesture.points.forEach((point, index) => {
          const x = point.x * canvasSize.width
          const y = point.y * canvasSize.height
          if (index === 0) context.moveTo(x, y)
          else context.lineTo(x, y)
        })
        context.stroke()
        context.restore()
        return
      }
      if (tool === 'lasso') {
        context.save()
        context.setLineDash([7, 5])
        context.strokeStyle = settings.color
        context.lineWidth = 2
        context.beginPath()
        activeGesture.points.forEach((point, index) => {
          const x = point.x * canvasSize.width
          const y = point.y * canvasSize.height
          if (index === 0) context.moveTo(x, y)
          else context.lineTo(x, y)
        })
        context.closePath()
        context.stroke()
        context.restore()
        return
      }
      const preview: ReaderAnnotation = {
        id: 'preview',
        documentId: '',
        documentType: 'pdf',
        contentId,
        kind: tool,
        payload: {
          points: activeGesture.points,
          x: Math.min(activeGesture.start.x, activeGesture.points.at(-1)?.x ?? activeGesture.start.x),
          y: Math.min(activeGesture.start.y, activeGesture.points.at(-1)?.y ?? activeGesture.start.y),
          width: Math.abs(activeGesture.start.x - (activeGesture.points.at(-1)?.x ?? activeGesture.start.x)),
          height: Math.abs(activeGesture.start.y - (activeGesture.points.at(-1)?.y ?? activeGesture.start.y)),
          color: settings.color,
          thickness: drawingThickness / Math.max(1, canvasSize.width),
          normalizedThickness: true,
          opacity: tool === 'highlighter' ? 0.35 : 1,
        },
        createdAt: 0,
        updatedAt: 0,
      }
      drawAnnotation(context, preview, canvasSize.width, canvasSize.height)
    }
  }, [annotations, canvasSize, contentId, drawingThickness, settings.color, showAnnotations, tool])

  const fadeLaserTrail = useCallback((gesture: ActiveGesture) => {
    const startedAt = Date.now()
    const fade = () => {
      const elapsed = Date.now() - startedAt
      if (elapsed >= LASER_FADE_DURATION) {
        renderCanvas()
        return
      }
      renderCanvas(gesture, 1 - elapsed / LASER_FADE_DURATION)
      window.requestAnimationFrame(fade)
    }
    window.requestAnimationFrame(fade)
  }, [renderCanvas])

  useEffect(() => {
    renderCanvas()
  }, [renderCanvas, tool])

  useEffect(() => {
    const cancelInk = () => {
      const current = gestureRef.current
      gestureRef.current = null
      if (liveFrameRef.current !== null) {
        window.cancelAnimationFrame(liveFrameRef.current)
        liveFrameRef.current = null
      }
      if (tool === 'laser' && current) {
        fadeLaserTrail(current)
        return
      }
      renderCanvas()
    }
    window.addEventListener('reader-cancel-ink', cancelInk)
    return () => window.removeEventListener('reader-cancel-ink', cancelInk)
  }, [fadeLaserTrail, renderCanvas, tool])

  const eraseAt = (event: React.PointerEvent<HTMLCanvasElement>) => {
    const point = pointAt(event)
    const bounds = event.currentTarget.getBoundingClientRect()
    const hits = annotations.filter((annotation) =>
      !erasedRef.current.has(annotation.id) &&
      hitAnnotation(annotation, point, bounds.width, bounds.height, settings.eraserSize / 2),
    )
    for (const hit of hits) {
      erasedRef.current.add(hit.id)
      onRemove(hit.id)
    }
  }

  const startTransform = (
    event: React.PointerEvent<HTMLElement>,
    annotation: ReaderAnnotation,
    mode: TransformGesture['mode'],
    handle: ResizeHandle | null = null,
  ) => {
    event.preventDefault()
    event.stopPropagation()
    window.getSelection()?.removeAllRanges()
    window.dispatchEvent(new Event('reader-clear-text-selection'))
    if (tool !== 'hand') return
    const x = typeof annotation.payload.x === 'number' ? annotation.payload.x : 0
    const y = typeof annotation.payload.y === 'number' ? annotation.payload.y : 0
    const width = typeof annotation.payload.width === 'number'
      ? annotation.payload.width
      : annotation.kind === 'sticker' ? 0.1 : 0.27
    const height = typeof annotation.payload.height === 'number'
      ? annotation.payload.height
      : annotation.kind === 'sticker' ? 0.1 : 0.16
    const bounds = canvasRef.current?.getBoundingClientRect()
    const itemBounds = selectedAnnotationRef.current?.getBoundingClientRect() ??
      event.currentTarget.getBoundingClientRect()
    const sourcePage = canvasRef.current?.closest<HTMLElement>('.reader-page-item') ?? null
    const rotation = typeof annotation.payload.rotation === 'number' ? annotation.payload.rotation : 0
    const center = {
      x: itemBounds.left + itemBounds.width / 2,
      y: itemBounds.top + itemBounds.height / 2,
    }
    const startAngle = Math.atan2(event.clientY - center.y, event.clientX - center.x) * (180 / Math.PI) + 90
    const aspectRatio = bounds?.width && bounds.height && height > 0
      ? Math.max(0.01, width * bounds.width / (height * bounds.height))
      : 1
    const next: TransformGesture = {
      pointerId: event.pointerId,
      annotation,
      sourcePage,
      mode,
      handle: mode === 'resize' ? handle ?? 'bottom-right' : null,
      aspectRatio,
      rotation,
      liveRotation: rotation,
      lastAngle: startAngle,
      center,
      captureTarget: event.currentTarget,
      startClientX: event.clientX,
      startClientY: event.clientY,
      grabOffsetX: event.clientX - itemBounds.left,
      grabOffsetY: event.clientY - itemBounds.top,
      startRect: {
        left: itemBounds.left,
        top: itemBounds.top,
        width: itemBounds.width,
        height: itemBounds.height,
      },
      x,
      y,
      width,
      height,
    }
    transformMovedRef.current = false
    dragDeltaRef.current = { x: 0, y: 0 }
    setViewerDragState(true)
    selectAnnotation(annotation.id)
    transformRef.current = next
    setTransformPreview({
      x,
      y,
      width,
      height,
      annotationId: annotation.id,
      ...(mode === 'move' && annotation.kind !== 'sticker'
        ? {
            fixed: {
              left: itemBounds.left,
              top: itemBounds.top,
              width: itemBounds.width,
              height: itemBounds.height,
            },
            targetContentId: annotation.contentId,
          }
        : {}),
    })
    event.currentTarget.setPointerCapture(event.pointerId)
  }

  const updateTransform = (event: React.PointerEvent<HTMLElement>) => {
    const current = transformRef.current
    const bounds = canvasRef.current?.getBoundingClientRect()
    if (!current || current.pointerId !== event.pointerId || !bounds?.width || !bounds.height) return null
    const deltaX = (event.clientX - current.startClientX) / bounds.width
    const deltaY = (event.clientY - current.startClientY) / bounds.height
    if (current.mode === 'move') {
      return {
        x: Math.max(0, Math.min(1 - current.width, current.x + deltaX)),
        y: Math.max(0, Math.min(1 - current.height, current.y + deltaY)),
        width: current.width,
        height: current.height,
        rotation: current.rotation,
      }
    }
    if (current.mode === 'rotate') {
      const angle = Math.atan2(
        event.clientY - current.center.y,
        event.clientX - current.center.x,
      ) * (180 / Math.PI) + 90
      let delta = angle - current.lastAngle
      if (delta > 180) delta -= 360
      else if (delta < -180) delta += 360
      current.liveRotation = (current.liveRotation + delta + 360) % 360
      current.lastAngle = angle
      return {
        x: current.x,
        y: current.y,
        width: current.width,
        height: current.height,
        rotation: current.liveRotation,
      }
    }
    const handle = current.handle ?? 'bottom-right'
    const horizontalDirection = handle.endsWith('left') ? -1 : 1
    const verticalDirection = handle.startsWith('top') ? -1 : 1
    const anchorX = horizontalDirection < 0 ? current.x + current.width : current.x
    const anchorY = verticalDirection < 0 ? current.y + current.height : current.y
    const startingHandleX = horizontalDirection < 0 ? current.x : current.x + current.width
    const startingHandleY = verticalDirection < 0 ? current.y : current.y + current.height
    const pointerX = startingHandleX + deltaX
    const pointerY = startingHandleY + deltaY
    const draggedWidth = Math.max(
      0,
      (pointerX - anchorX) * horizontalDirection * bounds.width,
    )
    const draggedHeight = Math.max(
      0,
      (pointerY - anchorY) * verticalDirection * bounds.height,
    )
    const maxWidth = Math.min(
      (horizontalDirection < 0 ? anchorX : 1 - anchorX) * bounds.width,
      (verticalDirection < 0 ? anchorY : 1 - anchorY) * bounds.height * current.aspectRatio,
      current.annotation.kind === 'sticker' ? 260 : Number.POSITIVE_INFINITY,
    )
    const minHeight = current.annotation.kind === 'sticker'
      ? 24
      : current.annotation.kind === 'sticky-note' ? 64 : 52
    const minWidth = Math.min(
      maxWidth,
      Math.max(current.annotation.kind === 'sticker' ? 24 : 58, minHeight * current.aspectRatio),
    )
    const resizedWidth = Math.max(
      minWidth,
      Math.min(maxWidth, Math.max(draggedWidth, draggedHeight * current.aspectRatio)),
    )
    const resizedHeight = resizedWidth / current.aspectRatio
    const width = resizedWidth / bounds.width
    const height = resizedHeight / bounds.height
    return {
      x: horizontalDirection < 0 ? anchorX - width : anchorX,
      y: verticalDirection < 0 ? anchorY - height : anchorY,
      width,
      height,
      rotation: current.rotation,
    }
  }

  const moveTransform = (event: React.PointerEvent<HTMLElement>) => {
    const current = transformRef.current
    if (!current) return
    if (current && Math.hypot(
      event.clientX - current.startClientX,
      event.clientY - current.startClientY,
    ) >= 3) transformMovedRef.current = true
    if (current.mode === 'move') {
      if (current.annotation.kind === 'sticker') {
        event.preventDefault()
        event.stopPropagation()
        const bounds = canvasRef.current?.getBoundingClientRect()
        if (!bounds?.width || !bounds.height) return
        const next = {
          x: Math.max(0, Math.min(1 - current.width, current.x + (event.clientX - current.startClientX) / bounds.width)),
          y: Math.max(0, Math.min(1 - current.height, current.y + (event.clientY - current.startClientY) / bounds.height)),
          width: current.width,
          height: current.height,
          rotation: current.rotation,
        }
        stickerPreviewRef.current = next
        if (transformPreviewFrameRef.current === null) {
          transformPreviewFrameRef.current = window.requestAnimationFrame(() => {
            transformPreviewFrameRef.current = null
            const preview = stickerPreviewRef.current
            const item = selectedAnnotationRef.current
            if (!preview || !item) return
            item.style.left = `${preview.x * 100}%`
            item.style.top = `${preview.y * 100}%`
            item.style.transformOrigin = 'center'
            item.style.transform = 'translate3d(0, 0, 0)'
          })
        }
        return
      }
      dragDeltaRef.current = {
        x: event.clientX - current.startClientX,
        y: event.clientY - current.startClientY,
      }
      if (dragFrameRef.current === null) {
        dragFrameRef.current = window.requestAnimationFrame(() => {
          dragFrameRef.current = null
          const preview = dragPreviewRef.current
          if (!preview) return
          const delta = dragDeltaRef.current
          preview.style.transform = `translate3d(${delta.x}px, ${delta.y}px, 0)`
        })
      }
      dragClientYRef.current = event.clientY
      if (autoScrollFrameRef.current === null) {
        autoScrollFrameRef.current = window.requestAnimationFrame(autoScrollDuringDrag)
      }
      return
    }
    const next = updateTransform(event)
    if (!next) return
    if (current.annotation.kind === 'sticker') {
      event.preventDefault()
      event.stopPropagation()
      stickerPreviewRef.current = next
      if (transformPreviewFrameRef.current === null) {
        transformPreviewFrameRef.current = window.requestAnimationFrame(() => {
          transformPreviewFrameRef.current = null
          const preview = stickerPreviewRef.current
          const active = transformRef.current
          const item = selectedAnnotationRef.current
          if (!preview || !active || !item) return
          const scale = preview.width / active.width
          if (active.mode === 'rotate') {
            const symbol = stickerSymbolRef.current
            if (symbol) symbol.style.transform = `rotate(${preview.rotation}deg)`
            return
          }
          const transformOrigin = active.handle === 'top-left'
              ? '100% 100%'
              : active.handle === 'top-right'
                ? '0% 100%'
                : active.handle === 'bottom-left'
                  ? '100% 0%'
                  : '0% 0%'
          item.style.transformOrigin = transformOrigin
          item.style.transform = `translate3d(0, 0, 0) scale3d(${scale}, ${scale}, 1)`
        })
      }
      return
    }
    setTransformPreview({ ...next, annotationId: current.annotation.id })
  }

  const updateMoveResult = (event: React.PointerEvent<HTMLElement>, current: TransformGesture): TransformResult => {
    const target = findPageAtPoint(current.sourcePage, event.clientX, event.clientY)
    const bounds = target?.bounds ?? current.sourcePage?.getBoundingClientRect()
    const targetContentId = target?.targetContentId ?? current.annotation.contentId
    if (!bounds?.width || !bounds.height) {
      return {
        x: current.x,
        y: current.y,
        width: current.width,
        height: current.height,
        rotation: current.rotation,
        targetContentId,
      }
    }

    const width = targetContentId === current.annotation.contentId ||
      current.annotation.kind === 'sticker'
      ? current.width
      : Math.min(1, current.startRect.width / bounds.width)
    const height = targetContentId === current.annotation.contentId ||
      current.annotation.kind === 'sticker'
      ? current.height
      : Math.min(1, current.startRect.height / bounds.height)
    const left = current.annotation.kind === 'sticker'
      ? event.clientX - (current.startClientX - current.center.x) - width * bounds.width / 2
      : event.clientX - current.grabOffsetX
    const top = current.annotation.kind === 'sticker'
      ? event.clientY - (current.startClientY - current.center.y) - height * bounds.height / 2
      : event.clientY - current.grabOffsetY
    return {
      x: Math.min(1 - width, Math.max(0, (left - bounds.left) / bounds.width)),
      y: Math.min(1 - height, Math.max(0, (top - bounds.top) / bounds.height)),
      width,
      height,
      rotation: current.rotation,
      targetContentId,
    }
  }

  const finishTransform = (event: React.PointerEvent<HTMLElement>) => {
    let captureTarget: HTMLElement | null = null
    try {
      const current = transformRef.current
      if (!current || current.pointerId !== event.pointerId) return
      captureTarget = current.captureTarget
      if (current.annotation.kind === 'sticker' && current.mode !== 'move') {
        event.preventDefault()
        event.stopPropagation()
      }
      const wasMoved = transformMovedRef.current
      const next: TransformResult | null = event.type === 'pointercancel'
        ? null
        : current.mode === 'move'
          ? updateMoveResult(event, current)
          : updateTransform(event)
      stopAutoScroll()
      if (dragFrameRef.current !== null) {
        window.cancelAnimationFrame(dragFrameRef.current)
        dragFrameRef.current = null
      }
      if (dragPreviewRef.current) {
        dragPreviewRef.current.style.transform = ''
        dragPreviewRef.current.style.willChange = ''
        dragPreviewRef.current.style.touchAction = ''
      }
      dragPreviewRef.current = null
      if (transformPreviewFrameRef.current !== null) {
        window.cancelAnimationFrame(transformPreviewFrameRef.current)
        transformPreviewFrameRef.current = null
      }
      stickerPreviewRef.current = null
      if (current.annotation.kind === 'sticker') {
        const sticker = selectedAnnotationRef.current
        const symbol = stickerSymbolRef.current
        const final = next ?? current
        if (sticker) {
          sticker.style.left = `${final.x * 100}%`
          sticker.style.top = `${final.y * 100}%`
          sticker.style.transformOrigin = 'center'
          sticker.style.transform = ''
          sticker.style.willChange = ''
        }
        if (symbol) symbol.style.transform = `rotate(${final.rotation}deg)`
      }
      if (wasMoved) {
        window.setTimeout(() => {
          transformMovedRef.current = false
        }, 0)
      }
      transformRef.current = null
      setTransformPreview(null)
      if (!next) return
      const targetContentId = next.targetContentId ?? current.annotation.contentId
      if (current.mode === 'move' && !wasMoved && targetContentId === current.annotation.contentId) {
        if (current.annotation.kind === 'sticker' && selectedAnnotationRef.current) {
          selectedAnnotationRef.current.style.left = `${current.x * 100}%`
          selectedAnnotationRef.current.style.top = `${current.y * 100}%`
        }
        return
      }
      if (
        Math.abs(next.x - current.x) < 0.0001 &&
        Math.abs(next.y - current.y) < 0.0001 &&
        Math.abs(next.width - current.width) < 0.0001 &&
        Math.abs(next.height - current.height) < 0.0001 &&
        Math.abs(next.rotation - current.rotation) < 0.0001 &&
        targetContentId === current.annotation.contentId
      ) {
        if (current.annotation.kind === 'sticker' && selectedAnnotationRef.current) {
          selectedAnnotationRef.current.style.left = `${current.x * 100}%`
          selectedAnnotationRef.current.style.top = `${current.y * 100}%`
        }
        return
      }
      if (targetContentId !== current.annotation.contentId) clearSelection()
      const payload = {
        ...current.annotation.payload,
        x: next.x,
        y: next.y,
        width: next.width,
        height: next.height,
        ...(current.annotation.kind === 'sticker' ? { rotation: next.rotation } : {}),
      }
      onCommit(
        current.annotation.kind,
        payload,
        current.annotation,
        targetContentId,
      )
    } finally {
      if (captureTarget?.hasPointerCapture(event.pointerId)) {
        captureTarget.releasePointerCapture(event.pointerId)
      }
      setViewerDragState(false)
    }
  }

  const onPointerDown = (event: React.PointerEvent<HTMLCanvasElement>) => {
    if (tool !== 'hand') clearSelection()
    if (event.pointerType === 'touch' && !settings.fingerDrawing) return
    if (event.pointerType === 'touch') {
      touchPointersRef.current.add(event.pointerId)
      if (touchPointersRef.current.size > 1) {
        gestureRef.current = null
        return
      }
    }
    if (!inputActive) return
    event.preventDefault()
    const point = pointAt(event)
    if (tool === 'eraser') {
      erasedRef.current.clear()
      gestureRef.current = { pointerId: event.pointerId, start: point, points: [point] }
      event.currentTarget.setPointerCapture(event.pointerId)
      eraseAt(event)
      return
    }
    if (tool === 'text-note' || tool === 'sticky-note') {
      onCreateNote(point, tool)
      return
    }
    event.currentTarget.setPointerCapture(event.pointerId)
    const next = { pointerId: event.pointerId, start: point, points: [point] }
    gestureRef.current = next
    renderCanvas(next)
  }

  const onPointerMove = (event: React.PointerEvent<HTMLCanvasElement>) => {
    if (event.pointerType === 'touch' && touchPointersRef.current.size > 1) return
    const current = gestureRef.current
    if (!current || current.pointerId !== event.pointerId) return
    if (tool === 'eraser') {
      eraseAt(event)
      return
    }
    const nativeEvents = event.nativeEvent.getCoalescedEvents?.() ?? [event.nativeEvent]
    const points = nativeEvents.map((nativeEvent) => {
      const bounds = event.currentTarget.getBoundingClientRect()
      const point = {
        x: Math.min(1, Math.max(0, (nativeEvent.clientX - bounds.left) / bounds.width)),
        y: Math.min(1, Math.max(0, (nativeEvent.clientY - bounds.top) / bounds.height)),
        pressure: nativeEvent.pressure > 0 ? nativeEvent.pressure : 0.5,
      }
      if (tool === 'highlighter' && settings.straightLineHighlighter) {
        const deltaX = point.x - current.start.x
        const deltaY = point.y - current.start.y
        return Math.abs(deltaX) >= Math.abs(deltaY)
          ? { ...point, y: current.start.y }
          : { ...point, x: current.start.x }
      }
      return point
    })
    const next = { ...current, points: [...current.points, ...points] }
    gestureRef.current = next
    if (liveFrameRef.current === null) {
      liveFrameRef.current = window.requestAnimationFrame(() => {
        liveFrameRef.current = null
        renderCanvas(gestureRef.current)
      })
    }
  }

  const finishGesture = (event: React.PointerEvent<HTMLCanvasElement>) => {
    if (event.pointerType === 'touch') touchPointersRef.current.delete(event.pointerId)
    const current = gestureRef.current
    if (!current || current.pointerId !== event.pointerId) return
    gestureRef.current = null
    if (liveFrameRef.current !== null) {
      window.cancelAnimationFrame(liveFrameRef.current)
      liveFrameRef.current = null
    }
    if (tool === 'laser') {
      fadeLaserTrail(current)
    } else {
      renderCanvas()
    }
    if (event.type === 'pointercancel') return

    const end = pointAt(event)
    const snappedEnd = tool === 'highlighter' && settings.straightLineHighlighter
      ? Math.abs(end.x - current.start.x) >= Math.abs(end.y - current.start.y)
        ? { ...end, y: current.start.y }
        : { ...end, x: current.start.x }
      : end
    const points = current.points.length > 1 ? [...current.points, snappedEnd] : current.points
    if (tool === 'eraser') return
    if (tool === 'lasso') {
      const selected = annotations.filter((annotation) => {
        if (!['pencil', 'highlighter'].includes(annotation.kind)) return false
        const bounds = annotationBounds(annotation)
        if (!bounds) return false
        return [
          { x: bounds.left, y: bounds.top, pressure: 0.5 },
          { x: bounds.right, y: bounds.top, pressure: 0.5 },
          { x: bounds.right, y: bounds.bottom, pressure: 0.5 },
          { x: bounds.left, y: bounds.bottom, pressure: 0.5 },
        ].every((point) => pointInsideLoop(point, points))
      })
      if (selected.length) {
        const bounds = selected.reduce((result, annotation) => {
          const item = annotationBounds(annotation)
          if (!item) return result
          return {
            left: Math.min(result.left, item.left),
            top: Math.min(result.top, item.top),
            right: Math.max(result.right, item.right),
            bottom: Math.max(result.bottom, item.bottom),
          }
        }, { left: 1, top: 1, right: 0, bottom: 0 })
        setLassoSelection({
          ids: selected.map((annotation) => annotation.id),
          bounds: {
            left: bounds.left * 100,
            top: bounds.top * 100,
            width: (bounds.right - bounds.left) * 100,
            height: (bounds.bottom - bounds.top) * 100,
          },
        })
      } else setLassoSelection(null)
      return
    }
    if (tool === 'highlighter' || tool === 'pencil' || tool === 'underline' || tool === 'strikethrough') {
      onCommit(tool, {
        points,
        color: settings.color,
        thickness: drawingThickness / Math.max(1, canvasSize.width),
        normalizedThickness: true,
        opacity: tool === 'highlighter' ? 0.35 : 1,
      })
      return
    }

    if (tool === 'rectangle' || tool === 'ellipse' || tool === 'arrow' || tool === 'line') {
      const x = Math.min(current.start.x, end.x)
      const y = Math.min(current.start.y, end.y)
      onCommit(tool, {
        x,
        y,
        width: Math.abs(end.x - current.start.x),
        height: Math.abs(end.y - current.start.y),
        points: [current.start, end],
        color: settings.color,
        thickness: settings.thickness / Math.max(1, canvasSize.width),
        normalizedThickness: true,
        opacity: 1,
      })
    }
  }

  const startLassoGroupDrag = (event: React.PointerEvent<HTMLDivElement>) => {
    event.preventDefault()
    event.stopPropagation()
    lassoDragRef.current = {
      pointerId: event.pointerId,
      startX: event.clientX,
      startY: event.clientY,
      dx: 0,
      dy: 0,
    }
    event.currentTarget.setPointerCapture(event.pointerId)
  }

  const moveLassoGroup = (event: React.PointerEvent<HTMLDivElement>) => {
    const drag = lassoDragRef.current
    if (!drag || drag.pointerId !== event.pointerId) return
    drag.dx = event.clientX - drag.startX
    drag.dy = event.clientY - drag.startY
    if (lassoDragFrameRef.current === null) {
      lassoDragFrameRef.current = window.requestAnimationFrame(() => {
        lassoDragFrameRef.current = null
        if (lassoGroupRef.current && lassoDragRef.current) {
          lassoGroupRef.current.style.transform = `translate3d(${lassoDragRef.current.dx}px, ${lassoDragRef.current.dy}px, 0)`
        }
      })
    }
  }

  const finishLassoGroup = (event: React.PointerEvent<HTMLDivElement>) => {
    const drag = lassoDragRef.current
    try {
      if (!drag || drag.pointerId !== event.pointerId) return
      const bounds = canvasRef.current?.getBoundingClientRect()
      if (lassoSelection && bounds?.width && bounds.height && (drag.dx || drag.dy)) {
        const dx = drag.dx / bounds.width
        const dy = drag.dy / bounds.height
        const updates = annotations
          .filter((annotation) => lassoSelection.ids.includes(annotation.id))
          .map((annotation) => ({
            annotation,
            payload: {
              ...annotation.payload,
              x: typeof annotation.payload.x === 'number' ? annotation.payload.x + dx : undefined,
              y: typeof annotation.payload.y === 'number' ? annotation.payload.y + dy : undefined,
              points: Array.isArray(annotation.payload.points)
                ? annotation.payload.points.map((point) => ({
                    ...point,
                    x: point.x + dx,
                    y: point.y + dy,
                  }))
                : undefined,
            },
          }))
        if (onCommitMany) onCommitMany(updates)
        else updates.forEach(({ annotation, payload }) => onCommit(annotation.kind, payload, annotation))
      }
    } finally {
      if (lassoDragFrameRef.current !== null) {
        window.cancelAnimationFrame(lassoDragFrameRef.current)
        lassoDragFrameRef.current = null
      }
      if (event.currentTarget.hasPointerCapture(event.pointerId)) {
        event.currentTarget.releasePointerCapture(event.pointerId)
      }
      lassoDragRef.current = null
      setLassoSelection(null)
    }
  }

  const overlayStyle = {
    pointerEvents: inputActive ? 'auto' as const : 'none' as const,
    touchAction: inputActive ? 'none' : 'auto',
    cursor: cursorForTool(tool, settings.color, settings.eraserSize),
  }
  const draggedAnnotation = transformPreview?.fixed
    ? annotations.find((annotation) => annotation.id === transformPreview.annotationId)
    : undefined

  return (
    <>
      <div className="reader-annotation-layer" data-reader-content-id={contentId}>
        <canvas
          ref={canvasRef}
          className="reader-annotation-canvas"
          style={overlayStyle}
          aria-label={`${contentId} annotations`}
          onPointerDown={onPointerDown}
          onPointerMove={onPointerMove}
          onPointerUp={finishGesture}
          onPointerCancel={finishGesture}
        />
        {lassoSelection && (
          <div
            ref={lassoGroupRef}
            className="reader-lasso-selection"
            style={{
              left: `${lassoSelection.bounds.left}%`,
              top: `${lassoSelection.bounds.top}%`,
              width: `${lassoSelection.bounds.width}%`,
              height: `${lassoSelection.bounds.height}%`,
            }}
            onPointerDown={startLassoGroupDrag}
            onPointerMove={moveLassoGroup}
            onPointerUp={finishLassoGroup}
            onPointerCancel={finishLassoGroup}
          >
            <button
              type="button"
              onPointerDown={(event) => event.stopPropagation()}
              onClick={() => {
                if (onRemoveMany) onRemoveMany(lassoSelection.ids)
                else lassoSelection.ids.forEach(onRemove)
                setLassoSelection(null)
              }}
            >
              Delete
            </button>
          </div>
        )}
        {showAnnotations && annotations.map((annotation) => {
          const isNote = annotation.kind === 'text-note' || annotation.kind === 'sticky-note'
          if (!isNote && annotation.kind !== 'sticker') return null
          const base = {
            x: typeof annotation.payload.x === 'number' ? annotation.payload.x : 0,
            y: typeof annotation.payload.y === 'number' ? annotation.payload.y : 0,
            width: typeof annotation.payload.width === 'number'
              ? annotation.payload.width
              : annotation.kind === 'sticker' ? 0.1 : 0.27,
            height: typeof annotation.payload.height === 'number'
              ? annotation.payload.height
              : annotation.kind === 'sticker' ? 0.1 : 0.16,
          }
          const isFixedDrag = transformPreview?.annotationId === annotation.id && Boolean(transformPreview.fixed)
          const transform = transformPreview?.annotationId === annotation.id && !isFixedDrag
            ? transformPreview
            : base
          const backgroundColor = typeof annotation.payload.color === 'string'
            ? annotation.payload.color
            : '#fff3b0'
          const symbol = annotation.payload.sticker || '⭐'
          const isSelected = selectedAnnotationId === annotation.id
          return (
            <article
              ref={isSelected ? selectedAnnotationRef : undefined}
              className={`reader-note-annotation ${annotation.kind === 'sticker' ? 'reader-sticker-annotation reader-select-none' : annotation.kind}${isSelected ? ' is-selected' : ''}`}
              key={annotation.id}
              style={{
                left: `${transform.x * 100}%`,
                top: `${transform.y * 100}%`,
                width: `${transform.width * 100}%`,
                height: `${transform.height * 100}%`,
                backgroundColor: annotation.kind === 'sticker' ? 'transparent' : backgroundColor,
                pointerEvents: tool === 'hand' ? 'auto' : 'none',
                touchAction: isSelected && tool === 'hand' ? 'none' : 'auto',
                transformOrigin: 'center',
                visibility: isFixedDrag ? 'hidden' : undefined,
              }}
              onClick={(event) => {
                if (tool !== 'hand' || (event.target instanceof Element && event.target.closest('button'))) return
                selectAnnotation(annotation.id)
              }}
              onPointerDown={(event) => {
                if (tool !== 'hand' || !isSelected) return
                if (event.target instanceof Element && event.target.closest('button')) return
                startTransform(event, annotation, 'move')
              }}
              onPointerMove={moveTransform}
              onPointerUp={finishTransform}
              onPointerCancel={finishTransform}
            >
              {isNote && (
                <button
                  type="button"
                  className="reader-note-header"
                  aria-label="Drag note"
                  onPointerDown={(event) => {
                    event.stopPropagation()
                    startTransform(event, annotation, 'move')
                  }}
                  onPointerMove={(event) => {
                    event.stopPropagation()
                    moveTransform(event)
                  }}
                  onPointerUp={(event) => {
                    event.stopPropagation()
                    finishTransform(event)
                  }}
                  onPointerCancel={(event) => {
                    event.stopPropagation()
                    finishTransform(event)
                  }}
                >
                  <strong>{annotation.payload.title || 'Study note'}</strong>
                </button>
              )}
              {isSelected && (
                <button
                  className={`reader-note-delete${annotation.kind === 'sticker' ? ' reader-sticker-delete' : ''}`}
                  type="button"
                  aria-label={annotation.kind === 'sticker' ? 'Delete sticker' : 'Delete note'}
                  onPointerDown={(event) => event.stopPropagation()}
                  onClick={(event) => {
                    event.stopPropagation()
                    clearSelection()
                    onRemove(annotation.id)
                  }}
                >
                  <X size={12} />
                </button>
              )}
              {isSelected && annotation.kind === 'sticker' && (
                <button
                  className="reader-sticker-rotate"
                  type="button"
                  aria-label="Rotate sticker"
                  onPointerDown={(event) => startTransform(event, annotation, 'rotate')}
                >
                  <RotateCw size={12} aria-hidden="true" />
                </button>
              )}
              {annotation.kind === 'sticker' ? (
                <div
                  ref={isSelected ? stickerSymbolRef : undefined}
                  className="reader-sticker-symbol"
                  aria-label={`Sticker ${symbol}`}
                  style={{
                    fontSize: `${Math.max(1, Math.min(
                      canvasSize.width * transform.width,
                      canvasSize.height * transform.height,
                    ) * 0.68)}px`,
                    transform: `rotate(${typeof annotation.payload.rotation === 'number' ? annotation.payload.rotation : 0}deg)`,
                  }}
                >
                  {symbol}
                </div>
              ) : (
                <button
                  type="button"
                  className="reader-note-open"
                  onPointerDown={(event) => {
                    event.stopPropagation()
                  }}
                  onClick={(event) => {
                    event.stopPropagation()
                    if (transformMovedRef.current) {
                      transformMovedRef.current = false
                      return
                    }
                    if (isSelected) onEditNote(annotation)
                    else selectAnnotation(annotation.id)
                  }}
                >
                  <span>{annotation.payload.text || ''}</span>
                </button>
              )}
              {isSelected && (annotation.kind === 'sticker'
                ? ['bottom-right'] as ResizeHandle[]
                : ['top-left', 'top-right', 'bottom-left', 'bottom-right'] as ResizeHandle[]).map((handle) => (
                <button
                  className={`reader-note-resize ${handle}`}
                  key={handle}
                  type="button"
                  aria-label={`Resize ${annotation.kind === 'sticker' ? 'sticker' : 'note'} from ${handle.replace('-', ' ')}`}
                  onPointerDown={(event) => startTransform(event, annotation, 'resize', handle)}
                />
              ))}
            </article>
          )
        })}
      </div>
      {draggedAnnotation && transformPreview?.fixed && createPortal(
        <article
          ref={dragPreviewRef}
          className={`reader-note-annotation ${draggedAnnotation.kind === 'sticker' ? 'reader-sticker-annotation reader-select-none' : draggedAnnotation.kind} is-selected reader-drag-preview`}
          aria-hidden="true"
          style={{
            position: 'fixed',
            zIndex: 120,
            left: transformPreview.fixed.left,
            top: transformPreview.fixed.top,
            transform: 'translate3d(0px, 0px, 0)',
            willChange: 'transform',
            width: `${transformPreview.fixed.width}px`,
            height: `${transformPreview.fixed.height}px`,
            backgroundColor: draggedAnnotation.kind === 'sticker'
              ? 'transparent'
              : typeof draggedAnnotation.payload.color === 'string'
                ? draggedAnnotation.payload.color
                : '#fff3b0',
            pointerEvents: 'none',
            touchAction: 'none',
          }}
        >
          {(draggedAnnotation.kind === 'text-note' || draggedAnnotation.kind === 'sticky-note') && (
            <div className="reader-note-header" aria-hidden="true">
              <strong>{draggedAnnotation.payload.title || 'Study note'}</strong>
            </div>
          )}
          {draggedAnnotation.kind === 'sticker' ? (
            <div
              className="reader-sticker-symbol"
              style={{
                fontSize: `${Math.max(20, Math.min(
                  transformPreview.fixed.width,
                  transformPreview.fixed.height,
                ) * 0.68)}px`,
              }}
            >
              {draggedAnnotation.payload.sticker || '⭐'}
            </div>
          ) : (
            <div className="reader-note-open">
              <span>{draggedAnnotation.payload.text || ''}</span>
            </div>
          )}
        </article>,
        document.body,
      )}
    </>
  )
}
