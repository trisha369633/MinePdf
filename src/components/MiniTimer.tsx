import { useEffect, useLayoutEffect, useRef, useState } from 'react'
import { Clock3, Pause, Play, RotateCcw, Timer, TimerReset } from 'lucide-react'

type TimerMode = 'timer' | 'stopwatch'
type Position = { left: number; top: number }

const STORAGE_KEY = 'minepdf-mini-timer-position'

function clampPosition(position: Position, readerOpen: boolean): Position {
  const minTop = readerOpen ? 52 : 8
  return {
    left: Math.max(8, Math.min(window.innerWidth - 116, position.left)),
    top: Math.max(minTop, Math.min(window.innerHeight - 42, position.top)),
  }
}

function readPosition(readerOpen: boolean): Position {
  try {
    const stored = JSON.parse(localStorage.getItem(STORAGE_KEY) ?? 'null') as Partial<Position> | null
    if (typeof stored?.left === 'number' && typeof stored?.top === 'number') {
      return clampPosition({ left: stored.left, top: stored.top }, readerOpen)
    }
  } catch {
    // Fall through to the default position.
  }
  return clampPosition({ left: window.innerWidth - 116, top: window.innerHeight - 58 }, readerOpen)
}

function formatTime(milliseconds: number) {
  const totalSeconds = Math.max(0, Math.floor(milliseconds / 1000))
  const minutes = Math.floor(totalSeconds / 60)
  const seconds = totalSeconds % 60
  return `${String(minutes).padStart(2, '0')}:${String(seconds).padStart(2, '0')}`
}

export default function MiniTimer({ readerOpen = false }: { readerOpen?: boolean }) {
  const [position, setPosition] = useState<Position>(() => readPosition(readerOpen))
  const [expanded, setExpanded] = useState(false)
  const [isDragging, setIsDragging] = useState(false)
  const [mode, setMode] = useState<TimerMode>('timer')
  const [timerRemaining, setTimerRemaining] = useState(25 * 60 * 1000)
  const [timerRunning, setTimerRunning] = useState(false)
  const [stopwatchElapsed, setStopwatchElapsed] = useState(0)
  const [stopwatchRunning, setStopwatchRunning] = useState(false)
  const [customMinutes, setCustomMinutes] = useState('25')
  const [finishedPulse, setFinishedPulse] = useState(false)
  const dragRef = useRef<{
    pointerId: number
    startX: number
    startY: number
    offsetX: number
    offsetY: number
    originLeft: number
    originTop: number
    pendingPosition: Position
  } | null>(null)
  const hasDraggedRef = useRef(false)
  const dragFrameRef = useRef(0)
  const timerEndRef = useRef(0)
  const timerRemainingRef = useRef(25 * 60 * 1000)
  const stopwatchStartRef = useRef(0)
  const stopwatchElapsedRef = useRef(0)
  const widgetRef = useRef<HTMLDivElement>(null)
  const positionRef = useRef(position)

  useEffect(() => () => window.cancelAnimationFrame(dragFrameRef.current), [])

  useEffect(() => {
    positionRef.current = position
  }, [position])

  useLayoutEffect(() => {
    const clamp = () => {
      setPosition((current) => {
        const next = clampPosition(current, readerOpen)
        positionRef.current = next
        return next
      })
    }
    clamp()
    window.addEventListener('resize', clamp)
    return () => window.removeEventListener('resize', clamp)
  }, [readerOpen])

  useEffect(() => {
    if (!expanded) return
    const handlePointerDown = (event: PointerEvent) => {
      if (!(event.target instanceof Node)) return
      const container = widgetRef.current
      if (container?.contains(event.target)) return
      setExpanded(false)
    }
    const handleKeyDown = (event: KeyboardEvent) => {
      if (event.key === 'Escape') setExpanded(false)
    }
    window.document.addEventListener('pointerdown', handlePointerDown, true)
    window.document.addEventListener('keydown', handleKeyDown)
    return () => {
      window.document.removeEventListener('pointerdown', handlePointerDown, true)
      window.document.removeEventListener('keydown', handleKeyDown)
    }
  }, [expanded])

  useEffect(() => {
    if (!timerRunning) return
    timerEndRef.current = Date.now() + timerRemainingRef.current
    const tick = () => {
      const remaining = timerEndRef.current - Date.now()
      if (remaining <= 0) {
        timerRemainingRef.current = 0
        setTimerRemaining(0)
        setTimerRunning(false)
        setFinishedPulse(true)
        window.setTimeout(() => setFinishedPulse(false), 900)
        try {
          const audioContext = new AudioContext()
          const oscillator = audioContext.createOscillator()
          const gain = audioContext.createGain()
          oscillator.type = 'sine'
          oscillator.frequency.setValueAtTime(660, audioContext.currentTime)
          gain.gain.setValueAtTime(0.08, audioContext.currentTime)
          gain.gain.exponentialRampToValueAtTime(0.001, audioContext.currentTime + 0.55)
          oscillator.connect(gain)
          gain.connect(audioContext.destination)
          oscillator.start()
          oscillator.stop(audioContext.currentTime + 0.55)
          oscillator.addEventListener('ended', () => void audioContext.close())
        } catch {
          // Audio may be blocked by browser policy; the visual pulse still confirms completion.
        }
        return
      }
      timerRemainingRef.current = remaining
      setTimerRemaining(remaining)
    }
    tick()
    const interval = window.setInterval(tick, 250)
    return () => window.clearInterval(interval)
  }, [timerRunning])

  useEffect(() => {
    if (!stopwatchRunning) return
    stopwatchStartRef.current = Date.now() - stopwatchElapsedRef.current
    const interval = window.setInterval(() => {
      const elapsed = Date.now() - stopwatchStartRef.current
      stopwatchElapsedRef.current = elapsed
      setStopwatchElapsed(elapsed)
    }, 100)
    return () => window.clearInterval(interval)
  }, [stopwatchRunning])

  const startDrag = (event: React.PointerEvent<HTMLDivElement>) => {
    if (!event.isPrimary) return
    const bounds = event.currentTarget.getBoundingClientRect()
    if (!bounds) return
    const origin = positionRef.current
    dragRef.current = {
      pointerId: event.pointerId,
      startX: event.clientX,
      startY: event.clientY,
      offsetX: event.clientX - bounds.left,
      offsetY: event.clientY - bounds.top,
      originLeft: origin.left,
      originTop: origin.top,
      pendingPosition: origin,
    }
    hasDraggedRef.current = false
  }

  const moveDrag = (event: React.PointerEvent<HTMLDivElement>) => {
    const drag = dragRef.current
    if (!drag || drag.pointerId !== event.pointerId) return
    if (!hasDraggedRef.current) {
      const distance = Math.hypot(event.clientX - drag.startX, event.clientY - drag.startY)
      if (distance <= 6) return
      hasDraggedRef.current = true
      setIsDragging(true)
      event.currentTarget.setPointerCapture(event.pointerId)
    }
    event.preventDefault()
    const nextPosition = clampPosition({
      left: event.clientX - drag.offsetX,
      top: event.clientY - drag.offsetY,
    }, readerOpen)
    drag.pendingPosition = nextPosition
    if (!dragFrameRef.current) {
      dragFrameRef.current = window.requestAnimationFrame(() => {
        dragFrameRef.current = 0
        const widget = widgetRef.current
        const currentDrag = dragRef.current
        if (!widget || !currentDrag) return
        widget.style.transform = `translate3d(${currentDrag.pendingPosition.left - currentDrag.originLeft}px, ${currentDrag.pendingPosition.top - currentDrag.originTop}px, 0)`
      })
    }
  }

  const finishDrag = (event: React.PointerEvent<HTMLDivElement>, shouldToggle: boolean) => {
    const drag = dragRef.current
    if (!drag || drag.pointerId !== event.pointerId) return
    try {
      if (!hasDraggedRef.current && shouldToggle) {
        setExpanded((current) => !current)
      } else if (hasDraggedRef.current) {
        window.cancelAnimationFrame(dragFrameRef.current)
        dragFrameRef.current = 0
        const nextPosition = event.type === 'pointerup'
          ? clampPosition({
              left: event.clientX - drag.offsetX,
              top: event.clientY - drag.offsetY,
            }, readerOpen)
          : drag.pendingPosition
        const widget = widgetRef.current
        if (widget) {
          widget.style.left = `${nextPosition.left}px`
          widget.style.top = `${nextPosition.top}px`
          widget.style.transform = 'none'
        }
        positionRef.current = nextPosition
        setPosition(nextPosition)
        try {
          localStorage.setItem(STORAGE_KEY, JSON.stringify(nextPosition))
        } catch {
          // Position persistence is optional.
        }
      }
    } finally {
      if (event.currentTarget.hasPointerCapture(event.pointerId)) {
        event.currentTarget.releasePointerCapture(event.pointerId)
      }
      dragRef.current = null
      hasDraggedRef.current = false
      setIsDragging(false)
    }
  }

  const setTimerMinutes = (minutes: number) => {
    setTimerRunning(false)
    const next = Math.max(1, minutes) * 60 * 1000
    timerRemainingRef.current = next
    setTimerRemaining(next)
  }

  const resetStopwatch = () => {
    setStopwatchRunning(false)
    stopwatchElapsedRef.current = 0
    setStopwatchElapsed(0)
  }

  const displayTime = mode === 'timer' ? formatTime(timerRemaining) : formatTime(stopwatchElapsed)

  return (
    <div
      ref={widgetRef}
      className={`mini-timer ${expanded ? 'expanded' : ''} ${finishedPulse ? 'finished' : ''}`}
      style={{ left: position.left, top: position.top }}
    >
      <div
        className={`mini-timer-pill ${isDragging ? 'dragging' : ''}`}
        onPointerDown={startDrag}
        onPointerMove={moveDrag}
        onPointerUp={(event) => finishDrag(event, true)}
        onPointerCancel={(event) => finishDrag(event, false)}
        role="button"
        tabIndex={0}
        aria-label={`${mode === 'timer' ? 'Timer' : 'Stopwatch'} ${displayTime}. Click to expand.`}
      >
        <Clock3 size={14} aria-hidden="true" />
        <strong>{displayTime}</strong>
      </div>
      {expanded && (
        <div className="mini-timer-popover">
          <div className="mini-timer-tabs">
            <button className={mode === 'timer' ? 'active' : ''} onClick={() => setMode('timer')}><Timer size={14} /> Timer</button>
            <button className={mode === 'stopwatch' ? 'active' : ''} onClick={() => setMode('stopwatch')}><TimerReset size={14} /> Stopwatch</button>
          </div>
          {mode === 'timer' ? (
            <>
              <div className="mini-timer-presets">
                {[25, 50, 5].map((minutes) => <button key={minutes} onClick={() => setTimerMinutes(minutes)}>{minutes}m</button>)}
              </div>
              <label className="mini-timer-custom">
                <span>Custom minutes</span>
                <input
                  type="number"
                  min="1"
                  max="999"
                  value={customMinutes}
                  onChange={(event) => setCustomMinutes(event.target.value)}
                  onBlur={() => setTimerMinutes(Number(customMinutes) || 25)}
                />
              </label>
              <div className="mini-timer-actions">
                <button onClick={() => setTimerRunning((running) => !running)} aria-label={timerRunning ? 'Pause timer' : 'Start timer'}>
                  {timerRunning ? <Pause size={15} /> : <Play size={15} />}
                </button>
                <button onClick={() => setTimerMinutes(25)} aria-label="Reset timer"><RotateCcw size={15} /></button>
              </div>
            </>
          ) : (
            <div className="mini-timer-actions">
              <button onClick={() => setStopwatchRunning((running) => !running)} aria-label={stopwatchRunning ? 'Pause stopwatch' : 'Start stopwatch'}>
                {stopwatchRunning ? <Pause size={15} /> : <Play size={15} />}
              </button>
              <button onClick={resetStopwatch} aria-label="Reset stopwatch"><RotateCcw size={15} /></button>
            </div>
          )}
        </div>
      )}
    </div>
  )
}
