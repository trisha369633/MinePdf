import { useEffect, useRef } from 'react'

const openMenuDismissers = new Map<string, () => void>()

export function useClickOutside<T extends HTMLElement>(
  menuId: string,
  isOpen: boolean,
  onClose: () => void,
  isInsideTarget?: (target: EventTarget | null) => boolean,
) {
  const ref = useRef<T>(null)
  const onCloseRef = useRef(onClose)
  const isInsideTargetRef = useRef(isInsideTarget)

  useEffect(() => {
    onCloseRef.current = onClose
  }, [onClose])

  useEffect(() => {
    isInsideTargetRef.current = isInsideTarget
  }, [isInsideTarget])

  useEffect(() => {
    if (!isOpen) return

    const close = () => onCloseRef.current()
    for (const [openMenuId, dismiss] of openMenuDismissers) {
      if (openMenuId !== menuId) dismiss()
    }
    openMenuDismissers.set(menuId, close)

    const handlePointerDown = (event: PointerEvent) => {
      const isInside = isInsideTargetRef.current
        ? isInsideTargetRef.current(event.target)
        : event.target instanceof Node && Boolean(ref.current?.contains(event.target))
      if (!isInside) close()
    }
    const handleKeyDown = (event: KeyboardEvent) => {
      if (event.key === 'Escape') close()
    }

    document.addEventListener('pointerdown', handlePointerDown, true)
    document.addEventListener('keydown', handleKeyDown)
    return () => {
      document.removeEventListener('pointerdown', handlePointerDown, true)
      document.removeEventListener('keydown', handleKeyDown)
      if (openMenuDismissers.get(menuId) === close) openMenuDismissers.delete(menuId)
    }
  }, [isOpen, menuId])

  return ref
}
