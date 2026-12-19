import { Check, Moon, Sun } from 'lucide-react'
import { useState } from 'react'
import { useClickOutside } from '../hooks/useClickOutside'

export type Theme = 'sky' | 'dark' | 'study'

const themeLabels: Record<Theme, string> = {
  sky: 'Sky Theme',
  dark: 'Dark Theme',
  study: 'Study Theme',
}

type ThemeSwitcherProps = {
  menuId: string
  theme: Theme
  onThemeChange: (theme: Theme) => void
  buttonClassName?: string
}

export function ThemeSwitcher({
  menuId,
  theme,
  onThemeChange,
  buttonClassName = 'theme-control',
}: ThemeSwitcherProps) {
  const [isOpen, setIsOpen] = useState(false)
  const anchorRef = useClickOutside<HTMLDivElement>(
    menuId,
    isOpen,
    () => setIsOpen(false),
  )
  const ThemeIcon = theme === 'dark' ? Moon : Sun

  return (
    <div className="popover-anchor theme-anchor" ref={anchorRef}>
      <button
        className={`${buttonClassName} ${isOpen ? 'selected' : ''}`}
        title={`Choose theme. Current theme: ${themeLabels[theme]}`}
        aria-label={`Choose theme. Current theme: ${themeLabels[theme]}`}
        aria-expanded={isOpen}
        aria-haspopup="menu"
        onClick={() => setIsOpen((open) => !open)}
      >
        <ThemeIcon size={18} aria-hidden="true" />
      </button>
      {isOpen && (
        <div className="header-popover theme-popover" role="menu" aria-label="Choose theme">
          {(['sky', 'dark', 'study'] as Theme[]).map((option) => (
            <button
              className="theme-option"
              key={option}
              role="menuitemradio"
              aria-checked={theme === option}
              onClick={() => {
                onThemeChange(option)
                setIsOpen(false)
              }}
            >
              <span className={`theme-dot ${option}`} />
              {themeLabels[option]}
              {theme === option && <Check size={16} aria-hidden="true" />}
            </button>
          ))}
        </div>
      )}
    </div>
  )
}
