import { BookOpen, Calculator, Cat, Check, Cloud, Mountain, Moon, Sparkles, Sun } from 'lucide-react'
import type { LucideIcon } from 'lucide-react'
import { useState } from 'react'
import { useClickOutside } from '../hooks/useClickOutside'

export type Theme =
  | 'sky'
  | 'dark'
  | 'study'
  | 'green'
  | 'tom'
  | 'rainy-window'
  | 'midnight-sakura'
  | 'engineering-grid'
  | 'autumn-library'

const themeLabels: Record<Theme, string> = {
  sky: 'Sky',
  dark: 'Dark',
  study: 'Study Warm',
  green: 'Green Hills',
  tom: 'Tom & Jerry',
  'rainy-window': 'Rainy Window',
  'midnight-sakura': 'Midnight Sakura',
  'engineering-grid': 'Engineering Grid',
  'autumn-library': 'Autumn Library',
}

const themeIcons: Record<Theme, LucideIcon> = {
  sky: Sun,
  dark: Moon,
  study: Sun,
  green: Mountain,
  tom: Cat,
  'rainy-window': Cloud,
  'midnight-sakura': Sparkles,
  'engineering-grid': Calculator,
  'autumn-library': BookOpen,
}

const themeOptions: Theme[] = [
  'sky',
  'dark',
  'study',
  'green',
  'tom',
  'rainy-window',
  'midnight-sakura',
  'engineering-grid',
  'autumn-library',
]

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
  const ThemeIcon = themeIcons[theme]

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
          {themeOptions.map((option) => {
            const OptionIcon = themeIcons[option]
            return (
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
              <OptionIcon size={16} aria-hidden="true" />
              {themeLabels[option]}
              {theme === option && <Check size={16} aria-hidden="true" />}
            </button>
            )
          })}
        </div>
      )}
    </div>
  )
}
