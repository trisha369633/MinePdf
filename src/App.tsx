import { lazy, Suspense, useEffect, useMemo, useRef, useState } from 'react'
import {
  Archive,
  Atom,
  Bell,
  BookOpen,
  Calculator,
  Check,
  CheckSquare,
  ChevronDown,
  Cloud,
  Cpu,
  Download,
  FileText,
  FlaskConical,
  Folder,
  FolderPlus,
  Globe,
  Home,
  Image as ImageIcon,
  Microscope,
  Mountain,
  NotebookPen,
  PenTool,
  Presentation,
  Plus,
  Pencil,
  Search,
  Share2,
  Settings2,
  Sparkles,
  Moon,
  Sun,
  Trash2,
  Upload,
  X,
  MoreVertical,
} from 'lucide-react'
import type { LucideIcon } from 'lucide-react'
import {
  createFolder,
  deleteDocument,
  deleteFolder,
  DuplicateDocumentError,
  getDocumentBlob,
  getDocuments,
  getFolders,
  moveDocument,
  renameDocument,
  renameFolder,
  saveDocument,
} from './storage'
import type { DocumentKind, DocumentRecord, FolderRecord } from './storage'
import { useClickOutside } from './hooks/useClickOutside'
import { MusicControl } from './components/MusicControl'
import { ThemeSwitcher, type Theme } from './components/ThemeSwitcher'
import MiniTimer from './components/MiniTimer'
import { MusicProvider } from './context/MusicContext'
import './App.css'

const DocumentReader = lazy(() => import('./reader/DocumentReader'))

type Page = 'home' | 'folders' | 'tasks' | 'notes' | 'appearance'
type FolderItem = FolderRecord
type StudyTask = { id: string; text: string; completed: boolean }
type StudyNote = {
  id: string
  title: string
  content: string
  archived: boolean
  updatedAt: number
}
type NavigationItem = { id: Page; label: string; icon: LucideIcon }
type DialogState =
  | { type: 'folder'; folder?: FolderItem }
  | { type: 'note'; note?: StudyNote }
  | { type: 'rename-document'; document: DocumentRecord }
  | { type: 'delete-folder'; folder: FolderItem }
  | { type: 'delete-document'; document: DocumentRecord }
  | { type: 'delete-note'; note: StudyNote }
  | null
type UploadProgress = { current: number; total: number; filename: string }
type DeferredInstallPrompt = Event & {
  prompt: () => Promise<void>
  userChoice: Promise<{ outcome: 'accepted' | 'dismissed'; platform: string }>
}
type AppHistoryState = {
  minepdf: true
  page: Page
  activeFolderId: string | null
  readerDocument: DocumentRecord | null
  dialog: DialogState
  popover: 'search' | 'notifications' | 'install' | null
}
type ContinueReadingRecord = {
  fileId: string
  title: string
  folderId: string | null
  folderName?: string
  lastPage: number
  totalPages: number
  lastOpenedAt: number
}
const uploadFormats: Record<string, { mimeType: string; fileType: DocumentKind }> = {
  '.pdf': { mimeType: 'application/pdf', fileType: 'pdf' },
  '.pptx': {
    mimeType: 'application/vnd.openxmlformats-officedocument.presentationml.presentation',
    fileType: 'pptx',
  },
  '.docx': {
    mimeType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
    fileType: 'docx',
  },
  '.jpg': { mimeType: 'image/jpeg', fileType: 'image' },
  '.jpeg': { mimeType: 'image/jpeg', fileType: 'image' },
  '.png': { mimeType: 'image/png', fileType: 'image' },
  '.webp': { mimeType: 'image/webp', fileType: 'image' },
}

const genericMimeTypes = new Set(['application/octet-stream'])
const zipMimeTypes = new Set(['application/zip', 'application/x-zip-compressed'])

const folderIconOptions: { value: string; label: string; Icon: LucideIcon; colorClass: string }[] = [
  { value: 'icon:folder', label: 'Folder', Icon: Folder, colorClass: 'folder-icon-color-folder' },
  { value: 'icon:book-open', label: 'Book', Icon: BookOpen, colorClass: 'folder-icon-color-book' },
  { value: 'icon:flask-conical', label: 'Flask', Icon: FlaskConical, colorClass: 'folder-icon-color-flask' },
  { value: 'icon:microscope', label: 'Microscope', Icon: Microscope, colorClass: 'folder-icon-color-microscope' },
  { value: 'icon:calculator', label: 'Calculator', Icon: Calculator, colorClass: 'folder-icon-color-calculator' },
  { value: 'icon:cpu', label: 'Computer', Icon: Cpu, colorClass: 'folder-icon-color-cpu' },
  { value: 'icon:atom', label: 'Atom', Icon: Atom, colorClass: 'folder-icon-color-atom' },
  { value: 'icon:globe', label: 'Globe', Icon: Globe, colorClass: 'folder-icon-color-globe' },
  { value: 'icon:pen-tool', label: 'Pen', Icon: PenTool, colorClass: 'folder-icon-color-pen' },
  { value: 'icon:sparkles', label: 'Sparkles', Icon: Sparkles, colorClass: 'folder-icon-color-sparkles' },
]

function FolderGlyph({ value, size }: { value: string; size: number }) {
  const option = folderIconOptions.find((item) => item.value === value)
  return option ? <option.Icon className={option.colorClass} size={size} aria-hidden="true" /> : value
}

function getFolderIconColorClass(value: string) {
  return folderIconOptions.find((option) => option.value === value)?.colorClass ?? ''
}

const navigation: NavigationItem[] = [
  { id: 'home', label: 'Home', icon: Home },
  { id: 'folders', label: 'My Folders', icon: Folder },
  { id: 'tasks', label: 'Daily Tasks', icon: CheckSquare },
  { id: 'notes', label: 'My Notes', icon: NotebookPen },
  { id: 'appearance', label: 'Appearance', icon: Settings2 },
]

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

function readStored<T>(key: string, fallback: T): T {
  try {
    const stored = localStorage.getItem(key)
    return stored ? (JSON.parse(stored) as T) : fallback
  } catch (error) {
    console.error(`Could not read saved ${key} data.`, error)
    return fallback
  }
}

function readTheme(): Theme {
  try {
    const stored = localStorage.getItem('minepdf-theme')
    const themes: Theme[] = [
      'dark',
      'study',
      'sky',
      'green',
      'tom',
      'rainy-window',
      'midnight-sakura',
      'engineering-grid',
      'autumn-library',
    ]
    if (themes.includes(stored as Theme)) return stored as Theme
    if (stored === null) return 'sky'
    const parsed: unknown = JSON.parse(stored)
    return typeof parsed === 'string' && themes.includes(parsed as Theme) ? parsed as Theme : 'sky'
  } catch (error) {
    console.error('Could not read the selected theme.', error)
    return 'sky'
  }

}

function readContinueReading(): ContinueReadingRecord | null {
  try {
    const value = JSON.parse(localStorage.getItem('minepdf-continue-reading') ?? 'null') as ContinueReadingRecord | null
    return value && typeof value.fileId === 'string' && typeof value.lastPage === 'number' ? value : null
  } catch {
    return null
  }
}

function useStoredState<T>(key: string, initialValue: T) {
  const [value, setValue] = useState<T>(() => readStored(key, initialValue))
  useEffect(() => {
    try {
      localStorage.setItem(key, JSON.stringify(value))
    } catch (error) {
      console.error(`Could not save ${key} data.`, error)
    }
  }, [key, value])
  return [value, setValue] as const
}

function greeting() {
  const hour = new Date().getHours()
  if (hour >= 5 && hour < 12) return 'Good Morning!'
  if (hour >= 12 && hour < 17) return 'Good Afternoon!'
  if (hour >= 17 && hour < 21) return 'Good Evening!'
  return 'Good Night!'
}

function formatBytes(bytes: number) {
  if (bytes < 1024 * 1024) return `${Math.max(1, Math.round(bytes / 1024))} KB`
  return `${(bytes / (1024 * 1024)).toFixed(1)} MB`
}

function extensionFromName(filename: string) {
  const dot = filename.lastIndexOf('.')
  return dot >= 0 ? filename.slice(dot).toLowerCase() : ''
}

function validateUpload(file: File) {
  const extension = extensionFromName(file.name)
  const format = uploadFormats[extension]
  if (!format) return 'This file format is not supported.'
  const mimeType = file.type.trim().toLowerCase()
  const isOfficeZip = (extension === '.pptx' || extension === '.docx') && zipMimeTypes.has(mimeType)
  if (mimeType && mimeType !== format.mimeType && !genericMimeTypes.has(mimeType) && !isOfficeZip) {
    return `The file type does not match ${extension}.`
  }
  return null
}

function documentBaseName(document: DocumentRecord) {
  return document.displayName.slice(0, -document.extension.length)
}

function formatUploadDate(timestamp: number) {
  return new Date(timestamp).toLocaleDateString(undefined, {
    month: 'short',
    day: 'numeric',
    year: 'numeric',
  })
}

function AppContent() {
  const [isSplashVisible, setSplashVisible] = useState(true)
  const [theme, setTheme] = useState<Theme>(readTheme)
  const [installPrompt, setInstallPrompt] = useState<DeferredInstallPrompt | null>(null)
  const [isAppInstalled, setIsAppInstalled] = useState(() => {
    if (typeof window === 'undefined') return false
    return window.matchMedia('(display-mode: standalone)').matches ||
      (navigator as Navigator & { standalone?: boolean }).standalone === true
  })
  const [folders, setFolders] = useState<FolderItem[]>([])
  const [tasks, setTasks] = useStoredState<StudyTask[]>('minepdf-tasks', [])
  const [notes, setNotes] = useStoredState<StudyNote[]>('minepdf-notes', [])
  const [documents, setDocuments] = useState<DocumentRecord[]>([])
  const [page, setPage] = useState<Page>('home')
  const [activeFolderId, setActiveFolderId] = useState<string | null>(null)
  const [taskDraft, setTaskDraft] = useState('')
  const [search, setSearch] = useState('')
  const [popover, setPopover] = useState<'search' | 'notifications' | 'install' | null>(null)
  const [dialog, setDialog] = useState<DialogState>(null)
  const [folderDraft, setFolderDraft] = useState('')
  const [folderEmoji, setFolderEmoji] = useState(folderIconOptions[0].value)
  const [customFolderEmojiDraft, setCustomFolderEmojiDraft] = useState('')
  const [customFolderEmojiOpen, setCustomFolderEmojiOpen] = useState(false)
  const isCustomFolderEmoji = !folderIconOptions.some((option) => option.value === folderEmoji)
  const [noteDraft, setNoteDraft] = useState<StudyNote | null>(null)
  const [noteTitle, setNoteTitle] = useState('')
  const [noteContent, setNoteContent] = useState('')
  const [documentDraft, setDocumentDraft] = useState('')
  const [readerDocument, setReaderDocument] = useState<DocumentRecord | null>(null)
  const [readerInitialPage, setReaderInitialPage] = useState(1)
  const [continueReading, setContinueReading] = useState<ContinueReadingRecord | null>(readContinueReading)
  const [uploadProgress, setUploadProgress] = useState<UploadProgress | null>(null)
  const [showArchivedNotes, setShowArchivedNotes] = useState(false)
  const [toast, setToast] = useState('')
  const [storageReady, setStorageReady] = useState(false)
  const historyReadyRef = useRef(false)
  const skipHistoryEffectRef = useRef(false)

  useEffect(() => {
    const handleProgress = (event: Event) => {
      const detail = (event as CustomEvent<ContinueReadingRecord>).detail
      if (!detail || typeof detail.fileId !== 'string') return
      const next = {
        ...detail,
        folderName: folders.find((folder) => folder.id === detail.folderId)?.name,
      }
      setContinueReading(next)
      try {
        localStorage.setItem('minepdf-continue-reading', JSON.stringify(next))
      } catch (error) {
        console.error('Could not save continue-reading progress.', error)
      }
    }
    window.addEventListener('minepdf-reading-progress', handleProgress)
    return () => window.removeEventListener('minepdf-reading-progress', handleProgress)
  }, [folders])
  const isIosInstallDevice = typeof navigator !== 'undefined' && (
    /iPad|iPhone|iPod/.test(navigator.userAgent) ||
    (navigator.platform === 'MacIntel' && navigator.maxTouchPoints > 1)
  )
  const fileInputRef = useRef<HTMLInputElement>(null)
  const uploadAbortControllerRef = useRef<AbortController | null>(null)
  const toastTimeoutRef = useRef<number | null>(null)
  const appHeaderRef = useClickOutside<HTMLElement>(
    'app-header-popovers',
    popover !== null,
    () => setPopover(null),
    (target) => {
      if (!(target instanceof Element)) return false
      if (target.closest('.header-popover')) return true
      if (popover === 'search') return Boolean(target.closest('.header-search-wrap'))
      if (popover === 'notifications') return Boolean(target.closest('.notification-anchor'))
      if (popover === 'install') return Boolean(target.closest('.install-anchor'))
      return false
    },
  )

  useEffect(() => {
    const timeout = window.setTimeout(() => setSplashVisible(false), 3300)
    return () => window.clearTimeout(timeout)
  }, [])

  useEffect(() => {
    const buildHistoryState = (): AppHistoryState => ({
      minepdf: true,
      page,
      activeFolderId,
      readerDocument,
      dialog,
      popover,
    })

    if (!historyReadyRef.current) {
      historyReadyRef.current = true
      window.history.replaceState(buildHistoryState(), '', window.location.href)
      return
    }
    if (skipHistoryEffectRef.current) {
      skipHistoryEffectRef.current = false
      return
    }

    const currentState = window.history.state as Partial<AppHistoryState> | null
    const isOverlayClose =
      currentState?.minepdf === true &&
      ((currentState.dialog != null && dialog == null) ||
        (currentState.popover != null && popover == null))
    if (isOverlayClose) {
      window.history.replaceState(buildHistoryState(), '', window.location.href)
    } else {
      window.history.pushState(buildHistoryState(), '', window.location.href)
    }
  }, [activeFolderId, dialog, page, popover, readerDocument])

  useEffect(() => {
    const handlePopState = (event: PopStateEvent) => {
      const state = event.state as Partial<AppHistoryState> | null
      if (!state || state.minepdf !== true) return
      skipHistoryEffectRef.current = true
      setPage(state.page ?? 'home')
      setActiveFolderId(state.activeFolderId ?? null)
      setReaderDocument(state.readerDocument ?? null)
      setDialog(state.dialog ?? null)
      setPopover(state.popover ?? null)
      window.setTimeout(() => {
        skipHistoryEffectRef.current = false
      }, 0)
    }
    window.addEventListener('popstate', handlePopState)
    return () => window.removeEventListener('popstate', handlePopState)
  }, [])

  useEffect(() => {
    const handleBeforeInstallPrompt = (event: Event) => {
      event.preventDefault()
      if (window.matchMedia('(display-mode: standalone)').matches) return
      setInstallPrompt(event as DeferredInstallPrompt)
    }
    const handleAppInstalled = () => {
      setIsAppInstalled(true)
      setInstallPrompt(null)
      setPopover(null)
    }
    window.addEventListener('beforeinstallprompt', handleBeforeInstallPrompt)
    window.addEventListener('appinstalled', handleAppInstalled)
    return () => {
      window.removeEventListener('beforeinstallprompt', handleBeforeInstallPrompt)
      window.removeEventListener('appinstalled', handleAppInstalled)
    }
  }, [])

  useEffect(() => {
    try {
      localStorage.setItem('minepdf-theme', JSON.stringify(theme))
    } catch (error) {
      console.error('Could not save the selected theme.', error)
    }
  }, [theme])

  useEffect(
    () => () => {
      if (toastTimeoutRef.current !== null) window.clearTimeout(toastTimeoutRef.current)
    },
    [],
  )

  useEffect(() => {
    let active = true
    Promise.allSettled([getDocuments(), getFolders()])
      .then(([documentResult, folderResult]) => {
        const errors: string[] = []
        if (documentResult.status === 'fulfilled') {
          if (active) setDocuments(documentResult.value)
        } else {
          console.error('Could not load saved documents.', documentResult.reason)
          errors.push('Could not load saved files.')
        }
        if (folderResult.status === 'fulfilled') {
          if (active) setFolders(folderResult.value)
        } else {
          console.error('Could not load saved folders.', folderResult.reason)
          errors.push('Could not load saved folders.')
        }
        if (active && errors.length) setToast(errors.join(' '))
      })
      .finally(() => {
        if (active) setStorageReady(true)
      })
    return () => {
      active = false
    }
  }, [])

  const showToast = (message: string) => {
    setToast(message)
    if (toastTimeoutRef.current !== null) window.clearTimeout(toastTimeoutRef.current)
    toastTimeoutRef.current = window.setTimeout(() => setToast(''), 3200)
  }

  const installApp = async () => {
    if (!installPrompt) {
      if (isIosInstallDevice) {
        setPopover(popover === 'install' ? null : 'install')
        return
      }
      showToast('Installation is not available in this browser.')
      return
    }
    try {
      await installPrompt.prompt()
      const { outcome } = await installPrompt.userChoice
      if (outcome === 'accepted') {
        setIsAppInstalled(true)
        setPopover(null)
      }
    } catch (error) {
      console.error('Could not open the app installation prompt.', error)
      showToast('Could not open the installation prompt. Please try again.')
    } finally {
      setInstallPrompt(null)
    }
  }

  const uploadFiles = async (files: FileList | null) => {
    if (!files?.length) return
    if (uploadAbortControllerRef.current) {
      showToast('An upload is already in progress.')
      return
    }

    const supportedFiles: File[] = []
    const messages: string[] = []
    for (const file of Array.from(files)) {
      const error = validateUpload(file)
      if (error) messages.push(`${file.name}: ${error}`)
      else supportedFiles.push(file)
    }

    if (!supportedFiles.length) {
      showToast(messages.join(' ') || 'No supported files were selected.')
      if (fileInputRef.current) fileInputRef.current.value = ''
      return
    }

    const controller = new AbortController()
    uploadAbortControllerRef.current = controller
    let savedCount = 0
    let duplicateCount = 0
    let failedCount = 0

    try {
      for (const [index, file] of supportedFiles.entries()) {
        if (controller.signal.aborted) break
        setUploadProgress({
          current: index + 1,
          total: supportedFiles.length,
          filename: file.name,
        })
        try {
          await saveDocument(file, activeFolderId, controller.signal)
          savedCount += 1
        } catch (error) {
          if (controller.signal.aborted) break
          if (error instanceof DuplicateDocumentError) {
            duplicateCount += 1
            messages.push(error.message)
          } else {
            failedCount += 1
            console.error(`Could not save ${file.name}.`, error)
            messages.push(`${file.name}: Could not save this file. Check available device storage.`)
          }
        }
      }
      if (savedCount) setDocuments(await getDocuments())
      if (savedCount) messages.push(`${savedCount} file${savedCount === 1 ? '' : 's'} saved on this device.`)
      if (duplicateCount) messages.push(`${duplicateCount} duplicate file${duplicateCount === 1 ? '' : 's'} skipped.`)
      if (failedCount) messages.push(`${failedCount} file${failedCount === 1 ? '' : 's'} could not be saved.`)
      if (controller.signal.aborted) messages.push('Upload cancelled. Files already saved remain in your library.')
      if (messages.length) showToast(messages.join(' '))
    } catch (error) {
      console.error('Could not refresh the local document library after upload.', error)
      showToast('Some files may have saved, but the library could not refresh. Reload to check.')
    } finally {
      uploadAbortControllerRef.current = null
      setUploadProgress(null)
      if (fileInputRef.current) fileInputRef.current.value = ''
    }
  }

  const openFolderDialog = (folder?: FolderItem) => {
    setFolderDraft(folder?.name ?? '')
    const emoji = folder?.emoji ?? folderIconOptions[0].value
    const isCustomEmoji = !folderIconOptions.some((option) => option.value === emoji)
    setFolderEmoji(emoji)
    setCustomFolderEmojiDraft(isCustomEmoji ? emoji : '')
    setCustomFolderEmojiOpen(false)
    setDialog({ type: 'folder', folder })
  }

  const saveFolder = async (event: React.FormEvent<HTMLFormElement>) => {
    event.preventDefault()
    const name = folderDraft.trim()
    if (!name) return
    const editingFolder = dialog?.type === 'folder' ? dialog.folder : undefined
    if (
      folders.some(
        (folder) =>
          folder.id !== editingFolder?.id &&
          folder.name.trim().toLocaleLowerCase() === name.toLocaleLowerCase(),
      )
    ) {
      showToast('A folder with that name already exists.')
      return
    }
    try {
      if (editingFolder) await renameFolder(editingFolder.id, name, folderEmoji)
      else await createFolder(name, folderEmoji)
      setFolders(await getFolders())
      setFolderDraft('')
      setDialog(null)
      showToast(editingFolder ? 'Folder updated.' : 'Folder created.')
    } catch (error) {
      console.error('Could not save the folder.', error)
      showToast(error instanceof Error ? error.message : 'Could not save the folder.')
    }
  }

  const saveNote = (event: React.FormEvent<HTMLFormElement>) => {
    event.preventDefault()
    const title = noteTitle.trim()
    const content = noteContent.trim()
    if (!title || !content) return
    const updatedNote: StudyNote = {
      id: noteDraft?.id ?? crypto.randomUUID(),
      title,
      content,
      archived: noteDraft?.archived ?? false,
      updatedAt: Date.now(),
    }
    setNotes((current) =>
      noteDraft
        ? current.map((note) => (note.id === noteDraft.id ? updatedNote : note))
        : [updatedNote, ...current],
    )
    setDialog(null)
    setNoteDraft(null)
    setNoteTitle('')
    setNoteContent('')
  }

  const confirmNoteDelete = (note: StudyNote) => {
    setNotes((current) => current.filter((item) => item.id !== note.id))
    setDialog(null)
    showToast('Note deleted.')
  }

  const openNote = (note?: StudyNote) => {
    setNoteDraft(note ?? null)
    setNoteTitle(note?.title ?? '')
    setNoteContent(note?.content ?? '')
    setDialog({ type: 'note', note })
  }

  const addTask = (event: React.FormEvent<HTMLFormElement>) => {
    event.preventDefault()
    const text = taskDraft.trim()
    if (!text) return
    setTasks((current) => [{ id: crypto.randomUUID(), text, completed: false }, ...current])
    setTaskDraft('')
  }

  const openDocumentRename = (document: DocumentRecord) => {
    setDocumentDraft(documentBaseName(document))
    setDialog({ type: 'rename-document', document })
  }

  const saveDocumentName = async (event: React.FormEvent<HTMLFormElement>) => {
    event.preventDefault()
    if (dialog?.type !== 'rename-document') return
    try {
      const updated = await renameDocument(dialog.document.id, documentDraft)
      setDocuments((current) =>
        current.map((document) => (document.id === updated.id ? updated : document)),
      )
      setDialog(null)
      showToast('File renamed.')
    } catch (error) {
      console.error('Could not rename the saved file.', error)
      showToast(error instanceof Error ? error.message : 'Could not rename this file.')
    }
  }

  const confirmFolderDelete = async (folder: FolderItem) => {
    try {
      const movedCount = await deleteFolder(folder.id)
      setFolders((current) => current.filter((item) => item.id !== folder.id))
      setDocuments((current) =>
        current.map((item) =>
          item.folderId === folder.id ? { ...item, folderId: null } : item,
        ),
      )
      if (activeFolderId === folder.id) {
        setActiveFolderId(null)
        setPage('folders')
      }
      setDialog(null)
      showToast(
        `Folder deleted. ${movedCount} file${movedCount === 1 ? '' : 's'} moved to Unfiled; no files were deleted.`,
      )
    } catch (error) {
      console.error('Could not delete the folder.', error)
      showToast(error instanceof Error ? error.message : 'Could not delete this folder.')
    }
  }

  const confirmDocumentDelete = async (document: DocumentRecord) => {
    try {
      await deleteDocument(document.id)
      setDocuments((current) => current.filter((item) => item.id !== document.id))
      if (readerDocument?.id === document.id) setReaderDocument(null)
      setDialog(null)
      showToast(`${document.displayName} deleted from this device.`)
    } catch (error) {
      console.error('Could not delete the saved file.', error)
      showToast(error instanceof Error ? error.message : 'Could not delete this file.')
    }
  }

  const moveFile = async (document: DocumentRecord, folderId: string | null) => {
    try {
      const updated = await moveDocument(document.id, folderId)
      setDocuments((current) =>
        current.map((item) => (item.id === updated.id ? updated : item)),
      )
      showToast(
        folderId
          ? `Moved to ${folders.find((folder) => folder.id === folderId)?.name ?? 'folder'}.`
          : 'Moved to Unfiled.',
      )
    } catch (error) {
      console.error('Could not move the saved file.', error)
      showToast(error instanceof Error ? error.message : 'Could not move this file.')
    }
  }

  const downloadDocument = async (document: DocumentRecord) => {
    try {
      const blob = await getDocumentBlob(document.id)
      if (blob.size !== document.size) throw new Error('The saved file is incomplete or corrupted.')
      const url = URL.createObjectURL(blob)
      const link = window.document.createElement('a')
      link.href = url
      link.download = document.displayName
      link.click()
      window.setTimeout(() => URL.revokeObjectURL(url), 1000)
    } catch (error) {
      console.error(`Could not export ${document.displayName}.`, error)
      showToast(error instanceof Error ? error.message : 'Could not export this file.')
    }
  }

  const shareDocument = async (document: DocumentRecord) => {
    try {
      const blob = await getDocumentBlob(document.id)
      if (blob.size !== document.size) throw new Error('The saved file is incomplete or corrupted.')
      const file = new File([blob], document.displayName, { type: document.mimeType })
      if (
        typeof navigator.share === 'function' &&
        typeof navigator.canShare === 'function' &&
        navigator.canShare({ files: [file] })
      ) {
        await navigator.share({ files: [file], title: document.displayName })
      } else {
        const url = URL.createObjectURL(blob)
        const link = window.document.createElement('a')
        link.href = url
        link.download = document.displayName
        link.click()
        window.setTimeout(() => URL.revokeObjectURL(url), 1000)
      }
    } catch (error) {
      if (error instanceof DOMException && error.name === 'AbortError') return
      console.error(`Could not share ${document.displayName}.`, error)
      showToast(error instanceof Error ? error.message : 'Could not share this file.')
    }
  }

  const openDocument = async (document: DocumentRecord, initialPage = 1) => {
    setReaderInitialPage(initialPage)
    setReaderDocument(document)
  }

  const closeReader = () => {
    const currentState = window.history.state as Partial<AppHistoryState> | null
    const hasReaderHistoryEntry =
      currentState?.minepdf === true &&
      currentState.readerDocument?.id === readerDocument?.id
    const closedState: AppHistoryState = {
      minepdf: true,
      page,
      activeFolderId,
      readerDocument: null,
      dialog,
      popover,
    }
    window.history.replaceState(closedState, '', window.location.href)
    skipHistoryEffectRef.current = true
    setReaderDocument(null)
    if (hasReaderHistoryEntry) {
      window.history.back()
    }
  }

  const renameFromReader = async (document: DocumentRecord, baseName: string) => {
    const updated = await renameDocument(document.id, baseName)
    setDocuments((current) =>
      current.map((item) => (item.id === updated.id ? updated : item)),
    )
    showToast('File renamed.')
    return updated
  }

  const completeTask = (id: string) => {
    setTasks((current) =>
      current.map((task) => (task.id === id ? { ...task, completed: true } : task)),
    )
  }

  const searchResults = useMemo(() => {
    const query = search.trim().toLowerCase()
    if (!query) return []
    return [
      ...documents
        .filter((document) =>
          `${document.displayName} ${document.originalFilename}`.toLowerCase().includes(query),
        )
        .map((document) => ({
          id: document.id,
          label: document.displayName,
          detail: `${document.extension.slice(1).toUpperCase()} file`,
          kind: 'document' as const,
        })),
      ...folders
        .filter((folder) => folder.name.toLowerCase().includes(query))
        .map((folder) => ({
          id: folder.id,
          label: folder.name,
          detail: 'Folder',
          kind: 'folder' as const,
        })),
      ...notes
        .filter((note) => `${note.title} ${note.content}`.toLowerCase().includes(query))
        .map((note) => ({
          id: note.id,
          label: note.title,
          detail: note.archived ? 'Archived note' : 'Note',
          kind: 'note' as const,
        })),
      ...tasks
        .filter((task) => task.text.toLowerCase().includes(query))
        .map((task) => ({
          id: task.id,
          label: task.text,
          detail: 'Daily task',
          kind: 'task' as const,
        })),
    ].slice(0, 7)
  }, [documents, folders, notes, search, tasks])

  const openSearchResult = (result: (typeof searchResults)[number]) => {
    setPopover(null)
    if (result.kind === 'folder') {
      setPage('folders')
      setActiveFolderId(result.id)
    } else if (result.kind === 'note') {
      const note = notes.find((item) => item.id === result.id)
      if (note) openNote(note)
      setPage('notes')
    } else if (result.kind === 'task') {
      setPage('tasks')
    } else {
      const document = documents.find((item) => item.id === result.id)
      if (document) void openDocument(document)
    }
    setSearch('')
  }

  if (isSplashVisible) {
    return (
      <div className="splash-screen" data-theme={theme} role="status" aria-label="MinePdf is opening">
        <div className="splash-brand">
          <img className="splash-logo" src="/images/logo.png" alt="" aria-hidden="true" />
          <h1>MinePdf</h1>
        </div>
      </div>
    )
  }

  return (
    <div className="app-shell" data-theme={theme}>
      <aside className="sidebar" aria-label="Main navigation">
        <nav className="sidebar-nav">
          {navigation.map(({ id, label, icon: Icon }) => (
            <button
              className={`nav-item ${page === id ? 'active' : ''}`}
              key={id}
              onClick={() => {
                setPage(id)
                setActiveFolderId(null)
              }}
              data-tooltip={label}
              aria-label={label}
              aria-current={page === id ? 'page' : undefined}
            >
              <Icon size={20} strokeWidth={1.8} aria-hidden="true" />
              <span>{label}</span>
            </button>
          ))}
        </nav>
        <div className="sidebar-footer">
          <span className="sidebar-owner">Your Personal Study Space</span>
        </div>
      </aside>

      <div className="app-main">
        <header className="app-header" ref={appHeaderRef}>
          <div className="header-brand">
            <img className="header-brand-logo" src="/images/logo.png" alt="" aria-hidden="true" />
            <span className="header-brand-name">MinePdf</span>
          </div>
          <div className="header-search-wrap">
            <Search size={18} aria-hidden="true" />
            <input
              value={search}
              onFocus={() => setPopover('search')}
              onChange={(event) => {
                setSearch(event.target.value)
                setPopover('search')
              }}
              onKeyDown={(event) => {
                if (event.key === 'Escape') setPopover(null)
                if (event.key === 'Enter' && searchResults[0]) openSearchResult(searchResults[0])
              }}
              placeholder="Search"
              aria-label="Search your study space"
            />
            {popover === 'search' && search.trim() && (
              <div className="header-popover search-popover">
                {searchResults.length ? (
                  searchResults.map((result) => (
                    <button
                      className="search-result"
                      key={`${result.kind}-${result.id}`}
                      onClick={() => openSearchResult(result)}
                    >
                      <span className="search-result-icon"><Search size={15} /></span>
                      <span><strong>{result.label}</strong><small>{result.detail}</small></span>
                    </button>
                  ))
                ) : (
                  <p className="popover-empty">No matches found.</p>
                )}
              </div>
            )}
          </div>
          <div className="header-actions">
            {!isAppInstalled && (installPrompt || isIosInstallDevice) && (
              <div className="popover-anchor install-anchor">
                <button
                  className="install-button"
                  onClick={() => void installApp()}
                  aria-label="Install MinePdf"
                  aria-expanded={popover === 'install'}
                  title="Install MinePdf"
                >
                  <Download size={15} aria-hidden="true" />
                </button>
                {popover === 'install' && (
                  <div className="header-popover install-hint" role="tooltip">
                    Tap Share <span aria-hidden="true">→</span> Add to Home Screen
                  </div>
                )}
              </div>
            )}
            <div className="popover-anchor notification-anchor">
              <button
                className={`icon-button ${popover === 'notifications' ? 'selected' : ''}`}
                title="Notifications"
                aria-label="Notifications"
                aria-expanded={popover === 'notifications'}
                onClick={() =>
                  setPopover(popover === 'notifications' ? null : 'notifications')
                }
              >
                <Bell size={19} aria-hidden="true" />
              </button>
              {popover === 'notifications' && (
                <div className="header-popover notification-popover">
                  <strong>You’re all caught up</strong>
                  <p>No new notifications right now.</p>
                </div>
              )}
            </div>
            <MusicControl menuId="app-header-music" buttonClassName="icon-button" />
            <ThemeSwitcher
              menuId="app-header-theme"
              theme={theme}
              onThemeChange={setTheme}
            />
          </div>
        </header>

        <main className="page-content">
          {page === 'home' && (
            <HomePage
              folders={folders}
              documents={documents}
              tasks={tasks}
              notes={notes}
              onCreateFolder={() => openFolderDialog()}
              onRenameFolder={openFolderDialog}
              onDeleteFolder={(folder) => setDialog({ type: 'delete-folder', folder })}
              onUpload={() => fileInputRef.current?.click()}
              uploading={uploadProgress !== null}
              onOpenFolder={(id) => {
                setActiveFolderId(id)
                setPage('folders')
              }}
              onViewFolders={() => {
                setActiveFolderId(null)
                setPage('folders')
              }}
              onViewTasks={() => setPage('tasks')}
              onViewNotes={() => setPage('notes')}
              onCompleteTask={completeTask}
              onEditNote={openNote}
              onOpenDocument={openDocument}
              continueReading={continueReading}
              onDownloadDocument={downloadDocument}
              onShareDocument={shareDocument}
              onRenameDocument={openDocumentRename}
              onDeleteDocument={(document) => setDialog({ type: 'delete-document', document })}
              onMoveDocument={moveFile}
              storageReady={storageReady}
            />
          )}
          {page === 'folders' && (
            <FoldersPage
              folders={folders}
              documents={documents}
              activeFolderId={activeFolderId}
              onCreateFolder={() => openFolderDialog()}
              onRenameFolder={openFolderDialog}
              onDeleteFolder={(folder) => setDialog({ type: 'delete-folder', folder })}
              onOpenFolder={setActiveFolderId}
              onBack={() => setActiveFolderId(null)}
              onUpload={() => fileInputRef.current?.click()}
              uploading={uploadProgress !== null}
              onOpenDocument={openDocument}
              onDownloadDocument={downloadDocument}
              onShareDocument={shareDocument}
              onRenameDocument={openDocumentRename}
              onDeleteDocument={(document) => setDialog({ type: 'delete-document', document })}
              onMoveDocument={moveFile}
            />
          )}
          {page === 'tasks' && (
            <TasksPage
              tasks={tasks}
              draft={taskDraft}
              onDraftChange={setTaskDraft}
              onAdd={addTask}
              onToggle={(id) =>
                setTasks((current) =>
                  current.map((task) =>
                    task.id === id ? { ...task, completed: !task.completed } : task,
                  ),
                )
              }
              onDelete={(id) => setTasks((current) => current.filter((task) => task.id !== id))}
            />
          )}
          {page === 'notes' && (
            <NotesPage
              notes={notes}
              showArchived={showArchivedNotes}
              onShowArchived={setShowArchivedNotes}
              onCreate={() => openNote()}
              onEdit={openNote}
              onToggleArchive={(id) =>
                setNotes((current) =>
                  current.map((note) =>
                    note.id === id ? { ...note, archived: !note.archived } : note,
                  ),
                )
              }
              onDelete={(note) => setDialog({ type: 'delete-note', note })}
            />
          )}
          {page === 'appearance' && (
            <AppearancePage theme={theme} onThemeChange={setTheme} />
          )}
        </main>
      </div>

      <nav className="mobile-nav" aria-label="Main navigation">
        {navigation.slice(0, 4).map(({ id, label, icon: Icon }) => (
          <button
            className={`mobile-nav-item ${page === id ? 'active' : ''}`}
            key={id}
            onClick={() => {
              setPage(id)
              setActiveFolderId(null)
            }}
            aria-label={label}
            aria-current={page === id ? 'page' : undefined}
          >
            <Icon size={20} aria-hidden="true" />
            <span>{id === 'folders' ? 'Folders' : id === 'tasks' ? 'Tasks' : id === 'notes' ? 'Notes' : 'Home'}</span>
          </button>
        ))}
        <button
          className={`mobile-nav-item ${page === 'appearance' ? 'active' : ''}`}
          onClick={() => setPage('appearance')}
          aria-label="Appearance"
          aria-current={page === 'appearance' ? 'page' : undefined}
        >
          <Settings2 size={20} aria-hidden="true" />
          <span>More</span>
        </button>
      </nav>

      <input
        ref={fileInputRef}
        className="visually-hidden"
        type="file"
        accept=".pdf,.pptx,.docx,.jpg,.jpeg,.png,.webp,application/pdf,application/vnd.openxmlformats-officedocument.presentationml.presentation,application/vnd.openxmlformats-officedocument.wordprocessingml.document,image/jpeg,image/png,image/webp"
        multiple
        onChange={(event) => void uploadFiles(event.target.files)}
        aria-label="Choose supported documents"
      />

      {uploadProgress && (
        <div className="upload-progress" role="status" aria-live="polite">
          <div className="upload-progress-copy">
            <strong>Saving files on this device</strong>
            <span>File {uploadProgress.current} of {uploadProgress.total}: {uploadProgress.filename}</span>
          </div>
          <progress value={uploadProgress.current - 1} max={uploadProgress.total} />
          <button
            className="secondary-button"
            onClick={() => uploadAbortControllerRef.current?.abort()}
          >
            Cancel upload
          </button>
        </div>
      )}

      {dialog && (
        <div className="dialog-backdrop" onMouseDown={() => setDialog(null)}>
          <section
            className="dialog-card"
            role="dialog"
            aria-modal="true"
            aria-labelledby="dialog-title"
            onMouseDown={(event) => event.stopPropagation()}
          >
            <div className={`dialog-heading${dialog.type === 'folder' ? ' dialog-heading-folder' : ''}`}>
              <div>
                {dialog.type !== 'folder' && (
                  <span className="eyebrow">
                    {dialog.type === 'delete-folder'
                      ? 'ORGANIZE YOUR LIBRARY'
                      : dialog.type === 'note'
                      ? 'KEEP A THOUGHT'
                      : dialog.type === 'delete-note'
                        ? 'PERMANENT ACTION'
                        : 'MANAGE YOUR FILE'}
                  </span>
                )}
                <h2 id="dialog-title">
                  {dialog.type === 'folder'
                    ? dialog.folder ? 'Rename folder' : 'Create a folder'
                    : dialog.type === 'note'
                      ? noteDraft ? 'Edit note' : 'Create a note'
                      : dialog.type === 'rename-document'
                        ? 'Rename file'
                        : dialog.type === 'delete-folder'
                          ? 'Delete folder?'
                            : dialog.type === 'delete-document'
                              ? 'Delete file?'
                              : 'Delete note?'}
                </h2>
              </div>
              <button className="icon-button" aria-label="Close dialog" onClick={() => setDialog(null)}>
                <X size={19} />
              </button>
            </div>

            {dialog.type === 'folder' && (
              <form className="dialog-form" onSubmit={saveFolder}>
                <label htmlFor="folder-name">Folder name</label>
                <input
                  autoFocus
                  id="folder-name"
                  value={folderDraft}
                  onChange={(event) => setFolderDraft(event.target.value)}
                  placeholder="e.g. Biology notes"
                  maxLength={50}
                  required
                />
                <span className="folder-icon-label">Choose an icon</span>
                <div className="folder-emoji-picker" role="group" aria-label="Choose a folder icon">
                  {folderIconOptions.map(({ value, label, Icon, colorClass }) => (
                    <button
                      type="button"
                      key={value}
                      className={`folder-icon-option ${colorClass}${folderEmoji === value ? ' selected' : ''}`}
                      aria-label={`Use ${label} folder icon`}
                      aria-pressed={folderEmoji === value}
                      onClick={() => {
                        setFolderEmoji(value)
                        setCustomFolderEmojiDraft('')
                        setCustomFolderEmojiOpen(false)
                      }}
                    >
                      <Icon className={colorClass} size={21} strokeWidth={1.8} aria-hidden="true" />
                      {folderEmoji === value && (
                        <span className="folder-icon-check" aria-hidden="true">
                          <Check size={10} strokeWidth={3} />
                        </span>
                      )}
                    </button>
                  ))}
                  <button
                    type="button"
                    className={`folder-icon-option folder-custom-icon${isCustomFolderEmoji ? ' selected' : ''}`}
                    aria-label={isCustomFolderEmoji ? `Use custom emoji ${folderEmoji}` : 'Add a custom folder emoji'}
                    aria-pressed={isCustomFolderEmoji}
                    aria-expanded={customFolderEmojiOpen}
                    onClick={() => setCustomFolderEmojiOpen((open) => !open)}
                  >
                    {isCustomFolderEmoji ? (
                      <>
                        <span className="folder-custom-emoji-preview">{folderEmoji}</span>
                        <span className="folder-icon-check" aria-hidden="true">
                          <Check size={10} strokeWidth={3} />
                        </span>
                      </>
                    ) : (
                      <Plus size={20} aria-hidden="true" />
                    )}
                  </button>
                  {customFolderEmojiOpen && (
                    <div className="folder-custom-emoji-popover">
                      <label htmlFor="folder-custom-emoji">Type or paste an emoji</label>
                      <div className="folder-custom-emoji-control">
                        <input
                          autoFocus
                          id="folder-custom-emoji"
                          aria-label="Custom folder emoji"
                          value={customFolderEmojiDraft}
                          onChange={(event) => {
                            const value = event.target.value.trim()
                            setCustomFolderEmojiDraft(event.target.value)
                            setFolderEmoji(value || folderIconOptions[0].value)
                          }}
                          placeholder="e.g. ⚡"
                          maxLength={16}
                        />
                        <button
                          type="button"
                          className="secondary-button"
                          onClick={() => setCustomFolderEmojiOpen(false)}
                        >
                          Done
                        </button>
                      </div>
                    </div>
                  )}
                </div>
                <button className="primary-button" type="submit">
                  <FolderPlus size={17} /> {dialog.folder ? 'Save changes' : 'Create folder'}
                </button>
              </form>
            )}

            {dialog.type === 'note' && (
              <form className="dialog-form" onSubmit={saveNote}>
                <label htmlFor="note-title">Title</label>
                <input
                  autoFocus
                  id="note-title"
                  value={noteTitle}
                  onChange={(event) => setNoteTitle(event.target.value)}
                  placeholder="Give your note a title"
                  maxLength={80}
                  required
                />
                <label htmlFor="note-content">Note</label>
                <textarea
                  id="note-content"
                  value={noteContent}
                  onChange={(event) => setNoteContent(event.target.value)}
                  placeholder="Write down what you want to remember…"
                  rows={5}
                  required
                />
                <button className="primary-button" type="submit"><Check size={17} /> Save note</button>
              </form>
            )}

            {dialog.type === 'rename-document' && (
              <form className="dialog-form" onSubmit={saveDocumentName}>
                <label htmlFor="document-name">Display name</label>
                <div className="filename-field">
                  <input
                    autoFocus
                    id="document-name"
                    value={documentDraft}
                    onChange={(event) => setDocumentDraft(event.target.value)}
                    maxLength={120}
                    required
                  />
                  <span>{dialog.document.extension}</span>
                </div>
                <p className="form-hint">Original filename: {dialog.document.originalFilename}</p>
                <button className="primary-button" type="submit"><Pencil size={16} /> Save name</button>
              </form>
            )}

            {dialog.type === 'delete-folder' && (
              <div className="confirmation-content">
                <p>
                  Delete <strong>{dialog.folder.name}</strong>? {documents.filter((document) => document.folderId === dialog.folder.id).length
                    ? `Its ${documents.filter((document) => document.folderId === dialog.folder.id).length} file(s) will be moved to Unfiled.`
                    : 'This folder is empty.'}
                  {' '}No files will be deleted.
                </p>
                <div className="confirmation-actions">
                  <button className="secondary-button" onClick={() => setDialog(null)}>Cancel</button>
                  <button className="danger-button" onClick={() => void confirmFolderDelete(dialog.folder)}>
                    <Trash2 size={16} /> Delete folder
                  </button>
                </div>
              </div>
            )}

            {dialog.type === 'delete-document' && (
              <div className="confirmation-content">
                <p>
                  Permanently delete <strong>{dialog.document.displayName}</strong> and its original file from this device?
                  This cannot be undone.
                </p>
                <div className="confirmation-actions">
                  <button className="secondary-button" onClick={() => setDialog(null)}>Cancel</button>
                  <button className="danger-button" onClick={() => void confirmDocumentDelete(dialog.document)}>
                    <Trash2 size={16} /> Delete file
                  </button>
                </div>
              </div>
            )}

            {dialog.type === 'delete-note' && (
              <div className="confirmation-content">
                <p>
                  Permanently delete <strong>{dialog.note.title}</strong>? This cannot be undone.
                </p>
                <div className="confirmation-actions">
                  <button className="secondary-button" onClick={() => setDialog(null)}>Cancel</button>
                  <button className="danger-button" onClick={() => confirmNoteDelete(dialog.note)}>
                    <Trash2 size={16} /> Delete note
                  </button>
                </div>
              </div>
            )}
          </section>
        </div>
      )}

      {readerDocument && (
        <Suspense fallback={<div className="dialog-backdrop" role="status">Loading reader tools…</div>}>
          <DocumentReader
            key={`${readerDocument.id}-${readerInitialPage}`}
            document={documents.find((item) => item.id === readerDocument.id) ?? readerDocument}
            theme={theme}
            onClose={closeReader}
            onDownload={(document) => void downloadDocument(document)}
            onRename={renameFromReader}
            onThemeChange={setTheme}
            initialPage={readerInitialPage}
          />
        </Suspense>
      )}

      <MiniTimer readerOpen={Boolean(readerDocument)} />

      {toast && <div className="toast-message" role="status">{toast}</div>}
    </div>
  )
}

type DocumentActionsProps = {
  document: DocumentRecord
  folders: FolderItem[]
  onOpen: (document: DocumentRecord) => void
  onDownload: (document: DocumentRecord) => void
  onShare: (document: DocumentRecord) => void
  onRename: (document: DocumentRecord) => void
  onDelete: (document: DocumentRecord) => void
  onMove: (document: DocumentRecord, folderId: string | null) => void
}

function DocumentRow({
  document,
  folders,
  onOpen,
  onDownload,
  onShare,
  onRename,
  onDelete,
  onMove,
  compact = false,
  folderCard = false,
}: DocumentActionsProps & { compact?: boolean; folderCard?: boolean }) {
  const [menuOpen, setMenuOpen] = useState(false)
  const menuAnchorRef = useClickOutside<HTMLDivElement>(
    `document-menu-${document.id}`,
    menuOpen,
    () => setMenuOpen(false),
  )
  const Icon =
    document.fileType === 'pptx'
      ? Presentation
      : document.fileType === 'image'
        ? ImageIcon
        : FileText
  const folderName = folders.find((folder) => folder.id === document.folderId)?.name ?? 'Unfiled'
  const actionMenu = (
    <div className="document-menu-anchor" ref={menuAnchorRef}>
      <button
        className="icon-button small-icon-button"
        onClick={(event) => {
          event.stopPropagation()
          setMenuOpen(!menuOpen)
        }}
        aria-label={`More actions for ${document.displayName}`}
        aria-expanded={menuOpen}
      >
        <MoreVertical size={18} />
      </button>
      {menuOpen && (
        <div className="document-menu">
          <button onClick={() => { onRename(document); setMenuOpen(false) }}>
            <Pencil size={14} /> Rename
          </button>
          <label className="document-move-option">
            <span>Move to</span>
            <select
              aria-label={`Move ${document.displayName} to a folder`}
              value={document.folderId ?? ''}
              onChange={(event) => {
                onMove(document, event.target.value || null)
                setMenuOpen(false)
              }}
            >
              <option value="">Unfiled</option>
              {folders.map((folder) => (
                <option value={folder.id} key={folder.id}>{folder.name}</option>
              ))}
            </select>
          </label>
          <button onClick={() => { onShare(document); setMenuOpen(false) }}>
            <Share2 size={14} /> Share / Export
          </button>
          <button className="document-delete-option" onClick={() => { onDelete(document); setMenuOpen(false) }}>
            <Trash2 size={14} /> Delete
          </button>
        </div>
      )}
    </div>
  )

  if (folderCard) {
    return (
      <article className={`folder-file-card${menuOpen ? ' menu-open' : ''}`}>
        <button
          className="folder-file-open"
          onClick={() => onOpen(document)}
          aria-label={`Open ${document.displayName}`}
          title={document.displayName}
        >
          <span className="document-type-icon folder-file-type-icon">
            <Icon size={20} aria-hidden="true" />
            <small>{document.extension.slice(1).toUpperCase()}</small>
          </span>
          <span className="document-info folder-file-info">
            <strong title={document.displayName}>{document.displayName}</strong>
            <span className="folder-file-meta">
              {formatBytes(document.size)} <i /> {formatUploadDate(document.uploadedAt)}
            </span>
          </span>
        </button>
        <div className="folder-file-actions">
          <button
            className="icon-button small-icon-button"
            onClick={(event) => {
              event.stopPropagation()
              onDownload(document)
            }}
            aria-label={`Export ${document.displayName}`}
            title="Export file"
          >
            <Download size={16} aria-hidden="true" />
          </button>
          {actionMenu}
        </div>
      </article>
    )
  }

  if (compact) {
    return (
      <article className={`home-folder-card home-file-card${menuOpen ? ' menu-open' : ''}`}>
        <div className="home-file-card-top">
          <button
            className={`document-type-icon ${document.fileType}`}
            onClick={() => onOpen(document)}
            aria-label={`Open ${document.displayName}`}
            title={document.extension.slice(1).toUpperCase()}
          >
            <Icon size={19} aria-hidden="true" />
            <small>{document.extension.slice(1).toUpperCase()}</small>
          </button>
          {actionMenu}
        </div>
        <button
          className="home-file-open"
          onClick={() => onOpen(document)}
          aria-label={`Open ${document.displayName}`}
          title={document.displayName}
        >
          <strong>{document.displayName}</strong>
        </button>
        <div className="home-file-card-footer">
          <span className="home-file-meta">
            <span className="home-file-meta-primary">
              <span>{formatBytes(document.size)}</span><i />
              <span>{formatUploadDate(document.uploadedAt)}</span>
            </span>
            <span className="home-file-folder" title={folderName}>{folderName}</span>
          </span>
          <button
            className="icon-button small-icon-button home-file-download"
            onClick={(event) => {
              event.stopPropagation()
              onDownload(document)
            }}
            aria-label={`Export ${document.displayName}`}
            title="Export file"
          >
            <Download size={15} aria-hidden="true" />
          </button>
        </div>
      </article>
    )
  }

  return (
    <article className={`document-row${menuOpen ? ' menu-open' : ''}`}>
      <button
        className="document-open-button"
        onClick={() => onOpen(document)}
        aria-label={`Open ${document.displayName}`}
      >
        <span className={`document-type-icon ${document.fileType}`}>
          <Icon size={19} aria-hidden="true" />
          <small>{document.extension.slice(1).toUpperCase()}</small>
        </span>
        <span className="document-info">
          <strong title={document.displayName}>{document.displayName}</strong>
          {document.originalFilename !== document.displayName && (
            <small className="document-original">Original: {document.originalFilename}</small>
          )}
          <span>
            {formatBytes(document.size)} <i /> {formatUploadDate(document.uploadedAt)} <i /> {folderName}
          </span>
        </span>
      </button>
      <div className="document-row-actions">
        <button
          className="icon-button small-icon-button"
          onClick={(event) => {
            event.stopPropagation()
            onDownload(document)
          }}
          aria-label={`Export ${document.displayName}`}
          title="Export file"
        >
          <Download size={17} />
        </button>
        {actionMenu}
      </div>
    </article>
  )
}

function HomePage({
  folders,
  documents,
  tasks,
  notes,
  onCreateFolder,
  onRenameFolder,
  onDeleteFolder,
  onUpload,
  uploading,
  onOpenFolder,
  onViewFolders,
  onViewTasks,
  onViewNotes,
  onCompleteTask,
  onEditNote,
  onOpenDocument,
  continueReading,
  onDownloadDocument,
  onShareDocument,
  onRenameDocument,
  onDeleteDocument,
  onMoveDocument,
  storageReady,
}: {
  folders: FolderItem[]
  documents: DocumentRecord[]
  tasks: StudyTask[]
  notes: StudyNote[]
  onCreateFolder: () => void
  onRenameFolder: (folder: FolderItem) => void
  onDeleteFolder: (folder: FolderItem) => void
  onUpload: () => void
  uploading: boolean
  onOpenFolder: (id: string) => void
  onViewFolders: () => void
  onViewTasks: () => void
  onViewNotes: () => void
  onCompleteTask: (id: string) => void
  onEditNote: (note: StudyNote) => void
  onOpenDocument: (document: DocumentRecord, initialPage?: number) => void
  continueReading: ContinueReadingRecord | null
  onDownloadDocument: (document: DocumentRecord) => void
  onShareDocument: (document: DocumentRecord) => void
  onRenameDocument: (document: DocumentRecord) => void
  onDeleteDocument: (document: DocumentRecord) => void
  onMoveDocument: (document: DocumentRecord, folderId: string | null) => void
  storageReady: boolean
}) {
  const [currentGreeting, setCurrentGreeting] = useState(greeting)
  useEffect(() => {
    const updateGreeting = () => setCurrentGreeting(greeting())
    updateGreeting()
    const interval = window.setInterval(updateGreeting, 60_000)
    return () => window.clearInterval(interval)
  }, [])
  const [openFolderMenu, setOpenFolderMenu] = useState<string | null>(null)
  useEffect(() => {
    const routeState = window.history.state as { folderMenu?: boolean } | null
    if (openFolderMenu !== null) {
      window.history.pushState(
        { ...routeState, folderMenu: true },
        '',
        window.location.href,
      )
    } else if (routeState?.folderMenu) {
      window.history.replaceState(
        { ...routeState, folderMenu: false },
        '',
        window.location.href,
      )
    }
  }, [openFolderMenu])
  useEffect(() => {
    const handlePopState = () => setOpenFolderMenu(null)
    window.addEventListener('popstate', handlePopState)
    return () => window.removeEventListener('popstate', handlePopState)
  }, [])
  const folderGridRef = useClickOutside<HTMLDivElement>(
    'home-folder-menus',
    openFolderMenu !== null,
    () => setOpenFolderMenu(null),
    (target) => target instanceof Element
      && target.closest<HTMLElement>('[data-folder-menu-owner]')?.dataset.folderMenuOwner === openFolderMenu,
  )
  const activeTasks = tasks.filter((task) => !task.completed)
  const activeNotes = notes.filter((note) => !note.archived)

  return (
    <div className="home-layout">
      <div className="home-main-column">
      <section className="home-overview">
        <div className="home-greeting">
          <span className="eyebrow">YOUR PERSONAL STUDY SPACE</span>
          <h1>{currentGreeting}</h1>
          <p>Your study journey continues here.</p>
        </div>
        <div className="home-stat-pills" aria-label="Library overview">
          <span className="home-stat-pill" aria-label={`Total Folders: ${folders.length}`}>
            <Folder size={14} aria-hidden="true" /><strong>{folders.length}</strong><span>Folders</span>
          </span>
          <span className="home-stat-pill" aria-label={`Total files: ${documents.length}`}>
            <FileText size={14} aria-hidden="true" /><strong>{documents.length}</strong><span>Files</span>
          </span>
          <span className="home-stat-pill" aria-label={`Total Notes: ${notes.length}`}>
            <NotebookPen size={14} aria-hidden="true" /><strong>{notes.length}</strong><span>Notes</span>
          </span>
        </div>
      </section>

      {continueReading && documents.some((document) => document.id === continueReading.fileId) && (
        <section
          className="continue-reading-card"
          role="button"
          tabIndex={0}
          onClick={() => {
            const document = documents.find((item) => item.id === continueReading.fileId)
            if (document) onOpenDocument(document, continueReading.lastPage)
          }}
          onKeyDown={(event) => {
            if (event.key !== 'Enter' && event.key !== ' ') return
            const document = documents.find((item) => item.id === continueReading.fileId)
            if (document) onOpenDocument(document, continueReading.lastPage)
          }}
        >
          <div className="continue-reading-icon"><FileText size={20} aria-hidden="true" /></div>
          <div className="continue-reading-copy">
            <span className="eyebrow">CONTINUE READING</span>
            <strong>{continueReading.title}</strong>
            <div className="continue-reading-meta">
              {(folders.find((folder) => folder.id === continueReading.folderId)?.name ?? continueReading.folderName) && (
                <span>{folders.find((folder) => folder.id === continueReading.folderId)?.name ?? continueReading.folderName}</span>
              )}
              <span>Page {continueReading.lastPage} of {continueReading.totalPages}</span>
            </div>
            <div className="continue-reading-progress" aria-hidden="true">
              <span style={{ width: `${Math.min(100, continueReading.lastPage / Math.max(1, continueReading.totalPages) * 100)}%` }} />
            </div>
          </div>
          <button
            className="continue-reading-button"
            onClick={(event) => {
              event.stopPropagation()
              const document = documents.find((item) => item.id === continueReading.fileId)
              if (document) onOpenDocument(document, continueReading.lastPage)
            }}
          >
            Resume
          </button>
        </section>
      )}

      <section className="home-action-row" aria-label="Quick actions">
        <button className="home-action-button" onClick={onCreateFolder}>
          <span className="home-action-icon"><FolderPlus size={18} aria-hidden="true" /></span>
          <span>+ Create Folder</span>
        </button>
        <button className="home-action-button" onClick={onUpload} disabled={uploading}>
          <span className="home-action-icon"><Upload size={18} aria-hidden="true" /></span>
          <span>↑ Upload PDF</span>
        </button>
      </section>

      <section className="section-block home-folders-section">
        <div className="section-heading">
          <span className="eyebrow">YOUR LIBRARY</span>
          <button className="text-button" onClick={onViewFolders}>View all</button>
        </div>
        {folders.length ? (
          <div className="home-folder-grid" ref={folderGridRef}>
            {folders.slice(0, 6).map((folder) => {
              const folderDocuments = documents.filter((document) => document.folderId === folder.id)
              const count = folderDocuments.length
              const pdfCount = folderDocuments.filter((document) => document.fileType === 'pdf').length
              const fileSummary = count === 0
                ? 'No files'
                : pdfCount === count
                  ? `${pdfCount} ${pdfCount === 1 ? 'PDF' : 'PDFs'}`
                  : pdfCount > 0
                    ? `${count} files · ${pdfCount} ${pdfCount === 1 ? 'PDF' : 'PDFs'}`
                    : `${count} ${count === 1 ? 'file' : 'files'}`
              return (
                <article className={`home-folder-card${openFolderMenu === folder.id ? ' menu-open' : ''}`} key={folder.id}>
                  <div className="home-folder-card-top">
                    <span className={`home-folder-emoji ${getFolderIconColorClass(folder.emoji)}`} aria-hidden="true">
                      <FolderGlyph value={folder.emoji} size={20} />
                    </span>
                    <div className="folder-menu-anchor" data-folder-menu-owner={folder.id}>
                      <button
                        className="icon-button small-icon-button home-folder-menu-trigger"
                        onClick={() => setOpenFolderMenu(openFolderMenu === folder.id ? null : folder.id)}
                        aria-label={`Manage ${folder.name}`}
                        aria-expanded={openFolderMenu === folder.id}
                      >
                        <MoreVertical size={18} aria-hidden="true" />
                      </button>
                      {openFolderMenu === folder.id && (
                        <div className="folder-card-menu">
                          <button onClick={() => { onRenameFolder(folder); setOpenFolderMenu(null) }}>
                            <Pencil size={14} /> Rename
                          </button>
                          <button onClick={() => { onDeleteFolder(folder); setOpenFolderMenu(null) }}>
                            <Trash2 size={14} /> Delete
                          </button>
                        </div>
                      )}
                    </div>
                  </div>
                  <button className="home-folder-open" onClick={() => onOpenFolder(folder.id)}>
                    <strong title={folder.name}>{folder.name}</strong>
                    <span className="home-folder-meta"><FileText size={13} aria-hidden="true" /> {fileSummary}</span>
                  </button>
                </article>
              )
            })}
          </div>
        ) : (
          <div className="home-folder-empty">
            <Folder size={19} aria-hidden="true" />
            <span>No folders yet. Create one to organize your subjects.</span>
            <button className="text-button" onClick={onCreateFolder}>Create folder</button>
          </div>
        )}
      </section>

      <section className="section-block recent-section">
        <div className="section-heading">
          <span className="eyebrow">RECENT FILES</span>
          <span className="section-count">{documents.length} {documents.length === 1 ? 'file' : 'files'}</span>
        </div>
        {documents.length ? (
          <div className="home-folder-grid home-file-grid">
            {documents.slice(0, 5).map((document) => (
              <DocumentRow
                key={document.id}
                compact
                document={document}
                folders={folders}
                onOpen={onOpenDocument}
                onDownload={onDownloadDocument}
                onShare={onShareDocument}
                onRename={onRenameDocument}
                onDelete={onDeleteDocument}
                onMove={onMoveDocument}
              />
            ))}
          </div>
        ) : (
          <EmptyState
            icon={BookOpen}
            brandLogo
            title={storageReady ? 'No files uploaded yet' : 'Loading your library…'}
            description={storageReady ? 'Create a folder or upload a PDF to get started.' : 'Checking for files saved on this device.'}
          />
        )}
      </section>
      </div>
      <StudyHub
        tasks={activeTasks}
        notes={activeNotes}
        onCompleteTask={onCompleteTask}
        onEditNote={onEditNote}
        onViewTasks={onViewTasks}
        onViewNotes={onViewNotes}
      />
    </div>
  )
}

function StudyHub({
  tasks,
  notes,
  onCompleteTask,
  onEditNote,
  onViewTasks,
  onViewNotes,
}: {
  tasks: StudyTask[]
  notes: StudyNote[]
  onCompleteTask: (id: string) => void
  onEditNote: (note: StudyNote) => void
  onViewTasks: () => void
  onViewNotes: () => void
}) {
  const [completingTasks, setCompletingTasks] = useState<Set<string>>(() => new Set())

  const completeWithAnimation = (id: string) => {
    if (completingTasks.has(id)) return
    setCompletingTasks((current) => new Set(current).add(id))
    window.setTimeout(() => onCompleteTask(id), 220)
  }

  return (
    <aside className="study-hub" aria-label="Study Hub">
      <div className="study-hub-heading">
        <span className="eyebrow">YOUR DAILY FOCUS</span>
      </div>

      <section className="hub-section">
        <div className="hub-section-heading">
          <div><h3>Today’s Tasks</h3><span>{tasks.length} active</span></div>
          <button className="text-button" onClick={onViewTasks}>View all</button>
        </div>
        {tasks.length ? (
          <div className="hub-task-list">
            {tasks.slice(0, 5).map((task) => (
              <div className={`hub-task-row ${completingTasks.has(task.id) ? 'completing' : ''}`} key={task.id}>
                <button
                  type="button"
                  className="hub-task-check"
                  onClick={() => completeWithAnimation(task.id)}
                  disabled={completingTasks.has(task.id)}
                  aria-label={`Complete ${task.text}`}
                >
                  {completingTasks.has(task.id) && <Check size={13} aria-hidden="true" />}
                </button>
                <span>{task.text}</span>
              </div>
            ))}
          </div>
        ) : (
          <div className="hub-empty">
            <CheckSquare size={17} aria-hidden="true" />
            <span>No tasks for today. Add one when you’re ready.</span>
          </div>
        )}
      </section>

      <section className="hub-section hub-notes-section">
        <div className="hub-section-heading">
          <div><h3>Important Notes</h3><span>{notes.length} active</span></div>
          <button className="text-button" onClick={onViewNotes}>View all</button>
        </div>
        {notes.length ? (
          <div className="hub-note-list">
            {notes.slice(0, 3).map((note) => (
              <button
                type="button"
                className="hub-note-card"
                key={note.id}
                onClick={() => onEditNote(note)}
                aria-label={`Edit note: ${note.title}`}
              >
                <span className="hub-note-pin" aria-hidden="true" />
                <strong>{note.title}</strong>
                <span>{note.content}</span>
              </button>
            ))}
          </div>
        ) : (
          <div className="hub-empty">
            <NotebookPen size={17} aria-hidden="true" />
            <span>Your active notes will be here.</span>
          </div>
        )}
      </section>
    </aside>
  )
}

function EmptyState({
  icon: Icon,
  title,
  description,
  action,
  brandLogo = false,
}: {
  icon: LucideIcon
  title: string
  description: string
  action?: React.ReactNode
  brandLogo?: boolean
}) {
  return (
    <div className="empty-state">
      {brandLogo ? (
        <span className="empty-brand-logo">
          <img src="/images/logo.png" alt="" aria-hidden="true" />
        </span>
      ) : (
        <span className="empty-icon"><Icon size={23} strokeWidth={1.6} aria-hidden="true" /></span>
      )}
      <h3>{title}</h3>
      <p>{description}</p>
      {action}
    </div>
  )
}

function FoldersPage({
  folders,
  documents,
  activeFolderId,
  onCreateFolder,
  onRenameFolder,
  onDeleteFolder,
  onOpenFolder,
  onBack,
  onUpload,
  uploading,
  onOpenDocument,
  onDownloadDocument,
  onShareDocument,
  onRenameDocument,
  onDeleteDocument,
  onMoveDocument,
}: {
  folders: FolderItem[]
  documents: DocumentRecord[]
  activeFolderId: string | null
  onCreateFolder: () => void
  onRenameFolder: (folder: FolderItem) => void
  onDeleteFolder: (folder: FolderItem) => void
  onOpenFolder: (id: string) => void
  onBack: () => void
  onUpload: () => void
  uploading: boolean
  onOpenDocument: (document: DocumentRecord) => void
  onDownloadDocument: (document: DocumentRecord) => void
  onShareDocument: (document: DocumentRecord) => void
  onRenameDocument: (document: DocumentRecord) => void
  onDeleteDocument: (document: DocumentRecord) => void
  onMoveDocument: (document: DocumentRecord, folderId: string | null) => void
}) {
  const [openFolderMenu, setOpenFolderMenu] = useState<string | null>(null)
  const [folderHeaderMenuOpen, setFolderHeaderMenuOpen] = useState(false)
  const folderPopoverOpen = openFolderMenu !== null || folderHeaderMenuOpen
  useEffect(() => {
    const routeState = window.history.state as { folderMenu?: boolean } | null
    if (folderPopoverOpen) {
      window.history.pushState(
        { ...routeState, folderMenu: true },
        '',
        window.location.href,
      )
    } else if (routeState?.folderMenu) {
      window.history.replaceState(
        { ...routeState, folderMenu: false },
        '',
        window.location.href,
      )
    }
  }, [folderPopoverOpen])
  useEffect(() => {
    const handlePopState = () => {
      setOpenFolderMenu(null)
      setFolderHeaderMenuOpen(false)
    }
    window.addEventListener('popstate', handlePopState)
    return () => window.removeEventListener('popstate', handlePopState)
  }, [])
  const folderGridRef = useClickOutside<HTMLDivElement>(
    'library-folder-menus',
    openFolderMenu !== null,
    () => setOpenFolderMenu(null),
    (target) => target instanceof Element
      && target.closest<HTMLElement>('[data-folder-menu-owner]')?.dataset.folderMenuOwner === openFolderMenu,
  )
  const folderHeaderMenuRef = useClickOutside<HTMLDivElement>(
    'folder-header-menu',
    folderHeaderMenuOpen,
    () => setFolderHeaderMenuOpen(false),
  )
  const selectedFolder = folders.find((folder) => folder.id === activeFolderId)
  const folderDocuments = documents.filter((document) => document.folderId === activeFolderId)
  const unfiledDocuments = documents.filter((document) => document.folderId === null)

  const renderDocuments = (items: DocumentRecord[], className = 'pdf-list', folderCards = false) => (
    <div className={className}>
      {items.map((document) => (
        <DocumentRow
          key={document.id}
          document={document}
          folders={folders}
          onOpen={onOpenDocument}
          onDownload={onDownloadDocument}
          onShare={onShareDocument}
          onRename={onRenameDocument}
          onDelete={onDeleteDocument}
          onMove={onMoveDocument}
          folderCard={folderCards}
        />
      ))}
    </div>
  )

  return (
    <div className={`content-page folder-view-page${selectedFolder ? '' : ' folder-index-page'}`}>
      <PageHeading
        title={selectedFolder ? `${selectedFolder.name} Folder` : 'My Folders'}
        titlePrefix={selectedFolder ? (
          <span className={`folder-heading-glyph ${getFolderIconColorClass(selectedFolder.emoji)}`} aria-hidden="true">
            <FolderGlyph value={selectedFolder.emoji} size={20} />
          </span>
        ) : undefined}
        titleAdornment={selectedFolder ? (
          <div className="folder-heading-menu-anchor" ref={folderHeaderMenuRef}>
            <button
              className="icon-button folder-heading-menu-trigger"
              onClick={() => setFolderHeaderMenuOpen((open) => !open)}
              aria-label={`Folder options for ${selectedFolder.name}`}
              aria-expanded={folderHeaderMenuOpen}
              aria-haspopup="menu"
            >
              <MoreVertical size={18} aria-hidden="true" />
            </button>
            {folderHeaderMenuOpen && (
              <div className="folder-card-menu folder-heading-menu" role="menu">
                <button role="menuitem" onClick={() => { setFolderHeaderMenuOpen(false); onUpload() }} disabled={uploading}>
                  <Upload size={14} /> Upload PDF
                </button>
                <button role="menuitem" onClick={() => { setFolderHeaderMenuOpen(false); onRenameFolder(selectedFolder) }}>
                  <Pencil size={14} /> Rename
                </button>
                <button
                  className="folder-danger-menu-item"
                  role="menuitem"
                  onClick={() => { setFolderHeaderMenuOpen(false); onDeleteFolder(selectedFolder) }}
                >
                  <Trash2 size={14} /> Delete
                </button>
              </div>
            )}
          </div>
        ) : undefined}
        action={
          selectedFolder ? (
            <button className="secondary-button" onClick={() => { setFolderHeaderMenuOpen(false); onBack() }}><ChevronDown className="back-chevron" size={16} /> All folders</button>
          ) : (
            <button className="primary-button" onClick={onCreateFolder}><FolderPlus size={17} /> Create Folder</button>
          )
        }
      />
      {selectedFolder ? (
        <>
          {folderDocuments.length ? (
            renderDocuments(folderDocuments, 'pdf-list folder-pdf-list', true)
          ) : (
            <EmptyState
              icon={Folder}
              title="This folder is empty"
              description="Upload a PDF, presentation, document, or image to get started."
            />
          )}
        </>
      ) : (
        <>
          {folders.length ? (
            <div className="folder-grid" ref={folderGridRef}>
              {folders.map((folder) => {
                const count = documents.filter((document) => document.folderId === folder.id).length
                return (
                  <article className={`folder-card${openFolderMenu === folder.id ? ' menu-open' : ''}`} key={folder.id}>
                    <button className="folder-open" onClick={() => { setOpenFolderMenu(null); onOpenFolder(folder.id) }}>
                      <span className={`folder-emoji ${getFolderIconColorClass(folder.emoji)}`} aria-hidden="true">
                        <FolderGlyph value={folder.emoji} size={22} />
                      </span>
                      <span className="folder-card-name">{folder.name}</span>
                      <span className="folder-card-meta">
                        <FileText size={14} aria-hidden="true" />
                        {count} {count === 1 ? 'file' : 'files'}
                      </span>
                    </button>
                    <div className="folder-menu-anchor" data-folder-menu-owner={folder.id}>
                      <button
                        className="icon-button folder-more-button"
                        onClick={() => setOpenFolderMenu(openFolderMenu === folder.id ? null : folder.id)}
                        aria-label={`Manage ${folder.name}`}
                        aria-expanded={openFolderMenu === folder.id}
                      >
                        <MoreVertical size={18} aria-hidden="true" />
                      </button>
                      {openFolderMenu === folder.id && (
                        <div className="folder-card-menu">
                          <button onClick={() => { onRenameFolder(folder); setOpenFolderMenu(null) }}>
                            <Pencil size={14} /> Rename
                          </button>
                          <button onClick={() => { onDeleteFolder(folder); setOpenFolderMenu(null) }}>
                            <Trash2 size={14} /> Delete
                          </button>
                        </div>
                      )}
                    </div>
                  </article>
                )
              })}
            </div>
          ) : (
            <EmptyState
              icon={Folder}
              title="A fresh start for your studies"
              description="Create your first folder to keep subjects and study materials organized."
              action={<button className="secondary-button" onClick={onCreateFolder}><Plus size={16} /> Create your first folder</button>}
            />
          )}
          {unfiledDocuments.length > 0 && (
            <section className="section-block unfiled-section">
              <div className="section-heading">
                <div><span className="eyebrow">NOT IN A FOLDER</span><h2>Unfiled documents</h2></div>
                <span className="section-count">{unfiledDocuments.length} files</span>
              </div>
              {renderDocuments(unfiledDocuments)}
            </section>
          )}
        </>
      )}
    </div>
  )
}

function PageHeading({
  title,
  titlePrefix,
  titleAdornment,
  action,
}: {
  title: string
  titlePrefix?: React.ReactNode
  titleAdornment?: React.ReactNode
  action: React.ReactNode
}) {
  return (
    <div className="page-heading">
      <div className="page-heading-copy">
        <div className="page-heading-title-row">
          {titlePrefix}
          <h1>{title}</h1>
          {titleAdornment}
        </div>
      </div>
      <div className="page-heading-action">{action}</div>
    </div>
  )
}

function TasksPage({
  tasks,
  draft,
  onDraftChange,
  onAdd,
  onToggle,
  onDelete,
}: {
  tasks: StudyTask[]
  draft: string
  onDraftChange: (value: string) => void
  onAdd: (event: React.FormEvent<HTMLFormElement>) => void
  onToggle: (id: string) => void
  onDelete: (id: string) => void
}) {
  const activeTasks = tasks.filter((task) => !task.completed)
  const completedTasks = tasks.filter((task) => task.completed)
  return (
    <div className="content-page">
      <PageHeading
        title="Daily Tasks"
        action={<span className="task-progress">{activeTasks.length} to do</span>}
      />
      <form className="task-entry" onSubmit={onAdd}>
        <Plus size={19} aria-hidden="true" />
        <input value={draft} onChange={(event) => onDraftChange(event.target.value)} placeholder="Add a study task…" aria-label="New study task" maxLength={160} />
        <button type="submit" className="primary-button" disabled={!draft.trim()}><span>Add task</span><Plus size={17} /></button>
      </form>
      {tasks.length ? (
        <div className="task-list-wrap">
          {activeTasks.length > 0 && (
            <section className="task-group">
              <h2>To do <span>{activeTasks.length}</span></h2>
              <div className="task-list">
                {activeTasks.map((task) => (
                  <TaskRow key={task.id} task={task} onToggle={onToggle} onDelete={onDelete} />
                ))}
              </div>
            </section>
          )}
          {completedTasks.length > 0 && (
            <section className="task-group completed-group">
              <h2>Completed <span>{completedTasks.length}</span></h2>
              <div className="task-list">
                {completedTasks.map((task) => (
                  <TaskRow key={task.id} task={task} onToggle={onToggle} onDelete={onDelete} />
                ))}
              </div>
            </section>
          )}
        </div>
      ) : (
        <EmptyState icon={CheckSquare} title="Make today yours" description="Your study tasks will show up here. Add one small thing to get started." />
      )}
    </div>
  )
}

function TaskRow({
  task,
  onToggle,
  onDelete,
}: {
  task: StudyTask
  onToggle: (id: string) => void
  onDelete: (id: string) => void
}) {
  return (
    <div className={`task-row ${task.completed ? 'completed' : ''}`}>
      <button className="task-check" onClick={() => onToggle(task.id)} aria-label={task.completed ? `Mark ${task.text} as active` : `Complete ${task.text}`} aria-pressed={task.completed}>
        {task.completed && <Check size={14} />}
      </button>
      <span>{task.text}</span>
      <button className="icon-button small-icon-button task-delete" onClick={() => onDelete(task.id)} aria-label={`Delete ${task.text}`} title="Delete task"><X size={16} /></button>
    </div>
  )
}

function NotesPage({
  notes,
  showArchived,
  onShowArchived,
  onCreate,
  onEdit,
  onToggleArchive,
  onDelete,
}: {
  notes: StudyNote[]
  showArchived: boolean
  onShowArchived: (show: boolean) => void
  onCreate: () => void
  onEdit: (note: StudyNote) => void
  onToggleArchive: (id: string) => void
  onDelete: (note: StudyNote) => void
}) {
  const filteredNotes = notes.filter((note) => note.archived === showArchived)
  return (
    <div className="content-page">
      <PageHeading
        title="My Notes"
        action={<button className="primary-button" onClick={onCreate}><Plus size={17} /> Create Note</button>}
      />
      <div className="notes-toolbar">
        <div className="segmented-control" role="group" aria-label="Filter notes">
          <button className={!showArchived ? 'selected' : ''} onClick={() => onShowArchived(false)}>Active <span>{notes.filter((note) => !note.archived).length}</span></button>
          <button className={showArchived ? 'selected' : ''} onClick={() => onShowArchived(true)}>Archived <span>{notes.filter((note) => note.archived).length}</span></button>
        </div>
      </div>
      {filteredNotes.length ? (
        <div className="notes-grid">
          {filteredNotes.map((note) => (
            <article className={`note-card ${note.archived ? 'archived' : ''}`} key={note.id}>
              <button className="note-open" onClick={() => onEdit(note)} aria-label={`Edit note: ${note.title}`}>
                <span className="note-card-icon"><NotebookPen size={18} aria-hidden="true" /></span>
                <h2>{note.title}</h2>
                <p>{note.content}</p>
                <time dateTime={new Date(note.updatedAt).toISOString()}>{new Date(note.updatedAt).toLocaleDateString(undefined, { month: 'short', day: 'numeric' })}</time>
              </button>
              <div className="note-card-actions">
                <button className="note-archive" onClick={() => onToggleArchive(note.id)} aria-label={note.archived ? `Restore ${note.title}` : `Archive ${note.title}`} title={note.archived ? 'Restore note' : 'Archive note'}>
                  {note.archived ? <BookOpen size={16} /> : <Archive size={16} />}
                  <span>{note.archived ? 'Restore' : 'Archive'}</span>
                </button>
                <button
                  className="note-delete"
                  onClick={(event) => {
                    event.stopPropagation()
                    onDelete(note)
                  }}
                  aria-label={`Permanently delete ${note.title}`}
                  title="Delete note permanently"
                >
                  <Trash2 size={15} aria-hidden="true" />
                  <span>Delete</span>
                </button>
              </div>
            </article>
          ))}
        </div>
      ) : (
        <EmptyState
          icon={showArchived ? Archive : NotebookPen}
          title={showArchived ? 'Nothing archived' : 'A space for your thoughts'}
          description={showArchived ? 'Notes you archive will stay here until you restore them.' : 'Create a note to keep an idea, reminder, or study insight.'}
          action={!showArchived ? <button className="secondary-button" onClick={onCreate}><Plus size={16} /> Write your first note</button> : undefined}
        />
      )}
    </div>
  )
}

function AppearancePage({ theme, onThemeChange }: { theme: Theme; onThemeChange: (theme: Theme) => void }) {
  const options: { id: Theme; description: string; icon: LucideIcon }[] = [
    { id: 'sky', description: 'Light, airy blues inspired by open skies.', icon: Cloud },
    { id: 'dark', description: 'A deep, easy-on-the-eyes study space.', icon: Moon },
    { id: 'study', description: 'Warm paper tones for comfortable reading.', icon: Sun },
    { id: 'green', description: 'Fresh forest tones for calm, focused study.', icon: Mountain },
    { id: 'tom', description: 'A playful warm cartoon-inspired study space.', icon: Sparkles },
    { id: 'rainy-window', description: 'Cozy lo-fi rain with soft lamp light for late-night reading.', icon: Cloud },
    { id: 'midnight-sakura', description: 'Soft lavender night sky and gentle fireflies.', icon: Sparkles },
    { id: 'engineering-grid', description: 'Ultra-clean off-white dot and grid paper for zero distraction.', icon: Calculator },
    { id: 'autumn-library', description: 'Warm vintage study room bathed in sunlit autumn leaves.', icon: BookOpen },
  ]
  return (
    <div className="content-page appearance-page">
      <PageHeading
        title="Appearance"
        action={null}
      />
      <div className="theme-card-list" role="radiogroup" aria-label="Choose a theme">
        {options.map(({ id, description, icon: Icon }) => (
          <button
            key={id}
            className={`appearance-card ${theme === id ? 'selected' : ''}`}
            role="radio"
            aria-checked={theme === id}
            onClick={() => onThemeChange(id)}
          >
            <span className={`theme-preview ${id}`}><Icon size={20} aria-hidden="true" /></span>
            <span className="appearance-copy"><strong>{themeLabels[id]}</strong><small>{description}</small></span>
            <span className="radio-indicator">{theme === id && <Check size={12} aria-hidden="true" />}</span>
          </button>
        ))}
      </div>
      <p className="appearance-footnote">Your choice is saved on this device.</p>
    </div>
  )
}

function App() {
  return (
    <MusicProvider>
      <AppContent />
    </MusicProvider>
  )
}

export default App
