export type DocumentKind = 'pdf' | 'pptx' | 'docx' | 'image'

export type DocumentRecord = {
  id: string
  originalFilename: string
  displayName: string
  extension: string
  fileType: DocumentKind
  mimeType: string
  size: number
  folderId: string | null
  uploadedAt: number
  updatedAt: number
  fingerprint: string
}

export type FolderRecord = {
  id: string
  name: string
  emoji: string
  createdAt: number
  updatedAt: number
}

export type AnnotationKind =
  | 'highlighter'
  | 'pencil'
  | 'underline'
  | 'strikethrough'
  | 'text-note'
  | 'sticky-note'
  | 'rectangle'
  | 'ellipse'
  | 'arrow'
  | 'line'
  | 'sticker'

export type AnnotationRecord = {
  id: string
  documentId: string
  contentId: string
  documentType: DocumentKind
  kind: AnnotationKind
  payload: Record<string, unknown>
  createdAt: number
  updatedAt: number
}

export type ReadingProgressRecord = {
  documentId: string
  contentId: string
  position: number
  bookmarks: string[]
  zoom: number
  rotation: number
  updatedAt: number
}

type StoredDocumentBlob = {
  documentId: string
  blob: Blob
}

type LegacyPdfRecord = {
  id: string
  name: string
  size: number
  type: string
  folderId: string | null
  createdAt: number
  blob: Blob
}

const DATABASE_NAME = 'minepdf-local-library'
const DATABASE_VERSION = 2
const DOCUMENTS_STORE = 'documents'
const BLOBS_STORE = 'documentBlobs'
const FOLDERS_STORE = 'folders'
const ANNOTATIONS_STORE = 'annotations'
const READING_PROGRESS_STORE = 'readingProgress'
const LEGACY_PDFS_STORE = 'pdfs'

const MIME_TYPES: Record<string, string> = {
  '.pdf': 'application/pdf',
  '.pptx': 'application/vnd.openxmlformats-officedocument.presentationml.presentation',
  '.docx': 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
  '.jpg': 'image/jpeg',
  '.jpeg': 'image/jpeg',
  '.png': 'image/png',
  '.webp': 'image/webp',
}

export class DuplicateDocumentError extends Error {
  constructor(filename: string) {
    super(`${filename} is already saved in this folder.`)
    this.name = 'DuplicateDocumentError'
  }
}

function extensionFromName(filename: string) {
  const dot = filename.lastIndexOf('.')
  return dot >= 0 ? filename.slice(dot).toLowerCase() : ''
}

function kindFromExtension(extension: string): DocumentKind {
  if (extension === '.pdf') return 'pdf'
  if (extension === '.pptx') return 'pptx'
  if (extension === '.docx') return 'docx'
  return 'image'
}

function fingerprintFor(folderId: string | null, filename: string, size: number) {
  return JSON.stringify([folderId, filename.trim().toLocaleLowerCase(), size])
}

function legacyPdfToDocument(pdf: LegacyPdfRecord): DocumentRecord {
  const extension = extensionFromName(pdf.name) || '.pdf'
  const uploadedAt = pdf.createdAt || Date.now()
  return {
    id: pdf.id,
    originalFilename: pdf.name,
    displayName: pdf.name,
    extension,
    fileType: 'pdf',
    mimeType: pdf.type || MIME_TYPES['.pdf'],
    size: pdf.size,
    folderId: pdf.folderId,
    uploadedAt,
    updatedAt: uploadedAt,
    fingerprint: fingerprintFor(pdf.folderId, pdf.name, pdf.size),
  }
}

function openDatabase() {
  return new Promise<IDBDatabase>((resolve, reject) => {
    if (!('indexedDB' in window)) {
      reject(new Error('IndexedDB is not available in this browser.'))
      return
    }

    const request = window.indexedDB.open(DATABASE_NAME, DATABASE_VERSION)
    request.onupgradeneeded = (event) => {
      const database = request.result
      const transaction = request.transaction
      if (!transaction) {
        throw new Error('The local library upgrade could not start.')
      }

      const documents = database.objectStoreNames.contains(DOCUMENTS_STORE)
        ? transaction.objectStore(DOCUMENTS_STORE)
        : database.createObjectStore(DOCUMENTS_STORE, { keyPath: 'id' })
      if (!documents.indexNames.contains('folderId')) {
        documents.createIndex('folderId', 'folderId', { unique: false })
      }
      if (!documents.indexNames.contains('fingerprint')) {
        documents.createIndex('fingerprint', 'fingerprint', { unique: false })
      }

      if (!database.objectStoreNames.contains(BLOBS_STORE)) {
        database.createObjectStore(BLOBS_STORE, { keyPath: 'documentId' })
      }
      if (!database.objectStoreNames.contains(FOLDERS_STORE)) {
        database.createObjectStore(FOLDERS_STORE, { keyPath: 'id' })
      }

      const annotations = database.objectStoreNames.contains(ANNOTATIONS_STORE)
        ? transaction.objectStore(ANNOTATIONS_STORE)
        : database.createObjectStore(ANNOTATIONS_STORE, { keyPath: 'id' })
      if (!annotations.indexNames.contains('documentId')) {
        annotations.createIndex('documentId', 'documentId', { unique: false })
      }
      if (!annotations.indexNames.contains('contentId')) {
        annotations.createIndex('contentId', 'contentId', { unique: false })
      }

      if (!database.objectStoreNames.contains(READING_PROGRESS_STORE)) {
        database.createObjectStore(READING_PROGRESS_STORE, { keyPath: 'documentId' })
      }

      if (
        event.oldVersion < 2 &&
        database.objectStoreNames.contains(LEGACY_PDFS_STORE)
      ) {
        const legacyPdfs = transaction.objectStore(LEGACY_PDFS_STORE)
        const requestLegacy = legacyPdfs.getAll() as IDBRequest<LegacyPdfRecord[]>
        const blobs = transaction.objectStore(BLOBS_STORE)
        requestLegacy.onsuccess = () => {
          for (const pdf of requestLegacy.result) {
            const document = legacyPdfToDocument(pdf)
            documents.put(document)
            blobs.put({ documentId: document.id, blob: pdf.blob } satisfies StoredDocumentBlob)
          }
        }
      }
    }
    request.onsuccess = () => {
      const database = request.result
      database.onversionchange = () => database.close()
      resolve(database)
    }
    request.onerror = () => reject(request.error ?? new Error('Could not open the local library.'))
    request.onblocked = () => reject(new Error('The local library is blocked by another tab.'))
  })
}

function runTransaction<T>(
  database: IDBDatabase,
  storeNames: string | string[],
  mode: IDBTransactionMode,
  setup: (
    transaction: IDBTransaction,
    setResult: (value: T) => void,
    fail: (error: Error) => void,
  ) => void,
  signal?: AbortSignal,
): Promise<T> {
  return new Promise((resolve, reject) => {
    const transaction = database.transaction(storeNames, mode)
    let result: T
    let failure: Error | undefined
    let settled = false

    const cleanup = () => {
      signal?.removeEventListener('abort', abortTransaction)
      database.close()
    }
    const abortTransaction = () => {
      failure = new DOMException('The operation was cancelled.', 'AbortError')
      try {
        transaction.abort()
      } catch {
        if (!settled) {
          settled = true
          cleanup()
          reject(failure)
        }
      }
    }

    transaction.oncomplete = () => {
      if (settled) return
      settled = true
      cleanup()
      resolve(result)
    }
    transaction.onerror = () => {
      failure ??= transaction.error ?? new Error('The local library operation failed.')
    }
    transaction.onabort = () => {
      if (settled) return
      settled = true
      cleanup()
      reject(failure ?? transaction.error ?? new Error('The local library operation was cancelled.'))
    }

    try {
      setup(
        transaction,
        (value) => {
          result = value
        },
        (error) => {
          failure = error
          try {
            transaction.abort()
          } catch {
            if (!settled) {
              settled = true
              cleanup()
              reject(error)
            }
          }
        },
      )
      if (signal) {
        signal.addEventListener('abort', abortTransaction, { once: true })
        if (signal.aborted) abortTransaction()
      }
    } catch (error) {
      failure = error instanceof Error ? error : new Error('The local library operation failed.')
      try {
        transaction.abort()
      } catch {
        if (!settled) {
          settled = true
          cleanup()
          reject(failure)
        }
      }
    }
  })
}

async function getAllRecords<T>(storeName: string): Promise<T[]> {
  const database = await openDatabase()
  return runTransaction(database, storeName, 'readonly', (transaction, setResult) => {
    const request = transaction.objectStore(storeName).getAll() as IDBRequest<T[]>
    request.onsuccess = () => setResult(request.result)
  })
}

export async function getDocuments(): Promise<DocumentRecord[]> {
  const documents = await getAllRecords<DocumentRecord>(DOCUMENTS_STORE)
  return documents.sort((a, b) => b.uploadedAt - a.uploadedAt)
}

function parseLegacyFolders(serialized: string): FolderRecord[] {
  const parsed: unknown = JSON.parse(serialized)
  if (!Array.isArray(parsed)) {
    throw new Error('Saved folder data could not be migrated.')
  }

  return parsed.map((value: unknown) => {
    if (typeof value !== 'object' || value === null) {
      throw new Error('Saved folder data could not be migrated.')
    }
    const folder = value as Record<string, unknown>
    if (
      typeof folder.id !== 'string' ||
      typeof folder.name !== 'string' ||
      typeof folder.emoji !== 'string'
    ) {
      throw new Error('Saved folder data could not be migrated.')
    }
    const timestamp = typeof folder.createdAt === 'number' ? folder.createdAt : Date.now()
    return {
      id: folder.id,
      name: folder.name,
      emoji: folder.emoji,
      createdAt: timestamp,
      updatedAt: typeof folder.updatedAt === 'number' ? folder.updatedAt : timestamp,
    }
  })
}

export async function getFolders(): Promise<FolderRecord[]> {
  let serialized: string | null
  try {
    serialized = window.localStorage.getItem('minepdf-folders')
  } catch (error) {
    console.error('Could not read legacy folder data for migration.', error)
    throw new Error('Could not read saved folders from this device.')
  }

  const folders = await getAllRecords<FolderRecord>(FOLDERS_STORE)
  if (serialized !== null) {
    let legacyFolders: FolderRecord[]
    try {
      legacyFolders = parseLegacyFolders(serialized)
    } catch (error) {
      console.error('Could not migrate legacy folder data.', error)
      throw error instanceof Error ? error : new Error('Could not migrate saved folders.')
    }

    const knownIds = new Set(folders.map((folder) => folder.id))
    const missingFolders = legacyFolders.filter((folder) => !knownIds.has(folder.id))
    if (missingFolders.length) {
      const database = await openDatabase()
      await runTransaction(database, FOLDERS_STORE, 'readwrite', (transaction) => {
        const store = transaction.objectStore(FOLDERS_STORE)
        for (const folder of missingFolders) store.put(folder)
      })
    }
    try {
      window.localStorage.removeItem('minepdf-folders')
    } catch (error) {
      console.error('Could not remove migrated folder data from local storage.', error)
    }
  }

  return getAllRecords<FolderRecord>(FOLDERS_STORE).then((items) =>
    items.sort((a, b) => a.name.localeCompare(b.name)),
  )
}

export async function createFolder(name: string, emoji: string): Promise<FolderRecord> {
  const now = Date.now()
  const folder: FolderRecord = {
    id: crypto.randomUUID(),
    name: name.trim(),
    emoji,
    createdAt: now,
    updatedAt: now,
  }
  const database = await openDatabase()
  return runTransaction(database, FOLDERS_STORE, 'readwrite', (transaction, setResult) => {
    transaction.objectStore(FOLDERS_STORE).add(folder)
    setResult(folder)
  })
}

export async function renameFolder(
  id: string,
  name: string,
  emoji: string,
): Promise<FolderRecord> {
  const database = await openDatabase()
  return runTransaction(database, FOLDERS_STORE, 'readwrite', (transaction, setResult, fail) => {
    const store = transaction.objectStore(FOLDERS_STORE)
    const request = store.get(id) as IDBRequest<FolderRecord | undefined>
    request.onsuccess = () => {
      if (!request.result) {
        fail(new Error('This folder no longer exists.'))
        return
      }
      const folder = { ...request.result, name: name.trim(), emoji, updatedAt: Date.now() }
      store.put(folder)
      setResult(folder)
    }
  })
}

export async function deleteFolder(id: string): Promise<number> {
  const database = await openDatabase()
  return runTransaction(
    database,
    [FOLDERS_STORE, DOCUMENTS_STORE],
    'readwrite',
    (transaction, setResult, fail) => {
      const folders = transaction.objectStore(FOLDERS_STORE)
      const documents = transaction.objectStore(DOCUMENTS_STORE)
      const request = folders.get(id)
      request.onsuccess = () => {
        if (!request.result) {
          fail(new Error('This folder no longer exists.'))
          return
        }
        const folderDocuments = documents.index('folderId').getAll(id) as IDBRequest<DocumentRecord[]>
        folderDocuments.onsuccess = () => {
          for (const document of folderDocuments.result) {
            documents.put({
              ...document,
              folderId: null,
              fingerprint: fingerprintFor(null, document.originalFilename, document.size),
              updatedAt: Date.now(),
            })
          }
          folders.delete(id)
          setResult(folderDocuments.result.length)
        }
      }
    },
  )
}

export async function saveDocument(
  file: File,
  folderId: string | null,
  signal?: AbortSignal,
): Promise<DocumentRecord> {
  const extension = extensionFromName(file.name)
  const fileType = kindFromExtension(extension)
  const fingerprint = fingerprintFor(folderId, file.name, file.size)
  const now = Date.now()
  const document: DocumentRecord = {
    id: crypto.randomUUID(),
    originalFilename: file.name,
    displayName: file.name,
    extension,
    fileType,
    mimeType: file.type || MIME_TYPES[extension] || 'application/octet-stream',
    size: file.size,
    folderId,
    uploadedAt: now,
    updatedAt: now,
    fingerprint,
  }

  const database = await openDatabase()
  return runTransaction(
    database,
    [DOCUMENTS_STORE, BLOBS_STORE, FOLDERS_STORE],
    'readwrite',
    (transaction, setResult, fail) => {
      const documents = transaction.objectStore(DOCUMENTS_STORE)
      const blobs = transaction.objectStore(BLOBS_STORE)
      const addDocument = () => {
        const duplicateRequest = documents.index('fingerprint').get(fingerprint) as IDBRequest<
          DocumentRecord | undefined
        >
        duplicateRequest.onsuccess = () => {
          if (duplicateRequest.result) {
            fail(new DuplicateDocumentError(file.name))
            return
          }
          documents.add(document)
          blobs.add({ documentId: document.id, blob: file } satisfies StoredDocumentBlob)
          setResult(document)
        }
      }

      if (folderId) {
        const folderRequest = transaction.objectStore(FOLDERS_STORE).get(folderId)
        folderRequest.onsuccess = () => {
          if (!folderRequest.result) {
            fail(new Error('The selected folder no longer exists.'))
            return
          }
          addDocument()
        }
      } else {
        addDocument()
      }
    },
    signal,
  )
}

export async function getDocumentBlob(documentId: string): Promise<Blob> {
  const database = await openDatabase()
  return runTransaction(database, BLOBS_STORE, 'readonly', (transaction, setResult, fail) => {
    const request = transaction.objectStore(BLOBS_STORE).get(documentId) as IDBRequest<
      StoredDocumentBlob | undefined
    >
    request.onsuccess = () => {
      if (!request.result?.blob) {
        fail(new Error('The original file is missing from this device.'))
        return
      }
      setResult(request.result.blob)
    }
  })
}

export async function getAnnotationsForContent(
  documentId: string,
  contentId: string,
): Promise<AnnotationRecord[]> {
  const database = await openDatabase()
  return runTransaction(database, ANNOTATIONS_STORE, 'readonly', (transaction, setResult) => {
    const request = transaction.objectStore(ANNOTATIONS_STORE)
      .index('documentId')
      .getAll(documentId) as IDBRequest<AnnotationRecord[]>
    request.onsuccess = () => {
      setResult(request.result.filter((annotation) => annotation.contentId === contentId))
    }
  })
}

export async function getAnnotationsForDocument(documentId: string): Promise<AnnotationRecord[]> {
  const database = await openDatabase()
  return runTransaction(database, ANNOTATIONS_STORE, 'readonly', (transaction, setResult) => {
    const request = transaction.objectStore(ANNOTATIONS_STORE)
      .index('documentId')
      .getAll(documentId) as IDBRequest<AnnotationRecord[]>
    request.onsuccess = () => setResult(request.result)
  })
}

export async function replaceAnnotationsForContent(
  documentId: string,
  contentId: string,
  annotations: AnnotationRecord[],
): Promise<void> {
  if (annotations.some((annotation) =>
    annotation.documentId !== documentId || annotation.contentId !== contentId,
  )) {
    throw new Error('Annotations must belong to the selected document and page.')
  }

  const database = await openDatabase()
  return runTransaction(
    database,
    [DOCUMENTS_STORE, ANNOTATIONS_STORE],
    'readwrite',
    (transaction, setResult, fail) => {
      const documentRequest = transaction.objectStore(DOCUMENTS_STORE).get(documentId)
      documentRequest.onsuccess = () => {
        if (!documentRequest.result) {
          fail(new Error('This document no longer exists in the library.'))
          return
        }
        const store = transaction.objectStore(ANNOTATIONS_STORE)
        const request = store.index('documentId').getAll(documentId) as IDBRequest<AnnotationRecord[]>
        request.onsuccess = () => {
          for (const saved of request.result) {
            if (saved.contentId === contentId) store.delete(saved.id)
          }
          for (const annotation of annotations) store.put(annotation)
          setResult(undefined)
        }
      }
    },
  )
}

export async function getReadingProgress(
  documentId: string,
): Promise<ReadingProgressRecord | null> {
  const database = await openDatabase()
  return runTransaction(database, READING_PROGRESS_STORE, 'readonly', (transaction, setResult) => {
    const request = transaction.objectStore(READING_PROGRESS_STORE)
      .get(documentId) as IDBRequest<ReadingProgressRecord | undefined>
    request.onsuccess = () => {
      const progress = request.result
      setResult(progress ? {
        ...progress,
        bookmarks: Array.isArray(progress.bookmarks) ? progress.bookmarks : [],
        zoom: Number.isFinite(progress.zoom) ? progress.zoom : 1,
        rotation: Number.isInteger(progress.rotation) ? progress.rotation : 0,
      } : null)
    }
  })
}

export async function saveReadingProgress(
  documentId: string,
  contentId: string,
  position: number,
  bookmarks: string[],
  zoom: number,
  rotation: number,
): Promise<ReadingProgressRecord> {
  const progress: ReadingProgressRecord = {
    documentId,
    contentId,
    position,
    bookmarks: [...new Set(bookmarks)],
    zoom,
    rotation,
    updatedAt: Date.now(),
  }
  const database = await openDatabase()
  return runTransaction(
    database,
    [DOCUMENTS_STORE, READING_PROGRESS_STORE],
    'readwrite',
    (transaction, setResult, fail) => {
      const documentRequest = transaction.objectStore(DOCUMENTS_STORE).get(documentId)
      documentRequest.onsuccess = () => {
        if (!documentRequest.result) {
          fail(new Error('This document no longer exists in the library.'))
          return
        }
        transaction.objectStore(READING_PROGRESS_STORE).put(progress)
        setResult(progress)
      }
    },
  )
}

export async function renameDocument(documentId: string, baseName: string): Promise<DocumentRecord> {
  const trimmedBase = baseName.trim()
  if (!trimmedBase || /[\\/]/.test(trimmedBase)) {
    throw new Error('Enter a valid filename without a file extension or path.')
  }
  const database = await openDatabase()
  return runTransaction(database, DOCUMENTS_STORE, 'readwrite', (transaction, setResult, fail) => {
    const store = transaction.objectStore(DOCUMENTS_STORE)
    const request = store.get(documentId) as IDBRequest<DocumentRecord | undefined>
    request.onsuccess = () => {
      if (!request.result) {
        fail(new Error('This file no longer exists in the library.'))
        return
      }
      const document = {
        ...request.result,
        displayName: `${trimmedBase}${request.result.extension}`,
        updatedAt: Date.now(),
      }
      store.put(document)
      setResult(document)
    }
  })
}

export async function moveDocument(
  documentId: string,
  folderId: string | null,
): Promise<DocumentRecord> {
  const database = await openDatabase()
  return runTransaction(
    database,
    [DOCUMENTS_STORE, FOLDERS_STORE],
    'readwrite',
    (transaction, setResult, fail) => {
      const documents = transaction.objectStore(DOCUMENTS_STORE)
      const documentRequest = documents.get(documentId) as IDBRequest<DocumentRecord | undefined>
      documentRequest.onsuccess = () => {
        const original = documentRequest.result
        if (!original) {
          fail(new Error('This file no longer exists in the library.'))
          return
        }
        const move = () => {
          const fingerprint = fingerprintFor(folderId, original.originalFilename, original.size)
          const duplicateRequest = documents.index('fingerprint').get(fingerprint) as IDBRequest<
            DocumentRecord | undefined
          >
          duplicateRequest.onsuccess = () => {
            if (duplicateRequest.result && duplicateRequest.result.id !== original.id) {
              fail(new DuplicateDocumentError(original.displayName))
              return
            }
            const document = { ...original, folderId, fingerprint, updatedAt: Date.now() }
            documents.put(document)
            setResult(document)
          }
        }

        if (folderId) {
          const folderRequest = transaction.objectStore(FOLDERS_STORE).get(folderId)
          folderRequest.onsuccess = () => {
            if (!folderRequest.result) {
              fail(new Error('The selected folder no longer exists.'))
              return
            }
            move()
          }
        } else {
          move()
        }
      }
    },
  )
}

export async function deleteDocument(documentId: string): Promise<void> {
  const database = await openDatabase()
  return runTransaction(
    database,
    [DOCUMENTS_STORE, BLOBS_STORE, ANNOTATIONS_STORE, READING_PROGRESS_STORE],
    'readwrite',
    (transaction, setResult, fail) => {
      const documents = transaction.objectStore(DOCUMENTS_STORE)
      const request = documents.get(documentId)
      request.onsuccess = () => {
        if (!request.result) {
          fail(new Error('This file no longer exists in the library.'))
          return
        }
        documents.delete(documentId)
        transaction.objectStore(BLOBS_STORE).delete(documentId)
        const annotationStore = transaction.objectStore(ANNOTATIONS_STORE)
        const annotationsRequest = annotationStore.index('documentId')
          .getAllKeys(documentId) as IDBRequest<IDBValidKey[]>
        annotationsRequest.onsuccess = () => {
          for (const key of annotationsRequest.result) annotationStore.delete(key)
          transaction.objectStore(READING_PROGRESS_STORE).delete(documentId)
          setResult(undefined)
        }
      }
    },
  )
}
