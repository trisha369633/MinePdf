# MinePdf

MinePdf is a responsive personal study space for folders, daily tasks, notes, and locally saved study documents.

## Development

```sh
npm install
npm run dev
```

Run `npm run build` for TypeScript validation and a production build, or `npm run lint` for linting.

## Local document library

- PDF, PPTX, DOCX, JPG/JPEG, PNG, and WebP files are stored locally in IndexedDB.
- Folder and document metadata, plus original file blobs, remain on this device; files are not uploaded to a server.
- Folders can be created, renamed, and deleted. Deleting a folder moves its documents to Unfiled instead of deleting them.
- Documents can be opened, renamed, moved, exported/shared, or deleted with confirmation. Rename preserves the original extension and filename.
- The local reader renders PDFs, PPTX slides, DOCX pages, and images with format-specific renderers. Original files remain unchanged.
- Reader tools include page/slide navigation, zoom, PDF/PPTX text search, bookmarks, image rotation, drawing/highlighting, shapes, draggable/resizable notes and emoji stickers, universal erasing, undo/redo, and JSON annotation backup/restore.
- PDF pages and PPTX slides scroll continuously; reader zoom gestures stay scoped to the PDF viewport, and normalized pen/highlighter strokes persist with their page annotations.
- Annotations and reading progress are stored in IndexedDB and scoped to each document and page/slide. Deleting a document also removes its associated annotations and progress.
- Image OCR is not available. DOCX pagination follows document page breaks, and PPTX playback-only content (such as animations or embedded media) is not rendered.
- Tasks, notes, and theme preferences use local storage.
- Existing PDF records and folder metadata are migrated from the earlier local library when it is opened.

Theme backgrounds are served locally from `public/images/themes/sky-background.webp`,
`dark-background.webp`, and `study-background.webp`.
The shared brand mark is served from `public/images/logo.png`.
# MinePdf
