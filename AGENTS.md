# AGENTS.md — prosemirror-docx Engineering Guide

Applies to the entire repository. `CLAUDE.md` provides a concise reference for Claude Code; this document defines architecture boundaries, OOXML invariants, and verification standards for all coding agents and contributors.

## 1. Purpose & Runtime Scope

`prosemirror-docx` (`prosemirror-docx-web`) serializes arbitrary ProseMirror documents (`prosemirror-model`) into native Microsoft Word OpenXML (`.docx`) files via `docx` v9—running identically in **browsers / WebViews** (`Packer.toBlob` / `Packer.toBase64String`) and **Node.js** (`Packer.toBuffer`) without requiring Node `fs` inside core library modules.

## 2. Non-Negotiable Serialization Invariants

1. **Browser & Node Isomorphism**: Never import `node:fs`, `node:path`, or Node-only globals in `src/*.ts`. Image buffers are injected by the caller through `Options.getImageBuffer`.
2. **9-Level Native Word Numbering (`src/numbering.ts`, `src/serializer.ts`)**:
   - Generate complete 9-level (`0..8`) definitions in `numbering.xml` so Word never falls back to unstyled bullets on deep nesting.
   - Multi-paragraph list items keep continuation paragraphs inside one logical item or suppress duplicate numbering markers on non-initial paragraphs.
   - Separate sibling nested lists under the same parent item must restart numbering cleanly unless explicitly continuing.
3. **Continuous Multi-Column Sections**:
   - Multi-column nodes emit `SectionType.CONTINUOUS` sections with proportional or equal twip column widths and trailing `ColumnBreak` runs on columns `0..n-2` (never a leading break before column `0`).
4. **Image Fidelity & Magic-Byte Sniffing**:
   - Detect `jpg`, `png`, `gif`, and `bmp` signatures directly from `ArrayBuffer` / `Uint8Array` headers before falling back to URL extensions so custom-scheme (`app-local://...`, `blob:...`) and extensionless asset URLs export valid Word `<w:drawing>` relationships.
5. **Academic Citations, Footnotes & Comments**:
   - Support both page-bottom native footnotes and end-of-document / pre-bibliography endnotes, native Word comment ranges (`CommentRangeStart` / `CommentRangeEnd` with valid `Date` guards), internal `Bookmark` + `SequentialIdentifier` cross-references, and CSL bibliography blocks.

## 3. Testing & Pre-Commit Protocol

- **Inspect Real OOXML**: Tests in `test/*.spec.ts` pack the generated `Document` via `Packer.toBuffer`, unzip `word/document.xml` and `word/numbering.xml`, and assert directly on the emitted OOXML structure rather than mocking `docx` constructors.
- **Required Checks Before Commit**:
  1. `npm test` (all Jest specs must pass)
  2. `npm run lint` (0 ESLint errors)
  3. `npm run build` (clean `dist/` compilation)
