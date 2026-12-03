# prosemirror-docx

[![CI](https://github.com/dxc111/prosemirror-docx/actions/workflows/test.yml/badge.svg)](https://github.com/dxc111/prosemirror-docx/actions/workflows/test.yml)
[![License: MIT](https://img.shields.io/badge/License-MIT-blue.svg)](./LICENSE)
[![docx v9.5](https://img.shields.io/badge/docx-v9.5-2b579a)](./package.json)
[![TypeScript](https://img.shields.io/badge/TypeScript-Isomorphic-3178c6?logo=typescript)](./tsconfig.json)

**English** | [简体中文](./README.zh-CN.md)

> **High-fidelity, isomorphic ProseMirror-to-Word (`.docx`) OOXML serializer for browser and Node.js publishing.**

Enhanced fork of [`curvenote/prosemirror-docx`](https://github.com/curvenote/prosemirror-docx) (published as `prosemirror-docx-web`), evolved over **5+ years of production academic and rich-document publishing** to support complex multi-level numbering, continuous multi-column layouts, native Word bookmarks/cross-references, footnotes/endnotes, range comments, CSL/Zotero bibliographies, merged-cell tables, and LaTeX equations.

---

## Key Capabilities Beyond Upstream

| Capability | Details |
| --- | --- |
| **9-Level Hybrid & CJK Numbering** | Generates complete 9-level (`ilvl 0..8`) native Word `numbering.xml` definitions with multi-level presets (`1. a. i.`, `1) a) i)`, `1. (a) (i)`, `A. a. i.`, `I. A. 1.`), Chinese ideographic counters (`一、`), custom start offsets, mixed bullet/ordered nesting recovery, and multi-paragraph list items. |
| **Multi-Column Sections** | Exports proportional and equal-width multi-column blocks via `SectionType.CONTINUOUS` with ordered `ColumnBreak` placement and column-width-aware image scaling. |
| **Academic Citations & CSL Bibliographies** | Supports inline and grouped CSL citations, Zotero reference links, configurable bibliography heading levels, and dedicated `BibliographyTitle` styles. |
| **Footnotes, Endnotes & Range Comments** | Supports native page-bottom footnotes, end-of-document or pre-bibliography endnotes, custom footnote section titles, and native Word comment ranges (`CommentRangeStart` / `CommentRangeEnd`) with author/timestamp metadata. |
| **Tables, Callouts, Code & Math** | Exports tables (`colspan`/`rowspan`, custom cell widths/borders, Apple Pages compatibility), bordered blockquotes, `BlockCode` shaded blocks, and inline/display LaTeX equations (`OMML` via `docx`). |
| **Page Geometry & Binary Image Sniffing** | Configurable page margins, headers, and footers; sniffs `PNG` / `JPEG` / `GIF` / `BMP` magic bytes directly from `ArrayBuffer` / `Uint8Array` views so extensionless or custom-scheme (`blob:`, `app-local://`) assets export cleanly in both browsers and Node.js. |

---

## Installation

```bash
npm install prosemirror-docx-web
# or
pnpm add prosemirror-docx-web
```

---

## Quick Start

### 1. Basic Isomorphic Serialization (Browser or Node.js)

Core serialization has zero Node `fs` dependencies and works identically in Web, Electron, Tauri, and Node.js:

```ts
import { Packer } from 'docx';
import { defaultDocxSerializer } from 'prosemirror-docx-web';

const wordDocument = defaultDocxSerializer.serialize(editorState.doc, {
  getImageBuffer(src: string) {
    // Return { arrayBuffer, width, height } preloaded from browser fetch/cache or disk
    return imageCache.get(src)!;
  },
});

// In Browser: const blob = await Packer.toBlob(wordDocument);
// In Node.js: const buffer = await Packer.toBuffer(wordDocument);
```

### 2. Custom Node & Mark Serializers + Style Overrides

```ts
import { DocxSerializer, defaultNodes, defaultMarks } from 'prosemirror-docx-web';

const customNodes = {
  ...defaultNodes,
  callout(state, node) {
    state.renderContent(node);
    state.closeBlock(node);
  },
};

export const serializer = new DocxSerializer(
  customNodes,
  defaultMarks,
  externalDocumentStyles,
  customNumberingStyles,
);
```

---

## Supported ProseMirror Schema Coverage

- **Block Nodes**: `paragraph`, `heading` (`H1–H6` + optional style bypass), `blockquote`, `code_block` (`BlockCode`), `horizontal_rule` (rule or page break), `ordered_list` / `bullet_list` / `list_item` (9-level mixed & CJK presets), `table` / `table_row` / `table_cell` / `table_header`, `columns` / `column`, `image` (block & inline), `math` / `latex` / `equation`, `footnote`, `bibliography` / `bibliography_display`.
- **Inline Nodes & Marks**: `text` (XML control-character sanitized), `hard_break`, `em`, `strong`, `link`, `code`, `subscript`, `superscript`, `strikethrough`, `underline` (multi-style), `textColor`, `highlight`, `fontFamily`, `fontSize` (fractional pt → half-point), `comment`, `citation` / `group_bio_citation`, internal `Bookmark` cross-references.

---

## Development & OOXML Regression Suite

Tests pack real `.docx` archives in memory and inspect emitted `word/document.xml` and `word/numbering.xml` structures directly:

```bash
npm ci
npm run lint     # ESLint TypeScript static check
npm test         # 30 Jest OOXML structural & numbering regression tests
npm run build    # Compile TypeScript -> dist/
```

See [`CLAUDE.md`](./CLAUDE.md) and [`AGENTS.md`](./AGENTS.md) for module boundaries and OOXML serialization invariants.

---

## Credits & License

Originally created by [Rowan Cockett / Curvenote](https://github.com/curvenote/prosemirror-docx) and released under the [MIT License](./LICENSE).
