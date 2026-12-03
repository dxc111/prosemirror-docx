# CLAUDE.md — prosemirror-docx Quick Reference

Isomorphic TypeScript ProseMirror-to-OOXML (`.docx`) serializer (`prosemirror-docx-web`, forked from `curvenote/prosemirror-docx` and extended over 5+ years for production academic and rich-document publishing).

Read [`AGENTS.md`](./AGENTS.md) for module responsibilities, OOXML serialization invariants, and testing rules.

## Verification Gates (Run Before Every Commit)

```bash
# 1. Jest OOXML unit & regression test suite (30 tests inspecting generated XML)
npm test

# 2. ESLint static analysis (zero errors)
npm run lint

# 3. Clean TypeScript build -> dist/
npm run build
```

## Module Map (`src/`)

| File | Responsibility |
| --- | --- |
| `src/index.ts` | Public package entrypoint (`DocxSerializer`, `DocxSerializerState`, `defaultDocxSerializer`, `defaultNodes`, `defaultMarks`, `writeDocx`, `createDocFromState`) |
| `src/serializer.ts` | Stateful ProseMirror AST walker (`DocxSerializerState`) emitting `docx` paragraphs, runs, multi-column sections, tables, footnotes/endnotes, native comments, cross-references, CSL bibliographies, and images |
| `src/schema.ts` | Default ProseMirror node & mark serializers (headings, lists, tables, blockquotes, code blocks, LaTeX math, citations, inline marks) |
| `src/numbering.ts` | 9-level native Word `numbering.xml` generator supporting mixed presets (`1. a. i.`, `1) a) i)`, `1. (a) (i)`, `A. a. i.`, `I. A. 1.`), CJK counters, and bullet nesting |
| `src/styles.ts` | Base Word paragraph, heading, code-block, and bibliography style definitions |
| `src/sizeTransfer.ts` | CSS/point/pixel to Word half-point, twip (`dxa`), and line-spacing conversions |
| `src/utils.ts` | `Document` assembly (`createDocFromState`), section header/footer wiring, and binary magic-byte image format detection |

## Core OOXML Invariants

1. **Per-Document State Isolation**: Never mutate shared module-level numbering or footnote state across `serialize()` calls; each `DocxSerializerState` owns its numbering definitions and counters.
2. **Depth-Driven Native Numbering**: Nested ordered/unordered lists map deterministically to native 9-level Word `numbering.xml` definitions (`ilvl 0..8`), restoring parent numbering references cleanly after mixed ordered/bullet nesting.
3. **Ordered Column Breaks**: In `SectionType.CONTINUOUS` multi-column blocks, emit each column's content first and append `ColumnBreak` at the tail of every column except the last.
4. **Valid OOXML Text & Media**: Strip XML-illegal control characters (`U+0000–U+001F` excluding valid whitespace) before constructing `TextRun`s, and sniff PNG/JPEG/GIF/BMP magic bytes when image URLs lack file extensions.
