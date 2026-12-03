# prosemirror-docx

[![CI](https://github.com/dxc111/prosemirror-docx/actions/workflows/test.yml/badge.svg)](https://github.com/dxc111/prosemirror-docx/actions/workflows/test.yml)
[![License: MIT](https://img.shields.io/badge/License-MIT-blue.svg)](./LICENSE)
[![docx v9.5](https://img.shields.io/badge/docx-v9.5-2b579a)](./package.json)
[![TypeScript](https://img.shields.io/badge/TypeScript-Isomorphic-3178c6?logo=typescript)](./tsconfig.json)

[English](./README.md) | **简体中文**

> **面向浏览器与 Node.js 双端同构的高保真 ProseMirror 转 Word（`.docx` / OOXML）出版级导出引擎。**

本项目 Fork 自 [`curvenote/prosemirror-docx`](https://github.com/curvenote/prosemirror-docx)（npm 包名 `prosemirror-docx-web`），历经 **5 年+ 商业级学术写作与复杂富文本出版场景持续演进**，在原版基础节点之上完整构建了 9 级混合与中文列表编号状态机、连续多栏分节、原生 Word 书签与题注交叉引用、脚注/尾注、原生批注区间、CSL/Zotero 参考文献、合并单元格表格、LaTeX 公式及二进制魔数图片嗅探能力。

---

## 核心增强特性

| 能力模块 | 技术实现细节 |
| --- | --- |
| **9 级混合与中文列表编号** | 生成完整的 9 级（`ilvl 0..8`）原生 Word `numbering.xml` 定义，内置 `1. a. i.`、`1) a) i)`、`1. (a) (i)`、`A. a. i.`、`I. A. 1.` 及中文计数（`一、`）多级预设；支持自定义起始序号、有序/无序混合嵌套状态恢复与单列表项多段落排版。 |
| **连续多栏分节排版** | 基于 `SectionType.CONTINUOUS` 导出等宽或按比例多栏布局，严格按栏序在栏尾写入 `ColumnBreak` 并按栏宽自适应缩放内嵌图片。 |
| **学术引文与 CSL 参考文献** | 支持行内单条及合并引文（`group_bio_citation`）、Zotero 文献超链接保留、可配置参考文献标题层级与独立 `BibliographyTitle` 样式。 |
| **原生脚注、尾注与批注** | 支持页底原生脚注、文末或参考文献前尾注（`before_bib`）及空列表自动隐藏；支持带作者与安全时间戳校验的原生 Word 批注区间（`CommentRangeStart` / `CommentRangeEnd`）。 |
| **表格、引用块、代码与公式** | 支持跨行/跨列合并表格、自定义列宽与边框及 Apple Pages 兼容修复；区分带边线引用块与底纹代码块（`BlockCode`）；支持行内与编号块级 LaTeX 数学公式。 |
| **页面版心与二进制图片嗅探** | 支持页边距、页眉页脚与标题图片尺寸控制；直接从 `ArrayBuffer` / `Uint8Array` 头部嗅探 `PNG` / `JPEG` / `GIF` / `BMP` 魔数签名，无扩展名或自定义协议（`blob:`、`app-local://`）图片均可零损导出。 |

---

## 安装与快速接入

```bash
npm install prosemirror-docx-web
# 或
pnpm add prosemirror-docx-web
```

核心序列化层零 Node `fs` 依赖，在浏览器、Electron、Tauri 与 Node.js 服务端均可直接运行：

```ts
import { Packer } from 'docx';
import { defaultDocxSerializer } from 'prosemirror-docx-web';

const wordDocument = defaultDocxSerializer.serialize(editorState.doc, {
  getImageBuffer(src: string) {
    return imageCache.get(src)!; // { arrayBuffer, width, height }
  },
});

// 浏览器端导出 Blob: const blob = await Packer.toBlob(wordDocument);
// Node.js 端导出 Buffer: const buffer = await Packer.toBuffer(wordDocument);
```

---

## 本地开发与 OOXML 结构回归测试

测试套件直接在内存中打包真实 `.docx` 并解压校验 `word/document.xml` 与 `word/numbering.xml` 原生结构：

```bash
npm ci
npm run lint     # ESLint 静态检查
npm test         # 运行 30 项 OOXML 编号、分栏与图片魔数回归测试
npm run build    # 编译生成 dist/
```

工程约束与 AI Coding 协作规范见 [`CLAUDE.md`](./CLAUDE.md) 与 [`AGENTS.md`](./AGENTS.md)。

---

## 致谢与许可证

最初基于 [Rowan Cockett / Curvenote](https://github.com/curvenote/prosemirror-docx) 构建，遵循 [MIT License](./LICENSE) 开源。
