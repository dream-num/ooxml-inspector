# @ooxml-inspector/docx

[English](./README.md) | 中文

纯 TypeScript 的 WordprocessingML（`.docx`）只读检查包。支持打开 Transitional 与 Strict 文档，检查主文档声明、背景颜色、段落、文本片段、表格和节属性，按需读取样式、编号和核心属性。

## 安装

```bash
pnpm add @ooxml-inspector/docx
```

支持 Node.js 20+、Bun 与现代浏览器，采用 ESM，无原生绑定或对等依赖。总入口包 `ooxml-inspector` 也导出 `openDocument`。

## 快速开始

```ts
import { readFileSync } from 'node:fs';
import { openDocument } from '@ooxml-inspector/docx';

const doc = openDocument(readFileSync('report.docx'));
const main = doc.parts.document;
console.log(main.path, main.conformance, main.background, main.body?.blocks);
console.log(doc.parts.coreProperties()?.title);
console.log(doc.parts.styles()?.styles);
const numbering = doc.parts.numbering();
console.log(numbering?.abstractNums, numbering?.instances);
console.log(doc.diagnostics());

const tree = doc.xmlDocument();
console.log(tree.root.child('body', tree.root.namespace)?.rawStr());
```

## 检查边界

- `openDocument(bytes, options?)` 与 `FDocument.open(bytes, options?)` 按包根 `officeDocument` 关系定位主文档。`maxUncompressedBytes` 默认值为 200 MiB。
- 正文缺失时 `body` 为 `undefined`，空正文为 `{ blocks: [], sectPr: undefined }`。`body.blocks` 和 `cell.blocks` 均按文档顺序收录直属段落与表格。先判断 `block.type`，再访问 `block.paragraph` 或 `block.table`。
- 段落保留文本片段、书签、超链接与简单域。表格保留显式网格、行、单元格以及 `gridSpan`、`vMerge` 合并声明（Transitional 的 `hMerge` 跳过，可通过 XML Tree 查看）。缺失网格时 `tblGrid` 为 `undefined`。表格嵌套与行内容器嵌套（超链接与简单域合计）分别限制为 32 层，超限抛出 `INVALID_DOCUMENT`。
- 通过 `body.sectPr` 查看末节，通过 `paragraph.pPr?.sectPr` 查看其他节。页眉页脚引用保留关系标识。读取器不解析目标、不求值或推算排版。绘图和跳过的包装元素可通过 XML Tree 查看。
- `doc.parts.styles()` 与 `doc.parts.numbering()` 按主文档关系独立加载，缺少对应关系时返回 `undefined`，成功后复用同一 Part。样式按声明顺序保留，包含重复标识与多个默认样式。编号保留抽象定义、级别和实例覆盖，不计算样式继承或编号文本。
- 编号实例缺少必填的 `w:numId` 时，`numId` 保留为 `undefined`，编号 Part 记录 `MISSING_REQUIRED_ATTRIBUTE`。实例的 `abstractNumId` 引用即使悬空也原样保留。
- `doc.xmlDocument()` 与 `main.xmlDocument()` 首次调用时建树并共享缓存。`doc.rawPart` 与 `doc.rawPackage` 提供底层 OPC 数据。`diagnostics()` 仅汇总已加载 Part 的诊断。

## 错误

主文档关系缺失、指向外部或目标不存在时抛出 `DocxError`，错误码为 `MISSING_DOCUMENT`。已检查的主文档结构或属性非法时错误码为 `INVALID_DOCUMENT`。样式或编号关系重复、指向外部、目标不存在，或对应 Part 结构非法时，访问该 Part 分别抛出 `INVALID_STYLES` 或 `INVALID_NUMBERING`。OPC 与 XML 错误原样透出。
