# @ooxml-inspector/xml

[English](./README.md) | 中文

基于 `saxes` 的纯 TypeScript 只读 W3C XML 1.0 与命名空间文档树读取库。

`@ooxml-inspector/xml` 将 XML 字符串或 UTF-8 字节流解析为只读的 `XmlDocument` / `XmlNode` 树，提供严格的良构性检查、命名空间 URI 解析、精确原始源码切片（`rawStr()`）以及 1-based 行列位置。

## 运行环境与依赖

- **运行环境**：Node.js 20+、Bun 与现代浏览器（ESM，纯 TypeScript/JavaScript，无原生绑定）。
- **Peer Dependencies**：无。

## 安装

```bash
pnpm add @ooxml-inspector/xml
```

## 快速开始

```ts
import { XmlDocument } from '@ooxml-inspector/xml';

const NS = 'http://schemas.openxmlformats.org/package/2006/relationships';
const doc = XmlDocument.parse(
    `<Relationships xmlns="${NS}"><Relationship Id="rId1" Target="xl/workbook.xml"/></Relationships>`,
);

const rel = doc.root.child('Relationship', NS);
console.log(rel?.attr('Id'));      // 'rId1'
console.log(rel?.attr('Target'));  // 'xl/workbook.xml'
console.log(rel?.rawStr());        // '<Relationship Id="rId1" Target="xl/workbook.xml"/>'
console.log(rel?.pos);             // { line: 1, col: ... }
```

## 公开 API

- `XmlDocument.parse(rawSource)` / `XmlDocument.parseBytes(bytes)`：按严格 UTF-8 与 XML 1.0 + 命名空间解析（自动剥离前导 UTF-8 BOM）。
- `XmlDocument`：提供 `source`、`root`、`descendants(localName?, namespaceUri?)`、`findFirst(localName, namespaceUri?)`。
- `XmlNode`：提供 `name`、`namespace`、`prefix`、`pos`、`range`、`parent`、`rawStr()`、`attrs()`、`attr(localName, namespaceUri?)`、`text()`、`collectText()`、`children()`、`child(localName, namespaceUri?)`、`childrenNamed(localName, namespaceUri?)`、`descendants(...)`、`findFirst(...)`。
- `XmlAttr`、`TextPos`、`CharRange`、`XmlErrorCode`、`XmlError`：属性、位置与错误类型定义。

## 许可

MIT
