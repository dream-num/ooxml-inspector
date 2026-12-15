# @ooxml-inspector/xml

English | [中文](./README.zh-CN.md)

Read-only W3C XML 1.0 and Namespaces tree reader in pure TypeScript, backed by `saxes`.

`@ooxml-inspector/xml` parses XML strings or UTF-8 bytes into an immutable `XmlDocument` / `XmlNode` tree with strict well-formedness checks, namespace URI resolution, and exact source slices (`rawStr()`).

## Runtime & Dependencies

- **Runtimes**: Node.js 20+, Bun, and modern browsers (ESM, pure TypeScript/JavaScript, no native bindings).
- **Peer dependencies**: None.

## Installation

```bash
pnpm add @ooxml-inspector/xml
```

## Quick Start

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
console.log(rel?.range);           // { start: ..., end: ... }
```

## Public API

- `XmlDocument.parse(rawSource)` / `XmlDocument.parseBytes(bytes)` — strict UTF-8 and XML 1.0 + Namespaces parser (strips leading UTF-8 BOM).
- `XmlDocument` — exposes `source`, `root`, `descendants(localName?, namespaceUri?)`, `findFirst(localName, namespaceUri?)`.
- `XmlNode` — exposes `name`, `namespace`, `prefix`, `range`, `parent`, `rawStr()`, `attrs()`, `attr(localName, namespaceUri?)`, `text()`, `collectText()`, `children()`, `forEachChild(fn)`, `child(localName, namespaceUri?)`, `childrenNamed(localName, namespaceUri?)`, `descendants(...)`, `findFirst(...)`.
- `XmlAttr`, `CharRange`, `TextPos`, `XmlErrorCode`, `XmlError` — typed attribute, source character range, error position (`XmlError.pos`), and error definitions.

## License

MIT
