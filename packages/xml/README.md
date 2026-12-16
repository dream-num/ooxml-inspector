# @ooxml-inspector/xml

English | [中文](./README.zh-CN.md)

Read-only W3C XML 1.0 and Namespaces streaming cursor and document tree reader in pure TypeScript, backed by `saxes`.

`@ooxml-inspector/xml` provides two complementary read-only APIs over strict UTF-8 and XML 1.0 + Namespaces validation:
- **Streaming pull cursor (`readXml` / `readXmlBytes`)**: Feeds input chunks to `saxes` on demand with no intermediate `XmlNode` tree allocation, designed for recursive-descent parsers.
- **On-demand document tree (`XmlDocument` / `XmlNode`)**: Parses an XML document into an immutable tree with namespace URI resolution and exact source slices (`rawStr()`).

## Runtime & Dependencies

- **Runtimes**: Node.js 20+, Bun, and modern browsers (ESM, pure TypeScript/JavaScript, no native bindings).
- **Peer dependencies**: None.

## Installation

```bash
pnpm add @ooxml-inspector/xml
```

## Quick Start

### Streaming Pull Cursor (`readXml` / `readXmlBytes`)

```ts
import { readXml } from '@ooxml-inspector/xml';

const NS = 'http://schemas.openxmlformats.org/package/2006/relationships';
const xml = `<Relationships xmlns="${NS}"><Relationship Id="rId1" Target="xl/workbook.xml"/></Relationships>`;

const ids = readXml(xml, (r) => {
    const root = r.readRoot();
    if (root.name !== 'Relationships' || root.namespace !== NS) {
        throw new Error('Unexpected root');
    }
    const out: string[] = [];
    r.readChildren((tag) => {
        if (tag.name === 'Relationship' && tag.namespace === NS) {
            out.push(tag.attr('Id') ?? '');
        }
    });
    return out;
});
```

### On-Demand Document Tree (`XmlDocument`)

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

- `readXml(rawSource, fn)` / `readXmlBytes(bytes, fn)`: Streaming pull cursor entry points (strip leading UTF-8 BOM and verify full well-formedness on completion).
- `XmlReader`: Pull cursor exposing `readRoot()`, `readChildren(fn)`, `readText()`, `collectText()`, `skipElement()`, and `readNode()` (captures the current element subtree as a standalone `XmlNode` with inherited namespaces and detached string copies so retaining a small subtree does not keep a large document string in memory).
- `XmlStartTag`: Start-tag view exposing `name`, `namespace`, `prefix`, `isSelfClosing`, `attr(localName, namespaceUri?)`, and `attrs()`.
- `XmlDocument.parse(rawSource)` / `XmlDocument.parseBytes(bytes)`: Strict UTF-8 and XML 1.0 + Namespaces tree parser.
- `XmlDocument`: Exposes `source`, `root`, `descendants(localName?, namespaceUri?)`, and `findFirst(localName, namespaceUri?)`.
- `XmlNode`: Exposes `name`, `namespace`, `prefix`, `range`, `parent`, `rawStr()`, `toJSON()` (acyclic plain JSON view omitting `parent` for safe `JSON.stringify`), `attrs()`, `attr(localName, namespaceUri?)`, `text()`, `collectText()`, `children()`, `forEachChild(fn)`, `child(localName, namespaceUri?)`, `childrenNamed(localName, namespaceUri?)`, `descendants(...)`, and `findFirst(...)`.
- `XmlAttr`, `CharRange`, `TextPos`, `XmlErrorCode`, `XmlError`: Typed attribute, source character range, error position (`XmlError.pos`), and error definitions.

## License

MIT
