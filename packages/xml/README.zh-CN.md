# @ooxml-inspector/xml

[English](./README.md) | 中文

基于 `saxes` 的纯 TypeScript 只读 W3C XML 1.0 与命名空间流式游标及文档树读取库。

`@ooxml-inspector/xml` 在统一的严格 UTF-8 与 XML 1.0 + 命名空间校验之上提供两套互补的只读 API：
- **同步流式拉取游标（`readXml` / `readXmlBytes`）**：按分块驱动 `saxes`，不构造中间 `XmlNode` 树，适合按子模块递归下降解析。
- **按需文档树（`XmlDocument` / `XmlNode`）**：将单个 XML 文档解析为只读元素树，提供命名空间 URI 解析与精确源码切片（`rawStr()`）。

## 运行环境与依赖

- **运行环境**：Node.js 20+、Bun 与现代浏览器（ESM，纯 TypeScript/JavaScript，无原生绑定）。
- **Peer Dependencies**：无。

## 安装

```bash
pnpm add @ooxml-inspector/xml
```

## 快速开始

### 同步流式拉取游标（`readXml` / `readXmlBytes`）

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

### 按需文档树（`XmlDocument`）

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

## 公开 API

- `readXml(rawSource, fn)` / `readXmlBytes(bytes, fn)`：同步流式拉取游标入口（自动剥离前导 UTF-8 BOM，回调结束时校验全文档良构性）。
- `XmlReader`：拉取游标接口，提供 `readRoot()`、`readChildren(fn)`、`readText()`、`collectText()`、`skipElement()` 与 `readNode()`（流式截取当前元素子树为带继承命名空间的独立 `XmlNode`，拷贝脱离源码切片与节点字符串，不锁定外层大文档堆内存）。
- `XmlStartTag`：开始标签视图，提供 `name`、`namespace`、`prefix`、`isSelfClosing`、`attr(localName, namespaceUri?)` 与 `attrs()`。
- `XmlDocument.parse(rawSource)` / `XmlDocument.parseBytes(bytes)`：按严格 UTF-8 与 XML 1.0 + 命名空间解析文档树。
- `XmlDocument`：提供 `source`、`root`、`descendants(localName?, namespaceUri?)`、`findFirst(localName, namespaceUri?)`。
- `XmlNode`：提供 `name`、`namespace`、`prefix`、`range`、`parent`、`rawStr()`、`toJSON()`（省略 `parent` 回指的无循环引用纯数据视图，安全支持 `JSON.stringify`）、`attrs()`、`attr(localName, namespaceUri?)`、`text()`、`collectText()`、`children()`、`forEachChild(fn)`、`child(localName, namespaceUri?)`、`childrenNamed(localName, namespaceUri?)`、`descendants(...)`、`findFirst(...)`。
- `XmlAttr`、`CharRange`、`TextPos`、`XmlErrorCode`、`XmlError`：属性、源码字符区间、错误行列位置（`XmlError.pos`）与错误类型定义。

## 许可

MIT
