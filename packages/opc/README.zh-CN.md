# @ooxml-inspector/opc

[English](./README.md) | 中文

纯 TypeScript 实现的只读 ECMA-376 Part 2（Open Packaging Conventions，OPC）容器读取库。

`@ooxml-inspector/opc` 用于同步解包标准 OPC ZIP 归档（`.xlsx`、`.docx`、`.pptx`、`.3mf`、`.nupkg` 等），并提供分层只读视图访问原始 ZIP 条目、业务 `Part`、`[Content_Types].xml` 与 `.rels` 关系图。完全格式中立，不含 Office 业务语义，无原生编译依赖。

## 运行环境与依赖

- **运行环境**：Node.js 20+、Bun 与现代浏览器（ESM，纯 TypeScript/JavaScript，无原生绑定）。
- **Peer Dependencies**：无。

## 安装

```bash
pnpm add @ooxml-inspector/opc
```

## 快速开始

```ts
import { openPackage } from '@ooxml-inspector/opc';

const pkg = openPackage(bytes);

// 遍历业务 Part（不含 [Content_Types].xml 与 *.rels）
for (const part of pkg.parts()) {
    console.log(part.path, part.contentType);
}

// 沿包级根关系（/_rels/.rels）与 Part 关系链跳转
const mainDoc = pkg.resolveRel('rId1');
if (mainDoc) {
    console.log(mainDoc.path, mainDoc.text());
    for (const target of mainDoc.relatedParts()) {
        console.log('related:', target.path, target.bytes().byteLength);
    }
}
```

## 公开 API

- `openPackage(bytes, options?)` / `Package.open(bytes, options?)`：同步打开 OPC ZIP 归档（`options.maxUncompressedBytes` 默认 200 MiB）。
- `Package`：
  - `entries()` / `entry(path)`：访问全部原始 ZIP 条目（含 `[Content_Types].xml` 与 `*.rels`）。
  - `parts()` / `part(path)`：访问业务 `Part`，支持 ASCII 大小写不敏感查找（前导 `/` 可选）。
  - `contentTypes()`：忠实 `ContentTypes` 模型（`path`、原始 `defaults`、`overrides`、`resolve(partPath)` 与按需懒解析缓存的 `xmlDocument()`）。
  - `coreProperties()`：按需流式解析并缓存 ECMA-376 Part 2 §11 核心属性 `CoreProperties`（`docProps/core.xml`，含按需 `xmlDocument()`；无关系时为 `undefined`）。
  - `diagnostics()`：按归档顺序汇总所有 `Relationships.diagnostics`，包含孤儿 `.rels`。
  - `relationshipsParts()` / `relationshipsPart(relsPath?)`：访问归档内全部 `.rels` 的忠实 `Relationships` 模型（含孤儿 `.rels`，各自提供按需 `xmlDocument()`）。
  - `relationships()` / `relationship(id)` / `resolveRelTarget(id)` / `resolveRel(id)` / `relatedParts(type?)`：访问 `/_rels/.rels` 包级根关系与目标解析。
- `Part`：
  - `path`、`rawEntryName`、`contentType`
  - `bytes()` / `text()`（严格 UTF-8 解码，自动剥离前导 BOM 并缓存）
  - `relationshipsPart()` / `relationships()` / `relationship(id)` / `resolveRelTarget(id)` / `resolveRel(id)` / `relatedParts(type?)`
- `ContentTypeDefault`、`ContentTypeOverride`、`ContentTypes`、`Relationship`、`Relationships`、`RelationshipTargetMode`、`ZipEntry`、`OpenPackageOptions`：只读数据与选项类型。
- `OpcError`、`OpcErrorCode`、`OpcErrorOptions`：面对非 ZIP、路径穿越、重复条目、缺失或非法 `[Content_Types].xml`、非法 `.rels`、重复关系 ID 或非法 UTF-8 时抛出的类型化错误。

## 不完整的关系

`Id` 或 `Target` 缺失或为空串时，关系图跳过该声明。`Relationships.diagnostics` 为每个受影响的属性记录一条 `MISSING_REQUIRED_ATTRIBUTE`，可通过 `xmlDocument()` 检查原始声明。诊断类型 `PartDiagnostic` 和 `PartDiagnosticCode` 由本包导出。缺失或为空的 `Type`、重复的非空 `Id`、非法 `TargetMode` 和越界内部路径仍会抛出 `OpcError`。

## 许可

MIT
