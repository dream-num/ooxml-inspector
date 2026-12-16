# @ooxml-inspector/opc

English | [中文](./README.zh-CN.md)

Read-only ECMA-376 Part 2 (Open Packaging Conventions) container reader in pure TypeScript.

`@ooxml-inspector/opc` unpacks OPC ZIP archives (`.xlsx`, `.docx`, `.pptx`, `.3mf`, `.nupkg`, etc.) and exposes a layered read-only model of raw ZIP entries, business `Part`s, `[Content_Types].xml`, and `.rels` relationship graphs. Format-neutral with no Office-specific semantics and no native dependencies.

## Runtime & Dependencies

- **Runtimes**: Node.js 20+, Bun, and modern browsers (ESM, pure TypeScript/JavaScript, no native bindings).
- **Peer dependencies**: None.

## Installation

```bash
pnpm add @ooxml-inspector/opc
```

## Quick Start

```ts
import { openPackage } from '@ooxml-inspector/opc';

const pkg = openPackage(bytes);

// List business parts (excluding [Content_Types].xml and *.rels)
for (const part of pkg.parts()) {
    console.log(part.path, part.contentType);
}

// Follow package root relationships (/_rels/.rels) -> part relationships
const mainDoc = pkg.resolveRel('rId1');
if (mainDoc) {
    console.log(mainDoc.path, mainDoc.text());
    for (const target of mainDoc.relatedParts()) {
        console.log('related:', target.path, target.bytes().byteLength);
    }
}
```

## Public API

- `openPackage(bytes, options?)` / `Package.open(bytes, options?)`: Synchronously opens an OPC ZIP archive (`options.maxUncompressedBytes` defaults to 200 MiB).
- `Package`:
  - `entries()` / `entry(path)`: Access raw ZIP entries (including `[Content_Types].xml` and `*.rels`).
  - `parts()` / `part(path)`: Access business parts with ASCII case-insensitive lookup (leading `/` optional).
  - `contentTypes()`: Faithful `ContentTypes` (`path`, raw `defaults`, raw `overrides`, `resolve(partPath)`, lazy cached `xmlDocument()`).
  - `coreProperties()`: Lazily streamed ECMA-376 Part 2 §11 `CoreProperties` (`docProps/core.xml` with lazy cached `xmlDocument()`, or `undefined` when absent).
  - `relationshipsParts()` / `relationshipsPart(relsPath?)`: Faithful `Relationships` parts across the archive (including orphan `.rels`, each with lazy cached `xmlDocument()`).
  - `relationships()` / `relationship(id)` / `resolveRelTarget(id)` / `resolveRel(id)` / `relatedParts(type?)`: Package root relationships from `/_rels/.rels`.
- `Part`:
  - `path`, `rawEntryName`, `contentType`
  - `bytes()` / `text()` (strict UTF-8 with BOM stripping and caching)
  - `relationshipsPart()` / `relationships()` / `relationship(id)` / `resolveRelTarget(id)` / `resolveRel(id)` / `relatedParts(type?)`
- `ContentTypeDefault`, `ContentTypeOverride`, `ContentTypes`, `Relationship`, `Relationships`, `RelationshipTargetMode`, `ZipEntry`, `OpenPackageOptions`: Read-only data and option types.
- `OpcError`, `OpcErrorCode`, `OpcErrorOptions`: Typed errors thrown on invalid ZIP archives, path traversal, duplicate entries, missing/invalid `[Content_Types].xml`, invalid `.rels`, duplicate relationship IDs, or invalid UTF-8 text.

## License

MIT
