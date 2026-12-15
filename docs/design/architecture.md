# OOXML Inspector 整体架构设计

`ooxml-inspector` 是用 TypeScript 实现的只读 OOXML 检查库，典型用途是程序化读取、单元测试、评测系统以及导出程序的产物检查。核心特点是纯只读（不做写入）、同时提供解析后的领域对象与无损 `rawXml`（`XmlNode`），以及纯 TypeScript 无原生依赖。

全文使用 [CONTEXT.md](../../CONTEXT.md) 定义的规范术语。

## 1. 架构与标准分层

按 W3C XML 1.0 → ECMA-376 Part 2（OPC）→ 具体 Office 领域（Part 1/3/4）组织为单向依赖的 pnpm TypeScript workspace：

```mermaid
flowchart TB
    subgraph entry["总入口层"]
        facade["ooxml-inspector (多格式聚合入口，后续按需附带 CLI)"]
    end

    subgraph formats["格式领域层 (面向用户的直接入口)"]
        xlsx["@ooxml-inspector/xlsx (Excel)"]
        docx["@ooxml-inspector/docx (后续)"]
        pptx["@ooxml-inspector/pptx (后续)"]
    end

    subgraph foundation["底层基础层 (按标准分层，内部依赖，高级场景可单独使用)"]
        opc["@ooxml-inspector/opc (纯 ECMA-376 Part 2 OPC 容器)"]
        xml["@ooxml-inspector/xml (纯 W3C XML 1.0 只读树)"]
        opc --> xml
    end

    facade --> xlsx
    facade -.-> docx
    facade -.-> pptx
    formats --> opc
    formats --> xml
```

各层职责与用户可见度：

- **底层基础层**：
  - `@ooxml-inspector/xml`：全仓库唯一的 XML 读取底座，仅实现纯 W3C XML 1.0 + Namespaces 只读树（`XmlDocument`/`XmlNode`），详见 [xml.md](./xml.md)。
  - `@ooxml-inspector/opc`：严格遵循 ECMA-376 Part 2 的纯 OPC 容器包，基于 `@ooxml-inspector/xml` 解析 `[Content_Types].xml` 与 `.rels`，格式中立，详见 [opc.md](./opc.md)。
  - 跨文档共享的 Office 子规范（如后续涉及 Part 3 MCE、DrawingML 的主题色/图形/图片/图表）按标准拆为独立共享包，避免混入基础层或单个格式包。
- **格式领域层（`@ooxml-inspector/xlsx` 及后续 `docx` / `pptx`）**：
  - 面向程序化读取、单元测试、评测与导出检查的直接入口。调用方只需安装对应格式包（如 `@ooxml-inspector/xlsx`）并调用 `openWorkbook(bytes)`，包内部自行组合底层基础包，并在领域对象上统一提供 `rawXml` 暴露底层 `XmlNode`。
- **总入口层（`ooxml-inspector`）**：
  - 聚合各格式包（后续按需附带轻量 CLI），仅依赖格式领域层。

## 2. 职责与非目标

| 负责范围 | 明确不做 |
| --- | --- |
| 面向程序化读取、单元测试、评测与导出检查的只读 OOXML 读取 | 写入、修改或重新打包 Office 文件 |
| 符合 W3C XML 1.0 与 ECMA-376 Part 2 的通用只读 XML 与 OPC 读取 | 公式求值或重算 |
| Excel 领域只读模型与无损 `rawXml` 透传 | 排版、渲染或视觉栅格化 |
| 纯 TypeScript、无原生编译依赖与测试框架无关的数据模型 | 旧版二进制格式（`.xls`、`.xlsb`）、加密包解密或绑定特定测试框架 matcher |

## 3. 核心设计取舍

### 纯 TypeScript 优先，保留底层引擎替换边界
核心逻辑用纯 TypeScript 编写，无原生二进制编译依赖，单次 `npm publish` 即可覆盖 macOS、Linux、Windows、Node、Bun 与浏览器，也方便维护者逐行 review。测试与评测常见的 KB~MB 级文件在纯 TS 下可在毫秒级完成解压与读取。若未来在百 MB 级超大工作簿或跨语言调用中遇到真实性能瓶颈，可在保持对外 TS API 不变的前提下，用 Rust（`napi-rs` 或 WASM）替换底层实现。

### 统一底层 XML 读取工具，同时保持 OPC 与 XML 各自纯净
全仓库只有 `@ooxml-inspector/xml` 直接封装 `saxes`；`@ooxml-inspector/opc` 直接复用 `@ooxml-inspector/xml` 读取 `[Content_Types].xml` 与 `.rels`，消除重复的流式解析样板代码。两包均不混入任何 Office 业务概念，Strict/Transitional 映射与 MCE 留到上层按需叠加。

### 领域对象统一透传 `rawXml`
所有领域对象（包括 `ContentTypes`、`Relationship` 以及后续 `Workbook`、`Sheet`、`Cell` 等）直接承载解析后的语义字段，同时通过 `rawXml` 暴露底层 `XmlDocument` / `XmlNode`。不维护并行的 `RawXxx` / `ResolvedXxx` 双结构体。

### 第一阶段快速失败，校验与 CLI 延后按需扩展
第一阶段集中打磨程序化只读检查模型：遇到损坏容器、非法路径、重复条目或畸形 XML 直接抛出类型化错误，不提前引入复杂容错分支。结构校验规则与轻量 CLI 等核心检查模型稳定后再按实际需求规划。

## 4. 仓库布局

目录按开发阶段增量创建，不提前保留空壳包：

```text
ooxml-inspector/
├── CONTEXT.md
├── AGENTS.md
├── README.md
├── docs/
│   └── design/
│       ├── architecture.md   # 整体架构（本文档）
│       ├── xml.md            # @ooxml-inspector/xml 模块设计
│       └── opc.md            # @ooxml-inspector/opc 模块设计
├── package.json
├── pnpm-workspace.yaml
├── tsconfig.base.json
└── packages/
    ├── xml/                  # 底层纯 W3C XML 只读树（唯一封装 saxes）
    ├── opc/                  # 底层纯 OPC 包（依赖 fflate + xml）
    ├── xlsx/                 # 后续：Excel 只读检查包（面向用户）
    └── ooxml-inspector/      # 后续：多格式聚合入口
```

## 5. 分步演进路线

每步控制为可独立测试、便于逐行 review 的小增量：

1. **Step 1（`@ooxml-inspector/xml`）**：实现纯 W3C 只读 XML 包（`XmlDocument`、`XmlNode`、`XmlError`），详见 [xml.md](./xml.md)。
2. **Step 2（`@ooxml-inspector/opc`）**：在已完成的 `errors` / `path` / `zip` 基础上，基于 `@ooxml-inspector/xml` 补齐 `content-types.ts`、`relationships.ts` 与 `package.ts`，详见 [opc.md](./opc.md)。
3. **Step 3（`@ooxml-inspector/xlsx` 最小切片）**：在内部组合 `opc` 与 `xml`，提供单入口 `openWorkbook(bytes)`，实现 `Workbook`（经 `.rels` 解析工作表、`date1904`、`metadata.xml`）、`SharedStrings`（自动排除 `<rPh>` 拼音节点）与稀疏 `Cell`（值、公式、`rawXml`）。
4. **Step 4+（按需增量补齐共享规范与 Excel 特性）**：独立拆出 DrawingML 等跨文档子规范，逐步补齐样式、数据验证、条件格式、迷你图、Tables、批注、绘图与图表。
5. **后续可选扩展**：核心检查模型稳定后，按实际需求评估是否补充结构校验规则与轻量 CLI。
