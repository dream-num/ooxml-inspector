# `@ooxml-inspector/xlsx` 绘图对象 Facade 专项设计

本文档定义 `@ooxml-inspector/xlsx` 中工作表与图表工作表绘图对象的高层只读门面（`FDrawingObject` 与 `FDrawingAnchor`）的公开契约、MCE（`mc:AlternateContent`）支持的 `Requires` 命名空间清单、锚点默认值补全与按需关系解引用边界。

- 模块总览：[README.md](../README.md)
- Facade 总纲：[facade.md](./README.md)
- 跨格式 Facade 与 MCE 约定：[../architecture.md](../../architecture.md#facade-设计通用规范)
- 规范与真 Excel 实测档案：[drawing.md](../../../research/xlsx/drawing.md)、[drawing-alternatives.md](../../../research/xlsx/drawing-alternatives.md)、[slicer-references.md](../../../research/xlsx/slicer-references.md)

## 1. 职责边界与核心取舍

绘图对象门面运行在 `DrawingPart` 纯只读内存对象之上，不重新解析 XML，也不修改底层 Part Model。

- **锚点信息扁平挂载在顶层对象上**：`FWorksheet` 与 `FChartsheet` 对称提供 `drawingObjects()`、`shapes()`、`pictures()`。每个顶层对象携带 `anchor: FDrawingAnchor`（按 ECMA-376 Part 1 §20.5 补全 `editAs`、`fLocksWithSheet`、`fPrintsWithSheet` 默认值，原始 0-based `DrawingMarker` 与 EMU 坐标保持原样）；组合图形 `FDrawingGroupShape.children()` 内的子对象 `anchor` 为 `undefined`。
- **展开两层 MCE 并保留组合层级**：按 ECMA-376 Part 3 §10.2.1–3 递归展开顶层锚点位（`DrawingAnchorAlternateContent`）与锚点/组合内对象位（`DrawingAlternateContentObject`）的 `<mc:AlternateContent>`。顶层 `shapes()` 与 `pictures()` 是直接顶层对象的显式子集投影，不隐式拍平 `FDrawingGroupShape`（组合内部坐标位于组合自身的 `chOff` / `chExt` 坐标系下）。
- **三层下钻入口**：Part 级全分支下钻继续经 `ws.parts.drawing()` / `cs.parts.drawing()`、`parts.charts()`、`parts.chartExs()`；元素级下钻经 `obj.partModel` 与 `obj.anchor?.partModel`；未建模区块与原始分支经 `drawing.xmlDocument()` 查看。

## 2. MCE（`mc:AlternateContent`）支持的 `Requires` 命名空间清单

遵循[跨格式 MCE 建模约定](../../architecture.md#mcemcalternatecontent建模约定)，`drawingObjects()` 与 `FDrawingGroupShape.children()` 在顶层锚点位与对象位遇到 `<mc:AlternateContent>` 时，按文档顺序选择首个所有 `requiresNamespaces` 均在下方支持清单内的 `Choice`，无匹配则落回 `Fallback`（省略 `Fallback` 则展开为空；嵌套 MCE 递归展开）。

`@ooxml-inspector/xlsx` 的支持清单由「按当前 `DrawingPart` 根 `<xdr:wsDr>` 匹配的宿主标准命名空间」与「已建模 Microsoft 扩展命名空间」共同构成：

- **Transitional 绘图（宿主核心）**：
  - `http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing`（SpreadsheetML Drawing）
  - `http://schemas.openxmlformats.org/drawingml/2006/main`（DrawingML Main）
  - `http://schemas.openxmlformats.org/drawingml/2006/chart`（DrawingML Chart）
  - `http://schemas.openxmlformats.org/officeDocument/2006/relationships`（Office Relationships）
- **Strict 绘图（宿主核心）**：
  - `http://purl.oclc.org/ooxml/drawingml/spreadsheetDrawing`
  - `http://purl.oclc.org/ooxml/drawingml/main`
  - `http://purl.oclc.org/ooxml/drawingml/chart`
  - `http://purl.oclc.org/ooxml/officeDocument/relationships`
- **已建模 Microsoft 扩展（Transitional 与 Strict 均匹配）**：
  - **ChartEx**：
    - `http://schemas.microsoft.com/office/drawing/2014/chartex`（`cx:chart` 载荷命名空间）
    - `http://schemas.microsoft.com/office/drawing/2015/9/8/chartex`（Excel 原生 `Requires="cx1"`，瀑布图/直方图/箱形图/树状图/旭日图/排列图）
    - `http://schemas.microsoft.com/office/drawing/2015/10/21/chartex`（Excel 原生 `Requires="cx2"`，漏斗图）
    - `http://schemas.microsoft.com/office/drawing/2016/5/10/chartex`（`Choice` 的 `Requires`，载荷仍为 2014 年的 `cx:chart`）
    - `http://schemas.microsoft.com/office/drawing/2016/5/13/chartex`（`Choice` 的 `Requires`，载荷仍为 2014 年的 `cx:chart`）
  - **切片器**：
    - `http://schemas.microsoft.com/office/drawing/2010/slicer`（`sle:slicer` 载荷命名空间）
    - `http://schemas.microsoft.com/office/drawingml/2010/slicer`（MS-XLSX §2.2.4.2 规范声明 URI）
    - `http://schemas.microsoft.com/office/drawing/2012/slicer`（Excel 原生表格切片器 `Requires="sle15"`）
  - **时间线**：
    - `http://schemas.microsoft.com/office/drawing/2012/timeslicer`（[时间线图框](../parts/timelines.md)的 `tsle:timeslicer` 载荷和 `Requires="tsle"`）
  - **DrawingML 2010（`a14`）**：
    - `http://schemas.microsoft.com/office/drawing/2010/main`（Excel 原生复选框锚点与透视表切片器 `Requires="a14"`）。纳入该 URI 仅表示支持读取对应 `Choice` 内的 `xdr:` 锚点与已建模对象，未建模的 `a14` 私有子元素仍经所属 Part 的 `xmlDocument()` 查看。

包含未列入上述清单的扩展命名空间（如 `asvg`、`a16` 等）的 `Choice` 会被跳过，解析器继续按顺序匹配后续 `Choice`；仅当全部 `Choice` 均未命中时才落回 `Fallback`（省略 `Fallback` 时展开为空）。需要检查未命中分支时，经 `parts.drawing()?.anchors` 或 `parts.drawing()?.xmlDocument()` 读取；文件级全分支图表收集仍由 `parts.charts()` 与 `parts.chartExs()` 承担。

## 3. 公开契约

### 3.1 `FWorksheet` 与 `FChartsheet` 入口

```ts
// FWorksheet 与 FChartsheet 对称提供
drawingObjects(): readonly FDrawingObject[];
shapes(): readonly FDrawingShape[];
pictures(): readonly FDrawingPicture[];
```

- `FWorksheet` 未关联 `<drawing>` 时，`drawingObjects()`、`shapes()`、`pictures()` 均返回空数组 `[]`。
- `drawingObjects()` 首次调用时按需读取 `parts.drawing()` 并展开顶层与锚点内 MCE，成功结果缓存；加载或解析失败不缓存。
- `shapes()` 与 `pictures()` 等价于对 `drawingObjects()` 按 `kind === 'shape'` / `kind === 'picture'` 做直接顶层子集投影并缓存。

### 3.2 锚点语义元数据 `FDrawingAnchor`

```ts
export interface FDrawingClientData {
    /** 省略时按 ECMA-376 Part 1 §20.5.2.3 补全默认值 `true`。 */
    readonly fLocksWithSheet: boolean;
    /** 省略时按 ECMA-376 Part 1 §20.5.2.3 补全默认值 `true`。 */
    readonly fPrintsWithSheet: boolean;
    readonly partModel: DrawingClientData;
}

export type FDrawingAnchor =
    | {
          readonly type: 'twoCellAnchor';
          /** 省略时按 ECMA-376 Part 1 §20.5.2.33 补全默认值 `'twoCell'`。 */
          readonly editAs: DrawingEditAs;
          /** 原始 0-based 起始单元格与 EMU 偏移。 */
          readonly from: DrawingMarker;
          /** 原始 0-based 结束单元格与 EMU 偏移。 */
          readonly to: DrawingMarker;
          readonly clientData: FDrawingClientData;
          readonly partModel: Extract<DrawingAnchor, { readonly type: 'twoCellAnchor' }>;
      }
    | {
          readonly type: 'oneCellAnchor';
          readonly from: DrawingMarker;
          readonly ext: DrawingSize2D;
          readonly clientData: FDrawingClientData;
          readonly partModel: Extract<DrawingAnchor, { readonly type: 'oneCellAnchor' }>;
      }
    | {
          readonly type: 'absoluteAnchor';
          readonly pos: DrawingPoint2D;
          readonly ext: DrawingSize2D;
          readonly clientData: FDrawingClientData;
          readonly partModel: Extract<DrawingAnchor, { readonly type: 'absoluteAnchor' }>;
      };
```

### 3.3 画布对象门面 `FDrawingObject`

```ts
export type FDrawingObject =
    | FDrawingShape
    | FDrawingPicture
    | FDrawingConnector
    | FDrawingGroupShape
    | FDrawingGraphicFrame
    | FDrawingContentPart;

export class FDrawingShape {
    readonly kind = 'shape' as const;
    readonly id: number;
    readonly name: string;
    readonly hidden: boolean;            // cNvPr.hidden === true
    readonly isTextBox: boolean;         // cNvSpPr.txBox === true
    readonly anchor: FDrawingAnchor | undefined;
    readonly transform: DrawingTransform2D | undefined;
    readonly partModel: DrawingShapeObject;

    /** 有 txBody 时经 drawingTextBodyToPlainText 返回纯文本；无 txBody 时返回 undefined。 */
    text(): string | undefined;
}

export class FDrawingPicture {
    readonly kind = 'picture' as const;
    readonly id: number;
    readonly name: string;
    readonly hidden: boolean;
    readonly anchor: FDrawingAnchor | undefined;
    readonly transform: DrawingTransform2D | undefined;
    readonly partModel: DrawingPictureObject;

    /** 经 blipFill.blip.embed 解引用内部图片 Part；未声明 embed 时返回 undefined。 */
    imagePart(): Part | undefined;

    /** 经 blipFill.blip.link 读取关系目标（外链返回原始 target，内链返回规范路径）；未声明 link 时返回 undefined。 */
    imageLink(): string | undefined;
}

export class FDrawingConnector {
    readonly kind = 'connector' as const;
    readonly id: number;
    readonly name: string;
    readonly hidden: boolean;
    readonly anchor: FDrawingAnchor | undefined;
    readonly transform: DrawingTransform2D | undefined;
    readonly partModel: DrawingConnectorObject;
}

export class FDrawingGroupShape {
    readonly kind = 'group' as const;
    readonly id: number;
    readonly name: string;
    readonly hidden: boolean;
    readonly anchor: FDrawingAnchor | undefined;
    readonly transform: DrawingGroupTransform2D | undefined;
    readonly partModel: DrawingGroupShapeObject;

    /** 按声明顺序返回直接子对象（展开组内 MCE，保留嵌套组合层级；子对象 anchor 为 undefined）。 */
    children(): readonly FDrawingObject[];
}

export class FDrawingGraphicFrame {
    readonly kind = 'graphicFrame' as const;
    readonly id: number;
    readonly name: string;
    readonly hidden: boolean;
    readonly anchor: FDrawingAnchor | undefined;
    readonly transform: DrawingTransform2D;
    readonly graphicUri: string;
    readonly partModel: DrawingGraphicFrameObject;

    /** 有 graphic.chartRId 时复用工作簿规范路径缓存返回 ChartPart；否则返回 undefined。 */
    chart(): ChartPart | undefined;

    /** 有 graphic.chartExRId 时复用工作簿规范路径缓存返回 ChartExPart；否则返回 undefined。 */
    chartEx(): ChartExPart | undefined;
}

export class FDrawingContentPart {
    readonly kind = 'contentPart' as const;
    readonly rId: string;
    readonly anchor: FDrawingAnchor | undefined;
    readonly partModel: DrawingContentPartObject;

    /** 按 rId 解引用内部目标 Part。 */
    targetPart(): Part;
}
```

## 4. 关系解引用与错误边界

关系解引用只在调用对应方法时按当前对象的单条 `rId` 按需执行，不扫描同图其他对象，且**不缓存失败结果**。经 `chart()` / `chartEx()` 返回的图表实例复用工作簿规范路径缓存，可直接传入 `wb.parts.chartStyle(chart)`、`wb.parts.chartColorStyle(chart)` 与 `wb.parts.chartThemeOverride(chart)`。

| 方法 | 省略声明时的返回值 | 正常解析结果 | 异常时的错误 |
| --- | --- | --- | --- |
| `FDrawingPicture.imagePart()` | `blipFill.blip?.embed === undefined` → `undefined` | 经所属绘图 Part 的内部 `image` 关系（Transitional / Strict）解析得到的目标 `Part` | 关系缺失、指向外部、类型非 `image` 或目标 Part 缺失 → `XlsxError('INVALID_DRAWING')` |
| `FDrawingPicture.imageLink()` | `blipFill.blip?.link === undefined` → `undefined` | 外部关系（`TargetMode="External"`）返回原始 `rel.target`；内部关系返回 `rawPart.resolveRelTarget(rId) ?? rel.target` | 关系缺失或类型非 `image` → `XlsxError('INVALID_DRAWING')` |
| `FDrawingGraphicFrame.chart()` | `graphic.chartRId === undefined` → `undefined` | 经所属绘图 Part 的内部 `chart` 关系并复用工作簿缓存返回 `ChartPart` | 关系缺失、指向外部、类型非 `chart` 或目标 Part 缺失 → `DrawingMlError('INVALID_CHART')` |
| `FDrawingGraphicFrame.chartEx()` | `graphic.chartExRId === undefined` → `undefined` | 经所属绘图 Part 的内部 `chartEx` 关系并复用工作簿缓存返回 `ChartExPart` | 关系缺失、指向外部、类型非 `chartEx` 或目标 Part 缺失 → `DrawingMlError('INVALID_CHART')` |
| `FDrawingContentPart.targetPart()` | `rId` 必填 | 经所属绘图 Part 的内部关系解析得到的目标 `Part`（不限定关系类型，匹配 `CT_Rel` 开放语义） | 关系缺失、指向外部或目标 Part 缺失 → `XlsxError('INVALID_DRAWING')` |

## 5. 候选建议（未纳入当前契约）

- **切片器视图跨 Part 匹配**：`FDrawingGraphicFrame.partModel.graphic.slicers` 保留切片器视图名称声明；跨 `ws.parts.slicers()` 的名称匹配留待切片器 Facade 专题在完成大小写与重名实测后再纳入。
- **工作表级 `charts()` 门面**：`ws.parts.charts()` / `ws.parts.chartExs()` 负责文件级全分支收集；工作表级 MCE 折叠图表快捷入口待真实消费反馈后再决定是否引入。
