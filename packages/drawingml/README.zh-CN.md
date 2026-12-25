# @ooxml-inspector/drawingml

[English](./README.md) | 中文

面向格式包（如 `@ooxml-inspector/xlsx`、`@ooxml-inspector/pptx` 及后续 `docx`）复用的纯 TypeScript DrawingML 内部共享解析包，覆盖 ECMA-376 Part 1 §20.1（`a:` DrawingML Main）、§21.4（`dgm:` Diagram）、§21.2（`c:` DrawingML Chart）与 MS-ODRAWXML §2.10（`dsp:` 图示绘图）、§2.28 与 §2.32（图示布局扩展）、§5.15（`cs:` 图表样式与配色）和 §5.22（`cx:` ChartEx）的流式只读解析。

检查 Office 文档的终端用户请直接安装 `ooxml-inspector`、`@ooxml-inspector/xlsx` 或 `@ooxml-inspector/pptx`，无需直接依赖本包。

## 运行环境与依赖

- **运行环境**：Node.js 20+、Bun 与现代浏览器（ESM，纯 TypeScript/JavaScript，无原生绑定）。
- **Peer Dependencies**：无。
- **内部依赖**：`@ooxml-inspector/xml`、`@ooxml-inspector/opc`。

## 职责边界

- **独立 DrawingML Part 解析**：
  - `parseThemePart(part)` → `ThemePart`（`a:theme`，兼容 Transitional 与 Strict），含配色方案、字体方案、填充、线条、效果和背景填充样式与懒解析并缓存的 `xmlDocument()`。根级 `extLst` 的 `themeFamily` 分支提供主题名称、主题 ID 和变体 ID，未知扩展保留为 XML 节点。
  - `parseThemeOverridePart(part)` → `ThemeOverridePart`（`a:themeOverride`，兼容 Transitional 与 Strict），分别读取覆盖部件声明的配色、字体和格式方案。省略的方案保留为 `undefined`。
  - `parseTableStylesPart(part)` → `TableStylesPart`（`a:tblStyleLst`），含默认样式 ID、区域格式与主题引用。
  - `parseDiagramDataPart(part)` → `DiagramDataPart`（`dgm:dataModel`），读取 SmartArt 点、连接、文字、格式与布局变量。
  - `parseDiagramDrawingPart(part)` → `DiagramDrawingPart`（`dsp:drawing`），读取上次布局的缓存形状树、文字与变换。
  - `parseDiagramLayoutPart(part)` → `DiagramLayoutPart`（`dgm:layoutDef`），保留示例数据、布局节点、条件、循环和约束，不执行布局。访问布局或形状扩展时先检查 `type`，仅未知条目提供 `node`。
  - `parseDiagramColorsPart(part)` → `DiagramColorsPart`（`dgm:colorsDef`），读取标签中的六类颜色列表。
  - `parseDiagramQuickStylePart(part)` → `DiagramQuickStylePart`（`dgm:styleDef`），读取场景、形状和文字三维属性与样式引用。
  - `parseChartDrawingPart(part)` → `ChartDrawingPart` 读取图表内部锚点及普通形状的属性和文字，其他对象仅标记种类。
  - `parseChartPart(part)` → `ChartPart`（`c:chartSpace`，含样式分支与图表扩展，兼容 Transitional 与 Strict），覆盖 ECMA-376 全部 16 种图表类型、4 类坐标轴、显示单位标签、系列公式与缓存、标题、图例、三维墙面与底面、图片选项、数据标签、透视图格式、垂直线、高低点连线、涨跌柱、趋势线、误差线、曲面图色带格式、打印设置与 `extLst`，附带懒解析缓存的 `xmlDocument()`。
  - `parseChartExPart(part)` → `ChartExPart`（`cx:chartSpace`），读取数据维度、系列布局、数据标签、坐标轴缩放、图表与数据点格式、仪表板声明。
  - `parseChartStylePart(part)` → `ChartStylePart`（`cs:chartStyle`），读取各图表元素的样式引用、格式属性和标记布局。
  - `parseChartColorStylePart(part)` → `ChartColorStylePart`（`cs:colorStyle`），读取配色方法、颜色、变体和扩展。
- **宿主无关的 `a:` 子树流式读取器**：
  - 颜色基元：`readDrawingColor`、`readDrawingColorElement`、`isDrawingColorTag`。
  - 几何与变换：`parseDrawingCoordinate`、`parsePositiveCoordinate`、`readDrawingPoint2D`、`readDrawingSize2D`、`readDrawingTransform2D`、`readDrawingGroupTransform2D`、`readDrawingRelativeRect`。
  - 非视觉属性：通用属性（`readNonVisualDrawingProps`，含超链接和创建标识）、对象锁定与连接线端点（`readDrawingNonVisual*Props`）。
  - 形状与图片属性：`isDrawingFillTag`、`readDrawingFill`（含线性与路径渐变）、`readDrawingBlipFill`（平铺、拉伸、图片效果和压缩设置）、`readDrawingLineProperties`（虚线、连接方式与线端装饰）、`readDrawingShapeProperties`（预设形状调整值、自定义几何和三维形状属性）、`readDrawingShapeStyle`、`readDrawingGroupShapeProperties`。形状与组合形状入口均可读取发光、外阴影、柔化边缘和三维场景属性。
  - 表格：`readDrawingTable` 读取网格、行、单元格、合并声明与直接格式。
  - 字体属性：`readDrawingTextFontAttributes` 读取 `CT_TextFont` 属性，子元素由宿主校验。
  - 文本框：`readDrawingTextBody`（含内边距、溢出、分栏、自动调整、列表样式、段落布局、项目符号与编号、默认字符格式、字体、字距、高亮和下划线）、`readDrawingTextListStyle`（读取任意宿主元素下的 `a:CT_TextListStyle`）、`drawingTextBodyToPlainText`。
- **边界外职责**：各格式专属锚点与宿主容器（Excel `xdr:`、Word `wp:`、PPT `p:`）以及格式专属主题色索引映射留在对应格式包内。

## 使用示例（面向格式包）

```ts
import { openPackage } from '@ooxml-inspector/opc';
import { drawingTextBodyToPlainText, parseChartPart, parseThemePart } from '@ooxml-inspector/drawingml';

const pkg = openPackage(bytes);
const themePart = pkg.part('/xl/theme/theme1.xml');
if (themePart) {
    const theme = parseThemePart(themePart);
    console.log(theme.name, theme.themeElements.clrScheme.name);
}

const chartPart = pkg.part('/xl/charts/chart1.xml');
if (chartPart) {
    const chart = parseChartPart(chartPart);
    const tx = chart.chart.title?.tx;
    if (tx?.type === 'rich') {
        console.log(drawingTextBodyToPlainText(tx.rich));
    }
}
```

## 错误处理

- `DrawingMlError`（附带 `code: 'INVALID_THEME' | 'INVALID_DRAWING' | 'INVALID_CHART'` 与可选 `path`）：遇到非法 DrawingML 结构、缺失必填元素/属性、子元素顺序或互斥选择冲突、数值越界时快速失败抛出（其中 `parseThemePart` 与 `parseThemeOverridePart` 也会将 XML 语法错误包装为 `DrawingMlError('INVALID_THEME', ..., { cause })`）。
- `XmlError`（来自 `@ooxml-inspector/xml`）：`parseDiagramDataPart`、`parseDiagramDrawingPart`、`parseDiagramLayoutPart`、`parseDiagramColorsPart`、`parseDiagramQuickStylePart`、`parseChartDrawingPart`、`parseChartPart`、`parseChartExPart`、`parseChartStylePart`、`parseChartColorStylePart` 与共享 `a:` 读取器遇到畸形 XML 或非法 UTF-8 时原样透出。

## 许可

MIT
