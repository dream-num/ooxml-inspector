# 工作表属性、视图与页面设置（`<sheetPr>` / `<sheetViews>` / `<pageMargins>` / `<pageSetup>`）

`<sheetView>` 的 `workbookViewId` 与 `<pageMargins>` 的全部 6 个英寸边距属性在 XSD 中均为必填。Excel 启用 `fitToPage` 打印缩放时在 `<sheetPr>` 写出 `<pageSetUpPr fitToPage="1"/>` 并在 `<pageSetup>` 省略等于默认值 `1` 的 `fitToWidth`；冻结首行首列时写出 `state="frozenSplit"` 及 3 个 `<selection>` 节点。

## 规范

- **ECMA-376 Part 1 §18.3.1.82（`sheetPr`，`CT_SheetPr`）**：含 9 个可选属性（`syncHorizontal`、`syncVertical`、`syncRef`、`transitionEvaluation`、`transitionEntry`、`published`、`codeName`、`filterMode`、`enableFormatConditionsCalculation`）；`<sequence>` 子元素依次为可选 `<tabColor>`（`CT_Color`）、`<outlinePr>`（`CT_OutlinePr`）、`<pageSetUpPr>`（`CT_PageSetUpPr`）。
- **ECMA-376 Part 1 §18.3.1.88（`sheetViews`）与 §18.3.1.87（`sheetView`，`CT_SheetView`）**：`workbookViewId`（`xsd:unsignedInt`）为必填属性，其余 18 个视图属性均为可选。
  - `<pane>`（§18.3.1.66，`maxOccurs="1"`）：可选 `xSplit` / `ySplit`（`xsd:double`）、`topLeftCell`、`activePane`（`ST_Pane`）、`state`（`split` \| `frozen` \| `frozenSplit`）。
  - `<selection>`（§18.3.1.78，`maxOccurs="4"`）：可选 `pane`、`activeCell`、`activeCellId`（`xsd:unsignedInt`）、`sqref`（`ST_Sqref`）。
- **ECMA-376 Part 1 §18.3.1.62（`pageMargins`，`CT_PageMargins`）**：`left`、`right`、`top`、`bottom`、`header`、`footer` 全部 6 个 `xsd:double` 属性均为必填（单位英寸）。
- **ECMA-376 Part 1 §18.3.1.63（`pageSetup`，`CT_PageSetup`）**：全部 19 个属性均为可选，包含 `paperSize`、`scale`、`fitToWidth`、`fitToHeight`、`pageOrder`、`orientation`、`cellComments`、`errors`、`horizontalDpi`、`verticalDpi`、`copies`、`r:id` 等。

## Excel for Mac 16.115.3（16.115.26112915）实测

### 原生写出

在[视图与页面设置样张](../../../../packages/xlsx/tests/fixtures/excel-native/worksheet/views-and-page-setup.xlsx)中设置红色标签页颜色、冻结第 1 行与第 1 列、隐藏网格线、125% 缩放、横向打印、按 1 页宽 × 2 页高缩放与自定义页边距后，Excel 写出：

```xml
<sheetPr><tabColor rgb="FFFF0000"/><pageSetUpPr fitToPage="1"/></sheetPr>
<sheetViews>
  <sheetView showGridLines="0" tabSelected="1" zoomScale="125" zoomScaleNormal="125" workbookViewId="0">
    <pane xSplit="1" ySplit="1" topLeftCell="B2" activePane="bottomRight" state="frozenSplit"/>
    <selection pane="bottomLeft" activeCell="A2" sqref="A2"/>
    <selection pane="topRight" activeCell="B1" sqref="B1"/>
    <selection pane="bottomRight"/>
  </sheetView>
</sheetViews>
<pageMargins left="0.5" right="0.5" top="0.75" bottom="0.75" header="0.25" footer="0.25"/>
<pageSetup paperSize="9" fitToHeight="2" orientation="landscape" horizontalDpi="0" verticalDpi="0"/>
```

- 启用 `fitToPage` 打印缩放时，`<sheetPr>` 中写出 `<pageSetUpPr fitToPage="1"/>`，`<pageSetup>` 中省略等于默认值的 `fitToWidth="1"` 并仅写出非默认的 `fitToHeight="2"`。
- 冻结首行首列时，Excel 写出 `state="frozenSplit"` 与 3 个 `<selection>` 节点（最后一个 `<selection pane="bottomRight"/>` 省略 `activeCell` 与 `sqref`）。
- `<pageMargins>` 将 36pt / 54pt / 18pt 换算为英寸 `0.5` / `0.75` / `0.25`。

## 未实测范围

Windows Excel、Excel for the Web、Strict 写出、边界输入读取与重存、`rightToLeft="1"`、`pageBreakPreview` / `pageLayout` 视图、`<outlinePr>` 显式覆写、`<pageSetup r:id>` 打印机二进制设置与 `paperHeight` / `paperWidth` 均未实测。
