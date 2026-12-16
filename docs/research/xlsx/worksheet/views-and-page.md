# SpreadsheetML `<sheetPr>`、`<sheetViews>`、`<pageMargins>` 与 `<pageSetup>` 规范与 Excel 实测记录

本文档记录 `xl/worksheets/sheet*.xml` 中工作表属性（`<sheetPr>`）、工作表视图与冻结/拆分窗格（`<sheetViews>` / `<sheetView>` / `<pane>` / `<selection>`）、页边距（`<pageMargins>`）与页面设置（`<pageSetup>`）相关的 ECMA-376 规范条款与 Microsoft Excel 实测结果，内容与具体代码实现无关。

- **实测环境**：Microsoft Excel for Mac `16.115.3`（build `16.115.26112915`）
- **实测样张**：`excel-native/worksheet/views-and-page-setup.xlsx`（脱敏入库）
- **未实测范围**：Windows Excel、Excel for the Web、`rightToLeft="1"`、`pageBreakPreview`/`pageLayout` 视图、`<outlinePr>` 显式覆写、`<pageSetup r:id>` 打印机二进制设置与 `paperHeight`/`paperWidth`。

---

## 1. 元素结构与 XSD 约束

### 规范条款
- **ECMA-376 Part 1 §18.3.1.82（`sheetPr`，`CT_SheetPr`）**：
  - 9 个可选属性（`syncHorizontal`、`syncVertical`、`syncRef`、`transitionEvaluation`、`transitionEntry`、`published`、`codeName`、`filterMode`、`enableFormatConditionsCalculation`）；
  - `<sequence>` 子元素依次为可选 `<tabColor>`（`CT_Color`）、`<outlinePr>`（`CT_OutlinePr`）、`<pageSetUpPr>`（`CT_PageSetUpPr`）。
- **ECMA-376 Part 1 §18.3.1.88（`sheetViews`）与 §18.3.1.87（`sheetView`，`CT_SheetView`）**：
  - `workbookViewId`（`xsd:unsignedInt`）为**必填**属性，其余 18 个视图属性均为可选。
  - `<pane>`（§18.3.1.66，`maxOccurs="1"`）：可选 `xSplit`/`ySplit`（`xsd:double`）、`topLeftCell`、`activePane`（`ST_Pane`）、`state`（`split` \| `frozen` \| `frozenSplit`）。
  - `<selection>`（§18.3.1.78，`maxOccurs="4"`）：可选 `pane`、`activeCell`、`activeCellId`（`xsd:unsignedInt`）、`sqref`（`ST_Sqref`）。
- **ECMA-376 Part 1 §18.3.1.62（`pageMargins`，`CT_PageMargins`）**：
  - `left`、`right`、`top`、`bottom`、`header`、`footer` 全部 6 个 `xsd:double` 属性均为**必填**（单位英寸）。
- **ECMA-376 Part 1 §18.3.1.63（`pageSetup`，`CT_PageSetup`）**：
  - 全部 19 个属性均为可选，包含 `paperSize`、`scale`、`fitToWidth`、`fitToHeight`、`pageOrder`、`orientation`、`cellComments`、`errors`、`horizontalDpi`、`verticalDpi`、`copies`、`r:id` 等。

---

## 2. Excel 原生写出行为

### Excel 实测（Mac Excel `16.115.3`）
在 `excel-native/worksheet/views-and-page-setup.xlsx` 中设置红色标签页颜色、冻结第 1 行与第 1 列、隐藏网格线、125% 缩放、横向打印、按 1 页宽 × 2 页高缩放与自定义页边距后，Excel 写出：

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

观察到的关键事实：
1. 启用 `fitToPage` 打印缩放时，`<sheetPr>` 中写出 `<pageSetUpPr fitToPage="1"/>`，`<pageSetup>` 中省略等于默认值的 `fitToWidth="1"` 并仅写出非默认的 `fitToHeight="2"`。
2. 冻结首行首列时，Excel 写出 `state="frozenSplit"` 与 3 个 `<selection>` 节点（最后一个 `<selection pane="bottomRight"/>` 省略 `activeCell` 与 `sqref`）。
3. `<pageMargins>` 将 36pt/54pt/18pt 换算为英寸 `0.5`/`0.75`/`0.25`。
