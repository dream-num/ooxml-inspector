# 工作簿视图、计算属性与工作表保护、页眉页脚

Excel 原生写出工作簿级 `<bookViews>` 与 `<calcPr calcId="..."/>`；工作表密码保护采用 SHA-512 强哈希并省略旧版 `password`，编辑类权限以 `0` 表示允许（如 `formatCells="0"`）；未开启奇偶页或首页不同时，页眉页脚统一写在 `<oddHeader>` 与 `<oddFooter>` 中。

## 规范

- **ECMA-376 Part 1 §18.2.1（`bookViews`）与 §18.2.30（`workbookView`，`CT_BookView`）**：位于 `xl/workbook.xml`，`<bookViews>` 至少包含 1 个 `<workbookView>`（`minOccurs="1"`）；含 13 个可选属性（`visibility`、`minimized`、`showHorizontalScroll`、`showVerticalScroll`、`showSheetTabs`、`xWindow`、`yWindow`、`windowWidth`、`windowHeight`、`tabRatio`、`firstSheet`、`activeTab`、`autoFilterDateGrouping`）。
- **ECMA-376 Part 1 §18.2.2（`calcPr`，`CT_CalcPr`）**：位于 `xl/workbook.xml`，含 13 个可选属性（`calcId`、`calcMode`、`fullCalcOnLoad`、`refMode`、`iterate`、`iterateCount`、`iterateDelta`、`fullPrecision`、`calcCompleted`、`calcOnSave`、`concurrentCalc`、`concurrentManualCount`、`forceFullCalc`）。
- **ECMA-376 Part 1 §18.3.1.85（`sheetProtection`，`CT_SheetProtection`）**：位于 `xl/worksheets/sheet*.xml`，全部 21 个属性均为可选，包含旧版 4 位十六进制 `password`（`ST_UnsignedShortHex`），现代哈希 `algorithmName`（`ST_Xstring`）、`hashValue` / `saltValue`（`xsd:base64Binary`）、`spinCount`（`xsd:unsignedInt`），以及 16 个布尔权限标志（`sheet`、`objects`、`scenarios`、`formatCells` 等）。其中编辑类限制项 `format*` / `insert*` / `delete*` / `sort` / `autoFilter` / `pivotTables` 的 XSD 默认值为 `true`，而 `sheet`、`objects`、`scenarios`、`selectLockedCells`、`selectUnlockedCells` 的 XSD 默认值为 `false`。
- **ECMA-376 Part 1 §18.3.1.46（`headerFooter`，`CT_HeaderFooter`）**：位于 `xl/worksheets/sheet*.xml`，含 4 个可选布尔属性（`differentOddEven`、`differentFirst`、`scaleWithDoc`、`alignWithMargins`），`<sequence>` 子元素依次为可选 `<oddHeader>`、`<oddFooter>`、`<evenHeader>`、`<evenFooter>`、`<firstHeader>`、`<firstFooter>`（均为 `ST_Xstring`）。

## Excel for Mac 16.115.3（16.115.26112915）实测

### 原生写出

在[命名区域样张](../../../../packages/xlsx/tests/fixtures/excel-native/workbook/defined-names.xlsx)的 `xl/workbook.xml` 中，工作簿视图带有[视图标识](../workbook-view-uid.md)。以下节选只列出窗口位置、大小和计算属性。

```xml
<bookViews><workbookView xWindow="4420" yWindow="660" windowWidth="24980" windowHeight="18460"/></bookViews>
<calcPr calcId="191029"/>
```

在[工作表保护与页眉页脚样张](../../../../packages/xlsx/tests/fixtures/excel-native/worksheet/protection-header-footer.xlsx)中对工作表设置密码保护（允许设置单元格格式）及左/中页眉与右页脚后，Excel 写出：

```xml
<sheetProtection algorithmName="SHA-512" hashValue="..." saltValue="..." spinCount="100000" sheet="1" objects="1" scenarios="1" formatCells="0"/>
<headerFooter>
  <oddHeader>&amp;LConfidential&amp;CMonthly Report</oddHeader>
  <oddFooter>&amp;RPage &amp;P of &amp;N</oddFooter>
</headerFooter>
```

- 现代 Excel 使用 `algorithmName="SHA-512"` + `hashValue` + `saltValue` + `spinCount="100000"`，省略旧版 `password` 属性。
- 允许用户设置单元格格式写为 `formatCells="0"`，对应 `CT_SheetProtection` 中编辑类限制项 XSD 默认为 `true` 的语义。
- 未开启奇偶页或首页不同时，页眉页脚统一写在 `<oddHeader>` 与 `<oddFooter>` 中，并用 `&L` / `&C` / `&R` 分隔左中右段落。

## 未实测范围

Windows Excel、Excel for the Web、Strict 写出、边界输入读取与重存、旧版 4 位十六进制 `password` 哈希、`evenHeader` / `evenFooter` / `firstHeader` / `firstFooter`、`calcMode="manual"` 与 `refMode="R1C1"` 均未实测。
