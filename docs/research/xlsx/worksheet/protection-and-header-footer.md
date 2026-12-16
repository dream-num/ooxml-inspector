# SpreadsheetML `<bookViews>`、`<calcPr>`、`<sheetProtection>` 与 `<headerFooter>` 规范与 Excel 实测记录

本文档记录 `xl/workbook.xml` 中的 `<bookViews>` / `<calcPr>` 与 `xl/worksheets/sheet*.xml` 中的 `<sheetProtection>` / `<headerFooter>` 相关的 ECMA-376 规范条款与 Microsoft Excel 实测结果，内容与具体代码实现无关。

- **实测环境**：Microsoft Excel for Mac `16.115.3`（build `16.115.26112915`）
- **实测样张**：`excel-native/worksheet/protection-header-footer.xlsx`、`excel-native/workbook/defined-names.xlsx`（均已脱敏入库）
- **未实测范围**：Windows Excel、Excel for the Web、旧版 4 位十六进制 `password` 哈希、`evenHeader`/`evenFooter`/`firstHeader`/`firstFooter`、`calcMode="manual"` 与 `refMode="R1C1"`。

---

## 1. 工作簿级 `<bookViews>` 与 `<calcPr>`

### 规范条款
- **ECMA-376 Part 1 §18.2.1（`bookViews`）与 §18.2.30（`workbookView`，`CT_BookView`）**：
  - `<bookViews>` 至少包含 1 个 `<workbookView>`（`minOccurs="1"`）；含 13 个可选属性（`visibility`、`minimized`、`showHorizontalScroll`、`showVerticalScroll`、`showSheetTabs`、`xWindow`、`yWindow`、`windowWidth`、`windowHeight`、`tabRatio`、`firstSheet`、`activeTab`、`autoFilterDateGrouping`）。
- **ECMA-376 Part 1 §18.2.2（`calcPr`，`CT_CalcPr`）**：
  - 含 13 个可选属性（`calcId`、`calcMode`、`fullCalcOnLoad`、`refMode`、`iterate`、`iterateCount`、`iterateDelta`、`fullPrecision`、`calcCompleted`、`calcOnSave`、`concurrentCalc`、`concurrentManualCount`、`forceFullCalc`）。

### Excel 实测（Mac Excel `16.115.3`）
在 `excel-native/workbook/defined-names.xlsx` 等所有真实 Excel 样张的 `xl/workbook.xml` 中均观察到：
```xml
<bookViews><workbookView xWindow="4420" yWindow="660" windowWidth="24980" windowHeight="18460"/></bookViews>
<calcPr calcId="191029"/>
```

---

## 2. 工作表级 `<sheetProtection>` 与 `<headerFooter>`

### 规范条款
- **ECMA-376 Part 1 §18.3.1.85（`sheetProtection`，`CT_SheetProtection`）**：
  - 全部 21 个属性均为可选：旧版 4 位十六进制 `password`（`ST_UnsignedShortHex`），现代哈希 `algorithmName`（`ST_Xstring`）、`hashValue` / `saltValue`（`xsd:base64Binary`）、`spinCount`（`xsd:unsignedInt`），以及 16 个布尔权限标志（`sheet`、`objects`、`scenarios`、`formatCells` 等）。
- **ECMA-376 Part 1 §18.3.1.46（`headerFooter`，`CT_HeaderFooter`）**：
  - 4 个可选布尔属性（`differentOddEven`、`differentFirst`、`scaleWithDoc`、`alignWithMargins`）；
  - `<sequence>` 子元素依次为可选 `<oddHeader>`、`<oddFooter>`、`<evenHeader>`、`<evenFooter>`、`<firstHeader>`、`<firstFooter>`（均为 `ST_Xstring`）。

### Excel 实测（Mac Excel `16.115.3`）
在 `excel-native/worksheet/protection-header-footer.xlsx` 中对工作表设置密码保护（允许设置单元格格式）及左/中页眉与右页脚后，Excel 写出：

```xml
<sheetProtection algorithmName="SHA-512" hashValue="..." saltValue="..." spinCount="100000" sheet="1" objects="1" scenarios="1" formatCells="0"/>
<headerFooter>
  <oddHeader>&amp;LConfidential&amp;CMonthly Report</oddHeader>
  <oddFooter>&amp;RPage &amp;P of &amp;N</oddFooter>
</headerFooter>
```

观察到的关键事实：
1. 现代 Excel 使用 `algorithmName="SHA-512"` + `hashValue` + `saltValue` + `spinCount="100000"`，省略旧版 `password` 属性。
2. 允许用户设置单元格格式在 OOXML 中写为 `formatCells="0"`（在 `CT_SheetProtection` 中，编辑类限制项 `format*`/`insert*`/`delete*`/`sort`/`autoFilter`/`pivotTables` 的 XSD 默认值为 `true`，而 `sheet`、`objects`、`scenarios`、`selectLockedCells`、`selectUnlockedCells` 的 XSD 默认值为 `false`）。
3. 未开启奇偶页/首页不同时，页眉页脚统一写在 `<oddHeader>` 与 `<oddFooter>` 中，并用 `&L`/`&C`/`&R` 分隔左中右段落。
