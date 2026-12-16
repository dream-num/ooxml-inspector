# SpreadsheetML `<dxfs>` 与 `<tableStyles>` 规范与 Excel 实测记录

本文档记录 `xl/styles.xml` 中差量格式表 `<dxfs>`（`CT_Dxf`）与表样式集合 `<tableStyles>`（`CT_TableStyles` / `CT_TableStyle` / `CT_TableStyleElement`）相关的 ECMA-376 规范条款与 Microsoft Excel 实测结果，内容与具体代码实现无关。

- **实测环境**：Microsoft Excel for Mac `16.115.3`（build `16.115.26112915`）
- **实测样张**：`excel-native/styles/conditional-table-formats.xlsx`（脱敏入库）
- **未实测范围**：Windows Excel、Excel for the Web、自定义 `<tableStyle>` 及其 `<tableStyleElement>` 的真实 Excel 写出、`<dxf>` 中的 `<numFmt>`/`<alignment>`/`<border>`/`<protection>` 写出。

---

## 1. 元素结构与 XSD 约束

### 规范条款
- **ECMA-376 Part 1 §18.8.15（`dxfs`，`CT_Dxfs`）与 §18.8.14（`dxf`，`CT_Dxf`）**：
  - `<dxfs>` 含可选属性 `count`（`xsd:unsignedInt`）与 0 或多个 `<dxf>` 子元素。
  - `<dxf>` 通过 `<sequence>` 按序包含最多 1 个 `<font>`（`CT_Font`）、`<numFmt>`（`CT_NumFmt`）、`<fill>`（`CT_Fill`）、`<alignment>`（`CT_CellAlignment`）、`<border>`（`CT_Border`）、`<protection>`（`CT_CellProtection`）与 `<extLst>`，全部可选。
- **ECMA-376 Part 1 §18.8.42（`tableStyles`，`CT_TableStyles`）、§18.8.40（`tableStyle`，`CT_TableStyle`）与 §18.8.41（`tableStyleElement`，`CT_TableStyleElement`）**：
  - `<tableStyles>` 含可选属性 `count`（`xsd:unsignedInt`）、`defaultTableStyle`（`xsd:string`）、`defaultPivotStyle`（`xsd:string`）与 0 或多个 `<tableStyle>` 子元素。
  - `<tableStyle>` 含必填属性 `name`（`xsd:string`），以及可选属性 `pivot`（`xsd:boolean`，`default="true"`）、`table`（`xsd:boolean`，`default="true"`）、`count`（`xsd:unsignedInt`），内含 0 或多个 `<tableStyleElement>`。
  - `<tableStyleElement>` 含必填属性 `type`（`ST_TableStyleType`，共 28 个枚举值）与可选属性 `size`（`xsd:unsignedInt`，`default="1"`）、`dxfId`（`ST_DxfId`，`xsd:unsignedInt`）。
  - 注意：`defaultTableStyle`、`defaultPivotStyle` 与 `tableStyle.name` 在 XSD 中均为 `xsd:string`（非 `ST_Xstring`），不执行 `_xHHHH_` 解码。

---

## 2. Excel 原生写出行为

### Excel 实测（Mac Excel `16.115.3`）
在 `excel-native/styles/conditional-table-formats.xlsx` 中对 `A1:B3` 创建内建样式 `TableStyleMedium9` 的表格，并对 `B2:B3` 添加条件格式（`> 10` 时深红加粗字 + 浅红底色）后，Excel 写出的 `<dxfs>` 与 `<tableStyles>`：

```xml
<dxfs count="1">
  <dxf>
    <font>
      <b/>
      <i val="0"/>
      <color rgb="FF9C0006"/>
    </font>
    <fill>
      <patternFill>
        <bgColor rgb="FFFFC7CE"/>
      </patternFill>
    </fill>
  </dxf>
</dxfs>
<tableStyles count="0" defaultTableStyle="TableStyleMedium2" defaultPivotStyle="PivotStyleLight16"/>
```

观察到的关键事实：
1. 在 `<dxf><font>` 中，Excel 会显式写出 `<i val="0"/>` 与 `<b/>` 组合，区分“明确关闭斜体（`false`）”与“未声明（`undefined`）”。
2. 在 `<dxf><fill><patternFill>` 中，Excel 省略了 `patternType` 属性，并将条件格式底色写在 `<bgColor>` 而非 `<fgColor>`（与 `<fills>` 中实心填充使用 `patternType="solid"` + `<fgColor>` 不同）。
3. 使用内建表样式（`TableStyleMedium9`）时，Excel 不将其展开为 `<tableStyle>` 子元素，`<tableStyles>` 仍保留 `count="0"` 与默认表/透视表样式名。

## 表格、直接填充与条件格式同时生效

ECMA-376 第四版 Part 1 §18.5.1.5 定义表样式选择，§18.3.1.10、§18.3.1.18 定义[条件格式规则](../worksheet/auto-filter-cf.md)。priority 数值越小优先级越高。stopIfTrue 缺省为 false，设为 true 时只有本条命中才阻止后续低优先级规则。

以下为 Excel for Mac 16.115.3（build 16.115.26112915，中文环境）对 Transitional 文件的实测。分别读取 Range 的 Interior.Color 与 DisplayFormat 的 Interior.Color、Font.Bold、Font.Strikethrough。颜色均用 RGB 表示。未实测其他平台、同优先级冲突、自定义表样式、公式求值或数据条等图形规则。

### 基础填充与显示填充

[原生样张](../../../../packages/xlsx/tests/fixtures/excel-native/styles/conditional-table-formats.xlsx) 中 A1:B3 使用 TableStyleMedium9 并启用行条纹，B2 为 5，B3 为 20。B2:B3 上有大于 10 时填粉色、加粗的规则。下表每项为基础读数 / 显示读数。

| 条件 | A1 表头 | A2 | A3 | B2 | B3 |
| --- | --- | --- | --- | --- | --- |
| 原生 | FFFFFF / 156082 | FFFFFF / 83CCEB | FFFFFF / C0E6F5 | FFFFFF / 83CCEB | FFFFFF / FFC7CE |
| B2:B3 直接填绿并设两位小数 | FFFFFF / 156082 | FFFFFF / 83CCEB | FFFFFF / C0E6F5 | C6EFCE / C6EFCE | C6EFCE / FFC7CE |
| 在上一行基础上去掉条件格式 | FFFFFF / 156082 | FFFFFF / 83CCEB | FFFFFF / C0E6F5 | C6EFCE / C6EFCE | C6EFCE / C6EFCE |

直接填充覆盖条纹，命中的条件填充再覆盖直接填充。B2、B3 的基础数字格式均读作 0.00。删除表样式名的双规则对照中，A1:A3 显示填充均为 FFFFFF，B3 仍为粉色。白色读数本身不能区分无填充和显式白色。

### 多条规则的组合

[人工输入](../../../../packages/xlsx/tests/fixtures/synthetic/styles/conditional-priority-over-table.xlsx) 在直接填充上加入大于 10 时填蓝色、加删除线的规则。两条规则均使用 dxf 的 patternFill/bgColor。以下各行只改变优先级、停止标记或阈值。B2 均保持绿色，B3 的显示结果如下。

| 优先级 1 → 2 | 第一条 stopIfTrue | B3 填充 | 加粗 | 删除线 |
| --- | --- | --- | --- | --- |
| 粉 → 蓝 | 1 | FFC7CE | 是 | 否 |
| 粉 → 蓝 | 0 或省略 | FFC7CE | 是 | 是 |
| 蓝 → 粉 | 1 | 0066CC | 否 | 是 |
| 蓝 → 粉 | 0 | 0066CC | 是 | 是 |
| 粉色阈值改为 30 → 蓝 | 1 | 0066CC | 否 | 是 |

两条规则同时命中且允许继续时，冲突的填充以高优先级为准，加粗与删除线可以同时出现。仅颠倒 XML 顺序，粉色优先的两组结果均不变。

人工输入按优先级 2、1 排列，粉色为 dxf 0。[重存件](../../../../packages/xlsx/tests/fixtures/excel-resaved/styles/conditional-priority-over-table.xlsx) 改为 1、2，粉色变为 dxf 1，第一条的显式 false 被省略。按各文件自己的 dxfId 解引用，两条规则关联的格式不变。再次打开后五格的基础与显示读数一致。
