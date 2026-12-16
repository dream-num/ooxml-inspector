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
