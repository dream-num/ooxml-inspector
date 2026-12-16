# SpreadsheetML `<numFmts>` / `<numFmt>` 规范与 Excel 实测记录

本文档记录 `xl/styles.xml` 中自定义数字格式容器 `<numFmts>` 与格式项 `<numFmt>` 相关的 ECMA-376 规范条款与 Microsoft Excel 实测结果，内容与具体代码实现无关。

- **实测环境**：Microsoft Excel for Mac `16.115.3`（build `16.115.26112915`）
- **未实测范围**：Windows Excel、Excel for the Web、`formatCode` 中 `_xHHHH_` 转义序列的实际写出、第三方工具在 `<numFmts>` 中覆写 `< 164` 内建 ID 时的重存行为。

---

## 1. 元素位置与属性定义

### 规范条款
- **ECMA-376 Part 1 §18.8.31（`numFmts`，`CT_NumFmts`）**：
  - `<numFmts>` 是 `<styleSheet>` 的可选直接子元素（`minOccurs="0" maxOccurs="1"`），仅保存自定义数字格式；不含自定义格式时可省略。
  - 可选属性 `count`（`xsd:unsignedInt`）记录子 `<numFmt>` 数量提示。
  - 子元素为 0 或多个 `<numFmt>`。
- **ECMA-376 Part 1 §18.8.30（`numFmt`，`CT_NumFmt`）**：
  - 同时用于 `<numFmts>` 子项与 `<dxf>` 差量格式中的 `<numFmt>`。
  - XSD 属性定义：

| 属性 | 类型 | 是否必填 | 说明 |
| --- | --- | --- | --- |
| `numFmtId` | `ST_NumFmtId`（`xsd:unsignedInt`） | 必填 | 数字格式 ID；`0`–`163` 为规范保留的内建/区域格式区间，自定义格式通常从 `164` 起分配 |
| `formatCode` | `ST_Xstring` | 必填 | 数字格式串（支持 `_xHHHH_` 单趟转义，参见 §22.9.2.19） |

---

## 2. Excel 原生写出行为

### Excel 实测（Mac Excel `16.115.3`）
构造工作簿并分别对 `A1`–`A4` 设置 4 个数字格式：`#,##0.00`、`"¥"#,##0.00;[Red]-"¥"#,##0.00`、`yyyy-mm-dd`、`0.00"元"`，Excel 实际写出的 `<numFmts>`（见 `excel-native/styles/number-formats.xlsx`）：

```xml
<numFmts count="3">
  <numFmt numFmtId="176" formatCode="&quot;¥&quot;#,##0.00;[Red]\-&quot;¥&quot;#,##0.00"/>
  <numFmt numFmtId="177" formatCode="yyyy\-mm\-dd"/>
  <numFmt numFmtId="178" formatCode="0.00&quot;元&quot;"/>
</numFmts>
```

观察到的关键事实：
1. `#,##0.00` 命中内建格式 `numFmtId="4"`，Excel **不会**将其写入 `<numFmts>`，仅在 `<cellXfs>` 中引用 `numFmtId="4"`。
2. 自定义格式 ID 在中文 locale 下从 `176` 开始分配（跳过了区域保留槽位），并非必然从 `164` 连续起始。
3. `formatCode` 中的双引号以 `&quot;` 实体转义，连字符 `-` 被规范化转义为 `\-`，中文字符以 UTF-8 原样写出。
4. 不含任何自定义数字格式的工作簿（如 `excel-native/worksheet/cell-values.xlsx`）直接省略整个 `<numFmts>` 容器。
