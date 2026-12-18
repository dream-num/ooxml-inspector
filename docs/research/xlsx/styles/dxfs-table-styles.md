# 差量格式与表样式（`<dxfs>` / `<tableStyles>`）

Excel 在 `<dxf>` 中用 `<bgColor>` 记录条件格式的纯色底色，用 `<i val="0"/>` 显式关闭斜体。内建表样式不展开定义，自定义表样式带有 `xr9:uid`，重存时区域规则的 `dxfId` 可能改变。实测中，命中的条件格式覆盖直接填充，直接填充覆盖表格行条纹，多条规则按 `priority` 处理冲突。

## 规范

- **ECMA-376 Part 1 §18.8.15（`dxfs`，`CT_Dxfs`）与 §18.8.14（`dxf`，`CT_Dxf`）**：
  - `<dxfs>` 含可选属性 `count`（`xsd:unsignedInt`）与 0 或多个 `<dxf>` 子元素。
  - `<dxf>` 通过 `<sequence>` 按序包含最多 1 个 `<font>`（`CT_Font`）、`<numFmt>`（`CT_NumFmt`）、`<fill>`（`CT_Fill`）、`<alignment>`（`CT_CellAlignment`）、`<border>`（`CT_Border`）、`<protection>`（`CT_CellProtection`）与 `<extLst>`，全部可选。
- **[ECMA-376](https://ecma-international.org/publications-and-standards/standards/ecma-376/) 第四版 Part 1 §18.8.42（`tableStyles`，`CT_TableStyles`）、§18.8.40（`tableStyle`，`CT_TableStyle`）与 §18.8.41（`tableStyleElement`，`CT_TableStyleElement`）**：
  - `<tableStyles>` 含可选属性 `count`（`xsd:unsignedInt`）、`defaultTableStyle`（`xsd:string`）、`defaultPivotStyle`（`xsd:string`）与 0 或多个 `<tableStyle>` 子元素。
  - `<tableStyle>` 含必填属性 `name`（`xsd:string`），以及可选属性 `pivot`（`xsd:boolean`，`default="true"`）、`table`（`xsd:boolean`，`default="true"`）、`count`（`xsd:unsignedInt`），内含 0 或多个 `<tableStyleElement>`。
  - `<tableStyleElement>` 含必填属性 `type`（`ST_TableStyleType`，共 28 个枚举值）与可选属性 `size`（`xsd:unsignedInt`，`default="1"`）、`dxfId`（`ST_DxfId`，`xsd:unsignedInt`）。
  - `defaultTableStyle`、`defaultPivotStyle` 与 `tableStyle.name` 在 XSD 中均为 `xsd:string`（非 `ST_Xstring`），不执行 `_xHHHH_` 解码。
  - 外层 `count` 统计样式定义，内层 `count` 统计该样式的区域规则。Strict 和 Transitional 的 `sml.xsd` 均允许省略这两个属性，均未在 `CT_TableStyle` 中定义 `uid`。
- [MS-XLSX §5.13](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/1df7cd78-d8bc-4ec4-8952-1b61beeaee76) 在 `http://schemas.microsoft.com/office/spreadsheetml/2016/revision9` 命名空间声明 `uid`，类型为 [`ST_Guid`](../revision-uids.md#规范)。该条未指定宿主或缺失时的生成规则。下文的 `xr9:uid` 位置来自样张。
- **ECMA-376 第四版 Part 1 §18.5.1.5、§18.3.1.10 与 §18.3.1.18**：§18.5.1.5 定义表样式选择，§18.3.1.10、§18.3.1.18 定义[条件格式规则](../worksheet/auto-filter-cf.md)。`priority` 数值越小优先级越高；`stopIfTrue` 缺省为 `false`，设为 `true` 时仅在本条命中时阻止后续低优先级规则。

## Excel for Mac 16.115.3（16.115.26112915，中文环境）实测

### 原生写出

在[条件格式与表格样张](../../../../packages/xlsx/tests/fixtures/excel-native/styles/conditional-table-formats.xlsx)中对 `A1:B3` 创建内建样式 `TableStyleMedium9` 的表格，并对 `B2:B3` 添加条件格式（`> 10` 时深红加粗字 + 浅红底色）后，Excel 写出的 `<dxfs>` 与 `<tableStyles>` 如下：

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

- 在 `<dxf><font>` 中显式写出 `<i val="0"/>` 与 `<b/>` 组合，区分明确关闭斜体（`false`）与未声明（`undefined`）。
- 在 `<dxf><fill><patternFill>` 中省略 `patternType` 属性，并将条件格式底色写在 `<bgColor>` 而非 `<fgColor>`（与 `<fills>` 中实心填充使用 `patternType="solid"` + `<fgColor>` 不同）。
- 使用内建表样式（`TableStyleMedium9`）时不展开为 `<tableStyle>` 子元素，`<tableStyles>` 保留 `count="0"` 与默认表/透视表样式名。

### 自定义表样式

在[条件格式与表格样张](../../../../packages/xlsx/tests/fixtures/excel-native/styles/conditional-table-formats.xlsx)的副本中用 AppleScript 创建两个样式，将 `StripeDemo` 应用到表格。对象模型读回表格的样式名为 `StripeDemo`。[原生文件](../../../../packages/xlsx/tests/fixtures/excel-native/styles/custom-table-styles.xlsx)的 `tableStyles@count` 为 2，两个 `tableStyle` 都带 `xr9:uid`。

| 样式 | 对象模型中可用的对象 | 文件中的可用性声明 | `count` | 区域与格式 |
| --- | --- | --- | --- | --- |
| `StripeDemo` | 仅表格 | `pivot="0"`，省略 `table` | 2 | 表头加粗，第一组行条纹用斜体 |
| `SummaryDemo` | 仅透视表 | `table="0"`，省略 `pivot` | 1 | 汇总行用斜体 |

### 边界输入读取与重存

从上述原生文件分别复制四份，每份只执行下表中的改动，然后用 Excel 保存。

| 输入改动 | 重存结果 |
| --- | --- |
| 无 | 两个标识及各层计数不变 |
| 删除 `tableStyles@count` | 补回 2，`styles.xml` 与直接重存件逐字节相同 |
| 删除 `StripeDemo` 的 `count` | 补回 2，`styles.xml` 与直接重存件逐字节相同 |
| 删除 `StripeDemo` 的 `xr9:uid` | [重存件](../../../../packages/xlsx/tests/fixtures/excel-resaved/styles/custom-table-style-uid.xlsx)写出 `{00000000-0011-0000-FFFF-FFFF00000000}`，`SummaryDemo` 的标识不变 |

四份输出的差量格式顺序均有变化。按表头、第一组行条纹、汇总行、条件格式的顺序，`dxfId` 从 `2, 0, 1, 3` 变为 `3, 2, 1, 0`。按各自文件的索引逐项查找，对应的 `dxf` 内容相同。

### 基础填充与显示填充

对 Transitional 文件分别读取 `Range` 的 `Interior.Color` 与 `DisplayFormat` 的 `Interior.Color`、`Font.Bold`、`Font.Strikethrough`，颜色均以 RGB 表示。

[原生样张](../../../../packages/xlsx/tests/fixtures/excel-native/styles/conditional-table-formats.xlsx)中 `A1:B3` 使用 `TableStyleMedium9` 并启用行条纹，`B2` 为 `5`，`B3` 为 `20`，`B2:B3` 上有大于 `10` 时填粉色、加粗的规则。下表每项为基础读数 / 显示读数：

| 条件 | A1 表头 | A2 | A3 | B2 | B3 |
| --- | --- | --- | --- | --- | --- |
| 原生 | FFFFFF / 156082 | FFFFFF / 83CCEB | FFFFFF / C0E6F5 | FFFFFF / 83CCEB | FFFFFF / FFC7CE |
| B2:B3 直接填绿并设两位小数 | FFFFFF / 156082 | FFFFFF / 83CCEB | FFFFFF / C0E6F5 | C6EFCE / C6EFCE | C6EFCE / FFC7CE |
| 在上一行基础上去掉条件格式 | FFFFFF / 156082 | FFFFFF / 83CCEB | FFFFFF / C0E6F5 | C6EFCE / C6EFCE | C6EFCE / C6EFCE |

直接填充覆盖条纹，命中的条件填充再覆盖直接填充。`B2`、`B3` 的基础数字格式均读作 `0.00`。删除表样式名的双规则对照中，`A1:A3` 显示填充均为 `FFFFFF`，`B3` 仍为粉色。白色读数本身不能区分无填充和显式白色。

### 多条规则的组合与重存

[合成输入](../../../../packages/xlsx/tests/fixtures/synthetic/styles/conditional-priority-over-table.xlsx)在直接填充上加入大于 `10` 时填蓝色、加删除线的规则。两条规则均使用 `dxf` 的 `patternFill/bgColor`。下表各行只改变优先级、停止标记或阈值，`B2` 均保持绿色，`B3` 的显示结果如下：

| 优先级 1 → 2 | 第一条 stopIfTrue | B3 填充 | 加粗 | 删除线 |
| --- | --- | --- | --- | --- |
| 粉 → 蓝 | 1 | FFC7CE | 是 | 否 |
| 粉 → 蓝 | 0 或省略 | FFC7CE | 是 | 是 |
| 蓝 → 粉 | 1 | 0066CC | 否 | 是 |
| 蓝 → 粉 | 0 | 0066CC | 是 | 是 |
| 粉色阈值改为 30 → 蓝 | 1 | 0066CC | 否 | 是 |

- 两条规则同时命中且允许继续时，冲突的填充以高优先级为准，加粗与删除线可以同时出现。仅颠倒 XML 顺序，粉色优先的两组结果均不变。
- 合成输入按优先级 `2`、`1` 排列，粉色为 `dxf 0`。[重存件](../../../../packages/xlsx/tests/fixtures/excel-resaved/styles/conditional-priority-over-table.xlsx)改为 `1`、`2`，粉色变为 `dxf 1`，第一条的显式 `false` 被省略。按各文件自己的 `dxfId` 解引用，两条规则关联的格式不变。再次打开后五格的基础与显示读数一致。

## 未实测范围

Windows Excel、Excel for the Web、Strict 原生写出、将自定义样式应用到透视表、声明计数与子项数不符时的重存、`<dxf>` 中的 `<numFmt>`/`<alignment>`/`<border>`/`<protection>` 写出，以及同优先级冲突、公式求值与数据条等图形条件格式规则均未实测。
