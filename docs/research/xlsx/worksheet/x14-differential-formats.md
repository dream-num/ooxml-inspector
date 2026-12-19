# 跨表条件格式中的内联差量格式

同一组字体、填充和数字格式，在标准规则中可以通过 `dxfId` 引用样式表，在 x14 规则中则直接写在 `x14:dxf` 下。两处内容即使相同，也需要分别检查。

## 规范

[MS-XLSX §2.6.27 CT_CfRule](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/025ea6e4-ad42-43ea-a016-16f4e4688ac8) 将可选的 `x14:dxf` 放在规则公式和可视化元素之后、`x14:extLst` 之前，至多出现一次。色阶、数据条、图标集和省略 `priority` 的规则均不得携带该元素。扩展的位置见[条件格式数据条](x14-data-bars.md)。

同节正文要求显式 `priority` 大于零且在工作表内唯一，省略时规则补充标准数据条。XSD 声明为 `<xsd:attribute name="priority" type="xsd:int" use="optional"/>`，允许 −2147483648 至 2147483647，未指定默认值。[标准规则](auto-filter-cf.md)的同名属性也使用 `xsd:int`，但必须声明。

`x14:dxf` 使用 SpreadsheetML 的 `CT_Dxf`。其中的 `font`、`numFmt`、`fill`、`alignment`、`border`、`protection`、`extLst` 属于 SpreadsheetML 主命名空间，依次出现且各自可省略，允许空的 `x14:dxf`。参见 [ECMA-376 第四版](https://ecma-international.org/wp-content/uploads/ECMA-376_4th_edition_december_2012.zip) Part 1 §18.8.14、Part 4 附录 A.2 和[样式表实测](../styles/dxfs-table-styles.md)。

## Excel for Mac 16.115.3（16.115.26112915）实测

### 原生写出

[原生样张](../../../../packages/xlsx/tests/fixtures/excel-native/worksheet/x14-differential-formats.xlsx)的母本由 openpyxl 3.1.3 创建。Scales 的 A 至 D 列各写入 −10、0、5、15、30，Bounds 的 A1:C1 写入 −12、7、32。在只有数据的副本 `targetBook` 中执行以下 AppleScript 片段，保存后重开。

```applescript
tell application "Microsoft Excel"
    set sh to worksheet "Scales" of targetBook
    repeat with k in {"A1:A5", "B1:B5"}
        set rng to range (contents of k) of sh
        set f to "=A1>0"
        if contents of k is "B1:B5" then set f to "=B1>Bounds!$B$1"
        set cs to make new format condition at rng with properties {format condition type:expression, formula 1:f}
        set bold of font object of cs to true
        set color of font object of cs to {18, 52, 86}
        set color of interior object of cs to {255, 224, 128}
        set number format of cs to "0.000%"
    end repeat
end tell
```

A1 和 B1 的 `format condition 1` 均返回 expression、粗体真、斜体假、数字格式 `0.000%`。A 的优先级为 1，B 为 2。解包后可见以下差异。

| 区域 | 工作表中的声明 | 格式内容 |
| --- | --- | --- |
| A1:A5 | 标准 `cfRule`，`dxfId="1"`，`formula` 为 `A1>0` | 样式表 `dxfs` 的第二项 |
| B1:B5 | 扩展 `x14:cfRule`，`xm:f` 为 `B1>Bounds!$B$1` | 直接声明 `x14:dxf`，无 `dxfId` |

两处都写了 `b`、`i val="0"`、字体色 FF123456、数字格式 ID 176 和背景色 FFFFE080。样式表中还存在另一份相同内容。仅凭内容相同无法判断引用关系。

### 扩展规则优先级

分别在原生样张的独立副本中只改动 `xl/worksheets/sheet1.xml` 的 `x14:cfRule/@priority`（原值 `2`）。各副本均无修复弹窗。打开后读取 Scales!B1 的条件格式数，强制保存后按 x14 命名空间核对工作表。

| 输入 | B1 条件格式数 | 重存结果 |
| --- | --- | --- |
| `0` | 1 | 保留 `priority="0"`，再打开并重存一次，计数和属性值均不变 |
| `-1` | 0 | 工作表中不再有 `x14:cfRule` |
| `1` | 1 | 与标准规则优先级重复，扩展规则改写为 `priority="2"` |
| `2147483647` | 1 | 保留 `priority="2147483647"` |

四组重存结果中，A 列标准规则均保留 `priority="1"`。上述计数不代表已验证规则的求值顺序。

### 边界输入读取与重存

[组合样张](../../../../packages/xlsx/tests/fixtures/excel-resaved/worksheet/x14-inline-dxfs.xlsx)使用相同的两张数据表。在 Scales 的前四列分别构造一条 x14 规则，再由 Excel 读取和保存。

- A 的表达式只引用同表单元格。重存后，规则移到标准节点并使用 `dxfId="2"`。
- B 的条件是 `B1>Bounds!$B$1`。Excel 报告粗体和斜体均为真、数字格式为 `0.0000`。重存保留字体、数字格式、主题色填充、居中换行、绿色细下边框和保护属性。数字格式 ID 从 165 改为 176，主题色 5 的 tint 从 0.4 改为 0.39997558519241921。
- C 使用 `cellIs` 和 `between`，两个 `xm:f` 分别为 `Bounds!$A$1`、`Bounds!$C$1`。Excel 返回的首个操作数是 `=Bounds!$A$1`。重存仍有两个操作数，差量格式只包含填充。
- D 使用跨表表达式，空的 `x14:dxf` 在重存后仍存在。

两份留存样张均只脱敏核心属性和工作簿绝对路径。重开副本并保存后，两份样张中的规则、差量格式与样式表差量格式内容分别保持一致。

### 编辑与第三方重存

另取一份不含对齐和保护的组合样张。通过 B1 的 `format condition 1` 关闭斜体并设数字格式为 `0.000%`，读数与设置一致。保存后得到两条标识相同的规则，区域分别为 B2:B5 与 B1:B5，公式分别从 B2 和 B1 开始。两条优先级都为 2。再次打开，B1 的读数为优先级 5，重存后两个优先级为 5 和 2，标识仍相同。此结果只描述该编辑路径。

使用 openpyxl 3.1.3 直接重存原生样张时，库警告将移除条件格式扩展。Excel 重开后 A1 仍能读到原显示格式，B1 查询规则返回 −1728。输出中只有 A 列的标准规则。

## 未实测范围

未实测 Windows、网页版、其他 Excel 版本、原生 Strict、非法差量格式的修复结果或单元格保护效果。
