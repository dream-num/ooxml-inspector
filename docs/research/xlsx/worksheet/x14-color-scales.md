# 条件格式色阶的公式与扩展位置

在这组样张中，跨表引用既可出现在规则公式中，也可出现在阈值中。两种情况下，Excel 都把相应的整条色阶规则写到了工作表扩展。只检查标准 `conditionalFormatting` 会漏掉这条规则。

## 规范

扩展位置与命名空间见[条件格式数据条](x14-data-bars.md)。[MS-XLSX §2.6.27 CT_CfRule](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/025ea6e4-ad42-43ea-a016-16f4e4688ac8) 要求 `type="colorScale"` 与同名子元素相互对应。规则下的 `xm:f` 决定是否显示色阶，有此公式时 `activePresent` 为真。标准规则中的 `formula` 和扩展中的 `xm:f` 均排在色阶元素之前。

[§2.6.29 CT_ColorScale](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/f0a52636-5494-4ff2-9e93-224788e352ed) 要求先列出 `x14:cfvo`，再列出 `x14:color`。XSD 没有给出数量上限，正文限定每组两项或三项，两组等长，按位置对应起点、可选中点与终点。颜色采用 SpreadsheetML 的 `CT_Color`，可声明 `rgb`、`theme`、`indexed`、`auto` 和默认值为零的 `tint`。

按 [§2.6.26 CT_Cfvo](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/15094f93-f587-4f4e-be74-1fbdc93da768)，阈值内的 `xm:f` 给出数值或引用。色阶的 `min` 只能出现在起点，`max` 只能出现在终点，这两种极值不带公式。中点不能用这两个极值。色阶不使用数据条专属的 `autoMin`、`autoMax`，也不使用图标集的 `gte`。

## Excel for Mac 16.115.3（16.115.26112915）实测

### 原生写出

[原生色阶样张](../../../../packages/xlsx/tests/fixtures/excel-native/worksheet/x14-color-scales.xlsx)使用 openpyxl 3.1.3 创建的两张数据表。Scales 的 A 至 D 列各写入 −10、0、5、15、30，Bounds 的 A1:C1 写入 −12、7、32。对核对过路径的副本 `targetBook` 执行以下 AppleScript 片段，再保存、重开，并读取各列首格的 `color scale format condition 1`。

```applescript
tell application "Microsoft Excel"
    set sh to worksheet "Scales" of targetBook
    repeat with k in {"A1:A5", "B1:B5", "C1:C5", "D1:D5"}
        set rng to range (contents of k) of sh
        set amount to 2
        if contents of k is "B1:B5" or contents of k is "D1:D5" then set amount to 3
        set cs to make new color scale format condition at rng with properties {color scale type:amount}
        if contents of k is "C1:C5" then set formula of cs to "=C1>0"
        if contents of k is "D1:D5" then set formula of cs to "=D1>Bounds!$A$1"
    end repeat
end tell
```

| 区域 | 重开后优先级与公式 | sheet1.xml 的写出结果 |
| --- | --- | --- |
| A1:A5 | 1，无 | 标准两色，min、max |
| B1:B5 | 2，无 | 标准三色，中点为 percentile，val 为 50 |
| C1:C5 | 3，`=C1>0` | 标准两色，公式在 `formula` |
| D1:D5 | 4，`=D1>Bounds!$A$1` | x14 三色，`activePresent="1"`。规则与中点各有一个 `xm:f`，内容分别为 `D1>Bounds!$A$1` 和 `50` |

交换 C、D 两列公式的引用范围后，只有 C 列进入 x14。两轮中 `color scale type` 的 AppleScript 读数都是 missing value，色数由 XML 中的阈值与颜色数确认。

### 边界输入读取与重存

[阈值样张](../../../../packages/xlsx/tests/fixtures/excel-resaved/worksheet/x14-scale-thresholds.xlsx)使用相同的数据和四条合成的 x14 规则。A、B 仅有常规阈值，保存后回到标准节点。C、D 均设置跨表规则公式，重存后仍位于 x14。

- C 列的两个阈值为 num 和 percent，`xm:f` 文本分别为 `-10`、`95`。
- D 列三个阈值类型均为 formula，依次指向 `Bounds!$A$1`、`Bounds!$B$1`、`Bounds!$C$1`。另一个副本去掉 D 的规则公式后，阈值仍留在扩展内，`activePresent` 省略。
- C 的起点与 D 的终点均为主题色 4，输入的 `tint="-0.25"` 被写成 `-0.249977111117893`。两份脱敏样张再重存后，色阶、规则公式、优先级和目标区域均保持一致。

### 兼容性对照

1. 原生输出的扩展 URI 是 `{78C0D931-6437-407d-A8EE-F0AAD7539E65}`。只将其改成全大写或全小写后，A 至 C 的对象读数不变，D1 查询返回 −1728。保存后仍能在 XML 中看到 D 列的规则和原始公式。保留扩展内容不能证明当前 Excel 已应用规则。
2. XlsxWriter 3.2.9 把四条色阶均写为标准规则。D 列的三个阈值通过 `cfvo/@val` 指向 Bounds 表。Excel 打开后报告优先级 4、无规则公式，保存后把 D 移入 x14，阈值改用 `xm:f`。
3. openpyxl 3.1.3 读取原生样张并直接保存时警告不支持条件格式扩展，输出缺少 D，C 的 `formula` 被移到 `colorScale` 之后。Excel 提示恢复内容。对临时副本选择恢复后，Scales 表显示为空，A1 读数为空，Bounds 的 A1 仍为 −12。未保存恢复结果。另一副本只把 C 的 `formula` 移回色阶之前，Excel 可读取 A 至 C 并重存，D 仍然缺失。

## 未实测范围

未实测 Windows、网页版 Excel、原生 Strict、颜色插值效果或非法阈值数量的修复行为。
