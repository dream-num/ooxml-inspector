# SpreadsheetML `<fonts>` / `<font>` 规范与 Excel 实测记录

本文档记录 `xl/styles.xml` 中字体集合 `<fonts>` 与字体记录 `<font>`（`CT_Font`）相关的 ECMA-376 规范条款与 Microsoft Excel 实测结果，内容与具体代码实现无关。

- **实测环境**：Microsoft Excel for Mac `16.115.3`（build `16.115.26112915`）
- **实测样张**：`excel-native/styles/fonts.xlsx`（脱敏入库）
- **未实测范围**：Windows Excel、Excel for the Web、`outline` / `shadow` / `condense` / `extend`、`u val="none"`、`vertAlign val="baseline"`、以及 `family` 越界（`> 14`）或 `sz <= 0` 时 Excel 的读取容错行为。

---

## 1. 元素结构与 XSD 约束

### 规范条款
- **ECMA-376 Part 1 §18.8.23（`fonts`，`CT_Fonts`）**：
  - `<styleSheet>` 的可选直接子元素，含可选属性 `count`（`xsd:unsignedInt`）与 0 或多个 `<font>` 子元素。
- **ECMA-376 Part 1 §18.8.22（`font`，`CT_Font`）**：
  - 同时用于 `<fonts>` 子项与 `<dxf>` 差量格式中的 `<font>`。
  - XSD 通过 `<choice maxOccurs="unbounded">` 允许 15 个子元素以**任意顺序**出现，且每类在单个 `<font>` 内至多出现一次：

| 子元素 | XSD 类型 | `val` 属性要求 | 值域 / 枚举 |
| --- | --- | --- | --- |
| `name` | `CT_FontName` | 必填 | `ST_Xstring`（支持 `_xHHHH_` 单趟转义） |
| `charset` | `CT_IntProperty` | 必填 | `xsd:int` |
| `family` | `CT_FontFamily` | 必填 | `ST_FontFamily`（整数 `0`–`14`） |
| `b` / `i` / `strike` / `outline` / `shadow` / `condense` / `extend` | `CT_BooleanProperty` | 可选（`default="true"`） | `xsd:boolean` |
| `color` | `CT_Color` | —（使用 `CT_Color` 属性） | 参见 [colors.md](./colors.md) |
| `sz` | `CT_FontSize` | 必填 | `xsd:double`（字号，单位 pt） |
| `u` | `CT_UnderlineProperty` | 可选（`default="single"`） | `single` \| `double` \| `singleAccounting` \| `doubleAccounting` \| `none` |
| `vertAlign` | `CT_VerticalAlignFontProperty` | 必填 | `baseline` \| `superscript` \| `subscript` |
| `scheme` | `CT_FontScheme` | 必填 | `none` \| `major` \| `minor` |

---

## 2. Excel 原生写出行为

### Excel 实测（Mac Excel `16.115.3`）
在 `excel-native/styles/fonts.xlsx` 中对单元格分别设置 Arial 14pt 粗斜体红字、删除线 + 单下划线、双下划线、单/双会计下划线、上标、下标后，Excel 写出的典型 `<font>` 记录：

```xml
<font>
  <b/><i/><sz val="14"/><color rgb="FFFF0000"/><name val="Arial"/><family val="2"/>
</font>
<font>
  <strike/><u/><sz val="12"/><color theme="1"/><name val="等线"/><family val="2"/><charset val="134"/><scheme val="minor"/>
</font>
<font>
  <u val="double"/><sz val="12"/><color theme="1"/><name val="等线"/><family val="2"/><charset val="134"/><scheme val="minor"/>
</font>
<font>
  <u val="singleAccounting"/><sz val="12"/><color theme="1"/><name val="等线"/><family val="2"/><charset val="134"/><scheme val="minor"/>
</font>
<font>
  <u val="doubleAccounting"/><sz val="12"/><color theme="1"/><name val="等线"/><family val="2"/><charset val="134"/><scheme val="minor"/>
</font>
<font>
  <vertAlign val="superscript"/><sz val="12"/><color theme="1"/><name val="等线"/><family val="2"/><charset val="134"/><scheme val="minor"/>
</font>
<font>
  <vertAlign val="subscript"/><sz val="12"/><color theme="1"/><name val="等线"/><family val="2"/><charset val="134"/><scheme val="minor"/>
</font>
```

观察到的关键事实：
1. 子元素顺序不固定（例如 `<b/>`、`<strike/>`、`<u/>`、`<vertAlign/>` 均写在 `<sz>` 与 `<name>` 之前）。
2. 加粗、斜体、删除线开启时均写为无属性自闭合标签 `<b/>`、`<i/>`、`<strike/>`；单下划线写为无属性自闭合 `<u/>`，其他下划线样式显式写 `val="double"` / `"singleAccounting"` / `"doubleAccounting"`。
3. 使用非主题字体（`Arial`）时，Excel 省略 `<scheme>` 与 `<charset>`；使用中文主题字体（`等线` / `等线 Light`）时写出 `<charset val="134"/>` 与 `<scheme val="minor"/>` / `<scheme val="major"/>`。
4. 字体可省略 `<color>`（如 `fonts[18]` 仅含 `sz`/`name`/`family`/`charset`/`scheme`）。

默认主题版本、字体方案与颜色取值的交叉实测见[工作簿默认主题、字体与颜色](./theme-resolution.md)。
