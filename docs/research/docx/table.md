# 表格、网格与合并单元格（`w:tbl`）

两套 XSD 都要求表格含 `w:tblPr` 和 `w:tblGrid`，正文同时规定了网格缺失时的构造方法。省略 `w:vMerge` 会结束该处的纵向合并，空元素则表示继续。ECMA-376 要求单元格有块级内容，微软 Word 实现说明另附加了含段落及末块为段落的约束。

## 规范

### 结构、顺序与基数

[ECMA-376 第四版](https://ecma-international.org/publications-and-standards/standards/ecma-376/) Part 1 §17.4.16、§17.4.37、§17.4.48、§17.4.59–§17.4.60、§17.4.65、§17.4.69、§17.4.78、§17.4.81 及 Part 1、Part 4 附录 A.1 定义以下结构。表中从左至右为 XSD 序列顺序，前缀见[主文档](document.md#包入口与命名空间)。

| 元素与类型 | 子内容 |
| --- | --- |
| `w:tbl`（`CT_Tbl`） | `EG_RangeMarkupElements`（`0..*`）→ `w:tblPr`（`1..1`）→ `w:tblGrid`（`1..1`）→ `EG_ContentRowContent`（`0..*`） |
| `w:tblGrid`（`CT_TblGrid`） | `w:gridCol`（`0..*`）→ `w:tblGridChange`（`0..1`） |
| `w:tr`（`CT_Row`） | `w:tblPrEx`（`0..1`）→ `w:trPr`（`0..1`）→ `EG_ContentCellContent`（`0..*`） |
| `w:tc`（`CT_Tc`） | `w:tcPr`（`0..1`）→ `EG_BlockLevelElts`（组引用为 `1..*`） |

- 行内容组可包含 `w:tr`，单元格内容组可包含 `w:tc`，两组还允许相应层级的 `w:customXml`、`w:sdt` 和文本片段级标记。直接子元素 `w:tr` 和 `w:tc` 各为 `0..*`。§17.4.78 在行定义中另用“单元格”作主语，要求至少有一个行属性以外的子元素，措辞与该节讨论的层级不一致。
- 表属性容器必需，内部属性元素可全部省略。`CT_TblPrBase` 按序列定义表格样式、宽度、边框、布局等，`CT_TblPr` 在末尾允许一个 `w:tblPrChange`。行属性的 `CT_TrPrBase` 采用可重复的选择组，随后依次允许各一个 `w:ins`、`w:del`、`w:trPrChange`。
- `CT_TcPrBase` 依次为 `cnfStyle`、`tcW`、`gridSpan`、`vMerge`、`tcBorders`、`shd`、`noWrap`、`tcMar`、`textDirection`、`tcFitText`、`vAlign`、`hideMark`、`headers`，各 `0..1`。Transitional 在 `gridSpan` 和 `vMerge` 之间另允许一个 `hMerge`。基础序列后还有可选的单元格修订标记组和 `tcPrChange`。

### 表格属性与词法

- Part 1 §17.4.28、§17.4.38、§17.4.66、§17.4.68、§17.18.45，Part 4 §14.3.1–§14.3.8、§14.10.3 与两套 XSD 规定表格对齐为 `start`、`center`、`end`，Transitional 另有 `left`、`right`。表格和单元格的边距、边框均按 `top → start → bottom → end` 排列，Transitional 在 `start`、`end` 后分别另允许 `left`、`right`。边框随后可有 `insideH`、`insideV`，单元格另有 `tl2br`、`tr2bl`。各边均可省略。
- Part 1 §17.4.50、§17.4.63、§17.4.71、§17.4.87、§17.18.11、§17.18.90、§17.18.107 与 Part 4 §14.10.1、§14.10.10 定义宽度、缩进和边距共用的 `CT_TblWidth`。`w:type` 可取 `nil`、`pct`、`dxa`、`auto`，省略默认 `dxa`。`w:w` 省略默认零。两套 XSD 均允许有符号的带单位长度及带百分号数值，Transitional 另允许裸整数（`pct` 下以 1/50 个百分点计）。**正文示例与 Strict 词法有差异**。§17.4.63、§17.4.87 示例中 `dxa` 配裸整数，以 1/20 磅计，Strict 的联合类型成员不含裸整数。§17.4.87 规定类型与度量值冲突时忽略类型。
- Part 1 §17.4.52、§17.4.55、§17.4.72、§17.4.80、§17.4.83、§17.18.93、§17.18.101 与 Part 4 §14.3.11–§14.3.13、§14.10.7 规定，布局类型为 `fixed` 或 `autofit`。`tblLook` 有首末行、首末列和禁止横纵条带六个可选开关，Transitional 另允许两字节十六进制 `val`。行高可带非负 `ST_TwipsMeasure` 值和 `auto`、`exact` 或 `atLeast` 规则。单元格垂直对齐枚举为 `top`、`center`、`both`、`bottom`，文字方向为 `tb`、`rl`、`lr`、`tbV`、`rlV`、`lrV`，Transitional 另允许 `btLr`、`lrTb`、`lrTbV`、`tbLrV`、`tbRl`、`tbRlV`。

### 网格与合并

- **网格**。每个 `w:gridCol` 定义一个逻辑列，可选的 `w:w` 为 [`ST_TwipsMeasure`](paragraph-and-run.md#数值单位与词法)，裸整数以 1/20 磅为单位。§17.4.16 规定省略宽度时上次保存的宽度视为零，最终宽度还受布局和单元格首选宽度影响。**正文与 XSD 不一致**。§17.4.48 明确要求缺少网格时按表格实际内容构造新网格，假定各列宽度为零，XSD 则只允许列数为零，不能省略网格容器。
- **跨列**（§17.4.17）。`w:gridSpan` 指定当前单元格占用的网格列数。省略元素时为一列，跨度超过网格大小时按需扩充网格。元素存在时 `w:val` 必填，`CT_DecimalNumber` 使用 `ST_DecimalNumber`（`xsd:integer`），XSD 没有正数下限，正文未说明零或负跨度的处理。
- **纵向合并**（§17.4.84、§17.18.57）。`CT_VMerge` 的 `w:val` 可选，`ST_Merge` 只有 `restart` 和 `continue`。同一纵向合并组各行必须覆盖相同的一组网格列。若上方对应单元格既未开始也未延续合并，孤立的 `continue` 按正文忽略。

| 当前单元格声明 | 正文语义 |
| --- | --- |
| 省略 `w:vMerge` | 不参加合并，结束此前在此处的合并组 |
| `<w:vMerge w:val="restart"/>` | 开始或重新开始合并组 |
| `<w:vMerge/>` | §17.4.84 规定属性省略时为 `continue`，XSD 未写 `default` |
| `<w:vMerge w:val="continue"/>` | 显式延续上方合并组 |

### 嵌套表格与末尾段落

- **XSD** 的 `EG_BlockLevelElts` 允许段落和表格等块级内容，没有单独的末尾 `w:p` 粒子。虽然 `CT_Tc` 对该组的引用下限为 1，但组内存在可匹配空序列的分支，例如 `w:altChunk` 的下限为 0。仅从组引用次数无法推出实际子元素个数。
- **ECMA-376 正文** §17.4.65 明确允许嵌套表格，缺少任何块级元素视为文档损坏。该条未要求最后一个块为段落。只含嵌套表格与完全没有块级内容是两种情况。
- **Word 实现说明** [MS-OI29500 §2.1.168(b)](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-oi29500/51518f1b-aa87-46ad-af91-607351eba2db) 描述了 Word 对单元格包含段落且末块为段落的要求，并指出不满足时 Word 打开失败；该复合条件在下方实验中仅通过移除唯一段落进行了测试，未单独区分“无段落”与“有段落但末块非段落”两种情形。

## Word for Mac 16.118.1（16.118.26121929，系统语言 zh-Hans-CN）实测

### 原生写出

使用[最小包与重存操作](document.md#原生写出)，将正文替换为下列合成输入。表后空段落始终保留在输入中。段落数为 Word 对整个文档的对象模型读数。脚本未监测弹窗，以下仅记录能否在限时内取得文档、段落数和重存 XML。

```xml
<w:body>
  <w:tbl>
    <w:tblPr/>
    <w:tblGrid><w:gridCol w:w="2400"/></w:tblGrid>
    <w:tr>
      <w:tc><w:p><w:r><w:t>A</w:t></w:r></w:p></w:tc>
    </w:tr>
  </w:tbl>
  <w:p/>
  <w:sectPr/>
</w:body>
```

- Transitional 基线为可写、3 段。重存保留一行一格及表后段落。`w:tblPr` 内依次写入 `tblW`、`tblInd`、`tblCellMar`、`tblLook`。网格列宽从 `2400` 变为 `160`。行首补入 `w:tblPrEx`，无 `w:trPr`。单元格在文字段落前补入 `<w:tcPr><w:tcW w:w="0" w:type="auto"/></w:tcPr>`。
- 换用 Strict 关系和命名空间，声明 `w:conformance="strict"`，仍为可写、3 段。重存保留 Strict，`w:gridCol/@w:w` 同为 `160`，`w:tcW/@w:w` 为 `0pt`。表格左右单元格边距分别写作 `start`、`end`，值均为 `0.50pt`，Transitional 对照为 `left`、`right`，值均为 `10`。

### 边界输入读取与重存

以下基于 Transitional 基线。除超时项外，均在 18 秒打开轮询期内取得可写副本并重存。

| 合成输入 | 段落数 | 重存观察 |
| --- | --- | --- |
| 仅删除整个 `w:tblGrid` | 3 | 在表属性和行之间补入一列网格，`w:w="160"`，与有网格对照一致 |
| 网格改为两个宽 `2400` 的列。首行 A 格声明 `<w:gridSpan w:val="2"/>`，次行放 B、C 两格 | 6 | 保留两列、首行一格和次行两格，首格仍写 `w:val="2"` |
| 外层单元格内容改为完整的基线表格，紧跟一个 `<w:p/>` | 5 | 保留内表、内表后的空段落和外表后的空段落 |
| 仅删除上项内表后的空段落，外格只含内表 | 未取得 | 18 秒内未取得目标文档，无重存结果 |

**纵向合并对照**。在基线首格的 `w:tcPr` 中加入 `<w:vMerge w:val="restart"/>`，追加第二行，唯一单元格含空段落。三份只改变第二格的合并声明，无声明时连同空属性容器一起省略。均读到 5 段，首格均保留 `restart`。

| 第二格输入 | 第二格重存 |
| --- | --- |
| 省略 | 仍省略 `w:vMerge` |
| `<w:vMerge/>` | `<w:vMerge/>` |
| `<w:vMerge w:val="continue"/>` | `<w:vMerge/>` |

**需维护者确认的边界**：缺网格输入违反 XSD，但本机生成了网格。写回的 `160` 是该样本保存时的列宽，无法用它确定构造网格时的初始值。无尾段样本超时后，紧接着测试的普通单段对照（文字 A 后接空末节属性）也超时，随后该对照延迟打开。关闭对照后再次运行普通单段输入可正常重存。因此无尾段样本仅能确认本次超时，不能确定是否出现修复提示或最终拒收。

## 未实测范围

既有重存实验未单独构造 Strict 裸整数表宽、重复行属性或边框方向组合，这些边界未实测。界面提示、手动修复、实际列宽及合并显示均未实测。空单元格、空行、缺失表属性、段落后紧跟嵌套表格（有段落但末块非段落）、零或负跨度、超出网格的跨度、孤立续合并、合并组跨列不齐、Strict 嵌套与合并、Windows 版及网页版 Word 未实测。
