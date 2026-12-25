# WordprocessingML 修订（`word/document.xml`）

段落内的 `w:ins`、`w:del`、`w:moveFrom`、`w:moveTo` 可以包住文本片段和其他修订，同名的段落标记修订则为空元素。第四版两套 XSD 都要求行内插入有编号和作者，但 Word for Mac 重存时为缺编号的插入补了编号，缺作者的插入仍无作者。删除区内用 `w:t` 和删除区外用 `w:delText` 的两份输入均通过 XSD，Word 分别提示修复。

## 规范

### 修订标识、作者与时间

[ECMA-376 第四版](https://ecma-international.org/publications-and-standards/standards/ecma-376/) Part 1 §17.13.1–§17.13.2、§17.13.5 区分包住内容的行内标注与起止标记界定的跨结构标注。修订类型由元素名及其位置表示。下文依据 Part 1（Strict）、Part 4（Transitional）附录 A.1 的 `wml.xsd`，两套声明相同处合述。`w` 分别指 `http://purl.oclc.org/ooxml/wordprocessingml/main` 和 `http://schemas.openxmlformats.org/wordprocessingml/2006/main`，元素和局部属性均限定命名空间。

依据 Part 1 §17.18.9–§17.18.10、§22.9.2.13 及 Part 1 附录 A.6.9、Part 4 附录 A.7.9，修订的共用属性如下。

- `CT_Markup` 只有必填的 `w:id`（`ST_DecimalNumber`，底层 `xsd:integer`）。允许正负号和零，未限定为非负数。§17.13.5 要求修订标识唯一，§17.13.5.14、§17.13.5.18 明确省略编号不合规。两套 XSD 均未对各修订声明唯一性约束。范围两端共用编号的规定见下。
- `CT_TrackChange` 扩展 `CT_Markup`，增加必填的 `w:author`（`s:ST_String`，底层 `xsd:string`，无最小长度）和可选的 `w:date`（`ST_DateTime`，底层 `xsd:dateTime`，可带或不带时区）。无子内容，三个属性都没有 XSD 默认值。
- **正文与 XSD 不一致**。§17.13.5 将作者和时间列为可选信息，§17.13.5.14、§17.13.5.18 分别描述省略时没有关联作者或日期。XSD 要求作者，移动范围起点还要求日期。[MS-OI29500 §2.1.334](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-oi29500/960dd701-8036-4eed-b52a-774caf7075d2) 记载 Word 要求插入有作者，并引用了[§2.1.317](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-oi29500/cf861d38-9d02-4d8e-8fe7-450a01f33d40) 对编号 `-1` 的限制。缺作者的本机结果见 05。

### 行内修订与删除文字

Part 1 §17.13.5.14、§17.13.5.18、§17.13.5.22、§17.13.5.25 的 `w:del`、`w:ins`、`w:moveFrom`、`w:moveTo` 分别标记删除、插入、移出和移入的内容。四者均为 `CT_RunTrackChange`，在 `CT_TrackChange` 上追加可重复 `0..*` 次的选择组。允许空内容，所含元素可交错。

- `EG_ContentRunContent` 直接列出 `w:customXml`、`w:smartTag`、`w:sdt`、`w:dir`、`w:bdo`、`w:r`，还引用 `EG_RunLevelElts`。后者包括 `w:proofErr`、`w:permStart`、`w:permEnd`、书签、批注及移动等范围标记、上述四种修订自身，以及 `m:oMathPara`、`m:oMath`。因而同名和异名修订都可递归嵌套。
- 另一分支是 `shared-math.xsd` 中的 `m:EG_OMathMathElements`，包括 `m:r`、`m:f`、`m:rad` 等数学元素。段落内容组 `EG_PContent` 另外列出的 `w:fldSimple`、`w:hyperlink`、`w:subDoc` 不在上述直接子元素中。`w:p`、`w:tbl` 和裸 `w:t` 也不能直接放在这四种修订内。

依据 Part 1 §17.3.2.25、§17.3.3.7、§17.3.3.31、§17.16.13、§17.16.23，普通 `w:r` 先有可选的 `w:rPr`，再有 `0..*` 个 `EG_RunInnerContent`。以下四项均为该组分支，类型均为 `CT_Text`，内容是 `s:ST_String`，可带 [XML 1.0 §2.10](https://www.w3.org/TR/xml/#sec-white-space) 的 `xml:space`（`default`、`preserve`）。未显式标记时适用所在作用域的空白处理规则。

| 内容 | 删除区外 | `w:del` 内 |
| --- | --- | --- |
| 普通文字 | `w:t` | `w:delText` |
| 复杂域的域代码 | `w:instrText` | `w:delInstrText` |

§17.16.13 明确 `w:delInstrText` 在删除区外不合规，在删除区内但不属于复杂域代码时按普通删除文字处理。§17.16.23 明确 `w:instrText` 在删除区内不合规。§17.3.3.7 要求删除区内的文字使用 `w:delText`，没有像 §17.16.13 那样单列反向条件。XSD 未根据祖先或域边界改变 `CT_R` 的选择组。

### 移动范围

Part 1 §17.13.5.21–§17.13.5.28、§17.18.13 区分被移动的内容与界定移动范围的四个空标记。

| 元素 | 类型 | 必填属性 | 可选属性 |
| --- | --- | --- | --- |
| `w:moveFromRangeStart`、`w:moveToRangeStart` | `CT_MoveBookmark` | `w:id`、`w:name`、`w:author`、`w:date` | `w:colFirst`、`w:colLast`、`w:displacedByCustomXml` |
| `w:moveFromRangeEnd`、`w:moveToRangeEnd` | `CT_MarkupRange` | `w:id` | `w:displacedByCustomXml` |

- **配对**。同侧起止按 `w:id` 匹配，源与目标通过两个起点的 `w:name`（`s:ST_String`）关联。范围内的修订另有自己的 `w:id`。§17.13.5.22 的示例先写目标再写源，源和目标内均用 `w:r/w:t`。正文要求两侧范围完整且相互匹配，禁止起点重号、同侧多个范围包围同一段文字。段落标记及行内的移出、移入都须位于相应的有效范围。XSD 未声明这些配对或覆盖条件。
- **位置**。四个标记经 `EG_RangeMarkupElements` 进入 `EG_RunLevelElts`。与四种行内修订一样，可经 `EG_ContentRunContent` 出现在段落的可选 `w:pPr` 之后，也可经 `EG_ContentBlockContent` 与段落、表格交错，直接出现在 `w:body` 的末节属性之前或 `w:tc` 的块级内容中。块级位置不改变修订容器内部的选择组。§17.13.5.21、§17.13.5.26 示例将起止标记置于段落外，§17.13.5.22、§17.13.5.25 示例置于段落内。
- **起点属性**。`CT_MoveBookmark` 经 `CT_Bookmark`、`CT_BookmarkRange` 继承 `CT_MarkupRange` 的属性。作者和日期类型同上。§17.13.5.24、§17.13.5.28 描述了省略作者和日期的情形，XSD 两者均必填。`w:colFirst`、`w:colLast` 是从零起的首末列号（`ST_DecimalNumber`）。正文要求成对出现，表外忽略这对值，XSD 各自可选。
- **相对位置**。`w:displacedByCustomXml`（`ST_DisplacedByCustomXml`）的 `next`、`prev` 分别指后方、前方的自定义 XML 标记。省略时锚点在该位置所有块级自定义 XML 标记之内，指定方向没有对应标记时忽略该属性。

### 段落标记、表格行与单元格

依据 Part 1 §17.13.5.1–§17.13.5.3、§17.13.5.12、§17.13.5.15、§17.13.5.17、§17.13.5.20–§17.13.5.21、§17.13.5.26 和两套附录 A.1，下列修订均无子内容。除 `w:cellMerge` 外，类型均为 `CT_TrackChange`。

| 位置 | 修订在属性中的顺序和基数 | 正文所指对象 |
| --- | --- | --- |
| `w:p/w:pPr/w:rPr` | `CT_ParaRPr` 开头的 `EG_ParaRPrTrackChanges` 依次为 `w:ins`、`w:del`、`w:moveFrom`、`w:moveTo`，各 `0..1`，先于基础字符属性 | 段落标记。删除段落标记使本段与下一段相接，不自动删除段内文字。段落移动也不自动标记段内文字 |
| `w:tr/w:trPr` | `CT_TrPrBase` 后依次为 `w:ins`、`w:del`，各 `0..1`，随后才是 `w:trPrChange` | 行本身。单元格及内容的修订独立标记 |
| `w:tc/w:tcPr` | `CT_TcPrBase` 后的 `EG_CellMarkupElements` 为 `0..1` 次选择，`w:cellIns`、`w:cellDel`、`w:cellMerge` 三选一，先于 `w:tcPrChange` | 单元格插入、删除或垂直合并状态改变 |

**正文内部不一致**。§17.13.5.20 标题和示例将段落标记上的 `w:ins` 解释为插入，首段却描述删除段落标记并与下段合并。

§17.13.5.3、§17.18.1 的 `CT_CellMergeTrackChange` 扩展 `CT_TrackChange`。可选的 `w:vMerge` 是修订后的状态，`w:vMergeOrig` 是原状态。两者均为 `ST_AnnotationVMerge`，`cont` 表示与上方单元格合并，`rest` 表示与上方拆开。正文规定省略原状态时按 `rest`，省略新状态时未提供新设置，两者都省略时可忽略该修订。XSD 未写默认值。普通单元格属性 `w:tcPr/w:vMerge/@w:val` 使用另一套枚举 `continue`、`restart`（§17.4.84、§17.18.57）。

### 属性变更与原属性快照

Part 1 §17.13.5.29–§17.13.5.34、§17.13.5.36–§17.13.5.37 将变更前的属性集或网格放在变更元素内，当前属性在外层。两套 XSD 中下表的变更元素在相应序列末尾，各 `0..1`。除 `w:tblGridChange` 只继承 `CT_Markup` 的必填 `w:id` 外，均继承 `CT_TrackChange` 的三个属性。旧属性元素自身不能再含同种变更元素。

| 变更元素与类型 | 在外层属性中的位置 | 内层快照及基数（Part 1） |
| --- | --- | --- |
| `w:pPrChange`（`CT_PPrChange`） | `CT_PPr` 中基础属性、可选 `w:rPr`、可选 `w:sectPr` 之后。`CT_PPrGeneral` 中直接跟在基础属性后 | `w:pPr`（`CT_PPrBase`）1 个，无段落标记属性和节属性，§17.3.1.25 |
| 段落标记 `w:rPrChange`（`CT_ParaRPrChange`） | `CT_ParaRPr` 中段落标记修订组、`0..*` 个 `EG_RPrBase` 之后 | `w:rPr`（`CT_ParaRPrOriginal`）1 个，仍允许段落标记修订组在基础字符属性前，§17.3.1.30 |
| 文本片段 `w:rPrChange`（`CT_RPrChange`） | `CT_RPr` 的 `EG_RPrContent` 中 `0..*` 个 `EG_RPrBase` 之后 | `w:rPr`（`CT_RPrOriginal`）1 个，仅基础字符属性，§17.3.2.27 |
| `w:tblPrChange`（`CT_TblPrChange`） | `CT_TblPrBase` 之后，基础序列止于可选 `w:tblDescription` | `w:tblPr`（`CT_TblPrBase`）1 个，§17.4.58 |
| `w:trPrChange`（`CT_TrPrChange`） | 行基础属性和可选 `w:ins`、`w:del` 之后 | `w:trPr`（`CT_TrPrBase`）1 个，不含行插入或删除，§17.4.82 |
| `w:tcPrChange`（`CT_TcPrChange`） | `CT_TcPrInner` 之后，包括可选的单元格修订组 | `w:tcPr`（`CT_TcPrInner`）1 个，仍允许单元格修订组，§17.4.70 |
| `w:sectPrChange`（`CT_SectPrChange`） | `CT_SectPr` 中页眉页脚引用和 `EG_SectPrContents` 之后 | `w:sectPr`（`CT_SectPrBase`）`0..1`，有节属性组和修订会话属性，无页眉页脚引用，§17.6.19 |
| `w:tblGridChange`（`CT_TblGridChange`） | `CT_TblGrid` 中全部 `w:gridCol` 之后 | `w:tblGrid`（`CT_TblGridBase`）1 个，内含 `0..*` 个 `w:gridCol`，§17.4.47 |

**正文、XSD 与产品说明的差异**。§17.13.5.32 描述由子元素给出变更前的完整节属性，XSD 允许省略整个子元素。[MS-OI29500 §2.1.348](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-oi29500/ab7b2013-909a-41d7-95d9-45a910802bd7) 记载 Word 相对于当前属性解释原节属性。§17.4.47 提到网格修订的作者和时间，§17.13.5.33 的属性表和 `CT_TblGridChange` 都只列编号。§17.4.82 标题为原行属性，首段又称单元格属性，§17.13.5.37 和 `CT_TrPrBase` 指向行属性。

两套 XSD 的修订结构相同，快照中的基础属性仍有变体差异。例如 Transitional 的单元格基础属性另有 `w:hMerge`，见[表格](./table.md)。`w:gridCol/@w:w` 为 `s:ST_TwipsMeasure`，下文无单位的整数宽度以 1/20 磅为单位（§17.4.16、§22.9.2.14）。

## Word for Mac 16.118.1（16.118.26121929，系统语言 zh-Hans-CN）实测

在 macOS 27.2.1（UTC+08:00）用[重存脚本](../../../.agents/skills/verify-ooxml-rule/scripts/word-roundtrip.sh)逐份打开 10 份合成输入的独立副本。均沿用[主文档最小包](./document.md)的三项结构，仅替换 `w:body` 内容，03 另切换为 Strict。无宏、外部关系或设置 Part。01–03 后台打开，04–10 使用 `--probe-dialogs --timeout 15`，每次探测后至少间隔 1 秒。01–08 均未检测到阻塞弹窗，路径匹配、可写，标记为已修改后原位保存并关闭。脚本读到 02 为 17 段，其余成功打开的副本各为 4 段。八份重存件新增的 `word/settings.xml` 均无 `w:trackRevisions`。

### XSD 对照

用 lxml 6.1.1（libxml2 2.14.6）校验各输入的 `word/document.xml`。第四版两套 XSD 中 `wml.xsd`、`shared-math.xsd` 对 XML 命名空间的导入未指定位置，校验时补入仅声明 `xml:space` 两个枚举值的来源。仅 05、06 未通过，分别报缺 `w:author`、`w:id`。另提取八份重存件的正文，去掉 `w14:paraId`、`w14:textId` 和 `w:rsid*` 属性，放回对应变体的最小主文档中校验。仅 05 仍报缺作者，此项未校验完整重存包。

以下为 **XSD 单独校验**，未另交 Word 打开。除注明外，两套结果相同。

- 在段落内将四种修订两两嵌套，外层编号 1、内层编号 2、作者均为 a，内层仅含 `w:r/w:t` 文字 Z。16 种组合均通过，包括未配范围的移动。单独将 01 的插入移到正文直属位置也通过。插入内只放 `w:r` 或 `w:moveFromRangeEnd` 通过，只放 `w:p`、`w:tbl`、`w:t`、`w:hyperlink`、`w:fldSimple` 或 `w:subDoc` 均未通过。普通段落内仅有 `w:r/w:delInstrText` 通过。
- 空插入带 `w:id="-1" w:author=""` 通过，带 `w:id="+1" w:author="a" w:date="2024-03-04T05:06:00"` 通过。仅有日期的 `2024-03-04` 或把 `w:id` 写成无前缀 `id` 均未通过。
- 源、目标起点各自单放在正文或段落内均通过，单加 `w:colFirst="1"` 也通过。分别去掉编号、名称、作者或日期均未通过。两种终点在编号外增加作者均未通过。
- 段落标记依次写四种修订再写 `w:b` 通过，同一行依次写插入和删除通过，同一单元格依次写插入和删除未通过。`w:cellMerge` 的两个状态属性分别改为 `cont`、`rest` 均通过，改为 `continue`、`restart` 均未通过。
- 02 直接换成 Strict 时，旧段落和旧表格的 `w:jc/@w:val="right"` 均不在其枚举内（§17.18.44–§17.18.45）。两套对照均将这两处改为 `center`。对上表八个位置逐一清空快照内部，均通过。删除快照元素仅 `w:sectPrChange` 通过。重复快照、重复变更元素、把变更元素移至已有属性之前、把同一变更再嵌入旧属性，均未通过。单给 `w:tblGridChange` 加作者或日期均未通过。

### 原生写出

**01 行内修订、删除域与两组移动**。以下为合成输入第一段，缩进只用于展示。下文所有未另说明的带作者修订均为 `w:author="a" w:date="2024-03-04T05:06:00Z"`，第一段的插入省略日期。

```xml
<w:p>
  <w:r><w:t>A</w:t></w:r>
  <w:ins w:id="1" w:author="a"><w:r><w:t>I</w:t></w:r></w:ins>
  <w:del w:id="2" w:author="a" w:date="2024-03-04T05:06:00Z">
    <w:r><w:delText>D</w:delText></w:r>
    <w:r><w:fldChar w:fldCharType="begin"/></w:r>
    <w:r><w:delInstrText xml:space="preserve"> PAGE </w:delInstrText></w:r>
    <w:r><w:fldChar w:fldCharType="separate"/></w:r>
    <w:r><w:delText>1</w:delText></w:r>
    <w:r><w:fldChar w:fldCharType="end"/></w:r>
  </w:del>
  <w:moveFromRangeStart w:id="3" w:author="a" w:date="2024-03-04T05:06:00Z" w:name="pair"/>
  <w:moveFrom w:id="4" w:author="a" w:date="2024-03-04T05:06:00Z"><w:r><w:t>M</w:t></w:r></w:moveFrom>
  <w:moveFromRangeEnd w:id="3"/>
  <w:r><w:t>X</w:t></w:r>
  <w:moveToRangeStart w:id="5" w:author="a" w:date="2024-03-04T05:06:00Z" w:name="pair"/>
  <w:moveTo w:id="6" w:author="a" w:date="2024-03-04T05:06:00Z"><w:r><w:t>M</w:t></w:r></w:moveTo>
  <w:moveToRangeEnd w:id="5"/>
</w:p>
```

其后依次为名为 `block` 的源范围、普通文字段落 Y、同名目标范围和 `<w:p/>`，无末节属性。两个范围的起止均为 `w:body` 直接子元素，各夹一个段落。源的范围编号为 7，段落先在 `w:pPr/w:rPr` 放空的 `w:moveFrom`（9），再在段落内用 `w:moveFrom`（8）包住 `w:r/w:t` 文字 B。目标对应改用 `moveTo` 一组元素，范围、段落标记、行内修订编号依次为 10、12、11。

重存后，第一段编号 1–6 依次变为 0–5，范围终点同步改号。插入仍无日期，删除区内六个片段、域代码两侧的空格及 `xml:space` 均保留。两组移动名称和文字均保留。`block` 的两个起点移到各自段落的 `w:pPr` 之后，两个终点仍直属正文。目标段落标记、范围、行内修订依次为 9、10、11。源的写回片段如下，省略段落和文本片段的会话及段落标识。

```xml
<w:p>
  <w:pPr><w:rPr><w:moveFrom w:id="6" w:author="a" w:date="2024-03-04T05:06:00Z"/></w:rPr></w:pPr>
  <w:moveFromRangeStart w:id="7" w:author="a" w:date="2024-03-04T05:06:00Z" w:name="block"/>
  <w:moveFrom w:id="8" w:author="a" w:date="2024-03-04T05:06:00Z"><w:r><w:t>B</w:t></w:r></w:moveFrom>
</w:p>
<w:moveFromRangeEnd w:id="7"/>
```

**03 Strict**。只将 01 的 `w`、`r` 及包根 `officeDocument` 关系类型切到 [Strict](./document.md)，主文档根加 `w:conformance="strict"`。重存保留这三处 URI 和该属性。去掉上述标识后，新增末节属性之前的正文与 01 重存结果相同，包括两处移入段落的起点和所有修订编号。

### 段落、表格与节属性重存

**02** 的正文依次为文字段落 P、Q，五行两列表格，空段落和末节属性。文字各用一个 `w:r/w:t`。下表括号内为本次 `w:id`，属性值按当前、原有的顺序列出。

| 位置 | 合成输入 | 重存观察 |
| --- | --- | --- |
| P 的 `w:pPr` | `w:jc` 为 `center`，接下行的 `w:rPr`，再接 `w:pPrChange`（22），旧 `w:pPr` 仅有 `w:jc` 为 `right` | `w:pPrChange`（3），保留两处对齐值 |
| P 的段落标记 | `w:del`（20）、`w:b`、`w:rPrChange`（21），旧 `w:rPr` 仅有 `w:i` | 当前删除（0）、变更（1），旧属性在 `w:i` 前新增删除（2） |
| P 的 `w:r/w:rPr` | `w:b`、`w:rPrChange`（23），旧 `w:rPr` 仅有 `w:i` | 变更（4），旧属性仍仅有 `w:i`。P、Q 仍分两段 |
| `w:tblPr` | `w:jc` 为 `center`，`w:tblPrChange`（24）内旧 `w:tblPr` 仅含 `w:jc` 为 `right` | 当前仍为 `center`，无 `w:tblPrChange`。第 3、4 行分别新增 `w:tblPrEx/w:tblPrExChange`（8、16），其中旧 `w:tblPrEx` 均含 `right` |
| `w:tblGrid` | 两个 `w:gridCol` 宽 2400、2400，`w:tblGridChange`（25）内旧网格宽 1800、3000 | 当前宽 169、173，变更（5）内旧网格宽 169、173、1458、3000。变更仍只有编号属性 |
| 末节 `w:sectPr` | `w:cols/@w:num="2"`，`w:sectPrChange`（33）内旧节仅含 `w:cols/@w:num="3"` | 变更（21），两处栏数保留。当前新增 `w:pgSz`、`w:pgMar` 及栏间距，旧节新增 `w:pgMar`，未写 `w:pgSz` |

输入各行在两格前均有 `w:trPr`，每格在一个文字段落前均有 `w:tcPr`，未列内容的属性容器为空。重存后的五行仍各有两格。

| 行与输入文字 | 合成输入 | 重存观察 |
| --- | --- | --- |
| 1，A、B | 行插入（26） | `w:trPr/w:ins`（6），两格仍为普通文字 |
| 2，C、D | 行删除（27） | `w:trPr/w:del`（7），两格仍为普通文字 |
| 3，E、F | 行有 `w:cantSplit`、`w:trPrChange`（28），旧行仅含 `w:tblHeader`。两格分别为 `w:cellIns`（29）、`w:cellDel`（30） | 行变更（9）保留，当前和旧行另有 `w:jc` 为 `center`、`right`。E、F 的单元格修订为 10、13，之后各新增 `w:tcPrChange`（11、14），旧属性再含 `w:cellIns`（12）、`w:cellDel`（15）。E 的旧属性还有 `w:gridSpan` 为 3 |
| 4，G、H | G 有 `<w:vMerge w:val="restart"/>`。H 的 `w:vAlign` 为 `center`，`w:tcPrChange`（31）内旧属性仅含 `w:vAlign` 为 `bottom` | 新增行变更（17），旧行含 `right`。G 保留合并起点，新增单元格变更（18），旧属性含跨度 3 和合并起点。H 的变更（19）保留两处垂直对齐值 |
| 5，空串、J | 首格依次为 `<w:vMerge/>`、`w:cellMerge`（32），新、旧状态为 `cont`、`rest` | 首格段落变空，合并修订（20）保留两个属性。J 仍在 |

以下两处重存片段分别对应段落标记和末行首格。

```xml
<w:rPr>
  <w:del w:id="0" w:author="a" w:date="2024-03-04T05:06:00Z"/>
  <w:b/>
  <w:rPrChange w:id="1" w:author="a" w:date="2024-03-04T05:06:00Z">
    <w:rPr><w:del w:id="2" w:author="a" w:date="2024-03-04T05:06:00Z"/><w:i/></w:rPr>
  </w:rPrChange>
</w:rPr>
```

```xml
<w:tcPr>
  <w:tcW w:w="0" w:type="auto"/>
  <w:vMerge/>
  <w:cellMerge w:id="20" w:author="a" w:date="2024-03-04T05:06:00Z" w:vMergeOrig="rest" w:vMerge="cont"/>
</w:tcPr>
```

**观察边界**。02 同时给出表、网格、行和单元格修订。旧网格列数的变化、表级变更消失和行内新增变更均为这份组合输入的读数，未分离各项改动的影响。

### 边界输入读取与重存

04–10 均从 01 独立改动，其他部分保持不变。

**04 嵌套插入**。在原插入的 I 之后追加作者 b 的插入（13，文字 N），再在外层插入末尾追加普通片段 Z。两套 XSD 均允许嵌套。[MS-OI29500 §2.1.334](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-oi29500/960dd701-8036-4eed-b52a-774caf7075d2) 记载 Word 不支持嵌套插入。本次重存得到同一段内两个相邻的插入标记，Z 位于两者之外，后续删除改为编号 2。

```xml
<w:ins w:id="0" w:author="a"><w:r><w:t>I</w:t></w:r></w:ins>
<w:ins w:id="1" w:author="b" w:date="2024-03-04T05:06:00Z"><w:r><w:t>N</w:t></w:r></w:ins>
<w:r><w:t>Z</w:t></w:r>
```

| 编号 | 合成输入的唯一改动 | 重存或弹窗观察 |
| --- | --- | --- |
| 05 | 去掉首个 `w:ins` 的 `w:author` | 写成 `<w:ins w:id="0"><w:r><w:t>I</w:t></w:r></w:ins>`，未补作者 |
| 06 | 去掉首个 `w:ins` 的 `w:id` | 写回 `w:id="0" w:author="a"`，仍包住 I |
| 07 | 清空插入内容，保留 `<w:ins w:id="1" w:author="a"/>` | 空插入消失，A 后紧接编号 0 的删除 |
| 08 | 将删除编号从 2 改为 1，与插入同号 | 插入、删除均保留，依次编号 0、1 |
| 09 | 仅将删除区内的 `<w:delText>D</w:delText>` 改为 `<w:t>D</w:t>` | 提示修复，拒绝后出现打开错误框 |
| 10 | 仅将删除区外的 `<w:t>A</w:t>` 改为 `<w:delText>A</w:delText>` | 提示修复，拒绝后出现打开错误框 |

**规范、产品说明与实测不一致**。05 的输入和重存片段均缺少 XSD 及上述产品说明要求的作者。06 缺编号，08 两条修订共用编号，均与正文的唯一标识要求不符。06、08 去掉会话及段落标识后，末节前正文均与 01 重存结果相同。01 本身也发生了重编号，不能由此区分常规重编号与对缺号、重号的专门处理。

09、10 各自提示“发现无法读取的内容。是否恢复此文档的内容?”，脚本选择“否(N)”，随后对打开错误框选择“确定”。每组两个框的文件名均与当次副本一致。两份均无文档读数或重存件。

## 未实测范围

未实测界面新建修订、非阻塞提示、同意修复、接受或拒绝修订、修订集合的对象模型读数、显示效果及分页。Strict 仅重存 03。未实测其他平台、时区及语言环境、其他 Part 中的修订、编号上下界及 `-1`、其他嵌套组合的 Word 写回、孤立或重叠移动范围、移动起点缺属性、错位的域代码、空节属性变更、单独的表格属性变更以及合并修订省略状态时的 Word 行为。
