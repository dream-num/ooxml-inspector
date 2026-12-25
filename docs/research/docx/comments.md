# WordprocessingML 批注、锚点与回复（`word/comments.xml` 及扩展 Part）

批注内容按十进制 `w:id` 与文档中的引用对应，回复关系使用批注**末段**的十六进制标识，另有独立的持久标识。Word for Mac 重存最小批注时补写了两份扩展 Part。在父子段落标识齐全的对照中，仅引用父批注时回复丢失，给回复追加正文引用后，两条批注及父子关系均保留。

## 规范

### Comments Part 与批注内容

[ECMA-376 第四版](https://ecma-international.org/publications-and-standards/standards/ecma-376/) Part 1 §11.3.2、Part 4 §9.1.2 规定，包内至多有两个 Comments Part，主文档和术语表文档各可通过隐式关系指向一个包内目标。按关系定位，文件名未固定。内容类型为 `application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml`。

| 项目 | Transitional | Strict |
| --- | --- | --- |
| 关系 `Type` | `http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments` | `http://purl.oclc.org/ooxml/officeDocument/relationships/comments` |
| 元素与属性命名空间 `w` | `http://schemas.openxmlformats.org/wordprocessingml/2006/main` | `http://purl.oclc.org/ooxml/wordprocessingml/main` |

依据 Part 1 §17.13.4.1–§17.13.4.6、§17.18.9–§17.18.10、§22.9.2.13，Part 1 附录 A.1、A.6.9 及 Part 4 附录 A.1、A.7.9，两套 XSD 的根 `w:comments`（`CT_Comments`）按序含 `0..*` 个 `w:comment`（`CT_Comment`）。后者经 `CT_TrackChange` 继承 `CT_Markup`。

| 属性 | XSD | 正文与实现说明 |
| --- | --- | --- |
| `w:id` | 必填，`ST_DecimalNumber`，底层 `xsd:integer` | 省略不合规。可带正负号，XSD 无非负限制。重复时只加载一条，未指定选哪条。未被有效引用的批注可忽略 |
| `w:author` | 必填，`s:ST_String` | **正文与 XSD 不一致**。§17.13.4.2 明述省略表示没有关联作者，§11.3.2 也有仅写 `w:id` 的示例。空字符串与省略是两种声明 |
| `w:date` | 可选，`ST_DateTime`，底层 `xsd:dateTime` | 省略表示没有日期信息。第四版 §17.13.4.2 示例未带时区，XSD 未要求尾随 `Z` |
| `w:initials` | 可选，`s:ST_String` | §17.13.4.2 在此属性下也写了省略时不关联作者，未规定如何与显式 `w:author` 协调。见下文基线 |

`CT_Comment` 的 `EG_BlockLevelElts` 为 `0..*`，允许空批注、段落和表格交错，也允许 `w:altChunk`。经 `EG_BlockLevelChunkElts`、`EG_ContentBlockContent` 可含块级 `w:customXml`、`w:sdt`、范围标记和修订等，表格单元格及块级内容控件内还可嵌套段落和表格。普通 `w:r` 和另一条 `w:comment` 均不能直接放入 `w:comment`。批注内的 `w:r/w:annotationRef`（`CT_Empty`）标示批注信息块，无 `w:id`，省略时允许在批注开头补入。

[MS-OI29500（2026-08-18）](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-oi29500/) §2.1.313、§2.1.532 记载 Word 限制作者最多 255 字符、首字母最多 9 字符，不支持批注内的修订，并把 `ST_DecimalNumber` 限定到 `xsd:int`。该文档还说明 Word 按用户时区存储 `w:date`，读取时忽略尾随 `Z`。这些实现说明与 XSD 的限制不同，不能由 `w:date` 的拼写推定相应的 UTC 值。

### 范围标记与引用的直接父元素

Part 1 §17.2.2、§17.3.1.22、§17.3.2.25、§17.4.65、§17.10.3–§17.10.4、§17.13.4.3–§17.13.4.5、§17.16.19、§17.16.22 及两套附录 A.1：

| 直接父元素 | 可出现的标记及 XSD 路径 |
| --- | --- |
| `w:body`、`w:tc`、`w:hdr`、`w:ftr` | `w:commentRangeStart`、`w:commentRangeEnd`。块级组经 `EG_ContentBlockContent` → `EG_RunLevelElts` → `EG_RangeMarkupElements`。正文中位于末节属性之前，单元格中位于可选的 `w:tcPr` 之后 |
| `w:p`、`w:hyperlink`、`w:fldSimple` | 同一对标记。`EG_PContent` → `EG_ContentRunContent` → `EG_RunLevelElts` → `EG_RangeMarkupElements`。在段落中位于可选的 `w:pPr` 之后，Transitional 简单域还允许在段落内容之前放一个 `w:fldData` |
| `w:r` | `w:commentReference` 经 `EG_RunInnerContent` 出现，位于可选的文本片段属性之后。范围起止标记不能直接放入 `w:r` |

起止均为 `CT_MarkupRange`，引用为 `CT_Markup`，三者均为空内容，必填 `w:id` 同上。起止另有可选的 `w:displacedByCustomXml`（§17.18.13，`next` 或 `prev`），省略时锚在块级自定义 XML 内。XSD 允许标记独立出现，不表达配对关系。

- **规范明确**。两端齐全时引用锚定同号范围，两端皆无时锚定引用位置。范围标记在当前故事中须有同号引用，引用须有同号批注。虽然批注内容复用相同的组，正文规定在批注故事中出现范围标记不合规，其中的 `w:commentReference` 可忽略。
- **正文内部不一致**。仅一端且有引用时，§17.13.4.3–§17.13.4.4 将该端视为单点，§17.13.4.5 却判为不合规。[MS-OI29500](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-oi29500/) §2.1.314–§2.1.316 说明 Word 取引用位置，并忽略页眉、页脚、文本框、脚注和尾注中的三种标记。§2.1.315 另称超过 32767 个批注范围时 Word 不打开文件。

### 现代批注扩展

[MS-DOCX（2026-08-18）](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-docx/) §2.1.2–§2.1.5 描述四份 Part 的用途。以下按 §2.2.4、§2.5、§2.6、§2.8–§2.10 和完整 XSD §5.1–§5.2、§5.4–§5.6 列出声明。前缀为示例，元素与属性均须匹配命名空间。

| 前缀 | 命名空间 | 声明 |
| --- | --- | --- |
| `w14` | `http://schemas.microsoft.com/office/word/2010/wordml` | `w:p` 上的 `w14:paraId`、`w14:textId` |
| `w15` | `http://schemas.microsoft.com/office/word/2012/wordml` | `w15:commentsEx`、`w15:people` |
| `w16cid` | `http://schemas.microsoft.com/office/word/2016/wordml/cid` | `w16cid:commentsIds` |
| `w16cex` | `http://schemas.microsoft.com/office/word/2018/wordml/cex` | `w16cex:commentsExtensible` |
| `w16` | `http://schemas.microsoft.com/office/word/2018/wordml` | 扩展列表类型及其子项 `w16:ext` |

标识类型 `ST_LongHexNumber`（Part 1 §17.18.50）为 4 字节 `xsd:hexBinary`，即 8 位十六进制，保留前导零。下列数值区间、唯一性和关联要求来自正文，XSD 的长度约束无法表达这些要求。开关 `ST_OnOff` 参见 Part 1 §22.9.2.7 及两套共享类型 XSD，Strict 为 `1/0/true/false`，Transitional 另含 `on/off`。扩展 XSD 导入的 `w12` 指向 2006 主命名空间，下面两项开关各有明确的省略语义。

| 条款及类型 | 局部结构、属性和关联要求 |
| --- | --- |
| §2.2.4、§2.6.2.3–§2.6.2.4 | `w:p`（也适用于 `w:tr`）可带 `w14:paraId` 与 `w14:textId`，使用时前缀须列入 `mc:Ignorable`。两者均为 `ST_LongHexNumber`，大于 0 且小于 `0x80000000`。段落标识在所属 Part 内唯一，`AlternateContent` 不同候选及回退分支之间例外。文本版本标识出现时必须同时给出段落标识 |
| §2.5.1.5、§2.5.3.1–§2.5.3.2，`CT_CommentsEx` | `w15:commentEx`（`CT_CommentEx`）`0..*`，无子元素。必填 `w15:paraId` 指向本批注末段，可选 `w15:paraIdParent` 指向所回复批注的末段，均为 `ST_LongHexNumber`。可选 `w15:done` 表示完成状态，类型为 `ST_OnOff`，默认 `0` |
| §2.8.1.1、§2.8.3.1–§2.8.3.2，`CT_CommentsIds` | `w16cid:commentId`（`CT_CommentId`）`0..*`，无子元素。`w16cid:paraId` 和 `w16cid:durableId` 均必填，均为 `ST_LongHexNumber`。前者指向批注末段，后者大于 0 且**小于** `0x7FFFFFFF` |
| §2.10.1.1、§2.10.3.1–§2.10.3.2，`CT_CommentsExtensible` | 先是 `w16cex:commentExtensible`（`CT_CommentExtensible`）`0..*`，再是 `w16cex:extLst` `0..1`。单条内也可有一个 `w16cex:extLst`。必填 `w16cex:durableId` 为上述持久标识。可选 `w16cex:dateUtc` 为 UTC 的 `ST_DateTime`。可选 `w16cex:intelligentPlaceholder` 为 `ST_OnOff`，默认假，为真表示待跟进事项，正文建议忽略批注内容。回复禁止出现该属性，即使显式为假 |
| §2.5.1.9、§2.5.3.4–§2.5.3.6，`CT_People` | `w15:person`（`CT_Person`）`0..*`。必填 `w15:author` 为 `ST_String`，须匹配至少一条批注或修订的作者。每人可有一个 `w15:presenceInfo`（`CT_PresenceInfo`），出现时必填 `w15:providerId` 和 `w15:userId`，均为 `xsd:string` |

§2.5.3.6 正文列出 `None`（作者名）、`AD`（目录安全标识或 Office 365 用户标识）及 `Windows Live`（有符号 64 位十进制标识），XSD 未限制为枚举。§2.9.3.1–§2.9.3.2 的 `CT_ExtensionList` 含 `0..*` 个 `w16:ext`，每项可带 `w16:uri`（`xsd:token`），含一个 `processContents="lax"` 的通配子元素。

## Word for Mac 16.118.1（16.118.26121929，系统语言 zh-Hans-CN）实测

共 14 份无宏、无外部关系的合成输入，按下文编号在同一 Word 会话中串行打开独立副本，核对路径、只读状态与段落数，标记为已修改后原位保存、关闭、解包比较。01–03 后台打开，04–14 前台探测弹窗，后者打开轮询限时 15 秒。01–11 均未检测到阻塞弹窗，可写并完成重存，除 04 读到 6 段外均为 1 段。12–14 均捕获修复提示，未取得文档读数或重存件。

### 原生写出

**01 最小批注**。以[主文档最小包](./document.md)的 Transitional 包根关系、主文档内容类型和 `w`、`r` 声明为基础。给 `/word/comments.xml` 增加内容类型覆盖项，在 `word/_rels/document.xml.rels` 增加唯一的 `rId1`，指向 `comments.xml`，关系类型如上。五项均为 UTF-8。主文档和批注根仅声明 `w`、`r`。输入分别如下，省略命名空间声明，缩进仅供阅读。

```xml
<w:document>
  <w:body>
    <w:p>
      <w:commentRangeStart w:id="0"/>
      <w:r><w:t>A</w:t></w:r>
      <w:commentRangeEnd w:id="0"/>
      <w:r><w:commentReference w:id="0"/></w:r>
    </w:p>
  </w:body>
</w:document>
```

```xml
<w:comments>
  <w:comment w:id="0" w:author="a"><w:p><w:r><w:t>C</w:t></w:r></w:p></w:comment>
</w:comments>
```

重存新增 `commentsExtended.xml` 和 `commentsIds.xml`，未写 `commentsExtensible.xml` 或 `people.xml`。以下按顺序摘录正文段落及三份批注 XML，除 XML 声明、根命名空间声明和排版空白外保留本次写出的属性和内容。主文档根的 `mc:Ignorable` 同批注根。标识值和样式名仅为本次读数。

```xml
<w:p w14:paraId="747BF6F7" w14:textId="77777777" w:rsidR="008F22FC" w:rsidRDefault="003A6953">
  <w:commentRangeStart w:id="0"/>
  <w:r><w:t>A</w:t></w:r>
  <w:commentRangeEnd w:id="0"/>
  <w:r>
    <w:rPr><w:rStyle w:val="a5"/><w:sz w:val="22"/><w:szCs w:val="24"/></w:rPr>
    <w:commentReference w:id="0"/>
  </w:r>
</w:p>
```

```xml
<w:comments mc:Ignorable="w14 w15 w16se w16cid w16 w16cex w16sdtdh w16sdtfl w16du wp14">
  <w:comment w:id="0" w:author="a" w:initials="">
    <w:p w14:paraId="52BE6993" w14:textId="77777777" w:rsidR="008F22FC" w:rsidRDefault="00173666">
      <w:r><w:rPr><w:rStyle w:val="a5"/></w:rPr><w:annotationRef/></w:r>
      <w:r w:rsidR="003A6953"><w:t>C</w:t></w:r>
    </w:p>
  </w:comment>
</w:comments>
```

```xml
<w15:commentsEx mc:Ignorable="w14 w15 w16se w16cid w16 w16cex w16sdtdh w16sdtfl w16du wp14">
  <w15:commentEx w15:paraId="52BE6993" w15:done="0"/>
</w15:commentsEx>
```

```xml
<w16cid:commentsIds mc:Ignorable="w14 w15 w16se w16cid w16 w16cex w16sdtdh w16sdtfl w16du wp14">
  <w16cid:commentId w16cid:paraId="52BE6993" w16cid:durableId="75678CB0"/>
</w16cid:commentsIds>
```

**关系与内容类型实测**。下表汇总 01–03 的重存结果。[MS-DOCX] §2.1.2–§2.1.5 未列出完整关系与内容类型表。关系均出自主文档，目标相对 `word/`。各内容类型均为 `application/vnd.openxmlformats-officedocument.wordprocessingml.` 后接表中后缀。01 的 `comments.xml` 关系为 `rId4`，两个新增关系依次为 `rId5`、`rId6`。

| 目标 | 关系 `Type` | 内容类型后缀 |
| --- | --- | --- |
| `commentsExtended.xml` | `http://schemas.microsoft.com/office/2011/relationships/commentsExtended` | `commentsExtended+xml` |
| `commentsIds.xml` | `http://schemas.microsoft.com/office/2016/09/relationships/commentsIds` | `commentsIds+xml` |
| `commentsExtensible.xml` | `http://schemas.microsoft.com/office/2018/08/relationships/commentsExtensible` | `commentsExtensible+xml` |
| `people.xml` | `http://schemas.microsoft.com/office/2011/relationships/people` | `people+xml` |

### 回复与完成状态

**02–03 共用输入**。在 01 的批注根加 `mc:Ignorable="w14"`，声明上述 `w14` 及指向 `http://schemas.openxmlformats.org/markup-compatibility/2006` 的 `mc`。以下两条批注各有一个文字段落，均设 `w14:textId="77777777"`。按上表顺序增加四份 Part、覆盖项及主文档关系 `rId2` 至 `rId5`，各根仅声明自身前缀。按表中行序写入各 Part，未列出的属性和子元素省略。

| 批注 | `w14:paraId` 和对应的 `w15:paraId`、`w16cid:paraId` | `w15:commentEx` 其余属性 | 两份扩展共用的 `durableId` | `w16cex:commentExtensible` 其余属性 |
| --- | --- | --- | --- | --- |
| `w:id="0"`，作者 a，文字 C，`w:initials="A"`，`w:date="2025-01-02T11:04:00Z"` | `11111111` | `w15:done="1"` | `12345678` | `w16cex:dateUtc="2025-01-02T03:04:00Z"`、`w16cex:intelligentPlaceholder="0"` |
| `w:id="1"`，作者 b，文字 D | `22222222` | `w15:paraIdParent="11111111"`，省略 `w15:done` | `23456789` | `w16cex:dateUtc="2025-01-02T03:05:00Z"` |

`w15:people` 的两个子元素为 `<w15:person w15:author="a"><w15:presenceInfo w15:providerId="None" w15:userId="a"/></w15:person>` 和 `<w15:person w15:author="b"/>`。

| 编号 | 正文输入 | 重存观察 |
| --- | --- | --- |
| 02 | 沿用 01，仅引用 0 | 仅余 C，三份批注扩展也只余父项，`w15:done="1"`。未写 D 或 `w15:paraIdParent` |
| 03 | 仅在 02 的引用之后追加 `<w:r><w:commentReference w:id="1"/></w:r>`，不给回复写范围 | C、D 均保留。正文依次为起点 0、起点 1、A、终点 0、引用 0、终点 1、引用 1。两条的段落标识、持久标识、UTC 日期均保留。回复补出 `w15:done="1"` |

两份重存件均保留父批注的日期、首字母及作者，省略父项的 `intelligentPlaceholder="0"`。人员表均仅保留 a 及原有联系方式，03 中 b 仍是 D 的作者。03 的 `w15:commentsEx` 子元素实录如下。

```xml
<w15:commentEx w15:paraId="11111111" w15:done="1"/>
<w15:commentEx w15:paraId="22222222" w15:paraIdParent="11111111" w15:done="1"/>
```

### 边界输入读取与重存

以下除 11、13 以 03 为母本外，均从 01 独立改动。文字段落沿用 01 的单个 `w:r/w:t`。新增批注作者均为 a。12–14 均先提示“发现无法读取的内容。是否恢复此文档的内容?”，脚本选“否(N)”后出现打开错误框，再选“确定”。未同意修复，未观察修复后内容。

| 编号 | 合成输入 | 重存或弹窗观察 |
| --- | --- | --- |
| 04 | 正文及单元格各含一组块级起止与引用，批注内另有表格，结构见下 | 两处起点均移到文字段落开头，终点仍分别直属 `w:body`、`w:tc`，引用仍在下一段。批注表格保留 |
| 05 | 正文超链接和简单域内各一组，页眉、页脚各一组，结构见下 | 超链接内保留 0。简单域转为复杂域，分隔符与结束符间保留结果及整组标记，3 改为 1。页眉页脚仅余文字段和空段，H、F 两条批注均消失 |
| 06 | 主文档、批注均切换到 Strict 的 `w`、`r`，根关系及批注关系均为 Strict，主文档设 `w:conformance="strict"` | 两份 XML 的 `w`、主文档属性及两条 Strict 关系保留。三种标记、C 和新增的 `w:annotationRef` 均在。`commentsExtended`、`commentsIds` 和 `people` 仍用上表 Microsoft 关系 |
| 07 | 仅删 `w:comment/@w:author` | 保留 C，写出 `w:author="" w:initials=""`，未写人员表 |
| 08 | 追加同为 `w:id="0"` 的批注 D | 仅余第一条 C 和一组对应的扩展记录。一次读数不能确定所有重复项的选取次序 |
| 09 | 改为 `<w:comment w:id="0" w:author="a"/>` | 补一个段落，段落样式 `a3`，内有样式 `a5` 的 `w:annotationRef`，无 `w:t`。两份标识相关扩展均用新段落的 `3E677A5C` |
| 10 | 仅删 `w:commentRangeEnd`，起点仍在 A 前 | 写成 A、起点 0、终点 0、引用 0。起止紧邻，位置符合 [MS-OI29500] 的引用位置说明 |
| 11 | 仅将 03 第一条 `w15:paraId` 改为无对应段落的 `33333333`，回复的 `paraIdParent` 不变 | 两条均在，首项改回 `11111111`，父子指向保留，双方 `done` 均为 `0`。两个持久标识未变 |
| 12 | 仅把批注的 `w:id` 从 0 改为 7，正文起止和引用仍为 0 | 修复弹窗。两份 XML 分开看均有合法整数，同号批注不存在 |
| 13 | 仅将 03 第一条 `w15:paraId` 改为 `ZZZZZZZZ` | 修复弹窗。与 11 同为找不到对应段落，另违反十六进制词法 |
| 14 | 仅删 `w:comment/@w:id`，保留 `w:author="a"` 和正文引用 | 修复弹窗。此输入同时缺少必填属性和可匹配的编号，未分离 Word 内部报错原因 |

**04 结构**。正文直接放起点 0、段落 A、终点 0、仅含引用 0 的段落、单格表、空段落。单元格直接放起点 1、段落 B、终点 1、仅含引用 1 的段落。批注 0 依次含段落 C、单格表（段落 T）和段落 E，批注 1 仅含段落 D。两表均用空 `w:tblPr`、一列 `w:gridCol w:w="2400"`、一行一格。重存 C、T、E 段落标识分别为 `15FC01C8`、`7FDD1976`、`4C72FEBC`，对应的 `commentEx` 和 `commentId` 均取 E 的 `4C72FEBC`。

**05 结构**。正文同一段内依次为 `<w:hyperlink w:anchor="_top">` 和 `<w:fldSimple w:instr=" PAGE " w:fldLock="1">`，各自包含 01 的起点、文字、终点、引用序列，分别用编号 0、3 和文字 A、1。末节通过默认页眉、页脚关系引用 `header1.xml`、`footer1.xml`。两根均沿用 04 的块级四项序列，分别用编号 1、2 和文字 hdr、ftr。批注 0–3 依次写 C、H、F、D。

**需维护者确认的边界**。03 与 11 都省略回复的 `done`，重存值却随父项匹配情况变化，不能据此把省略一律当作显式 `0` 或 `1`。01 未生成 `people.xml`，02 引入 a 的联系方式后，04–06、08–10 虽未提供人员表也写出了同一组 `None`、`a`。未隔离会话状态，无法确定来源，也无法据此断定 Word 总会为批注生成该 Part。

### 单 Part 校验建议

| 证据边界 | 建议 |
| --- | --- |
| 规范明确允许，或 Word 实际写出 | 保留空批注、块顺序、锚点所在层级及每个可选声明。区分省略、空字符串和显式开关，不复制重存时补出的段落、编号或属性 |
| 第 2 级，规范宽严不一 | 缺 `w:author` 按 §17.13.4.2 的省略语义保留，不记缺属性诊断（07）。单边范围（10）及页眉页脚的标记（05）按允许的结构读取。重复编号（08）有正文加载规则，XSD 无唯一键，保留各条及其顺序，不按 Word 的重存结果去重 |
| 第 3 级，明确违规却静默打开 | 本组未发现需要新增非致命诊断的局部违规。07 有明确的正文依据，09 和省略 `done` 均为 XSD 允许，11 的问题需查另一份 Part |
| 第 4 级，局部违规且触发修复 | 缺批注 `w:id`（14）和 `w15:commentEx/@w15:paraId` 为非十六进制（13）建议立即报错。证据仅覆盖表中位置 |
| 跨 Part 一致性 | 12 属于文档级修复现象，不据此拒收单个 Part。段落标识是否存在、批注是否被引用、作者是否匹配及回复是否带占位属性，均须对照其他 Part，不能作为单 Part 词法或结构错误 |

## 未实测范围

未实测界面原生新建、回复或解决批注、非阻塞提示、界面锚定位置、同意修复后的内容、批注对象模型读数、独立会话及其他时区、Windows 版和网页版 Word。Strict 仅测 06，未测 Strict 回复输入或混用关系。未实测术语表、脚注尾注、文本框、批注内修订及嵌套内容控件、仅有终点、标记自身缺编号、缺必填扩展属性、标识数值上下界、超长作者或首字母、超量范围、`on/off`、占位属性为真、其他身份提供方及私有扩展的往返。
