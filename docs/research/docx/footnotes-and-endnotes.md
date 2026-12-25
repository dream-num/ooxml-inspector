# WordprocessingML 脚注与尾注（`word/footnotes.xml`、`word/endnotes.xml`）

正文中的 `w:footnoteReference`、`w:endnoteReference` 用 `w:id` 指向注项，注内的 `w:footnoteRef`、`w:endnoteRef` 本身没有 ID。特殊注项由 `w:type` 区分，规范未固定其编号。Word for Mac 重存仅含普通注项和文字的输入时，补出了编号为 `-1`、`0` 的两类分隔项及设置引用，未补普通注内的编号标记。

## 规范

### Part、关系与命名空间

[ECMA-376 第四版](https://ecma-international.org/publications-and-standards/standards/ecma-376/) Part 1 §11.3.4、§11.3.7 和 Part 4 §9.1.4、§9.1.7 规定，包内至多有两个 Footnotes Part 和两个 Endnotes Part。主文档和术语表文档各可通过隐式关系指向每类的一个包内目标（`TargetMode` 为 `Internal`）。文件名未固定。两种变体使用相同的内容类型。

| 项目 | 脚注 | 尾注 |
| --- | --- | --- |
| 内容类型 | `application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml` | `application/vnd.openxmlformats-officedocument.wordprocessingml.endnotes+xml` |
| Transitional 关系 `Type` | `http://schemas.openxmlformats.org/officeDocument/2006/relationships/footnotes` | `http://schemas.openxmlformats.org/officeDocument/2006/relationships/endnotes` |
| Strict 关系 `Type` | `http://purl.oclc.org/ooxml/officeDocument/relationships/footnotes` | `http://purl.oclc.org/ooxml/officeDocument/relationships/endnotes` |
| 根元素与类型 | `w:footnotes`（`CT_Footnotes`） | `w:endnotes`（`CT_Endnotes`） |
| 根下直接子元素 | `w:footnote`，`0..*` | `w:endnote`，`0..*` |

下文 `w` 在 Transitional 中指 `http://schemas.openxmlformats.org/wordprocessingml/2006/main`，在 Strict 中指 `http://purl.oclc.org/ooxml/wordprocessingml/main`。两套 XSD 均限定元素和局部属性的命名空间。注项 ID 是 `w:id`，主文档与脚注、尾注 Part 的关系 ID 则在关系文件中声明。

### 注项的标识、类型与块级内容

依据 Part 1 §17.11.2、§17.11.8、§17.11.10、§17.11.15、§17.18.10、§17.18.33 及 Part 1、Part 4 附录 A.1，两类注项共用 `CT_FtnEdn`。

- **标识**。`w:id` 为 `ST_DecimalNumber`，底层 `xsd:integer`，允许正负号和零，无非负约束。正文分别禁止两条脚注同号、两条尾注同号，未禁止脚注与尾注同号。两套 XSD 都要求该属性，未声明集合内的唯一性约束。**正文与 XSD 不一致**。§17.11.2、§17.11.10 还描述了省略时该注项没有 ID 的情形。
- **类型**。`w:type` 可选，`ST_FtnEdn` 只有四个值。正文规定省略按 `normal` 解释，XSD 未写 `default`。只有 `normal` 可以被主文档正文的注引用指向。`separator` 分隔正文和本页注释，`continuationSeparator` 分隔正文和从前页接续的注释，`continuationNotice` 在本页底部提示注释延续到下页。
- **编号示例**。§17.11.8、§17.11.15 依次用 `0`、`1`、`2` 表示两种分隔项和普通项，§17.11.10 又示范了 `w:type="normal" w:id="0"`。资料性附录 L.1.12.4 的续页提示用 `3`。这些条款没有将 `-1`、`0`、`1` 保留给特定类型，也没有规定重存时如何重排 ID。
- **内容**。`CT_FtnEdn` 引用 `EG_BlockLevelElts` 的基数为 `1..*`，但组内 `EG_BlockLevelChunkElts` 和 `w:altChunk` 两个分支均允许零次，故空子序列也能匹配。经 `EG_ContentBlockContent` 可放交错的段落、表格、块级 `w:customXml`、`w:sdt`、范围标记和修订等。普通 `w:r` 不能直接放在注项下。XSD 没有按 `w:type` 要求特定段落或标记。

**正文、资料性说明与 XSD 的差异**。§11.3.4、§11.3.7 描述的注项包含注释文字和对应的 `Ref`。资料性附录 L.1.12.3–L.1.12.5 还分别描述了普通项、分隔项与续页分隔项中的对应标记，续页提示示例使用 `w:r/w:t`。两套 XSD 都没有 `w:continuationNotice` 这一行内元素。下文 02、07 的普通项没有 `Ref`，重存后仍没有。

### 文本片段中的引用与标记

Part 1 §17.3.2.25、§17.10.3–§17.10.4、§17.11.1、§17.11.6–§17.11.7、§17.11.13–§17.11.14、§17.11.23、§17.13.4.2 及两套附录 A.1 中，主文档、页眉、页脚、批注和注项内的普通 `w:r` 均复用 `CT_R`。可选的 `w:rPr` 之后是 `0..*` 个 `EG_RunInnerContent`。下列六个元素均可作为其分支，与 `w:t` 等同级。

| `w:r` 的直接子元素 | 声明与正文约束 |
| --- | --- |
| `w:footnoteReference`、`w:endnoteReference` | `CT_FtnEdnRef`，空内容。必填 `w:id`（`ST_DecimalNumber`），可选 `w:customMarkFollows`（`s:ST_OnOff`）。相应 Part 中无同号注项，或在脚注、尾注内出现任一种引用，正文均判为不合规 |
| `w:footnoteRef`、`w:endnoteRef` | `CT_Empty`，无属性和内容。表示注内自动编号标记。在对应注项之外出现时，正文允许忽略 |
| `w:separator`、`w:continuationSeparator` | `CT_Empty`，无属性和内容。分别表示占正文部分宽度、整个宽度的横线。§17.11.23、§17.11.1 将相应分隔项描述为典型使用位置 |

**名称差异**。§17.11.2、§17.11.10 的 `id` 说明提到用 `footnoteRef` 或 `endnoteRef` 匹配。两者均无 `id`，同条示例和 §17.11.7、§17.11.14 中带编号的是 `Reference`。[MS-OI29500 §2.1.304](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-oi29500/d5931152-c596-463d-931e-db02b303844b) 也明确 Word 通过 `Reference` 匹配。[§2.1.305](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-oi29500/d399b2b6-68ad-4c7f-aba0-0d1b77a5aa60) 记载 Word 忽略批注和文本框中的 `w:footnoteReference`。页眉、页脚和批注的两种引用重存结果见 06。

`w:customMarkFollows` 为真时抑制该项自动编号，该项不递增编号序列。省略时不跳过该项。标记文字可以出现在引用之后，`CT_FtnEdnRef` 自身不含文本，XSD 未限定后继文字的长度。依据 Part 1 §22.9.2.7、附录 A.6.9 和 Part 4 附录 A.7.9，Strict 允许 `true`、`false`、`1`、`0`，Transitional 另允许 `on`、`off`。

### 文档设置与节属性

依据 Part 1 §17.6.17–§17.6.18、§17.11.3–§17.11.5、§17.11.9、§17.11.11–§17.11.12、§17.15.1.78 和两套附录 A.1，两处均先 `w:footnotePr` 后 `w:endnotePr`，各 `0..1`，容器可空。

| 位置 | 类型与顺序 |
| --- | --- |
| `w:settings` | `CT_FtnDocProps`、`CT_EdnDocProps`。位于 `w:updateFields` 之后、`w:compat` 之前。Transitional 在 `w:updateFields` 与两项之间还允许 `w:hdrShapeDefaults` |
| `w:sectPr` | `CT_FtnProps`、`CT_EdnProps`。位于页眉页脚引用之后、`w:type` 之前，居 `EG_SectPrContents` 之首。节属性覆盖文档级属性，整项省略时沿用文档级属性。`w:pos` 另有专条，见下 |

四个容器均按下表顺序声明子元素，各 `0..1`，一旦出现都要求 `w:val`。末两项属于 `EG_FtnEdnNumProps`。省略说明来自 Part 1 §17.11.17–§17.11.22，值域见 §17.18.10、§17.18.22、§17.18.34、§17.18.59、§17.18.74、§22.9.2.13。

| 子元素 | 类型与取值 | 正文的省略说明 |
| --- | --- | --- |
| `w:pos` | 脚注为 `CT_FtnPos`，`ST_FtnPos` 允许 `pageBottom`、`beneathText`、`sectEnd`、`docEnd`。尾注为 `CT_EdnPos`，`ST_EdnPos` 只允许 `sectEnd`、`docEnd` | 文档级脚注在页底，尾注在文末 |
| `w:numFmt` | `CT_NumFmt`，`ST_NumberFormat` 在两套 XSD 均为 63 个枚举值，含 `decimal`、`lowerRoman`、`upperLetter`、`custom` 等。另有可选 `w:format`（`s:ST_String`），自定义格式采用 XSLT `format` 语法 | 脚注、尾注均为 `decimal` |
| `w:numStart` | `CT_DecimalNumber`，`ST_DecimalNumber`。起始值用十进制整数表示，重启时也用此值 | `1` |
| `w:numRestart` | `CT_NumRestart`，`ST_RestartNumber` 允许 `continuous`、`eachSect`、`eachPage` | `continuous` |

**仅文档级的特殊项列表**。两种文档级类型分别扩展相应节级类型，在上述序列之后追加 `0..3` 个 `w:footnote` 或 `w:endnote`。此处为 `CT_FtnEdnSepRef`，只有必填的 `w:id`（`ST_DecimalNumber`），无 `w:type` 和子内容。§17.11.3、§17.11.9 规定非普通项须列入对应列表才会加载，文档所需的特殊项未列入时不合规。XSD 未在列表中限定各编号对应的类型。[MS-OI29500 §2.1.301](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-oi29500/35d669a8-a0a0-4176-acf2-6f206cac5d4d) 在特殊尾注列表条款下记载 Word 的注项 ID 范围为 `-2147483648` 至 `32767`。

**正文内部不一致**。§17.11.21–§17.11.22 明述忽略节级 `w:pos`，但 §17.11.11 和 §17.11.21 的示例使用节级 `beneathText` 指定位置。§17.11.4 示例称 `sectEnd` 为尾注默认位置，§17.11.22 的省略说明却是文末，该条还有一处把示例的 `sectEnd` 写作 `endSect`。两套 XSD 都允许节级 `w:pos`，枚举中均无 `endSect`。§17.11.17–§17.11.18 提到的 `suppressRef` 也未出现在 `CT_FtnEdnRef` 中。

[Microsoft 的 Mac 版 Word 说明](https://support.microsoft.com/en-us/word/add-footnotes-and-endnotes-in-word-for-mac)列出整篇或当前节的设置范围及按节重新编号选项。[MS-OI29500 §2.1.541](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-oi29500/22bdb755-e0c9-48d2-8292-9d5fac2c9a7b) 记载 Word 的脚注位置不支持 `docEnd`，将 `sectEnd` 按 `beneathText` 处理。[§2.1.308](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-oi29500/3d4f2605-895d-43f7-9d2a-e695b1062787) 记载 Word 使用 `xsd:unsignedShort` 表示 `numStart` 的值。这些产品说明与下文实测范围分开。

## Word for Mac 16.118.1（16.118.26121929，系统语言 zh-Hans-CN）实测

共 12 份无宏、无外部关系的合成输入。用[重存脚本](../../../.agents/skills/verify-ooxml-rule/scripts/word-roundtrip.sh)逐份打开独立副本。01、03–05 后台打开，02、06–12 前台探测弹窗，后者打开轮询限时 15 秒。01–08 均未检测到阻塞弹窗，路径匹配、可写、正文 1 段。标记为已修改后原位保存、关闭，解包对比。09–12 的弹窗归属见下。

另用 lxml 6.1.1（libxml2 2.14.6）逐份校验输入的 WordprocessingML Part。第四版两套 XSD 的 XML 命名空间导入未指定位置，校验时为 `wml.xsd` 和 `shared-math.xsd` 补入仅声明 `xml:space`（`default`、`preserve`）的导入来源。仅 09、10、12 分别报必填属性缺失、必填属性缺失、枚举不符。另在两种命名空间下分别构造只含一条 `w:id="1"` 的脚注或尾注，空内容与仅有 `<w:p/>` 均通过，仅有 `<w:r/>` 均未通过。

以 01 和 04 为母本另做两组 **XSD 单独校验**，未交给 Word 打开。把设置中的脚注列表换成从 0 起连续编号的 0 至 4 项，两套 XSD 均接受 0 至 3 项，拒绝 4 项。把同样的列表放在新增的末节 `w:footnotePr` 内，两套均仅接受 0 项。单独给正文脚注引用增加 `w:customMarkFollows` 时，两套均接受 `1`、`0`、`true`、`false`，均拒绝 `yes`，只有 Transitional 接受 `on`、`off`。

### 原生写出

**01 显式分隔项**。沿用[主文档最小包](./document.md)的 Transitional 包根关系、内容类型和命名空间。新增三份 Part 及内容类型覆盖项，`word/_rels/document.xml.rels` 中 `rId1`、`rId2`、`rId3` 依次指向 `footnotes.xml`、`endnotes.xml`、`settings.xml`。设置关系类型为 `r` 命名空间 URI 后接 `/settings`，内容类型为 `application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml`。四份业务 XML 的根仅声明 `w`、`r`，均为 UTF-8。

输入主文档的 `w:body` 只有下列段落，输入段落自身不带属性。两份注释 XML 的输入即下列重存片段去掉 `mc:Ignorable` 和段落上的全部属性。`w:settings` 输入只含下列两组设置。以下按本次重存顺序摘录各 Part 的相关 XML，省略根命名空间声明，缩进仅供阅读，段落和修订标识为本次读数。主文档补写的末节属性中没有 `w:footnotePr` 或 `w:endnotePr`。

```xml
<w:p w14:paraId="35A2EDC9" w14:textId="77777777" w:rsidR="001D02C8" w:rsidRDefault="002C72F1">
  <w:r>
    <w:t>A</w:t>
  </w:r>
  <w:r>
    <w:footnoteReference w:id="1"/>
  </w:r>
  <w:r>
    <w:endnoteReference w:id="1"/>
  </w:r>
</w:p>
```

```xml
<w:footnotes mc:Ignorable="w14 w15 w16se w16cid w16 w16cex w16sdtdh w16sdtfl w16du wp14">
  <w:footnote w:type="separator" w:id="-1">
    <w:p w14:paraId="628A0D34" w14:textId="77777777" w:rsidR="002C72F1" w:rsidRDefault="002C72F1">
      <w:r>
        <w:separator/>
      </w:r>
    </w:p>
  </w:footnote>
  <w:footnote w:type="continuationSeparator" w:id="0">
    <w:p w14:paraId="018D0320" w14:textId="77777777" w:rsidR="002C72F1" w:rsidRDefault="002C72F1">
      <w:r>
        <w:continuationSeparator/>
      </w:r>
    </w:p>
  </w:footnote>
  <w:footnote w:id="1">
    <w:p w14:paraId="193551E1" w14:textId="77777777" w:rsidR="001D02C8" w:rsidRDefault="002C72F1">
      <w:r>
        <w:footnoteRef/>
      </w:r>
      <w:r>
        <w:t>F</w:t>
      </w:r>
    </w:p>
  </w:footnote>
</w:footnotes>
```

```xml
<w:endnotes mc:Ignorable="w14 w15 w16se w16cid w16 w16cex w16sdtdh w16sdtfl w16du wp14">
  <w:endnote w:type="separator" w:id="-1">
    <w:p w14:paraId="164E967D" w14:textId="77777777" w:rsidR="002C72F1" w:rsidRDefault="002C72F1">
      <w:r>
        <w:separator/>
      </w:r>
    </w:p>
  </w:endnote>
  <w:endnote w:type="continuationSeparator" w:id="0">
    <w:p w14:paraId="1263E1F2" w14:textId="77777777" w:rsidR="002C72F1" w:rsidRDefault="002C72F1">
      <w:r>
        <w:continuationSeparator/>
      </w:r>
    </w:p>
  </w:endnote>
  <w:endnote w:id="1">
    <w:p w14:paraId="74BCF050" w14:textId="77777777" w:rsidR="001D02C8" w:rsidRDefault="002C72F1">
      <w:r>
        <w:endnoteRef/>
      </w:r>
      <w:r>
        <w:t>E</w:t>
      </w:r>
    </w:p>
  </w:endnote>
</w:endnotes>
```

```xml
<w:footnotePr>
  <w:footnote w:id="-1"/>
  <w:footnote w:id="0"/>
</w:footnotePr>
<w:endnotePr>
  <w:endnote w:id="-1"/>
  <w:endnote w:id="0"/>
</w:endnotePr>
```

**02 省略分隔项、设置和注内标记**。从 01 删除两份注释 XML 中的全部特殊项、普通项首个含 `Ref` 的 `w:r`，以及整个设置 Part、关系和覆盖项。正文引用不变。Word 新增 `settings.xml`，其中两组设置与 01 的摘录一致。在两份注释 XML 中均先补 `separator`（`-1`）和 `continuationSeparator`（`0`），再写普通项（`1`）。与 01 不同，四个新增分隔段均在 `w:r` 前带有以下段落属性。

```xml
<w:pPr><w:spacing w:after="0" w:line="240" w:lineRule="auto"/></w:pPr>
```

普通脚注段落只有 `<w:r><w:t>F</w:t></w:r>`，普通尾注段落只有 `<w:r><w:t>E</w:t></w:r>`。正文两处 `Reference` 仍为 `1`，注内均未新增 `Ref`。01、02 都没有写出 `continuationNotice`。

### 自定义标记、表格与节属性

**03** 在 01 的两个正文引用上分别加 `w:customMarkFollows="1"`，紧随引用在同一 `w:r` 内加 `w:t`，脚注为 `*`，尾注为 `#`。注内将原 `Ref` 换成相同标记的 `w:t`，保留后面的独立文字片段。脚注段落后追加单格表和 `<w:p/>`。表格含空 `w:tblPr`、一列 `<w:gridCol w:w="2400"/>`、一行一格，格内仅有文字段落 T。

在正文末尾增加 `w:sectPr`，内容为下列两组属性。重存保留这两组属性，后接页面设置。

```xml
<w:footnotePr>
  <w:pos w:val="beneathText"/>
  <w:numFmt w:val="upperRoman"/>
  <w:numStart w:val="3"/>
  <w:numRestart w:val="eachPage"/>
</w:footnotePr>
<w:endnotePr>
  <w:pos w:val="sectEnd"/>
  <w:numFmt w:val="upperLetter"/>
  <w:numStart w:val="5"/>
  <w:numRestart w:val="eachSect"/>
</w:endnotePr>
```

`settings.xml` 输入仍只有 01 的两组特殊项引用。重存时脚注列表前新增与节级相同的四项，尾注列表前新增相同的 `numFmt`、`numStart`、`numRestart`，未写尾注 `pos`。正文的两个片段写成以下形式。

```xml
<w:r><w:footnoteReference w:customMarkFollows="1" w:id="1"/><w:t>*</w:t></w:r>
<w:r><w:endnoteReference w:customMarkFollows="1" w:id="1"/><w:t>#</w:t></w:r>
```

注内两段各合并为一个文字片段，分别写 `<w:t>*F</w:t>`、`<w:t>#E</w:t>`，均无 `Ref`。脚注仍按段落、表格、空段落排列，表格仍有 T，`w:gridCol/@w:w` 改为 `134`，增加 `<w:tblW w:w="0" w:type="auto"/>` 和 `<w:tcW w:w="0" w:type="auto"/>` 等属性元素。

### Strict 与特殊项重编号

**04 Strict**。仅将 01 四份业务 XML 的 `w`、`r` 切到 Strict，包根 `officeDocument` 与主文档三条关系的 `Type` 均切到 Strict，主文档根加 `w:conformance="strict"`。重存保留上述命名空间、关系类型和属性。01、04 重存后的设置、脚注、尾注关系 ID 依次为 `rId2`、`rId4`、`rId5`，目标文件名及内容类型未变。两份注释 XML 均保留 `-1`、`0`、`1` 和对应的两个分隔标记及普通项 `Ref`，正文两处引用、设置列表与 01 一致。

**05 三种特殊项与文档级编号**。在 01 两份注释 XML 中，分隔项和续页分隔项改用 `0`、`1`。紧随其后插入 `w:type="continuationNotice" w:id="2"`，仅含一个文字段落 NEXT。普通项及对应正文引用均改为 `7`。两组设置列表分别依序列出 `0`、`1`、`2`，列表前按 `pos`、`numFmt`、`numStart`、`numRestart` 顺序写入下列 `w:val`。主文档未给 `w:sectPr`。

| 设置 | 输入的四个值 | 重存后 `settings.xml` 的完整对应片段 |
| --- | --- | --- |
| 脚注 | `beneathText`、`lowerLetter`、`4`、`eachSect` | `<w:footnotePr><w:footnote w:id="-1"/><w:footnote w:id="0"/><w:footnote w:id="1"/></w:footnotePr>` |
| 尾注 | `sectEnd`、`upperRoman`、`6`、`eachSect` | `<w:endnotePr><w:pos w:val="sectEnd"/><w:endnote w:id="-1"/><w:endnote w:id="0"/><w:endnote w:id="1"/></w:endnotePr>` |

两份注释 XML 中的 `separator`、`continuationSeparator`、`continuationNotice` 和普通项依次写成 `-1`、`0`、`1`、`2`。NEXT、F、E 和两个 `Ref` 均保留。正文两处 `Reference` 同步改为 `2`。新增的末节属性没有 `footnotePr` 或 `endnotePr`。

**观察边界（需维护者确认）**。03 的节级位置均写回，05 的文档级编号属性均未写回。两份输入同时在节属性、注释内容和编号上有差别，无法据此分离各因素，也不能由 XML 的保留或省略推断实际分页位置或显示编号。

### 边界输入读取与重存

以下各份均从 01 独立改动。06 在正文段落末追加 `<w:r><w:commentReference w:id="0"/></w:r>`，增加默认[页眉、页脚](./sections-headers-footers.md)和一条[批注](./comments.md)（`w:id="0" w:author="a"`）。主文档关系 `rId4` 至 `rId6` 依次指向 `header1.xml`、`footer1.xml`、`comments.xml`，增加对应内容类型覆盖项，末节依次引用前两条关系。三个位置各放一段，依次含文字、脚注引用、尾注引用三个 `w:r`。页眉为 H 和两个 `2`，页脚为 B 和两个 `3`，批注为 C 和两个 `4`。两份注释 XML 均按 01 的普通项结构追加对应编号，脚注文字依次为 HF、BF、CF，尾注为 HE、BE、CE。

| 编号 | 合成输入 | 重存或弹窗观察 |
| --- | --- | --- |
| 06 | 页眉、页脚、批注内分别引用独立的脚注与尾注 | 三处共六个引用均消失，保留 H、B、C，批注另有 `w:annotationRef`。两份注释 XML 均只余 01 的三项，正文的两个 `1` 保留 |
| 07 | 仅将普通脚注替换成 `<w:footnote w:id="1"/>` | 脚注 `1` 补出一个无子元素的段落，无 `w:r`、`w:footnoteRef` 或文字。正文引用仍在 |
| 08 | 在脚注 F 后追加另一条 `w:id="1"` 的普通脚注，结构相同，文字 D | 只写回第一条 F 及其 `w:footnoteRef`。规范禁止同类重号，本次未检测到阻塞弹窗，单次结果不能确定一般选取顺序 |
| 09 | 仅删普通 `w:footnote` 的 `w:id` | 修复提示，拒绝后出现打开错误框 |
| 10 | 仅删正文 `w:footnoteReference` 的 `w:id` | 修复提示，拒绝后出现打开错误框 |
| 11 | 仅把正文 `w:footnoteReference` 的 `w:id` 从 `1` 改为 `99` | 修复提示，拒绝后延迟出现打开错误框。两个 Part 各自通过 XSD，没有脚注 `99` |
| 12 | 仅在普通脚注上加 `w:type="bogus"` | 打开时捕获的错误框指向 11。12 的文档窗口随后可见，未取得独立的脚本读数或重存件，无法判定非法值的写回形式 |

07 的普通脚注重存原文如下。

```xml
<w:footnote w:id="1"><w:p w14:paraId="27D3A971" w14:textId="77777777" w:rsidR="00942689" w:rsidRDefault="00942689"/></w:footnote>
```

09–11 均提示“发现无法读取的内容。是否恢复此文档的内容?”，脚本选择“否(N)”，对打开错误框选“确定”。三份均未同意修复，未取得文档读数或重存件。09、10 同时缺少必填属性和一端可匹配的编号，弹窗本身无法区分触发原因。11 的第二个框在启动 12 时才被捕获，框内文件名仍是 11 的副本名。

## 未实测范围

未实测界面原生新建、非阻塞提示、同意修复后的内容、脚注尾注对象模型读数、实际显示编号与跨页排版、多个节之间的设置覆盖、Windows 版和网页版 Word。Strict 仅测 04。未实测术语表、文本框、嵌套引用、正文指向特殊项、特殊项存在但未列入设置、仅缺一种分隔项、编号上下界、`on/off`、自定义编号格式、各项尾注异常输入及非法脚注类型的独立重存。
