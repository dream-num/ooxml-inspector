# WordprocessingML 内容控件、自定义 XML 数据存储、文档属性与字体表

第四版两套 XSD 都允许四种位置的 `w:sdt` 省略 `w:sdtContent` 或写空内容。Word for Mac 在两份空块级控件样本中均把后一个段落写进控件。两套 XSD 都要求 `w:dataBinding` 同时带 `w:xpath` 和 `w:storeItemID`，本次缺前者时 Word 报打开错误，缺后者时 Word 补写了数据项的 GUID。

## 规范

### Part、关系与命名空间

[ECMA-376 第四版](https://ecma-international.org/publications-and-standards/standards/ecma-376/) Part 1 §11.3.5、§15.2.5–§15.2.6、§15.2.12.2–§15.2.13 和 Part 4 §9.1.5、§13.1.5–§13.1.6、§13.1.11–§13.1.13 分别给出 Strict 与 Transitional 的关系和内容类型。下表路径为本文样本中的目标。关系类型由对应变体的 `r` 命名空间、斜杠与表中末段拼成。内容类型列除 `application/xml` 外均省去前缀 `application/vnd.openxmlformats-officedocument.`。

| 来源 → 目标 | Strict 关系末段 | Transitional 关系末段 | 内容类型 | 根元素 |
| --- | --- | --- | --- | --- |
| 主文档 → `customXml/item1.xml` | `customXml` | `customXml` | `application/xml` | 任意 XML |
| 上一行的数据项 → `customXml/itemProps1.xml` | `customXmlProps` | `customXmlProps` | `customXmlProperties+xml` | `ds:datastoreItem` |
| 包根 → `docProps/app.xml` | `extendedProperties` | `extended-properties` | `extended-properties+xml` | `ep:Properties` |
| 包根 → `docProps/custom.xml` | `customProperties` | `custom-properties` | `custom-properties+xml` | `cp:Properties` |
| 主文档或术语库文档 → `word/fontTable.xml` | `fontTable` | `fontTable` | `wordprocessingml.fontTable+xml` | `w:fonts` |

以上目标均在包内。主文档可通过隐式关系指向多个自定义 XML 数据项，数据项可通过隐式关系指向属性 Part。§15.2.6 允许包内有零个或多个数据项属性 Part。扩展属性和自定义文档属性各至多一份。字体表在主文档和术语库文档下各至多一份，均为隐式关系。字体表到嵌入字体的关系为显式关系，末段为 `font`。

- `w` 在 Strict 为 `http://purl.oclc.org/ooxml/wordprocessingml/main`，在 Transitional 为 `http://schemas.openxmlformats.org/wordprocessingml/2006/main`。
- 下表列出 XSD 的命名空间末段。Strict 前缀为 `http://purl.oclc.org/ooxml/officeDocument/`，Transitional 前缀为 `http://schemas.openxmlformats.org/officeDocument/2006/`。`w` 与 `ds` 的局部属性均限定命名空间，文档属性及其变体值的局部属性均无命名空间。

| 本文前缀 | Strict | Transitional |
| --- | --- | --- |
| `r` | `relationships` | `relationships` |
| `ds` | `customXml` | `customXml` |
| `ep` | `extendedProperties` | `extended-properties` |
| `cp` | `customProperties` | `custom-properties` |
| `vt` | `docPropsVTypes` | `docPropsVTypes` |

**正文、示例与 XSD 的差异**。Part 1 §15.2.6 与 Part 4 §13.1.6 的根命名空间栏均以 `customXmlDataProps` 结尾，附录 A.6.5、A.7.5 的 `shared-customXmlDataProperties.xsd` 均以 `customXml` 结尾。Part 1 §15.2.5 的关系栏写 `customXml`，示例写 `customXmlData`。§15.2.12.2–§15.2.12.3 的关系栏用驼峰拼写，示例用连字符。01、02、03 的实际 URI 见下。

### 四种位置的内容控件

Part 1 §17.5.2.29–§17.5.2.38 以所在层级区分同名的结构化文档标记（`w:sdt`）。Part 1 和 Part 4 附录 A.1 的 `wml.xsd` 对四种类型都规定同一序列，依次为 `w:sdtPr`、`w:sdtEndPr`、`w:sdtContent`，各 `0..1`，无属性。下表各内容组在相应 `w:sdtContent` 内均可出现 `0..*` 次。

| 位置举例 | `w:sdt` 类型 | `w:sdtContent` 类型及组 | 直接子元素举例 |
| --- | --- | --- | --- |
| `w:body`、`w:tc` 内的块 | `CT_SdtBlock` | `CT_SdtContentBlock`，`EG_ContentBlockContent` | `w:p`、`w:tbl` |
| `w:p` 内的行内内容 | `CT_SdtRun` | `CT_SdtContentRun`，`EG_PContent` | `w:r`、`w:hyperlink`、`w:fldSimple` |
| `w:tbl` 内的行 | `CT_SdtRow` | `CT_SdtContentRow`，`EG_ContentRowContent` | `w:tr` |
| `w:tr` 内的单元格 | `CT_SdtCell` | `CT_SdtContentCell`，`EG_ContentCellContent` | `w:tc` |

块级 `w:sdtContent`（§17.5.2.34）引用的 `EG_ContentBlockContent` 不含 `w:altChunk`。两套 XSD 均将 `w:altChunk` 列在正文等宿主使用的 `EG_BlockLevelElts` 中。

四组均允许同层级的 `w:customXml`、`w:sdt` 和 `EG_RunLevelElts` 中的范围标记、修订等。这里的 `w:customXml` 是文档内标记，另见 §17.5.1。`w:sdtContent` 记录上次已知的内容。§17.5.2.29–§17.5.2.32 描述包住一个或多个块、一个或多个行内结构、单行或单格的标记，并提及属性与内容两个子元素。**XSD 范围更宽**，允许空标记、空内容、多个行或多个格。上述条款未说明空块级控件重存时下一个段落的归属。

§17.5.2.27–§17.5.2.28、§17.5.2.37 区分 `w:sdtPr/w:rPr` 与 `w:sdtEndPr/w:rPr`。前者给出替换占位文字时的字符属性，后者给出结束字符的附加属性。`CT_SdtEndPr` 的可重复选择组仅有可选的 `w:rPr`（`CT_RPr`），因此可空，也可含多个 `w:rPr`。

### 控件属性与类型

两套 `CT_SdtPr` 都是序列。以下各项按出现顺序列出，各 `0..1`，最后为 `0..1` 次控件类型选择。依据 Part 1 §17.5.2、§17.17.4、§17.18.49、§17.18.76、§22.9.2 及两套附录 A.1、Part 1 A.6.9、Part 4 A.7.9，下文 `CT_String` 要求 `w:val` 为字符串，`CT_OnOff` 的 `w:val` 可省，元素存在而无值时表示开。`s:ST_OnOff` 在 Strict 接受 `true`、`false`、`1`、`0`，Transitional 还接受 `on`、`off`。

1. `w:rPr`，随后是友好名称 `w:alias` 和程序标记 `w:tag`（后两者均为 `CT_String`）。省略后两者分别表示没有相应名称或标记。
2. `w:id` 的 `w:val` 必填，为 `ST_DecimalNumber`（`xsd:integer`）。§17.5.2.18 要求标识唯一且跨会话保留，缺失时分配新值，重号时第一处保留，后续重新分配。XSD 不检查唯一性。
3. `w:lock` 的 `w:val` 可省。`sdtLocked` 禁止删除整个控件，`contentLocked` 禁止编辑内容，`sdtContentLocked` 两者都禁止，`unlocked` 不施加这两项锁定。§17.5.2.23 将缺值写作 `unlocked`，省略元素时对普通控件不加锁。该节对 `group` 写作内容可编辑、整体可删除，§17.5.2.17 又规定组内容不可编辑，内层控件可另行规定。两处对组内容的表述不一致。
4. `w:placeholder` 内必有且仅有一个 `w:docPart`（`CT_String`），指定 `bbPlcHdr` 文档部件名。§17.5.2.9、§17.5.2.25 对无匹配部件或省略占位声明均给出五个不换行空格。
5. `w:temporary`、`w:showingPlcHdr`（均为 `CT_OnOff`）分别表示首次修改内容时移除控件、当前内容为占位文字。省略分别表示不自动移除、未显示占位文字。
6. `w:dataBinding`（`CT_DataBinding`）见下节。
7. `w:label`、`w:tabIndex` 的 `w:val` 均必填，分别是标签所引用的控件编号（`xsd:integer`）和导航顺序（`xsd:unsignedLong`）。§17.5.2.19 描述多个标签从一般到具体的顺序，XSD 只允许一个 `w:label`。

类型分支共十二种，未指定时 §17.5.2.26 规定为富文本。XSD 的内容组不随类型分支改变。

- `w:richText`、`w:picture`、`w:group`、`w:bibliography`、`w:citation`、`w:equation` 均为 `CT_Empty`。§17.5.2.24 限定图片控件只含一张 DrawingML 图片。§17.5.2.2、§17.5.2.4、§17.5.2.16 的书目、引文和公式标记均不要求内容仅有对应域或公式。
- `w:text` 的可选 `w:multiLine` 为 `s:ST_OnOff`，省略时不能新增软换行，已有软换行仍保留。§17.5.2.44 要求单一文本片段，软换行有例外。
- `w:dropDownList` 和 `w:comboBox` 均可带字符串 `w:lastValue`，依次容纳 `0..*` 个 `w:listItem`。每项的 `w:displayText`、`w:value` 均为可选字符串，省略显示文字时使用值。§17.5.2.5、§17.5.2.15、§17.5.2.21–§17.5.2.22 区分可编辑的组合框和限制选择的下拉列表。未映射 XML 时忽略 `w:lastValue`。
- `w:date` 的 `w:fullDate` 可选（`xsd:dateTime`），省略时保留显示文字。依次可有 `w:dateFormat`（`CT_String`）、`w:lid`（必填 `w:val`，`s:ST_Lang`）、`w:storeMappedDataAs` 和 `w:calendar`，各 `0..1`。后两者的 `w:val` 可省，分别取 `text`、`date`、`dateTime` 之一和 `s:ST_CalendarType` 枚举。缺值时分别为 `text`、`gregorian`。省略格式时使用指定语言的标准日期格式，省略语言时取内容语言（§17.5.2.3、§17.5.2.7–§17.5.2.8、§17.5.2.20、§17.5.2.40）。
- `w:docPartObj` 与 `w:docPartList` 共用 `CT_SdtDocPart`，依次为 `w:docPartGallery`、`w:docPartCategory`（均为 `CT_String`）、`w:docPartUnique`（`CT_OnOff`），各 `0..1`。§17.5.2.10–§17.5.2.14 区分内置文档部件和部件库选择。正文在 `docPartObj` 下描述 `docPartUnique`，XSD 两者都允许它。

§17.5.2.5、§17.5.2.7、§17.5.2.15 还要求组合框、日期和下拉列表只有一个文本片段。组合框、下拉列表、图片、纯文本至多包含一段或一格，不能包含行或表。日期条款先写至多一段或一格，随后又排除行和格。

### Word 复选框扩展

[MS-DOCX §5.1](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-docx/9704b59f-bc49-4618-ac66-41beb82a0d7f) 的 `w14` 是 `http://schemas.microsoft.com/office/word/2010/wordml`。`w14:checkbox` 不在第四版 `CT_SdtPr` 的十二个分支内。依据 [§2.6.3.28](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-docx/d4682d85-ae4d-48a7-8376-ec2448ae7e35) 与 [§2.6.3.29](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-docx/70732972-df74-479b-87bc-b401df8fb03c)，`CT_SdtCheckbox` 按以下顺序各含 `0..1` 个子元素。

- `w14:checked` 的可选 `w14:val` 取 `true`、`false`、`0` 或 `1`。未指定选中状态时默认未选中。
- `w14:checkedState`、`w14:uncheckedState` 共用 `CT_SdtCheckboxSymbol`。可选的 `w14:font` 为字符串，默认 `MS Gothic`。可选的 `w14:val` 为 `ST_ShortHexNumber`（两字节、四位十六进制），默认符号分别为 U+2612、U+2610。

### XML 映射与数据项属性

Part 1 §17.5.2.6 的 `w:dataBinding` 无子内容。两套 `CT_DataBinding` 的三个属性均为 `s:ST_String`，无 XSD 默认值。

- `w:prefixMappings` 可选，形式为 `xmlns:前缀='命名空间'`，多项间用一个或多个空白字符分隔。省略时使用各自定义 XML 数据项中的前缀映射。
- `w:xpath` 必填。正文指定 XPath 1.0，XSD 不检查表达式语法。
- **正文与 XSD 不一致**。`w:storeItemID` 在 XSD 中必填。正文规定给定时仅在标识匹配的数据项上计算，无匹配时映射不连接。正文也明确描述了省略时依次查找各项直到定位到 XML 元素的情形。正文此处称属性 Part 上的标识为 `storeItemID`，§22.5.2.1 及 XSD 实际写作 `ds:itemID`。

省略 `w:dataBinding` 时无映射。该节规定富文本及文档部件库控件忽略此属性。对于适用的映射，定位到 XML 元素时用其内容替换当前文本片段内容。正文未给出唯一的近似匹配算法。

Part 1 §22.5.2.1–§22.5.2.3、附录 A.6.5 和 Part 4 附录 A.7.5 定义数据项属性。

- `ds:datastoreItem`（`CT_DatastoreItem`）必带 `ds:itemID`。`s:ST_Guid` 以 `xsd:token` 为基型，花括号内按 8-4-4-4-12 分组，用连字符分隔，字符集为 `0–9`、`A–F`。正文要求数据项标识在文档内唯一，重号时建议保留首个、重新分配后续值。XSD 未声明跨项唯一性。
- `ds:schemaRefs` 为 `0..1`，含 `0..*` 个 `ds:schemaRef`，每个必带 `ds:uri`（`xsd:string`），表示关联 Schema 的目标命名空间。省略集合时应用可自行确定 Schema，显式空集合表示不使用任何 Schema。§22.5.2.2 允许重存时省去打开时无法据以验证数据的引用。

### 扩展属性与自定义文档属性

Part 1 §22.2–§22.4、附录 A.6.2–A.6.4 和 Part 4 附录 A.7.2–A.7.4 分别对应 `shared-documentPropertiesExtended.xsd`、`shared-documentPropertiesCustom.xsd` 和 `shared-documentPropertiesVariantTypes.xsd`。两个 `Properties` 根均可空。

**扩展属性**。`ep:Properties` 的 `CT_Properties` 用 `xsd:all`，各子元素 `0..1`，次序不限。下表省略 `ep:`。

| 类型或内容 | 元素 |
| --- | --- |
| `xsd:string` | `Template`、`Manager`、`Company`、`PresentationFormat`、`HyperlinkBase`、`Application`、`AppVersion` |
| `xsd:int` | `Pages`、`Words`、`Characters`、`Lines`、`Paragraphs`、`Slides`、`Notes`、`TotalTime`、`HiddenSlides`、`MMClips`、`CharactersWithSpaces`、`DocSecurity` |
| `xsd:boolean` | `ScaleCrop`、`LinksUpToDate`、`SharedDoc`、`HyperlinksChanged` |
| 一个 `vt:vector` | `HeadingPairs`、`HLinks`（`CT_VectorVariant`）、`TitlesOfParts`（`CT_VectorLpstr`） |
| 一个 `vt:blob` | `DigSig`（`CT_DigSigBlob`） |

§22.2.2.2 要求 `AppVersion` 为两位数字、点、四位数字，XSD 仅限字符串。§22.2.2.7 列出 `DocSecurity` 的 1、2、4、8 分别表示密码保护、建议只读、强制只读、批注锁定，XSD 未限制为此枚举。§22.2.2.27 的 `TotalTime` 默认单位为分钟。

**自定义属性**。`cp:Properties` 的序列为 `0..*` 个 `cp:property`（`CT_Property`）。各项必带 `fmtid`（`s:ST_Guid`）和 `pid`（`xsd:int`），可带 `name`、`linkTarget`（均为字符串）。§22.3.2.2 将 `linkTarget` 在 WordprocessingML 中解释为书签名，有链接时子值为缓存。XSD 未给 `pid` 增加正数或唯一性约束。每项必须直接包含以下 `vt` 分支之一，恰好一个。

- `i1`、`i2`、`i4`、`i8` 分别为 1、2、4、8 字节有符号整数，`ui1`、`ui2`、`ui4`、`ui8` 为相应无符号整数。`int`、`uint` 各 4 字节。`r4`、`r8`、`decimal` 分别对应 `xsd:float`、`xsd:double`、`xsd:decimal`。§22.4.2.23–§22.4.2.24 引用的 [XML Schema Part 2 §3.2.4.1](https://www.w3.org/TR/2004/REC-xmlschema-2-20041028/#float) 和 [§3.2.5.1](https://www.w3.org/TR/2004/REC-xmlschema-2-20041028/#double) 均规定特殊值写作 `INF`、`-INF`、`NaN`，不接受 `+INF` 或 `inf`。按 [§4.3.6](https://www.w3.org/TR/2004/REC-xmlschema-2-20041028/#rf-whiteSpace)，两种类型的 `whiteSpace` 均固定为 `collapse`。
- `lpstr`、`lpwstr`、`bstr` 均为字符串，`date`、`filetime` 均为 `xsd:dateTime`，`bool` 为 `xsd:boolean`，`clsid` 为 `s:ST_Guid`。`cy`、`error` 分别为 `ST_Cy`、`ST_Error`，两套 XSD 的模式依次为 `\s*[0-9]*\.[0-9]{4}\s*`、`\s*0x[0-9A-Za-z]{8}\s*`。另有空元素 `empty`、`null`。
- `blob`、`oblob`、`stream`、`ostream`、`storage`、`ostorage` 为 `xsd:base64Binary`，`vstream`（§22.4.2.34）使用 `CT_Vstream`，在同一基型上增加可选的 `version`（`s:ST_Guid`）。
- `vector`、`array` 各有 `1..*` 个选项，可含 `vt:variant`。`vt:variant` 本身不在 `CT_Property` 的直接分支中。两种容器都必带各自枚举的 `baseType`，前者还必带 `size`（`xsd:unsignedInt`），后者必带 `lBounds`、`uBounds`（`xsd:int`）。`vector`（§22.4.2.33）要求向量元素类型一致且与 `baseType`（`ST_VectorBaseType`，§22.4.3.4）相符，`size` 表示元素数。XSD 没有把这两个属性与实际子项联动，两个扩展属性向量容器也未进一步限定 `baseType`。

**校验器差异**。用 xmllint（libxml2 2.9.13）分别按两套 `shared-documentPropertiesVariantTypes.xsd` 校验单个 `vt:r4` 或 `vt:r8` 根元素。三种特殊值均通过，`+INF`、`inf`、`nan` 和 `Infinity` 均未通过。给文本首尾各加一个空格后，`1.25` 仍通过，三种特殊值却均未通过，与上述空白规则不一致。

### 字体表

Part 1 §17.8.3.1–§17.8.3.6、§17.8.3.9–§17.8.3.14、§17.8.3.16 与两套附录 A.1 的 `w:fonts`（`CT_FontsList`）含 `0..*` 个 `w:font`（`CT_Font`）。§17.8.3.10 要求为文档使用的各字体写出记录。`w:name` 必填，为主字体名（`s:ST_String`）。以下子元素按表中顺序，各 `0..1`。

| 元素 | 声明及省略含义 |
| --- | --- |
| `w:altName` | `CT_String`，一个 `w:val` 内用逗号分隔多个备用名，忽略相邻的重复逗号。省略元素表示无备用名 |
| `w:panose1` | 必填 `w:val` 为 `s:ST_Panose`，10 字节 `xsd:hexBinary`，即 20 位十六进制。省略元素表示无此分类信息 |
| `w:charset` | 两套均可带字符串 `w:characterSet`，正文指 IANA 字符集名或别名。Transitional 另可带一字节十六进制 `w:val`，与 `w:characterSet` 共存时忽略 `w:val`（Part 4 §14.4.1.1）。省略元素时按 ISO/IEC 8859-1 |
| `w:family` | 必填 `w:val` 取 `decorative`、`modern`、`roman`、`script`、`swiss`、`auto`。省略元素时按 `auto` |
| `w:notTrueType` | `CT_OnOff`。省略元素时假定字体包含 TrueType 轮廓 |
| `w:pitch` | 必填 `w:val` 取 `fixed`、`variable`、`default`。省略元素时按 `default` |
| `w:sig` | `CT_FontSig` 必带 `w:usb0` 至 `w:usb3` 和 `w:csb0`、`w:csb1`，分别为 Unicode 子范围与代码页位图。每项为 `ST_LongHexNumber`，4 字节、8 位十六进制。省略元素时无此信息 |
| `w:embedRegular`、`w:embedBold`、`w:embedItalic`、`w:embedBoldItalic` | 依次对应常规、粗体、斜体、粗斜体。`CT_FontRel` 继承 `CT_Rel` 的必填 `r:id`，可带 `w:fontKey`（`s:ST_Guid`）与 `w:subsetted`（`s:ST_OnOff`）。省略两属性分别表示未提供键、不按子集处理 |

§15.2.13 的 Font Part 为二进制数据，列出的内容类型为 `application/x-fontdata`、`application/x-font-ttf` 和仅用于 WordprocessingML 的 `application/vnd.openxmlformats-officedocument.obfuscatedFont`。字体表的 `r:id` 指向字体表自身的关系。

## Word for Mac 16.118.1（16.118.26121929，系统语言 zh-Hans-CN）实测

在 macOS 27.2.1（zh_CN，UTC+08:00）用[重存脚本](../../../.agents/skills/verify-ooxml-rule/scripts/word-roundtrip.sh)串行打开 10 份合成输入的独立副本。以[主文档最小包](./document.md)为基础，按首表增加对应的内容类型和关系。`[Content_Types].xml` 将 `xml` 的默认类型设为 `application/xml`，其余业务 Part 逐一声明覆盖类型。所有输入均为 UTF-8，无宏、外部关系、设置 Part、术语库文档或末节属性。除 03 外均为 Transitional。01–03 后台打开，04–10 使用 `--probe-dialogs --timeout 15`，每次探测后至少间隔 1 秒。

01–06、08、09 均未检测到阻塞弹窗，脚本核对路径后读到可写副本，依次为 8、1、8、7、7、10、8、8 段。标记为已修改后原位保存并关闭。07、10 未取得段落读数，未生成重存件。以下“保留”指重存 XML 中仍有相应声明或内容。

### XSD 对照

用 lxml 6.1.1（libxml2 2.14.6）分别校验输入和重存件中的主文档、字体表、数据项属性、扩展属性和自定义文档属性。第四版 `wml.xsd`、`shared-math.xsd` 对 XML 命名空间的导入未给位置，校验副本补入仅声明 `xml:space` 为 `default` 或 `preserve` 的来源。未对任意 XML 数据项、关系或完整包做 Schema 校验。

含复选框的输入在主文档根声明 `mc:Ignorable="w14"`，`mc` 为 `http://schemas.openxmlformats.org/markup-compatibility/2006`。直接用基础 XSD 校验这些主文档均未通过。另在校验副本去掉 `mc` 属性与 Microsoft 扩展元素及属性（含整个 `w14:checkbox`、重存新增的 `w14:paraId` 等）。此项只比较剩余标准声明，未验证扩展 Schema。输入仅 07、08、09 的主文档和 10 的字体表未通过，错误分别为缺 `w:xpath`、缺 `w:storeItemID`、锁定枚举值非法和缺 `w:name`。八份重存件中上述范围内的 Part 去掉扩展后均通过。

以下为 **XSD 单独校验**，未另交 Word 打开。除注明外，两套结果相同。

- 分别在 `w:body`、`w:p`、含空 `w:tblPr` 与 `w:tblGrid` 的表格、该表格的行内放置控件。四处均接受 `<w:sdt/>`、仅有空 `w:sdtContent`、同层嵌套、`w:sdtEndPr` 内两个空 `w:rPr`。内容分别放两个段落、两个片段、两行、两个含空段落的格均通过。分别换成片段、段落、格、行均未通过。重复 `w:sdtContent` 或在它之后写 `w:sdtPr` 均未通过。
- 块级 `w:sdtPr` 中十二种类型逐一单放空元素均通过。`w:id/@w:val="-1"`、空 `w:lock`、下拉列表内空 `w:listItem`、同时写 `w:xpath="" w:storeItemID="X"` 均通过。`w:text` 与 `w:richText` 并列、`w:id` 后写 `w:tag`、空 `w:placeholder`、07–09 的三种属性改动均未通过。`w:temporary/@w:val="on"` 仅 Transitional 通过。
- 01 的数据项属性省去 `ds:schemaRefs` 或改为空集合均通过。将命名空间末段换成 `customXmlDataProps`、GUID 字母改为小写、去掉 `itemID` 的命名空间、保留 `ds:schemaRef` 却去掉 `ds:uri` 均未通过。
- 扩展属性一起写 `Pages=-1`、`AppVersion=X` 通过，重复 `Pages` 或 `ScaleCrop=on` 未通过。`TitlesOfParts` 下 `vt:vector` 声明 `baseType="i4" size="2"` 却仅有一个 `<vt:i4>1</vt:i4>` 通过。自定义属性有合法 `fmtid`、`pid="-1"`、无 `name`、仅一个 `vt:i4` 通过。去掉值、同时放 `vt:null` 与 `vt:empty`、用 `vt:variant` 直接包住 `vt:i4` 均未通过。
- 名为 X 的字体按表中顺序写四种嵌入声明，各带不同 `r:id`、同一合法 `w:fontKey` 与 `w:subsetted="1"` 通过。去掉首个 `r:id` 未通过。空 `w:charset`、仅带 `w:characterSet="GBK"` 均通过，仅带 `w:val="00"` 只在 Transitional 通过。`w:panose1` 值为 `00`、`w:sig` 只带 `w:usb0="00000000"`、`w:pitch` 在 `w:family` 前均未通过。

### 原生写出

**01 四种位置和数据项**。主文档的 `customXml` 关系目标为 `../customXml/item1.xml`，该项的 `customXmlProps` 关系目标为 `itemProps1.xml`。两份内容依次如下，缩进只用于展示。

```xml
<d:root xmlns:d="urn:probe"><d:name>Store</d:name></d:root>
```

```xml
<ds:datastoreItem xmlns:ds="http://schemas.openxmlformats.org/officeDocument/2006/customXml"
                  ds:itemID="{12345678-1234-4ABC-8DEF-1234567890AB}">
  <ds:schemaRefs><ds:schemaRef ds:uri="urn:probe"/></ds:schemaRefs>
</ds:datastoreItem>
```

正文依次为两个块级控件、一个只含三个行内控件的段落、一张表和空段落。首个控件的输入如下。

```xml
<w:sdt>
  <w:sdtPr>
    <w:alias w:val="Name"/>
    <w:tag w:val="key"/>
    <w:id w:val="1"/>
    <w:lock w:val="sdtLocked"/>
    <w:dataBinding w:prefixMappings="xmlns:d='urn:probe'" w:xpath="/d:root/d:name"
                   w:storeItemID="{12345678-1234-4ABC-8DEF-1234567890AB}"/>
    <w:text w:multiLine="0"/>
  </w:sdtPr>
  <w:sdtEndPr><w:rPr><w:b/></w:rPr></w:sdtEndPr>
  <w:sdtContent><w:p><w:r><w:t>Cache</w:t></w:r></w:p></w:sdtContent>
</w:sdt>
```

重存后 `Cache` 变为 `Store`，`w:text` 写成 `<w:text/>`。名称、标记、编号、锁定、三个映射属性和结束字符的粗体均保留。数据项字节未变，属性仍用 `customXml` 命名空间，GUID、Schema 引用、两条关系类型与目标保留。

其余控件均先写 `w:id`，输入无 `w:sdtEndPr`，文字各用一个 `w:r/w:t`。表格先写空 `w:tblPr` 和单列 `w:tblGrid`（`w:gridCol/@w:w="2400"`，即 2400 个 1/20 磅，§17.4.16），第一行由控件包住，第二行的唯一单元格由控件包住。每格一个文字段落。重存保留全部七个编号和所在层级，编号 2–7 均新增 `<w:sdtEndPr/>`。

| 编号与位置 | 合成输入中编号后的属性和内容 | 重存观察 |
| --- | --- | --- |
| 2，块 | `w:placeholder/w:docPart` 值 `Hint`，随后是空的 `w:temporary`、`w:showingPlcHdr`、`w:richText`。段落文字 `Hint` | 保留两项开关和文字，无 `w:placeholder` 和 `w:richText` |
| 3，行内 | `w:date/@w:fullDate="2024-03-04T00:00:00Z"`，格式、语言、存储格式、日历依次为 `yyyy-MM-dd`、`en-US`、`date`、`gregorian`。文字 `2024-03-04` | 四个子元素、时间及文字保留 |
| 4，行内 | `w:dropDownList/@w:lastValue="b"`。两个 `w:listItem` 的显示文字和值分别为 `Alpha` 与 `a`、`Beta` 与 `b`。文字 `Beta` | 两项及文字保留，无 `w:lastValue` |
| 5，行内 | 下列复选框，文字 `☒` | 三个子元素、属性值和文字均保留 |
| 6，行 | `w:richText`，内容为 `w:tr/w:tc`，文字 `Row` | 无 `w:richText`，仍包住第一行 |
| 7，格 | `w:richText`，内容为 `w:tc`，文字 `Cell` | 无 `w:richText`，仍包住第二行的格 |

```xml
<w14:checkbox>
  <w14:checked w14:val="1"/>
  <w14:checkedState w14:val="2612" w14:font="MS Gothic"/>
  <w14:uncheckedState w14:val="2610" w14:font="MS Gothic"/>
</w14:checkbox>
```

**02 文档属性与字体表**。正文仅一段一个片段，`w:rFonts` 的 `w:ascii`、`w:hAnsi` 均为 `ProbeFace`，文字为 `Test`。包根关系末段为 `extended-properties` 和 `custom-properties`，主文档的字体表关系目标为 `fontTable.xml`。

- `app.xml` 输入依次为 `Application=Probe`、`AppVersion=12.3456`、`Company=Lab`、`Manager=M`、`Pages=99`、`Words=88`、`TotalTime=7`、`ScaleCrop=true`。重存后应用和版本分别为 `Microsoft Office Word`、`16.0000`，页数为 1，字数为 0，另四项的值保留。新增 `Template=Normal.dotm`、`Characters=4`、`DocSecurity=0`、`Lines=1`、`Paragraphs=1`、`CharactersWithSpaces=4` 和值均为 `false` 的 `LinksUpToDate`、`SharedDoc`、`HyperlinksChanged`。
- `custom.xml` 五项的 `fmtid` 均为 `{D5CDD505-2E9C-101B-9397-08002B2CF9AE}`，`pid` 为 2–6，`name` 为 `P2` 至 `P6`，无 `linkTarget`。依次为 `vt:lpwstr` 的 `Sample`、`vt:i4` 的 `-7`、`vt:bool` 的 `1`、`vt:filetime` 的 `2024-03-04T05:06:00Z`、`vt:r8` 的 `1.25`。重存仅布尔值的文字变成 `true`，类型、属性及顺序均保留。
- `fontTable.xml` 输入只有下列记录。重存依次有 `DengXian`、`Times New Roman`、`ProbeFace`、`等线 Light`。`ProbeFace` 的 `w:altName` 改为 `Calibri`，其余所列值和正文中的字体名保留。

```xml
<w:font w:name="ProbeFace">
  <w:altName w:val="ProbeAlt"/>
  <w:panose1 w:val="020B0604020202020204"/>
  <w:charset w:val="00"/>
  <w:family w:val="swiss"/>
  <w:pitch w:val="variable"/>
  <w:sig w:usb0="00000001" w:usb1="00000000" w:usb2="00000000"
         w:usb3="00000000" w:csb0="00000001" w:csb1="00000000"/>
</w:font>
```

### Strict 重存

**03** 合并 01 的正文、数据项和 02 的两个文档属性 Part、字体表。切换为首表的 Strict 关系及命名空间，主文档根加 `w:conformance="strict"`，字体记录改用 `<w:charset w:characterSet="iso-8859-1"/>`。正文未引用 `ProbeFace`。

- 主文档保留 `strict` 声明和 Strict 命名空间。七个控件的位置、属性及文字变化与 01 相同，`w14` 仍用同一 Microsoft URI。`customXml`、`customXmlProps`、`fontTable` 均用 Strict 关系前缀，数据项字节未变，属性根命名空间为 `http://purl.oclc.org/ooxml/officeDocument/customXml`。
- 包根保留 `extendedProperties`、`customProperties` 关系，两个属性根及 `vt` 也保留 Strict URI。五项自定义属性与 02 有相同的布尔词法变化。扩展属性的 `Pages`、`Words`、`Characters`、`CharactersWithSpaces`、`Paragraphs` 分别为 1、7、46、52、1，脚本读到的段落数为 8。
- 字体表依次写出 `DengXian`、`Times New Roman`、`等线 Light`。三项 `w:charset/@w:characterSet` 依次为 `GBK`、`iso-8859-1`、`GBK`，均无 `w:val`。未写出 `ProbeFace`。02、03 的正文和字体引用也不同，未分离变体与字体使用情况对写回结果的影响。

### 边界输入读取与重存

**04–06 空控件与嵌套**。各自只改动 01 的第二个块级控件。

- 04 将整个控件换为 `<w:sdt/>`。重存新增 `w:sdtPr`，仅含 `w:id`，本次值为 `-623928846`。随后是空 `w:sdtEndPr` 和 `w:sdtContent`。
- 05 保留编号 2 的完整属性，将 `w:sdtContent` 改为空元素。重存仍有编号 2、`w:temporary`、`w:showingPlcHdr` 和空 `w:sdtEndPr`，无占位引用和显式富文本类型。
- 04、05 重存后，原先紧随控件的段落均成为其 `w:sdtContent` 的唯一直接子元素，段内仍有 3、4、5 三个控件。表格仍在外层控件之后。两份输入的属性不同，未单独比较相同属性下省略内容与显式空内容的差别。
- 06 换为富文本块 8，依次包含文字段落 A、富文本块 9、文字段落 E。块 9 仅含一段，依次为普通片段 B、纯文本行内控件 10（文字 C）、普通片段 D。重存保留 8 → 9 → 10 的嵌套、文字顺序和 10 的 `w:text`，两个 `w:richText` 均省去，三处新增空 `w:sdtEndPr`。

**07–10 属性边界**。07–09 分别只改 01 的首个控件，10 只改 02 的字体表。

| 编号 | 合成输入的唯一改动 | 脚本和重存 XML 观察 |
| --- | --- | --- |
| 07 | 去掉 `w:dataBinding/@w:xpath` | 仅捕获“Word 在试图打开文件时遇到错误”框，脚本选择“确定”，未捕获修复询问 |
| 08 | 去掉 `w:dataBinding/@w:storeItemID` | 补回与 01 数据项相同的 `{12345678-1234-4ABC-8DEF-1234567890AB}`，前缀映射和路径保留，`Cache` 变为 `Store` |
| 09 | 把 `w:lock/@w:val` 从 `sdtLocked` 改为 `badLock` | 整个 `w:lock` 消失，编号 1 后直接跟 `w:dataBinding`，文字仍写成 `Store` |
| 10 | 去掉唯一 `w:font` 的 `w:name` | 提示“发现无法读取的内容。是否恢复此文档的内容?”，脚本选择“否(N)”后出现打开错误框，选择“确定” |

**正文、XSD 与实测的区别**。08 对应正文明确描述的省略情形，两套 XSD 均拒绝该声明。本次仅一个数据项，未观察到多项之间的查找顺序。09 的非法值未阻止重存，重存 XML 中也没有显式的 `unlocked`。07、10 捕获的文件名均与各自副本一致，两份副本在脚本退出时均与输入字节相同。

## 未实测范围

未实测界面新建、控件交互与锁定效果、非阻塞提示、同意修复、显示或分页、控件及属性集合的对象模型读数。Strict 仅重存 03。未实测其他平台、版本、语言与字体环境，统计值和备用字体名均为本机单次读数，未分离其变化的原因。未实测块级控件内直属 `w:altChunk`、浮点特殊值、其他位置的空控件、多行或多格控件、其余控件类型及嵌套组合、实际术语库占位部件、多个数据项、重复标识、错误 XPath、外部 Schema 验证、链接属性、向量或数组属性、嵌入字体和字体子集的 Word 写回。
