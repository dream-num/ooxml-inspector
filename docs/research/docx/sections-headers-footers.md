# WordprocessingML 节、页眉页脚与文档设置

末节属性在正文末尾，其他节的属性在该节末段的段落属性内。页眉页脚引用、文档的奇偶页开关和节的首页开关分别存储。Word 在关闭奇偶页区分时仍保留偶数页页眉，能重存空页眉，但引用找不到关系或目标 Part 时均弹出恢复提示。

## 规范

### Part 与关系

依据 [ECMA-376 第四版](https://ecma-international.org/publications-and-standards/standards/ecma-376/) Part 1 §11.3.3、§11.3.6、§11.3.9、§14.2.7 和 Part 4 §9.1.3、§9.1.6、§9.1.9、§12.1.7，以下均为内部关系。完整 `Type` 由[主文档](./document.md)所列 `r` 命名空间 URI 接表中后缀组成，即 Transitional 使用 `http://schemas.openxmlformats.org/officeDocument/2006/relationships`，Strict 使用 `http://purl.oclc.org/ooxml/officeDocument/relationships`。

| 常见目标 | 根元素 | 后缀 | 主文档中的关联方式 |
| --- | --- | --- | --- |
| `word/header1.xml` 等 | `w:hdr` | `/header` | 节内显式引用，可跨节共用 |
| `word/footer1.xml` 等 | `w:ftr` | `/footer` | 节内显式引用，可跨节共用 |
| `word/settings.xml` | `w:settings` | `/settings` | 隐式关系，主文档与术语表文档各至多一份 |
| `word/theme/theme1.xml` | `a:theme` | `/theme` | 主文档的隐式关系，WordprocessingML 包中至多一份 |

前三种内容类型依次在 `application/vnd.openxmlformats-officedocument.wordprocessingml.` 后接 `header+xml`、`footer+xml`、`settings+xml`。主题为 `application/vnd.openxmlformats-officedocument.theme+xml`。`a` 在 Transitional、Strict 下分别为 `http://schemas.openxmlformats.org/drawingml/2006/main`、`http://purl.oclc.org/ooxml/drawingml/main`，配色、字体及格式方案见[主题](../drawingml/theme.md)。文件序号不表示节序号或页别。

### 节属性的位置与顺序

Part 1 §17.2.2、§17.6.17–§17.6.19 和两套 XSD（Part 1、Part 4 附录 A.1）将末节的 `w:sectPr` 放在 `CT_Body` 的所有块级内容之后（`0..1`）。非末节在该节最后一个 `w:p` 的 `w:pPr` 中声明。`CT_PPr` 在基础段落属性后依次允许 `w:rPr`、`w:sectPr`、`w:pPrChange` 各一次。修订记录 `w:sectPrChange` 内的 `w:sectPr` 表示原节属性。

`CT_SectPr` 可带 `w:rsidRPr`、`w:rsidDel`、`w:rsidR`、`w:rsidSect` 四字节十六进制标识。先是共 `0..6` 个 `w:headerReference` 或 `w:footerReference`，可交错。其后依次为以下各项（省略 `w:`，各 `0..1`）。

1. `footnotePr`、`endnotePr`、`type`、`pgSz`、`pgMar`、`paperSrc`、`pgBorders`。
2. `lnNumType`、`pgNumType`、`cols`、`formProt`、`vAlign`、`noEndnote`、`titlePg`。
3. `textDirection`、`bidi`、`rtlGutter`、`docGrid`、`printerSettings`，最后为 `sectPrChange`。

依据 Part 1 §17.6.3–§17.6.4、§17.6.11–§17.6.13、§17.6.22、§17.18.77、§17.18.81、§22.9.2.14 和 Part 1 附录 A.6.9、Part 4 附录 A.7.9，以下长度的无单位整数以 1/20 磅为单位，两套 XSD 也接受带 `mm`、`cm`、`in`、`pt`、`pc`、`pi` 的度量值。

| 子元素 | 属性、默认值与边界 |
| --- | --- |
| `w:type` | 可选 `w:val` 取 `nextPage`、`nextColumn`、`continuous`、`evenPage`、`oddPage`，描述本节相对前节从哪里开始。省略元素默认下一页，XSD 未给空元素的属性写默认值 |
| `w:pgSz` | 非负宽高 `w:w`、`w:h`，方向 `w:orient`（`portrait`、`landscape`）和整数纸张代码 `w:code` 均可选。省略方向为纵向，纸张代码不能替代宽高 |
| `w:pgMar` | `w:top`、`w:bottom` 可为负，`w:right`、`w:left`、`w:header`、`w:footer`、`w:gutter` 非负，七项均必填。页眉、页脚距离从相应纸边量起 |
| `w:pgNumType` | 可选 `w:fmt`（`ST_NumberFormat`）、整数 `w:start`、`w:chapStyle` 和章节分隔符 `w:chapSep`（`hyphen`、`period`、`colon`、`emDash`、`enDash`）。省略起值时接续前节最高页码 |
| `w:cols` | 可选开关 `w:equalWidth`、`w:sep`，整数 `w:num`、非负间距 `w:space`。等宽时由父元素指定栏数和间距，非等宽时按 `w:col`（`0..45`）逐栏给出可选非负宽度 `w:w` 和栏后间距 `w:space`。`w:sep` 控制栏间线 |

Part 1 §17.6.5、§17.18.14、§17.18.59 与两套 XSD 还规定，`w:pgNumType/@w:fmt` 使用 `ST_NumberFormat` 的字符串枚举，包含 `decimal`、`upperRoman`、`chineseCounting` 和 `custom` 等。`CT_DocGrid` 的三个属性均可省略。`w:type` 取 `default`、`lines`、`linesAndChars`、`snapToChars`。`w:linePitch` 为以 1/20 磅计的行距，`w:charSpace` 为目标字距与 Normal 字号对应字距之差的 4096 倍，两者均为 `ST_DecimalNumber`，不带长度后缀。

### 页眉、页脚与页别

Part 1 §17.10.1–§17.10.6、§17.18.36 和两套 XSD 的 `CT_HdrFtrRef` 要求 `w:type`（`default`、`first`、`even`）和 `r:id` 均存在。按声明引用的源 Part 查找对应类型的内部关系。正文规定同一节每种页别至多一个页眉和一个页脚，关系缺失、类型错误或指向外部均不合规。XSD 只限制引用总数及各项形态，不能保证页别唯一或目标存在。

- `default` 用于普通页，在区分奇偶页时用于奇数页。`w:settings/w:evenAndOddHeaders` 控制整份文档是否使用 `even`。关闭时即便有偶数页引用也忽略。页码奇偶按节起始页码计，单独使用首页页眉时首页仍计入。
- `w:sectPr/w:titlePg` 控制本节是否使用 `first`。两个开关均在元素缺失时为假，空元素为真，也可显式写 `w:val`。需要某页别却省略对应引用时，按同类从上一节继承，首节无来源时为空白。引用存在但悬空不属于省略。
- §17.10.6 对这一组合的**表述存在歧义**。一处规定关闭首页区分时按起始页码选奇偶，另一处在关闭且有首页引用时写为只显示奇数页页眉页脚。起始偶数页、显式首页引用与两个开关的组合不能仅凭重存确定。界面选项见 [Microsoft Support 的奇偶页设置](https://support.microsoft.com/en-us/word/create-different-headers-or-footers-for-odd-and-even-pages)。

`w:hdr`、`w:ftr` 共用 `CT_HdrFtr`。与 `w:body` 共享 `EG_BlockLevelElts`，可含段落、表格、内容控件、范围标记、`w:altChunk` 等，不允许像正文一样在末尾直接放置 `w:sectPr`。组引用为 `1..*`，但组内 `EG_BlockLevelChunkElts` 和 `altChunk` 分支均可出现零次，因此空根也能匹配两套 XSD。

### 文档设置

Part 1 §17.15.1.21、§17.15.1.25、§17.15.1.29、§17.15.1.78、§17.15.1.89、§17.15.1.94、§17.15.3.4、§22.9.2.7、§22.9.2.9 和 Part 4 §14.10.1、§14.10.10 规定以下设置。`CT_Settings` 中这六项各 `0..1`，相对顺序如下，中间可有其他设置。开关在 Strict 下用 `true`、`false`、`1`、`0`，Transitional 另接受 `on`、`off`。

1. `w:zoom` 的 `w:val` 可选，取 `none`（默认）、`fullPage`、`bestFit`、`textFit`。仅 `none` 使用百分比，其他模式下百分比为缓存。省略整个元素时由应用决定缩放。
2. `w:trackRevisions` 以可选 `w:val` 控制是否记录新修订，空元素为真，整个元素省略时关闭。
3. `w:documentProtection` 的 `w:edit` 可选，取 `none`、`readOnly`、`comments`、`trackedChanges`、`forms`，省略为无限制。可选 `w:formatting` 控制格式限制，`w:enforcement` 控制强制执行，省略后者时不强制执行。两套 XSD 均允许 `AG_Password`，Transitional 另有 `AG_TransitionalPassword`。
4. `w:defaultTabStop` 必填非负长度 `w:val`，省略元素时正文建议自动制表位间距为 720 个 1/20 磅。
5. `w:evenAndOddHeaders` 见上文。
6. `w:compat` 在一系列可选兼容开关后允许任意多个 `w:compatSetting`，各自的 `w:name`、`w:uri`、`w:val` 均为可选字符串，语义由应用定义。Transitional 还允许 `w:useFELayout` 等兼容开关。

两套 XSD 的 `CT_DocProtect` 中，`AG_Password` 包含字符串 `algorithmName`、`xsd:base64Binary` 类型的 `hashValue`、`saltValue` 与整数 `spinCount`。Part 4 附录 A.1 的 `AG_TransitionalPassword` 还包含下列可选属性（枚举见 Part 4 §20.1.2.1、§20.1.2.2、§20.1.2.4）。

- `cryptProviderType` 取 `rsaAES`、`rsaFull` 或 `custom`，`cryptAlgorithmClass` 取 `hash` 或 `custom`，`cryptAlgorithmType` 取 `typeAny` 或 `custom`。
- `cryptAlgorithmSid`、`cryptSpinCount` 为整数，`algIdExt`、`cryptProviderTypeExt` 为四字节十六进制值，`hash`、`salt` 为 `xsd:base64Binary`，`cryptProvider`、`algIdExtSource`、`cryptProviderTypeExtSource` 为字符串。

缩放比例的**正文与 XSD 不一致**。§17.15.1.94 讨论了省略 `w:percent` 时由应用选择百分比，并描述带百分号的整数。两套 `CT_Zoom` 却都要求该属性。Strict 接受带百分号的整数或小数，Transitional 另接受无百分号整数，单位为整个百分点。

## Word for Mac 16.118.1（16.118.26121929，系统语言 zh-Hans-CN）实测

### 原生写出

以[主文档的 Transitional 最小包](./document.md)为起点，用[重存脚本](../../../.agents/skills/verify-ooxml-rule/scripts/word-roundtrip.sh)逐份打开独立副本，检查路径、只读状态、正文段落数和模态框，标脏保存、关闭后解包。

- 空段落基线为可写、1 段。Word 新建 `settings.xml` 和 `theme/theme1.xml`，没有页眉页脚。设置含 `<w:zoom w:percent="100"/>`、`<w:defaultTabStop w:val="420"/>`，`compat` 中有 `useFELayout` 和 `compatibilityMode` 值 12，无 `evenAndOddHeaders`、`trackRevisions` 或 `documentProtection`。主题根为 `a:theme`。
- 另用 Word 对象模型把最小包副本的正文设为 A、B 两段，给第一节的普通页眉、页脚分别写入 H、F，再对正文应用默认编号。读到 2 段、1 节，普通页眉页脚文本为 H、F（各带段尾）。保存并重存副本，仍为可写、2 段。两次末节都依次写出偶数页眉、普通页眉、偶数页脚、普通页脚、首页页眉、首页页脚，再写 `pgSz`、`pgMar`、`cols`、`docGrid`。没有 `titlePg` 和 `evenAndOddHeaders`。按关系查到 H、F 在 `header2.xml`、`footer2.xml`，两类的第 1、3 份各有一个带样式的空段落。

### 边界输入读取与重存

页眉页脚合成输入的正文为文字 A 的单段，后接下列末节。主文档内部关系 `h`、`f` 分别指向 `header1.xml`、`footer1.xml`，按上表声明内容类型。两根内各有一段，段内仅有一个 `w:r/w:t`，分别写 H、F。除表中明确添加外没有设置 Part。成功组均可写，除两节组读到 2 段外均为 1 段，未捕获模态框。

```xml
<w:sectPr>
  <w:headerReference w:type="default" r:id="h"/>
  <w:footerReference w:type="default" r:id="f"/>
</w:sectPr>
```

| 合成输入 | 重存观察 |
| --- | --- |
| 上述单节 | 仍只有两条普通引用，关系标识改为 `rId6`、`rId7`，保留 H、F |
| 仅把页眉改为 `<w:hdr/>` | 保留引用，补成 `<w:hdr><w:p><w:r><w:cr/></w:r></w:p></w:hdr>`（略去标识） |
| 在两条引用之间加 `w:type="even" r:id="e"` 的页眉引用，关系 `e` 指向写 E 的 `header2.xml`，另加 `<w:settings/>` | 偶数页眉排到普通页眉前，E 改存于 `header1.xml`，H 改存于 `header2.xml`，未写奇偶页开关 |
| 仅在上一组设置内加 `<w:evenAndOddHeaders/>` | 页眉引用、目标和内容与上一组相同，保留开关 |
| 将上述初始末节移入 A 段的 `w:pPr`，追加 B 段和仅含 `<w:type w:val="continuous"/>` 的末节 | 第一节的两条引用仍在 A 段内，正文末节保留 `continuous`，没有复制两条引用 |
| 保留 `r:id="h"`，移除关系和页眉 Part。另一份保留关系，仅移除目标 Part（均移除对应内容类型声明） | 两份均先提示发现无法读取的内容、询问是否恢复。脚本记录 `repair` 并选“否(N)”，随后记录 `error`，提示打开文件时遇到错误，点“确定”。均无段落读数和重存件 |

缩放另用单段 A、无末节和页眉页脚的最小包，仅添加设置 Part。分别只放 `<w:zoom/>`、`<w:zoom w:percent="82.5%"/>`，均写回 `<w:zoom w:percent="100"/>`。

缺百分比违反 XSD 但 Word 静默接受，**这一差异需维护者确认**。小数百分比合法却也写成 100，仅据重存无法判断加载时的缩放比例或舍入规则。默认制表位、兼容设置与页眉编号仅反映本机样本。规范未要求按上述方式补写空页眉或重排目标。

## 未实测范围

既有重存实验未单独改变文档网格、页码格式或分栏上限，这些属性的边界值未实测。未实测实际分页与奇偶页显示、跨节继承的屏幕结果、显式关闭首页且偶数页起始的组合、重复同类引用、接受恢复后的内容、保护属性组合与词法边界、修订和保护的交互以及非阻塞提示。Strict 读写、其他模板与区域设置、Windows 版和网页版 Word 未实测。
