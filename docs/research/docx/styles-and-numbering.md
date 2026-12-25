# WordprocessingML 样式与编号（`word/styles.xml`、`word/numbering.xml`）

同类型有多个默认样式时，规范取最后一个。Word 重存时把该选择写成段落上的显式样式引用。样式标识可以省略，编号实例标识必填，但实测缺少实例标识和引用不存在的抽象定义都未触发修复提示，重存后段落指向新生成的九级编号。

## 规范

### Part 与关系

[ECMA-376 第四版](https://ecma-international.org/publications-and-standards/standards/ecma-376/) Part 1 §11.3.11–§11.3.12、Part 4 §9.1.11–§9.1.12 规定两种 Part 各至多两份，分别由主文档和术语表文档通过隐式内部关系关联。下表为完整关系类型，路径以源 Part 的关系目标为准。`w`、`r` 的绑定见[主文档](./document.md)。

| 根元素 | Transitional | Strict |
| --- | --- | --- |
| `w:styles` | `http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles` | `http://purl.oclc.org/ooxml/officeDocument/relationships/styles` |
| `w:numbering` | `http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering` | `http://purl.oclc.org/ooxml/officeDocument/relationships/numbering` |

内容类型分别为 `application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml`、`application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml`。编号定义可以通过显式关系引用图片。下述顺序与基数依据 Part 1 附录 A.1、A.6.9 及 Part 4 附录 A.1、A.7.9。列表中省去的元素和属性前缀均为 `w:`。`ST_OnOff` 在 Strict 中接受 `true`、`false`、`1`、`0`，Transitional 另允许 `on`、`off`。

### 样式定义

Part 1 §17.7.1–§17.7.9、§17.18.83、§22.9.2.7 及两套 XSD 的 `CT_Styles` 规定如下顺序。

| 子元素 | 基数 | 内容与省略语义 |
| --- | --- | --- |
| `w:docDefaults` | `0..1` | 依次为 `rPrDefault/rPr`、`pPrDefault/pPr`，每层各 `0..1`。文档默认属性最先应用，缺整个元素时由应用决定 |
| `w:latentStyles` | `0..1` | 对应用已知但未嵌入文档的样式给出默认行为。可选 `count`、`defLockedState`、`defUIPriority`、`defSemiHidden`、`defUnhideWhenUsed`、`defQFormat`，可含任意多个按必填属性 `w:name` 指定的 `lsdException` |
| `w:style` | `0..*` | 每个元素定义一个样式。潜在样式的 `count` 不约束这里的个数 |

两套 XSD 中，`CT_LsdException` 另有可选整数 `uiPriority` 和可选开关 `locked`、`semiHidden`、`unhideWhenUsed`、`qFormat`。`CT_PPrDefault`、`CT_Style`、`CT_TblStylePr` 和 `CT_Lvl` 的 `pPr` 均为 `CT_PPrGeneral`，在 `CT_PPrBase` 后仅允许可选的 `pPrChange`，没有正文段落属性中的 `rPr` 或 `sectPr`。样式与条件区域的 `tblPr` 均为 `CT_TblPrBase`，不含 `CT_TblPr` 扩展的 `tblPrChange`。

`CT_Style` 的四个属性在两套 XSD 中都可选。§17.7.4.17 明确了以下语义。

- `w:type` 取 `paragraph`、`character`、`table`、`numbering`，省略按 `paragraph`。链接样式由段落和字符样式配对。
- `w:styleId` 是字符串标识。缺失时可自行分配。重复时第一项保留原标识，其他项重新分配，不要求同步修复内容引用。
- `w:default` 为开关。同类型未显式指定样式的内容使用该类型的默认样式，多项声明为真时取最后一项。若该类型无默认样式，则不从默认样式取得属性。
- `w:customStyle` 为开关，省略按内置样式。它与默认样式标志独立。

`CT_Style` 子元素依次为以下三组。除末项 `tblStylePr` 为 `0..*`，其余各 `0..1`。

1. `name`、`aliases`、`basedOn`、`next`、`link` 均用必填的字符串 `w:val`。前两项为主名称、别名，后三项引用样式标识。`basedOn` 仅接受同类型的段落、字符或表格父样式，缺失时无父样式，编号样式忽略它。`next` 仅在段落样式间指定新建的下一段样式，省略时沿用当前样式。`link` 在段落与字符样式之间配对。三种引用目标不存在或类型不符时忽略相应元素（§17.7.4.3、§17.7.4.6、§17.7.4.9–§17.7.4.10）。
2. `autoRedefine`、`hidden`、`uiPriority`、`semiHidden`、`unhideWhenUsed`、`qFormat`、`locked`、`personal`、`personalCompose`、`personalReply`、`rsid`。
3. `pPr`、`rPr`、`tblPr`、`trPr`、`tcPr` 分别为段落、文本片段、表格、行、单元格属性。其后每个 `tblStylePr` 用必填的 `w:type` 指定条件区域（如 `firstRow`、`band1Horz`），内部可按相同顺序各放一份上述属性。XSD 没有按样式类型拆分这些子序列，应用范围见 §17.7.6–§17.7.9。

### 编号定义、实例与段落引用

依据 Part 1 §17.3.1.19、§17.9.1–§17.9.29、§17.18.10、§17.18.44、§17.18.58–§17.18.59 和 Part 4 §14.5.1–§14.5.2、§14.10.2，`CT_Numbering` 依次为以下四项。编号和级别标识使用 `ST_DecimalNumber`（`xsd:integer`）。出现次数上限与属性的词法范围是两项独立约束。

| 子元素 | 基数 | 声明 |
| --- | --- | --- |
| `w:numPicBullet` | `0..*` | 必填 `w:numPicBulletId`。Strict 要求一个 `w:drawing`，Transitional 在 `w:pict` 和 `w:drawing` 中选一个 |
| `w:abstractNum` | `0..*` | 必填 `w:abstractNumId`。依次为 `nsid`、`multiLevelType`、`tmpl`、`name`、`styleLink`、`numStyleLink`（各 `0..1`），再接 `lvl`（`0..9`） |
| `w:num` | `0..*` | 必填 `w:numId`。先有且仅有一个 `w:abstractNumId`，其必填 `w:val` 指向抽象定义，再接 `lvlOverride`（`0..9`） |
| `w:numIdMacAtCleanup` | `0..1` | 必填整数 `w:val`，记录清理时审查到的抽象编号标识 |

两套 XSD 中，`nsid` 与 `tmpl` 的 `w:val` 必填，与 `tplc` 同为 `ST_LongHexNumber`（四字节 `xsd:hexBinary`）。`suff` 的 `w:val` 必填，`ST_LevelSuffix` 允许 `tab`、`space`、`nothing`。

`w:multiLevelType/@w:val` 必填，取 `singleLevel`、`multilevel` 或 `hybridMultilevel`。省略元素时由应用决定类型。§17.9.12 明确该标记用于界面行为，不能据 `singleLevel` 禁止使用其余级别。

`CT_Lvl` 的 `w:ilvl` 必填，级别从 0 开始，另有可选的四字节十六进制 `w:tplc` 和开关 `w:tentative`。子元素各 `0..1`，顺序与含义如下。

1. `start`、`numFmt`、`lvlRestart`、`pStyle`、`isLgl`、`suff`。`start` 存在时必须写整数 `w:val`，省略元素时起值为 0。`numFmt` 存在时必须写 `ST_NumberFormat` 的 `w:val`，如 `decimal`、`upperRoman`、`bullet`，省略元素时为 `decimal`。可选 `w:format` 指定自定义格式。
2. `lvlText`、`lvlPicBulletId`。前者的 `w:val` 可省略，省略按空串。普通编号用 `%1` 等从 1 起的占位符，忽略超出当前级别的引用。`bullet` 按字面使用文本。可选 `w:null` 表示空字符，`w:val` 有内容时忽略该开关。后者按 `w:val` 引用图片项目符号。
3. 仅 Transitional 可在此插入 `legacy`。随后是 `lvlJc`、`pPr`、`rPr`。`lvlJc` 的 `w:val` 必填，Strict 的 `ST_Jc` 包括 `start`、`center`、`end` 等，Transitional 另允许 `left`、`right`。省略元素时从左到右段落左对齐，从右到左段落右对齐。最后两项分别控制编号段落和编号符号的格式。

`w:lvlOverride` 必填 `w:ilvl`，依次可含 `w:startOverride`（必填整数 `w:val`）和 `w:lvl` 各一次；Part 1 §17.9.8 规定当 `w:lvlOverride/@w:ilvl` 与其子元素 `w:lvl/@w:ilvl` 取值不一致时，以父级 `w:lvlOverride/@w:ilvl` 为准（Word 实际显示行为未实测）。正文段落通过 `w:pPr/w:numPr` 中依次可选的 `w:ilvl`、`w:numId` 引用级别和实例，两者出现时均须给出 `w:val`。§17.9.18 明确段落引用值 0 表示移除该层编号属性，不能用它引用实例。抽象定义标识 0 不受此规则限制。

§17.9.15 要求实例引用基础抽象定义。XSD 检查子元素和属性，不检查目标存在性。规范未说明 Word 如何重建悬空引用或缺少标识的实例。

## Word for Mac 16.118.1（16.118.26121929，系统语言 zh-Hans-CN）实测

### 原生写出

以[主文档的 Transitional 最小包](./document.md)为合成输入。用[重存脚本](../../../.agents/skills/verify-ooxml-rule/scripts/word-roundtrip.sh)逐份打开独立副本，核对路径、只读状态和正文段落数，标脏保存、关闭并解包。以下各组均可写，打开轮询期间未捕获模态框。

- 一个空段落重存后有 `styles.xml`，没有 `numbering.xml`。`docDefaults` 先写 `rPrDefault` 再写 `pPrDefault`，其后 `latentStyles` 的 `count="376"`。实际有四个 `default="1"` 的样式，按段落、字符、表格、编号顺序，标识依次为 `a`、`a0`、`a1`、`a2`，名称为 `Normal`、`Default Paragraph Font`、`Normal Table`、`No List`。
- 另开最小包副本，用 Word 对象模型将正文设为 A、B 两段，设置普通页眉 H、页脚 F，对正文应用默认编号，保存后另取副本重存。对象模型读到 2 段、1 节，重存仍为 2 段。两次写出均有 9 个样式，页眉段落样式 `a3` 的 `basedOn` 为 `a`、`link` 为 `a4`。两段均引用 `a7`（`List Paragraph`），`ilvl=0`、`numId=1`。实例 1 指向抽象定义 0，类型 `singleLevel`，唯一级别依次写出起值 1、`decimal`、`%1.`、`left`、段落缩进 `left="440" hanging="440"`，无 `rPr`。

### 边界输入读取与重存

以下均从最小包改为只含文字 A 的一段，按上表添加对应内部关系和内容类型。每组只添加该组所述的一个 Part。重存均读到 1 段。

样式组不在段落指定样式，初始内容如下，省略命名空间声明。

```xml
<w:styles>
  <w:style w:type="paragraph" w:styleId="One" w:default="1"><w:name w:val="Alpha"/><w:rPr><w:b/></w:rPr></w:style>
  <w:style w:type="paragraph" w:styleId="Two"><w:name w:val="Beta"/><w:rPr><w:i/></w:rPr></w:style>
</w:styles>
```

| 相对初始内容的改动 | 重存后的段落 `w:pStyle/@w:val` |
| --- | --- |
| 无 | `Alpha` |
| 仅给第二项也加 `w:default="1"` | `Beta`，与 §17.7.4.17 取末项一致 |
| 仅删去第二项的 `w:styleId` | `Alpha`，第二项仍写出标识 `Beta` |

三份输出都以 `Normal` 为默认段落样式，另写 `Alpha`、`Beta` 两个以各自名称为标识的自定义样式，保留粗体、斜体，均有 `w:customStyle="1"`，均无 `w:default`。有无输入标识的对照不能证明仅在标识缺失时才按名称赋值。

编号组在段落 `w:pPr/w:numPr` 中指定 `ilvl=0`、`numId=5`，编号 Part 初始内容如下。

```xml
<w:numbering>
  <w:abstractNum w:abstractNumId="7">
    <w:multiLevelType w:val="singleLevel"/>
    <w:lvl w:ilvl="0"><w:start w:val="3"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/><w:lvlJc w:val="left"/></w:lvl>
  </w:abstractNum>
  <w:num w:numId="5"><w:abstractNumId w:val="7"/></w:num>
</w:numbering>
```

| 相对初始内容的改动 | 重存后的实例与抽象定义 | 段落引用 |
| --- | --- | --- |
| 无 | 实例 1 指向定义 0，保留单级、起值 3 | 实例 1 |
| 在实例末尾加 `<w:lvlOverride w:ilvl="0"><w:startOverride w:val="9"/></w:lvlOverride>` | 同上，保留起值覆盖 9 | 实例 1 |
| 仅删 `w:num` 上的 `w:numId` | 实例 1 指向原单级定义 0，实例 2 指向新增九级定义 1 | 实例 2 |
| 仅将实例内 `w:abstractNumId/@w:val` 改为 8 | 实例 1、2 均指向新增九级定义 0，原单级定义改编号为 1 | 实例 2 |

缺实例标识违反两套 XSD，Word 仍静默重存，**这一差异需维护者确认**。悬空组则能通过 Transitional XSD。两组生成的 `multilevel` 定义各级起值均为 1。上述数字只描述这两份输出，无法据此推定通用重编号规则或屏幕显示值。样式名称、标识和缩进也仅为本机观测。

## 未实测范围

Strict 读取与写出、其他语言及模板、Windows 版和网页版 Word 未实测。重复样式标识、循环继承、表格条件格式叠加、图片项目符号、跨段重启和覆盖冲突的显示效果、非阻塞提示均未实测。
