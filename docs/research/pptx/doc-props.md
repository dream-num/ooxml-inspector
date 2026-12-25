# 演示文稿的扩展属性与自定义属性

包根关系分别指向扩展属性和自定义属性，Strict 与 Transitional 的关系类型和根命名空间拼写不同。PowerPoint 原生样张中，公司名为空时仍有 `Company` 元素，未设置的 `Manager` 则省略。PowerPoint for Mac 打开含五种常用自定义属性的合成输入时未提示修复，重存后保留了各项的类型和值。

## 规范

[ECMA-376](https://ecma-international.org/publications-and-standards/standards/ecma-376/) Part 1 §15.2.12.2–3、§22.2–22.4 及 Part 1、Part 4 的扩展属性、自定义属性与变体类型 XSD 明确规定了以下结构。跨格式的命名空间对照另见[工作簿文档属性](../xlsx/doc-props.md#规范)，核心属性见[核心属性规范](../opc/core-properties.md)。

两种属性部件各至多一个，均由 `/_rels/.rels` 的内部关系定位。下表各项拼接在对应的基址之后。Transitional 基址为 `http://schemas.openxmlformats.org/officeDocument/2006/`，Strict 基址为 `http://purl.oclc.org/ooxml/officeDocument/`。

| 用途 | Transitional | Strict |
| --- | --- | --- |
| 扩展属性关系 | `relationships/extended-properties` | `relationships/extendedProperties` |
| 扩展属性根命名空间 | `extended-properties` | `extendedProperties` |
| 自定义属性关系 | `relationships/custom-properties` | `relationships/customProperties` |
| 自定义属性根命名空间 | `custom-properties` | `customProperties` |
| 变体类型命名空间（`vt`） | `docPropsVTypes` | `docPropsVTypes` |

- 扩展属性的根元素 `Properties` 使用 `xsd:all`。27 个子元素均可省略，各至多一次，顺序不限。统计值用 `xsd:int`，`TotalTime` 以分钟计。`ScaleCrop`、`LinksUpToDate`、`SharedDoc` 和 `HyperlinksChanged` 为布尔值。字符串允许空值。
- `HeadingPairs`、`HLinks` 各含一个以 `variant` 为基元类型的 `vt:vector`，`TitlesOfParts` 含一个以 `lpstr` 为基元类型的 `vt:vector`。`DigSig` 含一个以 Base64 编码的 `vt:blob`。
- 自定义属性的根元素 `Properties` 含零到多个 `property`。每项必填 `fmtid`（`ST_Guid`）和 `pid`（`xsd:int`），可选 `name` 与 `linkTarget`。§22.3.2.2 正文另要求编号从 2 开始且在同一 `fmtid` 内唯一，单凭 XSD 整数类型无法约束这两点。
- 每项直接包含一个变体值，不能用 `vt:variant` 包裹。向量以 `baseType` 和 `size` 声明元素类型和数量，数组以 `baseType`、`lBounds` 和 `uBounds` 声明类型和上下界。当基元类型为 `variant` 时，每项用 `vt:variant` 包裹一个值。

## PowerPoint for Mac 16.115.3（16.115.26112915，简体中文）实测

### 原生写出

解包核对[空白宽屏文稿](../../../packages/pptx/tests/fixtures/powerpoint-native/presentation/empty-widescreen.pptx)、[两页文稿](../../../packages/pptx/tests/fixtures/powerpoint-native/presentation/slides-and-size.pptx)及由后者添加[自定义放映](custom-shows.md#原生写出)所得的[自定义放映样张](../../../packages/pptx/tests/fixtures/powerpoint-native/presentation/custom-show.pptx)。三者的包根均用 Transitional 关系 `rId4` 指向 `docProps/app.xml`，均无自定义属性关系。

自定义放映样张的 `docProps/app.xml` 按以下顺序写出。

1. `TotalTime=1`、`Words=6`、`Application=Microsoft Macintosh PowerPoint`、`PresentationFormat=全屏显示(4:3)`、`Paragraphs=3`、`Slides=2`、`Notes=0`、`HiddenSlides=0`、`MMClips=0`、`ScaleCrop=false`。
2. `HeadingPairs` 中的 `<vt:vector size="8" baseType="variant">` 交替写出中文组名（`vt:lpstr`）和数量（`vt:i4`），依次为已用的字体 3、主题 1、幻灯片标题 2、自定义放映 1。
3. `TitlesOfParts` 中的 `<vt:vector size="7" baseType="lpstr">` 依次写出“等线”“等线 Light”“Arial”“Office 主题”“Hello OOXML”“Second Slide”“Reverse”。主题名末尾还有两个 U+200B 零宽空格。
4. `<Company></Company>`、`LinksUpToDate=false`、`SharedDoc=false`、`HyperlinksChanged=false`、`AppVersion=16.0000`。

未写出 `Template`、`Manager`、`Pages`、`Characters`、`Lines`、`CharactersWithSpaces`、`HyperlinkBase`、`HLinks`、`DigSig` 和 `DocSecurity`。两页母本的两个向量长度分别为 6 和 6，没有自定义放映组。空白文稿写出 `PresentationFormat=宽屏` 和 `Slides=0`，保留数量为 0 的幻灯片标题组，两个向量长度分别为 6 和 4。

## PowerPoint for Mac 16.118.1（16.118.26121929）实测

### 边界输入读取与重存

以[空白宽屏文稿](../../../packages/pptx/tests/fixtures/powerpoint-native/presentation/empty-widescreen.pptx)的副本为母本，加入 `docProps/custom.xml`，在包根增加 Transitional 的 `custom-properties` 关系，在 `[Content_Types].xml` 增加指向该部件的 `Override`，内容类型为 `application/vnd.openxmlformats-officedocument.custom-properties+xml`。

使用 Transitional 自定义属性和变体类型命名空间。在 `Properties` 下按表中顺序写入五个 `property`，各项均使用 `fmtid="{D5CDD505-2E9C-101B-9397-08002B2CF9AE}"`。

| `pid` | `name` | 元素 | 文本 |
| --- | --- | --- | --- |
| 2 | Department | `vt:lpwstr` | `Engineering` |
| 3 | BuildNumber | `vt:i4` | `42` |
| 4 | Score | `vt:r8` | `98.5` |
| 5 | Reviewed | `vt:bool` | `true` |
| 6 | ReviewDate | `vt:filetime` | `2026-06-15T12:00:00Z` |

PowerPoint 打开时未显示修复对话框。重存后，五个 `property` 的 `fmtid`、`pid`、名称、变体类型及值均原样保留。包根的 `custom-properties` 关系编号规范化为 `Id="rId5"`。

## 未实测范围

- 未在 Windows 版 PowerPoint 和 PowerPoint 网页版实测，也未实测 Strict 命名空间（`extendedProperties`、`customProperties`、`docPropsVTypes`）的原生保存。
- 扩展属性中未实测 `HLinks`、`DigSig`、`HyperlinkBase`、`Template`、`Manager`、`DocSecurity` 以及主要供其他文档格式使用的 `Pages`、`Lines`、`Characters`、`CharactersWithSpaces`。
- 自定义属性中未实测 `linkTarget` 和以下变体类型的重存行为：`i1`、`i2`、`i8`、`int`、`ui1`、`ui2`、`ui4`、`ui8`、`uint`、`r4`、`decimal`、`lpstr`、`bstr`、`date`、`cy`、`error`、`clsid`、`blob`、`oblob`、`stream`、`ostream`、`storage`、`ostorage`、`vstream`、`empty`、`null`、`vector`、`array`。
- 合成输入只覆盖合法的五项声明。非法 `pid`、非法 `fmtid` 或重复包根关系是否触发修复提示均未实测。
