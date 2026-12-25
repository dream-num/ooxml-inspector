# WordprocessingML 主文档（`word/document.xml`）

包根的 `officeDocument` 关系确定主文档位置，`word/document.xml` 是 Word 的常见写出路径。两套 XSD 均允许省略正文，正文直属的节属性只能出现在末尾且至多一次。Word 重存空正文时补出一个空段落和末节属性，省略末节属性与显式给出空元素产生了不同的页面尺寸。

## 规范

### 包入口与命名空间

[ECMA-376 第四版](https://ecma-international.org/publications-and-standards/standards/ecma-376/) Part 1 §11.2、§11.3.10 和 Part 4 §9.1.10 规定包级关系指向一个 Main Document Part。普通文档的内容类型为 `application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml`，根元素为 `<w:document>`。按 `/_rels/.rels` 中关系的 `Target` 相对包根解析，§11.2 的最小示例使用 `document.xml`。

| 项目 | Transitional | Strict |
| --- | --- | --- |
| 关系 `Type` | `http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument` | `http://purl.oclc.org/ooxml/officeDocument/relationships/officeDocument` |
| 主命名空间 `w` | `http://schemas.openxmlformats.org/wordprocessingml/2006/main` | `http://purl.oclc.org/ooxml/wordprocessingml/main` |
| 关系属性命名空间 `r` | `http://schemas.openxmlformats.org/officeDocument/2006/relationships` | `http://purl.oclc.org/ooxml/officeDocument/relationships` |

两种包的关系文件本身均使用 `http://schemas.openxmlformats.org/package/2006/relationships`。表中的前缀仅用于指代命名空间。两套 WordprocessingML XSD 均限定元素与局部属性的命名空间，例如 `w:conformance` 与无前缀的 `conformance` 不同。

### 主文档与正文

依据 Part 1 §17.2.1–§17.2.3、§17.6.17–§17.6.18、§22.9.2.2 及 Part 1 附录 A.1、A.6.9 与 Part 4 附录 A.1、A.7.9：

- `CT_Document` 扩展 `CT_DocumentBase`。先是 `<w:background>`（`0..1`），再是 `<w:body>`（`0..1`）。可选属性 `w:conformance` 的类型为 `ST_ConformanceClass`，两套 XSD 均列出小写 `strict`、`transitional`。§17.2.3 规定省略时为 `transitional`，XSD 未写 `default`。属性值本身不会改变元素和属性的命名空间。
- `CT_Background` 定义整页背景。可选的 `w:color` 为 `auto` 或六位十六进制 RGB，`w:themeColor` 为主题色枚举（§17.18.97），指定主题色时优先于 `w:color`。可选的 `w:themeTint`、`w:themeShade` 各为一字节十六进制数；**正文与 XSD 存在差异**：§17.2.1 正文规定缺少 `w:themeColor` 时不得出现 `w:themeTint` 或 `w:themeShade`，两套 XSD 则将这三个属性均定义为独立可选。Strict 允许一个可选的 `<w:drawing>`，Transitional 还允许在它之前出现 VML 和 Office 命名空间的通配元素。
- `CT_Body` 依次为 `EG_BlockLevelElts`（`0..*`）、`<w:sectPr>`（`0..1`）。该组允许 `w:altChunk`，也可经 `EG_BlockLevelChunkElts`、`EG_ContentBlockContent` 放置段落、表格、`w:customXml`、`w:sdt` 和 `EG_RunLevelElts` 中的范围标记、修订等。段落与表格可交错，普通 `w:r` 不能直接放在正文下。
- 末节的 `w:sectPr` 位于正文末尾。其他节的节属性位于该节末段的 `w:pPr` 内。§11.2 的示例含一个空段落，XSD 也允许 `<w:body/>` 和无 `w:body` 的根元素。正文直属的 `w:sectPr` 后再接段落违反顺序约束。规范未规定 Word 重存时如何改写乱序输入。

## Word for Mac 16.118.1（16.118.26121929，系统语言 zh-Hans-CN）实测

### 原生写出

以合成输入测量 Word 的基线重存输出。最小包只有以下三项，所有 XML 均为 UTF-8：

1. `[Content_Types].xml` 为扩展名 `rels` 声明 `application/vnd.openxmlformats-package.relationships+xml`，为 `/word/document.xml` 单独声明上述主文档内容类型。
2. `_rels/.rels` 只有一条 Transitional 包根关系，`Id="rId1"`，`Target="word/document.xml"`，省略 `TargetMode`。
3. 主文档根仅声明表中的 Transitional `w`、`r`，内容为 `<w:body><w:p/></w:body>`。没有样式、设置或主题输入。

用脚本逐份打开独立副本，核对路径，读取只读状态与段落数，标记为已修改，原位保存、关闭，再解包比较。基线为可写、1 段。脚本未监测界面提示，取得文档和写出 XML 仅表明自动化操作完成。重存包共 11 项，除原有三项外新增 `word/_rels/document.xml.rels` 和七个 Part：

- 主文档关联的 `word/styles.xml`、`word/settings.xml`、`word/webSettings.xml`、`word/fontTable.xml`、`word/theme/theme1.xml`。
- 包根关联的 `docProps/core.xml`、`docProps/app.xml`。

根保留 Transitional 命名空间，新增多组扩展命名空间声明，含绑定到 `http://schemas.openxmlformats.org/markup-compatibility/2006` 的 `mc`。除命名空间声明外只有 `mc:Ignorable="w14 w15 w16se w16cid w16 w16cex w16sdtdh w16sdtfl w16du wp14"`，无 `w:conformance`、无背景。空段落带 `w14:paraId`、`w14:textId`、`w:rsidR`、`w:rsidRDefault`，末节带 `w:rsidR`。略去这些标识后正文如下：

```xml
<w:body>
  <w:p/>
  <w:sectPr>
    <w:pgSz w:w="11906" w:h="16838"/>
    <w:pgMar w:top="1440" w:right="1800" w:bottom="1440" w:left="1800" w:header="851" w:footer="992" w:gutter="0"/>
    <w:cols w:space="425"/>
    <w:docGrid w:type="lines" w:linePitch="312"/>
  </w:sectPr>
</w:body>
```

### 边界输入读取与重存

以下均沿用最小包，仅作表中改动。含文字的段落为 `<w:p><w:r><w:t>A</w:t></w:r></w:p>`。各项均在 18 秒打开轮询期内取得可写副本，读到 1 段并完成重存。

| 合成输入 | 重存观察 |
| --- | --- |
| 省略整个 `w:body`，或仅写 `<w:body/>`（两份） | 均写出上述空段落和末节结构，页面尺寸、边距、分栏与文档网格值同基线 |
| 正文仅含文字段落，省略 `w:sectPr` | 保留 A，补写与基线相同的末节设置 |
| 在空段落或文字段落后加 `<w:sectPr/>`（两份） | 页面宽高变为 `12240 × 15840`，页眉、页脚距离均为 `720`，栏间距为 `720`，无 `w:docGrid` |
| 把文字段落移到 `<w:sectPr/>` 之后 | 输入违反 XSD，重存仍保留 A，段落在前、末节在后，页面设置同显式空末节组 |
| 文字段落加空末节，将主文档移到 `word/main.xml` 并同步修改内容类型与关系目标 | 主文档及根关系目标均写回 `word/document.xml`，保留 A |
| 文字段落加空末节，改用 Strict 关系类型及 `w`、`r`，声明 `w:conformance="strict"` | 保留 Strict 关系、命名空间和属性。宽高为 `612pt × 792pt`，上下边距 `72pt`，左右边距 `90pt`，栏间距 `36pt` |

**需维护者确认的边界**：页面参数只反映本机环境。省略末节和显式空末节的写出差异可复现于空段落和文字段落，未确定区域设置、模板或兼容选项各自的影响。乱序组仅证实重存顺序发生变化。

## 未实测范围

界面新建空白文档、打开时的修复提示及页面显示均未实测。背景绘图、多节、重复末节、关系类型与命名空间混用、其他区域设置、Windows 版及网页版 Word 未实测。Strict 仅验证上述合成输入的读取与重存。
