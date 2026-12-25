# WordprocessingML 形状、文本框与组合（`wps:wsp`、`wpg:wgp`）

链接文本框的整段内容存放在首框，后续框以 `id` 和 `seq` 标识所属文本流和位置。本次 Word 重存时将首框和后续框的 `id` 一起从 7 改为 1。Strict 样本的 `a:graphicData/@uri` 仍为微软形状扩展 URI，载荷却写成了 `wp:wsp`，其中的文字位于 `wp:txbx/wne:txbxContent`。

## 规范

### 图形数据与命名空间

[ECMA-376 第四版](https://ecma-international.org/publications-and-standards/standards/ecma-376/) Part 1 §17.3.3.9、§20.1.2.2.16–§20.1.2.2.17、§20.4 及 Part 1、Part 4 附录 A.4.1、A.4.4 定义[行内与浮动绘图](./drawing-inline-anchor.md)。`w:drawing` 中的 `wp:inline` 或 `wp:anchor` 含一个 `a:graphic`，其中恰有一个 `a:graphicData`。后者必填无前缀的 `uri`（`xsd:token`），允许 `0..*` 个通配子元素，`processContents="strict"`。该 XSD 没有把属性值和子元素命名空间绑定为等式。

[MS-ODRAWXML §2.2.7.3](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-odrawxml/1ba79d37-c640-41dc-ba4e-9180ed31651e) 和 [§2.2.7.4](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-odrawxml/d97ae943-93d6-47ff-a261-6fca341fc5a8) 给出以下兼容分支。两行的 URI 同时用于 `mc:Choice/@Requires` 所列前缀的绑定和 `a:graphicData/@uri` 的值。

| 前缀 | URI | `a:graphicData` 中的全局元素 |
| --- | --- | --- |
| `wps` | `http://schemas.microsoft.com/office/word/2010/wordprocessingShape` | `wps:wsp` |
| `wpg` | `http://schemas.microsoft.com/office/word/2010/wordprocessingGroup` | `wpg:wgp` |

这两节的 `Choice` 内放完整的 `w:drawing`，回退为 VML 的 `w:pict`。按 ECMA-376 Part 3 §10.2.1–§10.2.3、§13，`mc:AlternateContent` 中按序取首个能理解其所要求全部命名空间的分支，无匹配时取可选的 `mc:Fallback`。以下区分三套同名声明。

- 微软扩展 [§5.2](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-odrawxml/f73ea06d-4749-4611-b20b-755df087eb21) 和 [§5.4](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-odrawxml/fbe733bf-85e2-46f9-b548-9292b44670ce) 在上述两个命名空间分别定义形状和组合。两份 XSD 均导入 2006 年的 DrawingML Main，局部元素有命名空间，局部属性无前缀。
- ECMA-376 第四版两套 `dml-wordprocessingDrawing.xsd` 均在各自的 `wp` 下定义全局 `wp:wsp`、`wp:wgp` 和局部 `wp:grpSp`。其 `wp:txbx` 要求恰好一个 `wp:txbxContent`，之后可有一个 `wp:extLst`（Part 1 §20.4.2.32、§20.4.2.34、§20.4.2.37–§20.4.2.39、§20.4.2.42，附录 A.4.4）。
- Part 4 §14.8.1.1、附录 A.1 另在 Transitional 的 `w` 下声明全局 `w:txbxContent`。Part 1 附录 A.1 的 Strict `wml.xsd` 没有该全局声明。

### 形状与文字属性

[MS-ODRAWXML §2.13.3.3](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-odrawxml/69190647-27d1-4890-8089-a8aca57becb9) 与 §5.2 的 `CT_WordprocessingShape` 按下列顺序排列。`?` 表示零或一次，`*` 表示零或多次，竖线表示择一，无后缀为恰好一次。

```text
wps:cNvPr?
(wps:cNvSpPr | wps:cNvCnPr)
wps:spPr
wps:style?
wps:extLst?
(wps:txbx | wps:linkedTxbx)?
wps:bodyPr
```

**正文比 XSD 更窄**。当直接父元素为 `a:graphicData` 时禁止 `wps:cNvPr`，其他位置要求存在，包括组内形状。XSD 统一写作 `0..1`。组合的 `wpg:cNvPr` 也有同一条件。二者均为 `a:CT_NonVisualDrawingProps`，必填 `id`（无符号 32 位整数）、`name`（字符串），可选 `descr`、`title`（默认空串）和 `hidden`（默认假），依次可含 `a:hlinkClick`、`a:hlinkHover`、`a:extLst` 各一次。

按 ECMA-376 Part 1 §20.4.2.22–§20.4.2.28、§20.4.2.35–§20.4.2.36 和附录 A.4.1，以下各项内部的 DrawingML 子元素属于 `a`。

- `wps:cNvSpPr` 的布尔属性 `txBox` 可选，默认假，表示是否专为文本框。普通形状也可有文字。其内依次可有 `a:spLocks`、`a:extLst`。连接符用 `wps:cNvCnPr`，依次可有 `a:cxnSpLocks`、`a:stCxn`、`a:endCxn`、`a:extLst`，各至多一次。两个端点各必填无符号 32 位的 `id` 和 `idx`。
- `wps:spPr`（`CT_ShapeProperties`）依次可含变换、几何（`a:prstGeom` 或 `a:custGeom`）、填充、线条、效果、`a:scene3d`、`a:sp3d`、`a:extLst` 各一项，可带 `bwMode`。[MS-ODRAWXML 附录 B 注 120–123](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-odrawxml/25473cfd-41bc-44b9-9cf9-c863922c6bb8) 单列 Word 2010 的行为，包括要求形状具备几何，以及画布直接子形状省略 `cNvPr` 的情形。
- `wps:style`（`CT_ShapeStyle`）一旦出现，依次必有 `a:lnRef`、`a:fillRef`、`a:effectRef`、`a:fontRef` 各一个。四者均必填 `idx`，前三者为无符号 32 位整数，最后一个为 `major`、`minor` 或 `none`。
- 形状自身的 `wps:extLst` 位于文本框之前。它与文本框、组合及图形框各自的扩展列表均为 `a:CT_OfficeArtExtensionList`，含 `0..*` 个 `a:ext`，每项必填 `uri`（`xsd:token`），内部通配子元素为 `0..*`，`processContents="lax"`。

`wps:txbx` 和 `wps:linkedTxbx` 属于同一个可选选择组，同一形状同时声明两者不符合 §5.2。即使两者都省略，末尾仍要求 `wps:bodyPr`。其类型 `a:CT_TextBodyProperties` 允许空元素。按 Part 1 §21.1.2.1.1 和附录 A.4.1，子元素依次为可选的 `a:prstTxWarp`、自动调整选项（`a:noAutofit`、`a:normAutofit`、`a:spAutoFit` 三选一）、`a:scene3d`、三维文字选项（`a:sp3d` 或 `a:flatTx`）、`a:extLst`，每项至多一次。属性均可选，以下为正文的省略含义，XSD 中只有 `upright` 显式声明默认值。

| 属性 | 声明值 | 省略时 |
| --- | --- | --- |
| `rot` | 有符号 32 位整数，每度 60000 单位 | 0 |
| `lIns`、`rIns`、`tIns`、`bIns` | `ST_Coordinate32`，无单位时为有符号 32 位整数 EMU，亦可带 `ST_UniversalMeasure` 单位 | 左右各 91440，上下各 45720 EMU |
| `numCol`、`spcCol` | 栏数 1–16，栏距为 0–2147483647 EMU 的整数 | 1、0 |
| `vert` | `horz`、`vert`、`vert270`、`wordArtVert`、`eaVert`、`mongolianVert`、`wordArtVertRtl` | `horz` |
| `wrap`、`anchor` | 分别为 `none` / `square` 和 `t` / `ctr` / `b` / `just` / `dist` | `square`、`t` |
| `horzOverflow`、`vertOverflow` | 均可取 `overflow`、`clip`，后者还可取 `ellipsis` | 均为 `overflow` |
| `spcFirstLastPara`、`rtlCol`、`fromWordArt`、`anchorCtr`、`forceAA`、`upright`、`compatLnSpc` | 布尔值 `true`、`false`、`1`、`0` | 均为假 |

`wps:wsp` 自身另有可选布尔属性 `normalEastAsianFlow`，默认假。§2.13.3.3 规定为真时忽略 `bodyPr/@vert`，采用 `ST_TextDirection` 的 `tbV` 方向。界面选项见 [Microsoft Support 的文本方向和位置说明](https://support.microsoft.com/en-us/word/set-text-direction-and-position-in-a-shape-or-text-box-in-word)。

### 首框、后续框与块级内容

[MS-ODRAWXML §2.13.3.2](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-odrawxml/9ef316cc-3b39-4765-89ac-f8524fab383b)、[§2.13.3.1](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-odrawxml/bddd410e-b5a3-4af0-b5ac-96074a6d25e8) 和 §5.2 区分同一文本流（text box story）的两个位置。以下 `id`、`seq` 均为无前缀的 `xsd:unsignedShort`，十进制整数范围为 0–65535。

- `wps:txbx`（`CT_TextboxInfo`）只出现在首框，包含整条文本流的文字。`id` 可选，默认 0。正文要求各首框的标识在文档中唯一。XSD 按序允许 `w12:txbxContent`、`wne:txbxContent`、`wps:extLst` 各零或一次。`w12` 绑定到 `http://schemas.openxmlformats.org/wordprocessingml/2006/main`，即下文 Transitional 的 `w`。`wne` 绑定到 `http://schemas.microsoft.com/office/word/2006/wordml`。**正文与 XSD 的表达不同**。正文要求 Strict 用后者替代前者，XSD 的序列本身允许两个容器均省略或依次出现。
- `wps:linkedTxbx`（`CT_LinkedTextboxInformation`）在首框禁止，在每个后续框必需。只有一个可选子元素 `wps:extLst`。`id` 和 `seq` 均必填，前者是首框的文本流标识，后者是当前形状在流中的位置。**正文比 XSD 更窄**，要求 `seq` 大于 0 且同一 `id` 内唯一。该条未规定序号必须连续。

Part 4 附录 A.1 的 `w:CT_TxbxContent` 和两套附录 A.4.4 的 `wp:CT_TxbxContent` 都引用 `w:EG_BlockLevelElts`（`1..*`）。该组的两个分支 `EG_BlockLevelChunkElts` 和 `w:altChunk` 均可出现零次，因此空序列也能匹配。前一分支经 `EG_ContentBlockContent` 展开，直接子元素包括以下内容。

- 段落 `w:p`、表格 `w:tbl`、块级自定义 XML `w:customXml` 和结构化文档标签 `w:sdt`（`CT_SdtBlock`）。`w:sectPr` 不在此组内。
- 经 `EG_RunLevelElts` 可出现 `w:proofErr`、`w:permStart`、`w:permEnd`，以及 `w:ins`、`w:del`、`w:moveFrom`、`w:moveTo`（`CT_RunTrackChange`）和 `m:oMathPara`、`m:oMath`。
- 经 `EG_RangeMarkupElements` 可出现书签、移动范围、批注范围（`w:commentRangeStart`、`w:commentRangeEnd`）及自定义 XML 修订范围的起止标记。普通 `w:r` 和 `w:drawing` 不在这组直接子元素中，段落内的 `w:r` 可含 `w:drawing`。

**正文另有限制**。Part 4 §14.8.1.1 对 VML 文本框、Part 1 §20.4.2.38 对 DrawingML 文本框均禁止引用其他文档故事（批注、脚注、尾注）以及嵌套的 `txbxContent`，后者还禁止 VML。范围标记出现在 XSD 中与正文对故事引用的限制是两项不同的事实。上述条款没有一概禁止不含第二层文本框的绘图。[MS-OI29500 §2.1.1779](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-oi29500/dc83bfa3-db21-4eb4-b3c0-63b11f2575d3) 还记载 Word 不允许在尾注、脚注、批注或其他文本框中放文本框内容，其关于 `wne` 的说明针对 VML 的兼容分支。

### 组合与图形框

[MS-ODRAWXML §2.16.3.2](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-odrawxml/c89701a2-99ac-4948-b84f-1eaecc69dfa0) 和 §5.4 的全局 `wpg:wgp` 与局部 `wpg:grpSp` 同为 `CT_WordprocessingGroup`。

```text
wpg:cNvPr?
wpg:cNvGrpSpPr
wpg:grpSpPr
(wps:wsp | wpg:grpSp | wpg:graphicFrame | pic:pic | w14:contentPart)*
wpg:extLst?
```

- 直接位于 `a:graphicData` 下的组合不带 `wpg:cNvPr`，内层组合必带。`wpg:cNvGrpSpPr` 依次可含 `a:grpSpLocks`、`a:extLst` 各一次。`wpg:grpSpPr`（`CT_GroupShapeProperties`）可带 `bwMode`，依次可有变换、填充、效果、`a:scene3d`、`a:extLst` 各一项。
- 组变换 `a:xfrm`（`CT_GroupTransform2D`）依次可含 `a:off`、`a:ext`、`a:chOff`、`a:chExt` 各一次。前两项记录组的位置和尺寸，后两项记录子坐标系的原点和范围。两类偏移必填 `x`、`y`，两类尺寸必填 `cx`、`cy`，无单位整数以 EMU 计。`rot` 默认 0，`flipH`、`flipV` 默认假。
- 成员可混排，XSD 没有规定最少两个成员。嵌套使用 `wpg:grpSp`。图片沿用 `pic:pic`，内容部件引用为 `w14:contentPart`（`http://schemas.microsoft.com/office/word/2010/wordml`）。ECMA-376 第四版 `wp:wgp` 对应位置则为 `wp:wsp`、`wp:grpSp`、`wp:graphicFrame`、`pic:pic`、`wp:contentPart`。
- [§2.16.3.1](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-odrawxml/8ae0d876-8e2a-405f-b9c1-3e777d3f8a40) 的 `wpg:graphicFrame`（`CT_GraphicFrame`）依次必有 `wpg:cNvPr`、`wpg:cNvFrPr`、`wpg:xfrm`（`CT_Transform2D`）、`a:graphic` 各一份，最后可有一个 `wpg:extLst`。`a:graphic` 内另有自己的 `a:graphicData`。

## Word for Mac 16.118.1（16.118.26121929，系统语言 zh-Hans-CN）实测

### 原生写出

以下均为合成输入经 Word 打开，未用界面创建。沿用[主文档最小包](./document.md)，正文只有一个段落。除 Strict 组外使用 Transitional。用[重存脚本](../../../.agents/skills/verify-ooxml-rule/scripts/word-roundtrip.sh)逐份打开独立副本，核对路径、只读状态和段落数，标脏、原位保存、关闭，再解包比较。Strict 和边界输入使用 `--probe-dialogs --timeout 15`。下述成功重存组均读到可写、1 段，脚本未捕获模态框。段落数是文档对象的读数。

**1．段落与表格。** 唯一的 `w:r` 如下，省略命名空间声明。回退分支为空，未提供 VML 副本。

```xml
<w:r>
  <mc:AlternateContent>
    <mc:Choice Requires="wps">
      <w:drawing>
        <wp:inline>
          <wp:extent cx="1828800" cy="1828800"/>
          <wp:docPr id="1" name="D1"/>
          <a:graphic>
            <a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">
              <wps:wsp>
                <wps:cNvSpPr txBox="1"/>
                <wps:spPr>
                  <a:xfrm><a:off x="0" y="0"/><a:ext cx="1828800" cy="1828800"/></a:xfrm>
                  <a:prstGeom prst="rect"><a:avLst/></a:prstGeom>
                </wps:spPr>
                <wps:txbx>
                  <w:txbxContent>
                    <w:p><w:r><w:t>A</w:t></w:r></w:p>
                    <w:tbl>
                      <w:tblPr/><w:tblGrid><w:gridCol w:w="1440"/></w:tblGrid>
                      <w:tr><w:tc><w:p><w:r><w:t>B</w:t></w:r></w:p></w:tc></w:tr>
                    </w:tbl>
                  </w:txbxContent>
                </wps:txbx>
                <wps:bodyPr/>
              </wps:wsp>
            </a:graphicData>
          </a:graphic>
        </wp:inline>
      </w:drawing>
    </mc:Choice>
    <mc:Fallback/>
  </mc:AlternateContent>
</w:r>
```

重存保留 `Requires="wps"`、空回退、行内外框、形状 URI、矩形几何、`txBox="1"` 和空 `wps:bodyPr`，仍未写 `wps:txbx/@id`。文字 A、B 均在原位置。`w:txbxContent` 直接子元素由 `p → tbl` 变为 `p → tbl → p`，末段无文本片段。`w:gridCol/@w:w` 从 1440 变为 143，表宽和单元格宽均写为 `w:type="auto" w:w="0"`。

**2．无文字矩形和一对链接文本框。** 同一段落依次放三个上述 `w:r`，外框 `id` 为 1、2、3，名称为 D1、D2、D3。第一份删去 `txBox` 属性和整个 `wps:txbx`，第二份改为 `<wps:txbx id="7">` 且容器内仅一段 `Chain`，第三份用 `<wps:linkedTxbx id="7" seq="1"/>` 替换整个首框声明。

重存仍有三个独立的兼容分支容器，外框标识不变。第一份直接按 `wps:cNvSpPr`、`wps:spPr`、`wps:bodyPr` 写回，未补文本框。第二份变为 `<wps:txbx id="1">`，保留 `Chain`。第三份变为 `<wps:linkedTxbx id="1" seq="1"/>`，没有内容容器。仅观察到此对标识同步变化，未确定一般编号顺序。

**3．嵌套组合。** 基线的 `Requires` 改为 `wpg`，`uri` 改为组合 URI。成员按下列顺序放置。两个形状沿用第 2 组的无文字矩形，图片沿用[行内图片](./drawing-inline-anchor.md)的 `pic:pic` 和 1 × 1 红色 RGB PNG。下表尺寸均为正方形边长，单位 EMU，所有纵偏移为 0。

| 元素（按文档顺序） | 自身 `cNvPr` 的 `id`、`name` | 横偏移 | 边长 |
| --- | --- | --- | --- |
| `wpg:wgp` | 省略 | 0 | 1828800 |
| 外组的 `wps:wsp` | 2、S2 | 0 | 914400 |
| 外组的 `wpg:grpSp` | 3、G | 914400 | 914400 |
| 内组的 `wps:wsp` | 4、S4 | 0 | 457200 |
| 内组的 `pic:pic` | 5、P | 457200 | 457200 |

两组均有空 `wpg:cNvGrpSpPr` 和 `wpg:grpSpPr/a:xfrm`，`a:chOff` 为 (0, 0)，`a:chExt` 与各自 `a:ext` 相同。重存保留 `Requires="wpg"`、组合 URI、两级结构、成员顺序、上述标识与变换。图片 `a:blip/@r:embed` 由 `im` 改为 `rId4`，主文档关系中的目标仍是 `media/image1.png`。

### Strict 的载荷与内容容器

**4．两种输入容器。** 采用[主文档](./document.md)的 Strict 包根关系和 `r`，根声明 `w:conformance="strict"`。同段放两个基线形状，外框标识为 1、2，名称为 D1、D2。两者均用 `Requires="wps"` 和形状扩展 URI，仅含一个文字段落。第一份为 `wps:txbx id="7"`、Strict `w:txbxContent`、文字 `StrictW`，第二份为 `wps:txbx id="8"`、`wne:txbxContent`、文字 `StrictWne`。这里的 Strict 指包关系、标准命名空间与根属性。第一份容器名不在 Strict 的 `wml.xsd` 或微软 §5.2 的两个引用之中。

| 前缀 | 本组 URI | 重存时的使用位置 |
| --- | --- | --- |
| `w` | `http://purl.oclc.org/ooxml/wordprocessingml/main` | 文档、绘图、框内的 `p`、`r`、`t` |
| `a` | `http://purl.oclc.org/ooxml/drawingml/main` | `graphic`、`graphicData`、变换与几何 |
| `wp` | `http://purl.oclc.org/ooxml/drawingml/wordprocessingDrawing` | 行内外框及 `wsp`、`cNvSpPr`、`spPr`、`txbx`、`bodyPr` |
| `wps` | `http://schemas.microsoft.com/office/word/2010/wordprocessingShape` | 两处 `graphicData/@uri` 仍是该字符串，未再声明 `xmlns:wps` |
| `wne` | `http://schemas.microsoft.com/office/word/2006/wordml` | 两个 `txbxContent` |

重存保留 Strict 关系与根属性。两处都直接写出 `w:r/w:drawing`，不再有 `mc:AlternateContent`。两个 `wp:txbx` 均省略 `id`，文字各自保留。第一处的局部输出如下，略去段落标识。

```xml
<wp:txbx>
  <wne:txbxContent>
    <w:p><w:r><w:t>StrictW</w:t></w:r></w:p>
  </wne:txbxContent>
</wp:txbx>
```

**规范与实测存在差异**。内容容器的命名空间与 MS-ODRAWXML §2.13.3.2 对 Strict 的说明一致，父元素却属于 Strict 的 `wp`。ECMA-376 第四版附录 A.4.4 的 `wp:txbx` 要求 `wp:txbxContent`，本次两处均为 `wne:txbxContent`。这一组合需维护者确认。两种输入在同一文档内，未分别测试单独出现的情形。

### 边界输入读取与重存

以下每份均从第 1 组独立改动。

**5．空内容。** 将整个内容容器换成 `<w:txbxContent/>`。重存保留 `wps:txbx` 和内容容器，容器内补入一个带段落标识、无子元素的 `w:p`。

**6．缺少文字属性。** 仅删除末尾的 `<wps:bodyPr/>`。脚本捕获 `error`，提示“Word 在试图打开文件时遇到错误”，点“确定”后未取得重存件。此前未捕获恢复询问。

**7．框内绘图。** 在 A 所在 `w:r` 中紧接 `w:t` 加入一个 `w:drawing`，无内层兼容分支。沿用第 2 组无文字矩形，外框标识为 2、名称 D2，`wp:extent` 与 `a:ext` 的宽高均为 457200 EMU。内层没有 `wps:txbx` 或第二个 `txbxContent`。脚本取得可写文档，读到 1 段，打开期间未捕获模态框。原位保存返回自动化错误 `-1708`（文档对象不理解 `save` 消息），当时的副本与输入逐字节相同。未取得重存件，不能确定内层绘图是否被保留，也不能据此判定 Word 拒绝打开该结构。

## 未实测范围

同一形状同时声明 `wps:txbx` 和 `wps:linkedTxbx` 的重存行为未实测。连接符、显式样式和扩展载荷、组内图形框及内容部件、框内批注标记、修订和结构化文档标签、嵌套文本框、链接序号边界及多文本流均未实测。界面创建、文字跨框流动、排版、非阻塞提示、其他 Strict 组合、其他语言环境、Windows 版和网页版 Word 未实测。
