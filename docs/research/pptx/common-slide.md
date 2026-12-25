# 公共幻灯片画布数据（`p:cSld` / `p:bg` / `p:spTree`）

幻灯片（`slide*.xml`）、版式（`slideLayout*.xml`）、母版（`slideMaster*.xml`）与备注页（`notesSlide*.xml`）共享同一套公共画布结构 `<p:cSld>`（`CT_CommonSlideData`），由可选背景 `<p:bg>` 与必填形状树 `<p:spTree>` 组成。PowerPoint 原生写出中，显式纯色背景在 `<p:bgPr>` 填充后附带空 `<a:effectLst/>`，母版以 `<p:bgRef idx="1001">` 引用主题背景样式矩阵首项，版式显式写出 `p:cSld/@name`，且 `<p:cSld>` 与 `<p:nvPr>` 广泛携带 `<p:extLst>` 私有扩展。

## 规范

以下条款核对自 [ECMA-376 第四版](https://ecma-international.org/wp-content/uploads/ECMA-376_4th_edition_december_2012.zip) Part 1（Strict）与 Part 4（Transitional）的 `pml.xsd`、`dml-main.xsd`；`CT_CommonSlideData`、`CT_GroupShape`、`CT_Shape`、`CT_Placeholder` 与 `EG_Background` 的元素顺序与属性定义在 Strict 与 Transitional 下完全一致，差异仅在命名空间 URI（PresentationML / DrawingML / Relationships）与 DrawingML 百分比词法。

- **`CT_CommonSlideData`（`<p:cSld>`，ECMA-376 Part 1 §19.3.1.16）**：
  - 属性：`name`（可选 `xsd:string`，XSD 默认 `""`）。
  - 子元素严格顺序：`bg`（`0..1`）、`spTree`（**`1..1` 必填**）、`custDataLst`（`0..1`）、`controls`（`0..1`）、`extLst`（`0..1`，`CT_ExtensionList`）。
- **`CT_Background`（`<p:bg>`，ECMA-376 Part 1 §19.3.1.2）**：
  - 属性：`bwMode`（可选 `a:ST_BlackWhiteMode`，11 个枚举值：`clr`、`auto`、`gray`、`ltGray`、`invGray`、`grayWhite`、`blackGray`、`blackWhite`、`black`、`white`、`hidden`；XSD 默认 `white`）。
  - 子元素（`EG_Background`，二选一且必填其一）：
    - `bgPr`（`CT_BackgroundProperties`）：属性 `shadeToTitle`（可选 `xsd:boolean`，默认 `false`）；子元素顺序为 `a:EG_FillProperties`（**`1..1` 必填**）、`a:EG_EffectProperties`（`0..1`，如 `<a:effectLst/>` 或 `<a:effectDag>`）、`extLst`（`0..1`）。
    - `bgRef`（`a:CT_StyleMatrixReference`，ECMA-376 Part 1 §19.3.1.3）：必填属性 `idx`（`a:ST_StyleMatrixColumnIndex`，`xsd:unsignedInt`），可选单个 `a:EG_ColorChoice` 子元素（`0..1`）。**规范明确** `idx` 的索引分段含义：`0` 或 `1000` 表示无背景填充；`1`–`999` 为 1-based 索引指向主题样式矩阵的 `<a:fillStyleLst>`；`>= 1001` 指向 `<a:bgFillStyleLst>`（其中 `1001` 对应第 1 项，依此类推）。
- **`CT_GroupShape`（`<p:spTree>` 与 `<p:grpSp>`，ECMA-376 Part 1 §19.3.1.22 / §19.3.1.45）**：
  - 子元素顺序：`nvGrpSpPr`（`1..1`：`cNvPr`、`cNvGrpSpPr`、`nvPr`）、`grpSpPr`（`1..1`，`a:CT_GroupShapeProperties`）、任意数量混合子对象（`sp` / `grpSp` / `graphicFrame` / `cxnSp` / `pic` / `contentPart`；对象位可出现 Part 3 `<mc:AlternateContent>` 兼容性分支）、`extLst`（`0..1`，`CT_ExtensionListModify`，含可选布尔属性 `mod`，默认 `false`）。
- **六类形状树对象**：
  1. **`<p:sp>`（`CT_Shape`，§19.3.1.43）**：可选布尔属性 `useBgFill`（默认 `false`）；子元素顺序为 `nvSpPr`（`1..1`：`cNvPr`、`cNvSpPr` 含可选布尔 `txBox` 默认 `false`、`nvPr`）、`spPr`（`1..1`）、`style`（`0..1`）、`txBody`（`0..1`）、`extLst`（`0..1`，`CT_ExtensionListModify`）。
  2. **`<p:pic>`（`CT_Picture`，§19.3.1.37）**：子元素顺序为 `nvPicPr`（`1..1`：`cNvPr`、`cNvPicPr`、`nvPr`）、`blipFill`（`1..1`）、`spPr`（`1..1`）、`style`（`0..1`）、`extLst`（`0..1`，`CT_ExtensionListModify`）。
  3. **`<p:cxnSp>`（`CT_Connector`，§19.3.1.19）**：子元素顺序为 `nvCxnSpPr`（`1..1`：`cNvPr`、`cNvCxnSpPr`、`nvPr`）、`spPr`（`1..1`）、`style`（`0..1`）、`extLst`（`0..1`，`CT_ExtensionListModify`）。
  4. **`<p:grpSp>`（`CT_GroupShape`，§19.3.1.22）**：递归嵌套与 `<p:spTree>` 同构。
  5. **`<p:graphicFrame>`（`CT_GraphicalObjectFrame`，§19.3.1.21）**：可选属性 `bwMode`（`a:ST_BlackWhiteMode`）；子元素顺序为 `nvGraphicFramePr`（`1..1`：`cNvPr`、`cNvGraphicFramePr`、`nvPr`）、`xfrm`（`1..1`，`a:CT_Transform2D`）、`a:graphic`（`1..1`，内含 `<a:graphicData uri="...">` 承载图表 `<c:chart r:id="..."/>`、`[MS-ODRAWXML]` 扩展图表 `<cx:chart r:id="..."/>`、表格 `<a:tbl>` 或其他图形对象）、`extLst`（`0..1`，`CT_ExtensionListModify`）。
  6. **`<p:contentPart>`（`CT_Rel`，§19.3.1.14）**：必填属性 `r:id`。
- **应用级非视觉属性与占位符（`CT_ApplicationNonVisualDrawingProps` / `<p:nvPr>`，§19.3.1.33；`CT_Placeholder` / `<p:ph>`，§19.3.1.36）**：
  - `<p:nvPr>` 可选布尔属性 `isPhoto`（默认 `false`）、`userDrawn`（默认 `false`）；子元素顺序为 `ph`（`0..1`）、`a:EG_Media`（`0..1`）、`custDataLst`（`0..1`）、`extLst`（`0..1`，`CT_ExtensionList`）。
  - `<p:ph>` 可选属性：`type`（`ST_PlaceholderType`，16 个枚举值：`title`、`body`、`ctrTitle`、`subTitle`、`dt`、`sldNum`、`ftr`、`hdr`、`obj`、`chart`、`tbl`、`clipArt`、`dgm`、`media`、`sldImg`、`pic`，XSD 默认 `obj`）、`orient`（`ST_Direction`：`horz` | `vert`，默认 `horz`）、`sz`（`ST_PlaceholderSize`：`full` | `half` | `quarter`，默认 `full`）、`idx`（`xsd:unsignedInt`，默认 `0`）、`hasCustomPrompt`（`xsd:boolean`，默认 `false`）；可选子元素 `extLst`（`CT_ExtensionListModify`）。

### 媒体声明

ECMA-376 第四版 Part 1 §20.1.3.1–7、附录 A.4.1 与 Part 4 的 `dml-main.xsd` 在以下约束上一致。Strict 和 Transitional 使用各自的关系命名空间。

- `audioCd` 必须依次声明 `st` 和 `end`，各自必填 `track`（0 至 255），可选 `time`（无符号 32 位整数，单位秒，默认 0）。
- `audioFile`、`videoFile`、`quickTimeFile` 必填 `r:link`，前两者还能声明 `contentType`。这三类与 `audioCd` 均可在末尾带一个 `extLst`。
- `wavAudioFile` 与超链接下的 `snd` 同属 `CT_EmbeddedWAVAudioFile`，必填 `r:embed`，可选 `name`（默认空串），无子元素。

### 图片关系

ECMA-376 第四版 Part 1 §15.2.14、§20.1.8.13 规定图片关系类型末段为 `image`，目标可以在包内或包外。`a:blip` 的 `r:embed` 指向包内图片，`r:link` 描述外部图片。Strict 和 Transitional 的 `dml-main.xsd` 中，`CT_Blip` 引用 `AG_Blob`，两个属性均可省略，默认空串。

### 媒体扩展

ECMA-376 第四版 Part 1 §15.2.2、§15.2.17 的音频和视频关系类型末段分别为 `audio` 和 `video`，均可指向包内或包外。§20.1.3 同时列出 QuickTime 音频和视频。§20.1.3.4 将 `r:link` 描述为外部引用。

[MS-PPTX §2.1.1](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-pptx/922b7818-6e5f-4641-a9c5-fab4063ec124) 的媒体关系类型为 `http://schemas.microsoft.com/office/2007/relationships/media`，可从幻灯片、版式或母版显式引用包内或包外的音视频。

[MS-PPTX §2.2.4](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-pptx/a504076c-0bb2-4aeb-b268-f380b71a74d0) 将 `p:nvPr/p:extLst/p:ext` 的 URI `{DAA4B4D4-6D71-4841-9C94-3DE7FCFB9230}` 对应到 `p14:media`。

- [CT_Media](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-pptx/f8b7e1cb-976e-4f38-8139-f9e5ffa826e8) 正文要求 `r:embed` 和 `r:link` 至少声明一个，同时声明时链接优先。[p14 架构](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-pptx/cc915728-85a4-46a0-a07c-eb5416a5762e) 引用 Transitional DrawingML 的 `AG_Blob`，两个属性均可选，默认空串。
- 按顺序可各有一个 `trim`、`fade`、`bmkLst`、`extLst`。裁剪的 `st` 和 `end`、淡入淡出的 `in` 和 `out` 默认 0。扩展列表的类型为 `p:CT_ExtensionList`，条目为 Transitional PresentationML 命名空间中的 `p:ext`。
- 书签列表可有零到多个 `bmk`。[CT_MediaBookmark](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-pptx/2594f161-c031-4cf3-9608-657c32deef77) 的 `name`、`time` 在 XSD 中均可选。正文要求同一列表中名称和时间分别唯一，时间不超过媒体长度。上述时间均使用与[切换时长](./transition.md)相同的 `ST_UniversalTimeOffset`。

### 变更跟踪扩展

[MS-PPTX §2.2.9](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-pptx/6c8bd1b8-ffc1-4198-ba1d-d52828544d6a) 在两个宿主的 `p:extLst/p:ext` 中定义变更标识。

| 宿主 | URI | 声明 |
| --- | --- | --- |
| `p:cSld` | `{BB962C8B-B14F-4D97-AF65-F5344CB8AC3E}` | [p14:creationId](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-pptx/82a107dd-beeb-4646-8bd2-48f433e1d62e) 在创建幻灯片时生成 |
| `p:nvPr` | `{D42A27DB-BD31-4B8C-83A1-F6EECF244321}` | [p14:modId](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-pptx/c7f10e50-8b6f-42e0-9926-e1d15f6a4861) 随形状修改而更新，正文要求在幻灯片内唯一 |

二者均使用 [CT_RandomId](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-pptx/853d9ddb-5e61-4bc7-8e07-3e3d05f27e2c)，命名空间为 `http://schemas.microsoft.com/office/powerpoint/2010/main`。架构要求 `val` 为必填的 `xsd:unsignedInt`，没有跨形状唯一性约束。

### 对象专属非视觉属性与样式

Part 1 §19.3.1.8–11、§19.3.1.13 与两版 XSD 明确规定，`p:cNvPr` 和 `p:nvPr` 之间必须出现一次对象专属元素。下表按声明顺序列出可选子元素，每项至多一次，末尾还可有一个 `a:extLst`。

| 专属元素 | DrawingML 类型 | 可选子元素 |
| --- | --- | --- |
| `p:cNvSpPr` | `a:CT_NonVisualDrawingShapeProps` | `a:spLocks` |
| `p:cNvPicPr` | `a:CT_NonVisualPictureProperties` | `a:picLocks` |
| `p:cNvCxnSpPr` | `a:CT_NonVisualConnectorProperties` | `a:cxnSpLocks`、`a:stCxn`、`a:endCxn` |
| `p:cNvGraphicFramePr` | `a:CT_NonVisualGraphicFrameProperties` | `a:graphicFrameLocks` |
| `p:cNvGrpSpPr` | `a:CT_NonVisualGroupDrawingShapeProps` | `a:grpSpLocks` |

`txBox`、`preferRelativeResize` 和各锁定属性均为可选布尔值。图片的 `preferRelativeResize` 默认 `true`，其余默认 `false`。连接线的起点和终点各自要求目标对象编号 `id` 与连接点索引 `idx`，两者均为无符号 32 位整数（§20.1.2.2.13、§20.1.2.2.36）。各类锁定属性及 `noUngrp` 的正文歧义见[绘图对象锁定与连接线端点](../drawingml/main/object-locks.md#规范)。

按 §19.3.1.46 和两版 XSD，形状、图片和连接线在 `p:spPr` 后可声明一个 `p:style`（`a:CT_ShapeStyle`）。声明时必须依次包含 `a:lnRef`、`a:fillRef`、`a:effectRef`、`a:fontRef` 各一次。各项必填 `idx`，前三项为无符号 32 位整数，字体为 `major`、`minor` 或 `none`。每项可带一个颜色子元素，颜色可带变换。引用类型与条款见[形状、图片与连接线的样式引用](../drawingml/main/shape-style.md#规范)。

### 画布控件声明

[ECMA-376 第四版](https://ecma-international.org/publications-and-standards/standards/ecma-376/) Part 1 §19.3.1.15、§19.3.2.1 及 Part 1、Part 4 的 `pml.xsd` 中，`controls` 包含零至多个 `control`。每项可依次包含 `extLst`（不带 `mod`）与预览图片 `pic`，均可省略。`AG_Ole` 的 `name`、`showAsIcon`、`r:id`、`imgW` 和 `imgH` 均可省略，名称默认空串，图标标志默认假，宽高为非负 32 位有符号整数。仅 Transitional 允许 `spid`。

解包 [Apache POI 的 keyframes.pptx](https://github.com/apache/poi/blob/e34e5aa20f91862c692afa6f5da86c5f1f32083f/test-data/slideshow/keyframes.pptx)，检查 `ppt/slides/slide15.xml` 和 `slide26.xml` 的 `cSld/controls` 及各自的关系文件。前者声明 `ShockwaveFlash1`，`spid` 为 2053，宽高均为 1828571。后者声明 `WindowsMediaPlayer1`，`spid` 为 3074，宽高为 4315427 和 3820058。两页均省略预览图片，各自的 `rId2` 分别指向 `../activeX/activeX1.xml` 和 `../activeX/activeX2.xml`。两个幻灯片 XML 均通过 Part 4 的 `pml.xsd` 校验。

## PowerPoint for Mac 16.115.3（16.115.26112915，zh-CN）实测

### 原生写出

以下观察均来自[形状与背景样张](../../../packages/pptx/tests/fixtures/powerpoint-native/common-slide/shapes-and-background.pptx)。制样操作以[空白宽屏样张](../../../packages/pptx/tests/fixtures/powerpoint-native/presentation/empty-widescreen.pptx)副本为起点，经 macOS AppleScript 调用 PowerPoint 对象模型完成并保存：
- 第 1 页：以 `slide layout title slide` 新建幻灯片，写入标题/副标题占位符正文，通过 `make new shape`（`autoshape rounded rectangle`）插入圆角矩形并写入文本 `"AutoShape"`，通过 `make new connector`（`connector type:straight`）插入直线连接符；
- 第 2 页：以 `slide layout blank` 新建幻灯片，将 `follow master background` 设为 `false` 并将背景填充前景色设为 RGB `{240, 248, 255}`，通过 `make new text box` 插入独立文本框并写入 `"Standalone TextBox"`，通过 `make new shape table` 插入 2×2 表格。

实测 XML 观察结果：

- **两种背景声明（`bgPr` 与 `bgRef`）**：
  - 第 2 页 `ppt/slides/slide2.xml` 写出：
    ```xml
    <p:bg>
      <p:bgPr>
        <a:solidFill><a:srgbClr val="F0F8FF"/></a:solidFill>
        <a:effectLst/>
      </p:bgPr>
    </p:bg>
    ```
    省略 `p:bg/@bwMode` 与 `p:bgPr/@shadeToTitle`，并在填充后附带空 `<a:effectLst/>`。
  - 同文件的 `ppt/slideMasters/slideMaster1.xml` 原生写出主题背景引用：`<p:bg><p:bgRef idx="1001"><a:schemeClr val="bg1"/></p:bgRef></p:bg>`。
- **`<p:cSld>` 名称与扩展**：
  - `slide1.xml`、`slide2.xml` 与 `slideMaster1.xml` 均省略 `p:cSld/@name`，而 `slideLayout1.xml` 显式写出 `<p:cSld name="标题幻灯片">`。
  - `slide1.xml` 与 `slide2.xml` 均在 `<p:cSld>` 末尾写出 `<p:extLst><p:ext uri="{BB962C8B-B14F-4D97-AF65-F5344CB8AC3E}"><p14:creationId .../></p:ext></p:extLst>`。
- **占位符形状、普通自选形状与独立文本框**：
  - 第 1 页标题占位符写出 `<p:ph type="ctrTitle"/>`（省略 `idx`），副标题占位符写出 `<p:ph type="subTitle" idx="1"/>`，两者均写出 `<p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr>`、空 `<p:spPr/>` 与 `<p:txBody>`。
  - 第 1 页圆角矩形 `Shape_0` 写出完整 `<p:spPr>`（`a:xfrm` + `a:prstGeom prst="roundRect"`）、空 `<p:cNvSpPr/>`（省略 `txBox`）、`<p:txBody>` 以及带 `shade` 变换的 `<p:style>`：
    ```xml
    <p:style><a:lnRef idx="2"><a:schemeClr val="accent1"><a:shade val="15000"/></a:schemeClr></a:lnRef><a:fillRef idx="1"><a:schemeClr val="accent1"/></a:fillRef><a:effectRef idx="0"><a:schemeClr val="accent1"/></a:effectRef><a:fontRef idx="minor"><a:schemeClr val="lt1"/></a:fontRef></p:style>
    ```
  - 第 2 页独立文本框显式写出 `<p:cNvSpPr txBox="1"/>` 与 `<a:noFill/>`。
- **连接线与表格框架**：
  - 第 1 页“直线箭头连接符 6”写出 `<p:cxnSp>`，含空 `<p:cNvCxnSpPr/>`、`<p:spPr>`（`a:xfrm flipH="1" flipV="1"`、`prst="straightConnector1"`）与 `<p:style>`（填充引用 `idx="0"` 仍带颜色子元素）：
    ```xml
    <p:style><a:lnRef idx="2"><a:schemeClr val="accent1"/></a:lnRef><a:fillRef idx="0"><a:schemeClr val="accent1"/></a:fillRef><a:effectRef idx="1"><a:schemeClr val="accent1"/></a:effectRef><a:fontRef idx="minor"><a:schemeClr val="tx1"/></a:fontRef></p:style>
    ```
  - 第 2 页 2×2 表格“表格 2”写出 `<p:graphicFrame>`，含 `<p:cNvGraphicFramePr><a:graphicFrameLocks noGrp="1"/></p:cNvGraphicFramePr>`，`<p:nvPr>` 内携带 `<p:extLst>`（`p14:modId`），主体为 `<p:xfrm>` + `<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table"><a:tbl>...</a:tbl></a:graphicData></a:graphic>`。

### 边界输入读取与重存

在[合成输入](../../../packages/pptx/tests/fixtures/synthetic/media/audio-relationships.pptx)第一页形状树末尾加入图片，使用 1×1 PNG 和 0.25 秒静音 WAV（单声道、16 kHz、16 位 PCM）。在图片的 `p:nvPr` 中写入 `a:audioFile` 和扩展列表中的 `p14:media`。两条关系均省略 TargetMode。

| 对照项 | 合成输入 | [PowerPoint 直接重存件](../../../packages/pptx/tests/fixtures/powerpoint-resaved/media/audio-relationships.pptx) |
| --- | --- | --- |
| `a:audioFile/@r:link`（audio 关系） | rId102 | rId2 |
| `p14:media/@r:embed`（media 关系） | rId103 | rId1 |
| 两条关系在第一页关系表中的目标 | `../media/silence.wav` | `../media/media1.wav` |

重存后这两条关系仍指向同一个包内文件。图片自身的 `p:blipFill/a:blip/@r:embed` 从 `rId101` 改为 `rId4`，对应 `image` 关系的目标从 `../media/icon.png` 改为 `../media/image1.png`。仅脱敏重存件核心属性中的作者和最后修改人，两份文件的副本均可重新打开，均为两页。未验证播放效果、原生插入、其他四类媒体、外部目标及缺失关系的重存行为。

在同一合成输入上，仅改第一页的 `p14:media`，分别打开独立副本并重存。

| 改动 | PowerPoint 结果 |
| --- | --- |
| 移除唯一的 `r:embed`，保留同级标准音频声明 | 无提示打开，重存仍为无关系属性的 `p14:media` |
| 加入 `trim st="10" end="20"`、`fade in="5" out="7"` 和书签 A（50）、B（125） | 四个时间属性与两个书签均保留 |
| 在上一行基础上只把 B 改名为 A | 两个同名书签均保留 |
| 从 A、B 各一个的输入只将 B 的时间改为 50 | 重存仅剩 A（50） |
| 仅添加 `trim st="0.01s"` | 重存写为 `st="10"` |
| 仅添加 `trim st="bad"` | 提示内容有问题并询问修复，取消后未重存 |

未实测媒体扩展在 Strict 文档中的重存、两种关系同时存在时的播放选择和超过媒体长度的时间。

### 变更标识重存

每次单独修改[形状与背景样张](../../../packages/pptx/tests/fixtures/powerpoint-native/common-slide/shapes-and-background.pptx)的 `ppt/slides/slide2.xml`。原始画布的创建标识为 2951703270，表格的修改标识为 1845999949。

| 单一改动 | 打开与重存结果 |
| --- | --- |
| 画布创建标识改为 4294967295 | 无提示，重存保留 |
| 表格修改标识改为 0 | 无提示，重存移除该标识 |
| 把表格的修改标识扩展复制到同页文本框的 `nvPr` | 无提示，重存仅保留表格的标识 |
| 删除表格修改标识的 `val` | 提示修复，取消，未重存 |

同页重复值满足基础类型但违反正文，桌面端仍能打开。未实测其他形状组合的保留顺序。

## 未实测范围

控件样张仅检查 ZIP 和 XML，未在 Office 中打开，未实测控件加载、Strict 写出及重存。

原生 PowerPoint 的 `a:picLocks`、`p:cNvPicPr/@preferRelativeResize`、`a:cxnSpLocks`、`a:stCxn`、`a:endCxn` 与 `a:grpSpLocks` 写出均未实测。

Windows PowerPoint、PowerPoint for the Web、PowerPoint 对 Strict OOXML 公共画布的读取与写出、通过界面交互（非对象模型脚本）制样的写出差异、原生 `<p:pic>` 图片插入（本机沙盒授权限制下脚本插入图片超时，未实测）、原生 `<p:grpSp>` 组合形状、`<p:contentPart>`、嵌入式图表 `<p:graphicFrame>`（含 `c:chart` 与 `cx:chart` `<mc:AlternateContent>` 分支）、`p:bg/@bwMode`、`p:bgPr/@shadeToTitle`、`p:sp/@useBgFill`、`p:nvPr/@isPhoto` / `userDrawn`、`<p:ph>` 除 `type`/`idx` 外的属性及 `CT_ExtensionListModify/@mod` 的重存行为均未实测。
