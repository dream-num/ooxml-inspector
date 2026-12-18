# 公共幻灯片画布数据（`p:cSld` / `p:bg` / `p:spTree`）

幻灯片（`slide*.xml`）、版式（`slideLayout*.xml`）、母版（`slideMaster*.xml`）与备注页（`notesSlide*.xml`）共享同一套公共画布结构 `<p:cSld>`（`CT_CommonSlideData`），由可选背景 `<p:bg>` 与必填形状树 `<p:spTree>` 组成。形状树内的对象（`<p:sp>`、`<p:pic>`、`<p:cxnSp>`、`<p:grpSp>`、`<p:graphicFrame>`、`<p:contentPart>`）在 PresentationML 宿主外壳内直接嵌套 DrawingML（`a:`）几何、填充、图片与文本子树；`<p:cSld>` 与对象 `<p:nvPr>` 在原生写出中广泛携带 `<p:extLst>` 私有扩展。

## 规范

以下条款均核对自 ECMA-376 Part 1（Strict `pml.xsd` / `dml-main.xsd`）与 Part 4（Transitional `pml.xsd`）；`CT_CommonSlideData`、`CT_GroupShape`、`CT_Shape`、`CT_Placeholder` 与 `EG_Background` 的元素顺序与属性定义在 Strict 与 Transitional 下完全一致，差异仅在命名空间 URI（PresentationML / DrawingML / Relationships）与 DrawingML 百分比词法。

- **`CT_CommonSlideData`（`<p:cSld>`，ECMA-376 Part 1 §19.3.1.16）**：
  - 属性：`name`（可选 `xsd:string`，XSD 默认 `""`）。
  - 子元素严格顺序：`bg`（`0..1`）、`spTree`（**`1..1` 必填**）、`custDataLst`（`0..1`）、`controls`（`0..1`）、`extLst`（`0..1`，`CT_ExtensionList`）。
- **`CT_Background`（`<p:bg>`，ECMA-376 Part 1 §19.3.1.2）**：
  - 属性：`bwMode`（可选 `a:ST_BlackWhiteMode`，11 个枚举值：`clr`、`auto`、`gray`、`ltGray`、`invGray`、`grayWhite`、`blackGray`、`blackWhite`、`black`、`white`、`hidden`；XSD 默认 `white`）。
  - 子元素（`EG_Background`，二选一且必填其一）：
    - `bgPr`（`CT_BackgroundProperties`）：属性 `shadeToTitle`（可选 `xsd:boolean`，默认 `false`）；子元素顺序为 `a:EG_FillProperties`（**`1..1` 必填**）、`a:EG_EffectProperties`（`0..1`，如 `<a:effectLst/>` 或 `<a:effectDag>`）、`extLst`（`0..1`）。
    - `bgRef`（`a:CT_StyleMatrixReference`）：必填属性 `idx`（`a:ST_StyleMatrixColumnIndex`，`xsd:unsignedInt`；主题背景样式矩阵习惯使用 `1001` 起步），可选单个 `a:EG_ColorChoice` 子元素（`0..1`）。
- **`CT_GroupShape`（`<p:spTree>` 与 `<p:grpSp>`，ECMA-376 Part 1 §19.3.1.22 / §19.3.1.45）**：
  - 子元素顺序：`nvGrpSpPr`（`1..1`：`cNvPr`、`cNvGrpSpPr`、`nvPr`）、`grpSpPr`（`1..1`，`a:CT_GroupShapeProperties`）、任意数量混合子对象（`sp` / `grpSp` / `graphicFrame` / `cxnSp` / `pic` / `contentPart`；对象位可出现 Part 3 `<mc:AlternateContent>` 兼容性分支）、`extLst`（`0..1`，`CT_ExtensionListModify`，含可选布尔属性 `mod`，默认 `false`）。
- **六类形状树对象**：
  1. **`<p:sp>`（`CT_Shape`，§19.3.1.43）**：可选布尔属性 `useBgFill`（默认 `false`）；子元素顺序为 `nvSpPr`（`1..1`：`cNvPr`、`cNvSpPr` 含可选布尔 `txBox` 默认 `false`、`nvPr`）、`spPr`（`1..1`）、`style`（`0..1`）、`txBody`（`0..1`）、`extLst`（`0..1`，`CT_ExtensionListModify`）。
  2. **`<p:pic>`（`CT_Picture`，§19.3.1.37）**：子元素顺序为 `nvPicPr`（`1..1`：`cNvPr`、`cNvPicPr`、`nvPr`）、`blipFill`（`1..1`）、`spPr`（`1..1`）、`style`（`0..1`）、`extLst`（`0..1`，`CT_ExtensionListModify`）。
  3. **`<p:cxnSp>`（`CT_Connector`，§19.3.1.19）**：子元素顺序为 `nvCxnSpPr`（`1..1`：`cNvPr`、`cNvCxnSpPr`、`nvPr`）、`spPr`（`1..1`）、`style`（`0..1`）、`extLst`（`0..1`，`CT_ExtensionListModify`）。
  4. **`<p:grpSp>`（`CT_GroupShape`，§19.3.1.22）**：递归嵌套与 `<p:spTree>` 同构。
  5. **`<p:graphicFrame>`（`CT_GraphicalObjectFrame`，§19.3.1.21）**：可选属性 `bwMode`（`a:ST_BlackWhiteMode`）；子元素顺序为 `nvGraphicFramePr`（`1..1`：`cNvPr`、`cNvGraphicFramePr`、`nvPr`）、`xfrm`（`1..1`，`a:CT_Transform2D`）、`a:graphic`（`1..1`，内含 `<a:graphicData uri="...">` 承载图表 `<c:chart r:id="..."/>`、表格 `<a:tbl>` 或其他图形对象）、`extLst`（`0..1`，`CT_ExtensionListModify`）。
  6. **`<p:contentPart>`（`CT_Rel`，§19.3.1.14）**：必填属性 `r:id`。
- **应用级非视觉属性与占位符（`CT_ApplicationNonVisualDrawingProps` / `<p:nvPr>`，§19.3.1.33；`CT_Placeholder` / `<p:ph>`，§19.3.1.36）**：
  - `<p:nvPr>` 可选布尔属性 `isPhoto`（默认 `false`）、`userDrawn`（默认 `false`）；子元素顺序为 `ph`（`0..1`）、`a:EG_Media`（`0..1`）、`custDataLst`（`0..1`）、`extLst`（`0..1`，`CT_ExtensionList`）。
  - `<p:ph>` 可选属性：`type`（`ST_PlaceholderType`，16 个枚举值：`title`、`body`、`ctrTitle`、`subTitle`、`dt`、`sldNum`、`ftr`、`hdr`、`obj`、`chart`、`tbl`、`clipArt`、`dgm`、`media`、`sldImg`、`pic`，XSD 默认 `obj`）、`orient`（`ST_Direction`：`horz` | `vert`，默认 `horz`）、`sz`（`ST_PlaceholderSize`：`full` | `half` | `quarter`，默认 `full`）、`idx`（`xsd:unsignedInt`，默认 `0`）、`hasCustomPrompt`（`xsd:boolean`，默认 `false`）；可选子元素 `extLst`（`CT_ExtensionListModify`）。

## PowerPoint for Mac 16.115.3（16.115.26112915，zh-CN）实测

### 原生写出

以下观察均来自[形状与背景样张](../../../packages/pptx/tests/fixtures/powerpoint-native/common-slide/shapes-and-background.pptx)：

- **两种背景声明（`bgPr` 与 `bgRef`）**：
  - 第 2 页显式关闭“跟随母版背景”并设置浅蓝纯色背景后，在 `ppt/slides/slide2.xml` 中写出：
    ```xml
    <p:bg>
      <p:bgPr>
        <a:solidFill><a:srgbClr val="F0F8FF"/></a:solidFill>
        <a:effectLst/>
      </p:bgPr>
    </p:bg>
    ```
    省略 `p:bg/@bwMode` 与 `p:bgPr/@shadeToTitle`，并在填充后附带空 `<a:effectLst/>`。
  - 同一文件的 `ppt/slideMasters/slideMaster1.xml` 原生写出主题背景引用：`<p:bg><p:bgRef idx="1001"><a:schemeClr val="bg1"/></p:bgRef></p:bg>`。
- **`<p:cSld>` 名称与扩展**：
  - `slide1.xml`、`slide2.xml` 与 `slideMaster1.xml` 均省略 `p:cSld/@name`，而 `slideLayout1.xml` 显式写出 `<p:cSld name="标题幻灯片">`。
  - `slide1.xml` 与 `slide2.xml` 均在 `<p:cSld>` 末尾写出 `<p:extLst><p:ext uri="{BB962C8B-B14F-4D97-AF65-F5344CB8AC3E}"><p14:creationId .../></p:ext></p:extLst>`。
- **占位符形状、普通自选形状与独立文本框**：
  - 第 1 页标题占位符写出 `<p:ph type="ctrTitle"/>`（省略 `idx`），副标题占位符写出 `<p:ph type="subTitle" idx="1"/>`，两者均写出空 `<p:spPr/>` 与 `<p:txBody>`。
  - 第 1 页圆角矩形自选形状写出完整 `<p:spPr>`（`a:xfrm` + `a:prstGeom prst="roundRect"`）、`<p:style>`（含 `lnRef`/`fillRef`/`effectRef`/`fontRef`）与 `<p:txBody>`，`<p:cNvSpPr/>` 省略 `txBox`。
  - 第 2 页独立文本框显式写出 `<p:cNvSpPr txBox="1"/>` 与 `<a:noFill/>`。
- **连接线与表格框架**：
  - 第 1 页直线连接符写出 `<p:cxnSp>`，含 `<p:nvCxnSpPr>`、`<p:spPr>`（`a:xfrm flipH="1" flipV="1"`、`prst="straightConnector1"`）与 `<p:style>`。
  - 第 2 页 2×2 表格写出 `<p:graphicFrame>`，`<p:nvGraphicFramePr>/<p:nvPr>` 内携带 `<p:extLst>`（`p14:modId`），主体为 `<p:xfrm>` + `<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table"><a:tbl>...</a:tbl></a:graphicData></a:graphic>`。

## 未实测范围

Windows PowerPoint、PowerPoint for the Web、原生 `<p:pic>` 图片插入（本机沙盒授权限制下脚本插入图片超时，留待后续交互制样补充）、原生 `<p:grpSp>` 组合形状、`<p:contentPart>`、嵌入式图表 `<p:graphicFrame>`（含 `c:chart` 与 `cx:chart` `<mc:AlternateContent>` 分支）、`<p:bg/@bwMode>`、`<p:bgPr/@shadeToTitle>`、`<p:sp/@useBgFill>`、`<p:nvPr/@isPhoto>` / `userDrawn` / `a:EG_Media`、`<p:ph>` 除 `type`/`idx` 外的属性及 `CT_ExtensionListModify/@mod` 的重存行为均未实测。
