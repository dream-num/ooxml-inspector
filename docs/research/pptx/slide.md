# 单页幻灯片（`ppt/slides/slide*.xml`）

单页幻灯片由 `ppt/presentation.xml` `<p:sldIdLst>` 中的 `<p:sldId id="..." r:id="..."/>` 经 `ppt/_rels/presentation.xml.rels` 的 `slide` 关系定位，根元素为 `<p:sld>`（`CT_Slide`）。PowerPoint 原生常规可见幻灯片省略 `show`、`showMasterSp`、`showMasterPhAnim` 三个可选布尔属性，仅写出 `<p:cSld>` 与 `<p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>`；页面使用的版式由对应 `slide*.xml.rels` 的 `slideLayout` 关系指向，标准图表由 `chart` 关系指向。

## 规范

以下条款核对自 ECMA-376 Part 1（Strict `pml.xsd` / `dml-main.xsd`）与 Part 4（Transitional `pml.xsd`）；`CT_Slide` 在 Strict 与 Transitional 下的元素顺序与属性定义完全一致，差异仅在命名空间 URI。

- **Part 定位与关系（ECMA-376 Part 1 §13.3.8）**：
  - 由演示文稿主 Part 的出向关系 `.../relationships/slide`（Transitional / Strict）定位，规范不要求路径固定为 `ppt/slides/slide*.xml`。
  - 幻灯片自身出向关系可包含 `slideLayout`（页面版式）、`notesSlide`（演讲者备注）、`chart`（嵌入式标准图表）、`comments`（批注）、`image` / `hyperlink` 等。
- **`CT_Slide` 根元素与属性（`<p:sld>`，ECMA-376 Part 1 §19.3.1.38）**：
  - 属性（均为可选 `xsd:boolean`）：
    - `showMasterSp`（来自 `AG_ChildSlide`，默认 `true`）：是否显示母版上的非占位符图形；
    - `showMasterPhAnim`（来自 `AG_ChildSlide`，默认 `true`）：是否运行母版占位符动画；
    - `show`（默认 `true`）：幻灯片放映时是否显示该页（隐藏幻灯片为 `false` / `0`）。
  - 子元素严格顺序：
    1. `cSld`（**`1..1` 必填**，`CT_CommonSlideData`，详见[公共幻灯片画布数据](./common-slide.md)）；
    2. `clrMapOvr`（`0..1`，来自 `EG_ChildSlide`，`a:CT_ColorMappingOverride`）；
    3. `transition`（`0..1`，`CT_SlideTransition`）；
    4. `timing`（`0..1`，`CT_SlideTiming`）；
    5. `extLst`（`0..1`，`CT_ExtensionListModify`，含可选布尔属性 `mod`，默认 `false`）。
- **`<p:clrMapOvr>`（`a:CT_ColorMappingOverride`，ECMA-376 Part 1 §19.3.1.7）**：
  - 必填二选一（`choice 1..1`）：
    - `<a:masterClrMapping/>`（`a:CT_EmptyElement`，§20.1.6.6）：沿用所属母版的颜色映射；
    - `<a:overrideClrMapping>`（`a:CT_ColorMapping`，§20.1.6.8）：覆写 12 个必填主题色槽位映射属性（`bg1`、`tx1`、`bg2`、`tx2`、`accent1`–`accent6`、`hlink`、`folHlink`，取值均为 `a:ST_ColorSchemeIndex` 12 个枚举：`dk1`、`lt1`、`dk2`、`lt2`、`accent1`–`accent6`、`hlink`、`folHlink`），内可含可选 `<a:extLst>`。

### 扩展图表关系与兼容分支

[MS-ODRAWXML §2.1.5](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-odrawxml/5d0d453e-adac-43be-a797-59b9916593dd) 规定扩展图表的关系类型为 `http://schemas.microsoft.com/office/2014/relationships/chartEx`。[§5.22 XSD](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-odrawxml/e2723b0a-9120-42a5-bd11-c252ccb13c1e) 的目标命名空间为 `http://schemas.microsoft.com/office/drawing/2014/chartex`，`cx:chart` 必填的 `r:id` 使用 2006 年的 OfficeDocument 关系命名空间。

[Excel 绘图分支调研](../xlsx/drawing-alternatives.md)记录了 Excel for Mac 16.115.3（16.115.26112915，中文）原生瀑布图的 `mc:Choice Requires="cx1"`。其中 `cx1` 绑定到 `http://schemas.microsoft.com/office/drawing/2015/9/8/chartex`，分支内的 `cx:chart` 仍使用 2014 年的命名空间。

## PowerPoint for Mac 16.115.3（16.115.26112915，zh-CN）实测

### 原生写出

复查已入库的两份 PowerPoint 原生样张——[多页与画布尺寸样张](../../../packages/pptx/tests/fixtures/powerpoint-native/presentation/slides-and-size.pptx)（经对象模型添加标题页与文本页）与[形状与背景样张](../../../packages/pptx/tests/fixtures/powerpoint-native/common-slide/shapes-and-background.pptx)（经对象模型添加含形状/连接符的标题页与含纯色背景/文本框/表格的空白页），共 4 个原生 `ppt/slides/slide*.xml`：

- 4 个幻灯片根节点均为 `<p:sld>`，省略全部三个可选布尔属性（`show`、`showMasterSp`、`showMasterPhAnim`）；
- 4 个幻灯片均按顺序写出 `<p:cSld>` 与 `<p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>`，未设置切换动画与时间线时省略 `<p:transition>`、`<p:timing>` 与根级 `<p:extLst>`；
- 对应 `slide*.xml.rels` 中 `rId1` 指向所用版式 Part（两份样张中 4 页分别指向 `../slideLayouts/slideLayout1.xml`、`../slideLayouts/slideLayout7.xml` 与 `../slideLayouts/slideLayout12.xml`）。

### 隐藏幻灯片与页码编号

ECMA-376 Part 1 §19.2.1.26（`firstSlideNum`）与 §19.3.1.38（`show`）未明确规定隐藏幻灯片是否占用页码序号（规范未明示）。基于[多页与画布尺寸样张](../../../packages/pptx/tests/fixtures/powerpoint-native/presentation/slides-and-size.pptx)（`firstSlideNum="3"`，共 2 页）制作副本，经 PowerPoint 对象模型将第 1 页设为隐藏（`hidden of slide show transition of slide 1 = true`）并原位重存：

- 对象模型读出第 1 页 `slide number = 3`、`hidden = true`，第 2 页 `slide number = 4`、`hidden = false`。隐藏幻灯片仍按文档位置占据页码序列（`firstSlideNum + index`），后续可见页不会跳号或前移。
- 写出 XML 中，第 1 页根节点变为 `<p:sld ... show="0">`，第 2 页仍省略 `show`。

## 未实测范围

PowerPoint 原生创建与重存 ChartEx 图表的行为未实测。扩展图表的依据限于 MS-ODRAWXML 和上述 Excel 16.115.3 的兼容分支实测。

Windows PowerPoint、PowerPoint for the Web、PowerPoint 对隐藏母版图形（`showMasterSp="0"`）、`showMasterPhAnim="0"`、覆写颜色映射（`<a:overrideClrMapping>`）、`<p:transition>` / `<p:timing>`、幻灯片根级 `<p:extLst>`、嵌入式标准图表（`c:chart`）与 Strict OOXML 幻灯片的原生写出及重存行为均未实测。
