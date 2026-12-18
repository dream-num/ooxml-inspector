# 幻灯片版式（`ppt/slideLayouts/slideLayout*.xml`）

幻灯片版式用于定义某一类页面的占位符骨架与背景覆写，由母版 `<p:sldLayoutIdLst>` 的 `slideLayout` 关系或单页幻灯片 `slide*.xml.rels` 的 `slideLayout` 关系定位，根元素为 `<p:sldLayout>`（`CT_SlideLayout`）。PowerPoint 原生内置版式均写出 `type` 与 `preserve="1"`、带本地化名称的 `<p:cSld name="...">` 与 `<p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>`，并在 `slideLayout*.xml.rels` 中以 `slideMaster` 关系指回所属母版。

## 规范

以下条款核对自 ECMA-376 4th Edition Part 1（Strict `pml.xsd` / `dml-main.xsd`）与 Part 4（Transitional `pml.xsd`）；`CT_SlideLayout`、`ST_SlideLayoutType` 与 `CT_HeaderFooter` 在 Strict 与 Transitional 下的结构与枚举完全一致，差异仅在命名空间 URI。

- **Part 定位与关系（ECMA-376 Part 1 §13.3.9）**：
  - 由母版 Part 的出向关系 `.../relationships/slideLayout`（及 `<p:sldLayoutId r:id="..."/>`）与单页幻灯片 Part 的出向关系 `.../relationships/slideLayout` 定位，规范不要求路径固定为 `ppt/slideLayouts/slideLayout*.xml`。
  - 版式自身经出向关系 `.../relationships/slideMaster` 指回所属母版，也可包含 `chart`、`image`、`themeOverride`、`diagram*` 等出向关系。
- **`CT_SlideLayout` 根元素与属性（`<p:sldLayout>`，ECMA-376 Part 1 §19.3.1.39）**：
  - 属性（均为可选）：
    - `showMasterSp`（来自 `AG_ChildSlide`，`xsd:boolean`，默认 `true`）：是否显示母版上的非占位符图形；
    - `showMasterPhAnim`（来自 `AG_ChildSlide`，`xsd:boolean`，默认 `true`）：是否运行母版占位符动画；
    - `matchingName`（`xsd:string`，默认 `""`）：切换母版或重用版式时的匹配名；
    - `type`（`ST_SlideLayoutType`，§19.7.15，默认 `cust`）：36 个内置版式类型枚举（`title`、`tx`、`twoColTx`、`tbl`、`txAndChart`、`chartAndTx`、`dgm`、`chart`、`txAndClipArt`、`clipArtAndTx`、`titleOnly`、`blank`、`txAndObj`、`objAndTx`、`objOnly`、`obj`、`txAndMedia`、`mediaAndTx`、`objOverTx`、`txOverObj`、`txAndTwoObj`、`twoObjAndTx`、`twoObjOverTx`、`fourObj`、`vertTx`、`clipArtAndVertTx`、`vertTitleAndTx`、`vertTitleAndTxOverChart`、`twoObj`、`objAndTwoObj`、`twoObjAndObj`、`cust`、`secHead`、`twoTxTwoObj`、`objTx`、`picTx`）；
    - `preserve`（`xsd:boolean`，默认 `false`）：未被幻灯片引用时是否保留该版式；
    - `userDrawn`（`xsd:boolean`，默认 `false`）：是否由用户自绘创建。
  - 子元素严格顺序：
    1. `cSld`（**`1..1` 必填**，`CT_CommonSlideData`，详见[公共幻灯片画布数据](./common-slide.md)）；
    2. `clrMapOvr`（`0..1`，来自 `EG_ChildSlide`，`a:CT_ColorMappingOverride`，§19.3.1.7；子元素必填二选一 `<a:masterClrMapping/>` §20.1.6.6 或 `<a:overrideClrMapping>` §20.1.6.8）；
    3. `transition`（`0..1`，`CT_SlideTransition`）；
    4. `timing`（`0..1`，`CT_SlideTiming`）；
    5. `hf`（`0..1`，`CT_HeaderFooter`，§19.3.1.25）；
    6. `extLst`（`0..1`，`CT_ExtensionListModify`，含可选布尔属性 `mod`，默认 `false`）。
- **`CT_HeaderFooter`（`<p:hf>`，ECMA-376 Part 1 §19.3.1.25）**：
  - 4 个可选布尔属性（默认均为 `true`）：`sldNum`（幻灯片编号）、`hdr`（页眉）、`ftr`（页脚）、`dt`（日期/时间）；
  - 唯一可选子元素：`extLst`（`0..1`，`CT_ExtensionListModify`）。

## PowerPoint for Mac 16.115.3（16.115.26112915，zh-CN）实测

### 原生写出

复查已入库的三份 PowerPoint 原生样张——[空宽屏样张](../../../packages/pptx/tests/fixtures/powerpoint-native/presentation/empty-widescreen.pptx)（11 个版式）、[多页与画布尺寸样张](../../../packages/pptx/tests/fixtures/powerpoint-native/presentation/slides-and-size.pptx)（12 个版式）与[形状与背景样张](../../../packages/pptx/tests/fixtures/powerpoint-native/common-slide/shapes-and-background.pptx)（11 个版式），共 34 个原生 `ppt/slideLayouts/slideLayout*.xml`：

- 全部 34 个版式根节点均为 `<p:sldLayout type="..." preserve="1">`，省略 `matchingName`、`userDrawn`、`showMasterSp` 与 `showMasterPhAnim`；
- 34 个版式覆盖 12 种 `ST_SlideLayoutType` 枚举：`blank`、`obj`、`objTx`、`picTx`、`secHead`、`title`、`titleOnly`、`twoObj`、`twoTxTwoObj`、`tx`、`vertTitleAndTx`、`vertTx`；
- 全部 34 个版式均按序仅写出 `<p:cSld name="...">` 与 `<p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>`（如 `slideLayout1.xml` 的 `cSld/@name="标题幻灯片"`、`slideLayout12.xml` 的 `cSld/@name="标题和文本"`），省略 `<p:transition>`、`<p:timing>`、`<p:hf>` 与根级 `<p:extLst>`；
- 全部 34 个 `slideLayout*.xml.rels` 均通过 `rId1` 的 `slideMaster` 关系指向 `../slideMasters/slideMaster1.xml`。

## 未实测范围

Windows PowerPoint、PowerPoint for the Web、用户自定义版式（`type="cust"`、`userDrawn="1"`、`matchingName`）、非默认 `showMasterSp="0"` / `showMasterPhAnim="0"` / `preserve="0"`、版式 `<p:hf>`、版式覆写颜色映射（`<a:overrideClrMapping>`）、版式 `<p:transition>` / `<p:timing>` / 根级 `<p:extLst>`、版式级 `themeOverride` 与 Strict OOXML 版式的原生写出及重存行为均未实测。
