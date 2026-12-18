# 幻灯片母版与主题关联（`ppt/slideMasters/slideMaster*.xml`）

幻灯片母版定义一组版式共享的画布背景、公共占位符、主题颜色映射（`<p:clrMap>`）与文本样式层级，由 `ppt/presentation.xml` `<p:sldMasterIdLst>` 中的 `<p:sldMasterId>` 经 `presentation.xml.rels` 的 `slideMaster` 关系定位，根元素为 `<p:sldMaster>`（`CT_SlideMaster`）。母版自身经 `slideMaster*.xml.rels` 关联下属 `slideLayout` 与所属 `theme`（`ppt/theme/theme*.xml`）。

## 规范

以下条款核对自 ECMA-376 4th Edition Part 1（Strict `pml.xsd` / `dml-main.xsd`）与 Part 4（Transitional `pml.xsd`）；`CT_SlideMaster`、`CT_SlideLayoutIdList`、`CT_SlideLayoutIdListEntry`、`ST_SlideLayoutId`、`EG_TopLevelSlide` 与 `CT_SlideMasterTextStyles` 在 Strict 与 Transitional 下完全一致，差异仅在命名空间 URI。

- **Part 定位与关系（ECMA-376 Part 1 §13.3.10）**：
  - 由演示文稿主 Part 的出向关系 `.../relationships/slideMaster`（及 `<p:sldMasterId r:id="..."/>`）与各版式 Part 的出向关系 `.../relationships/slideMaster` 定位。
  - 母版出向关系指向其管辖的 `slideLayout`（与 `<p:sldLayoutId r:id="..."/>` 对应）及所属 `theme`（`.../relationships/theme`）；同时 `presentation.xml.rels` 也可带独立的 `theme` 关系（§13.3.6），多母版演示文稿中不同母版可分别关联不同 `theme*.xml`。
- **`CT_SlideMaster` 根元素与属性（`<p:sldMaster>`，ECMA-376 Part 1 §19.3.1.42）**：
  - 属性：`preserve`（可选 `xsd:boolean`，默认 `false`）。
  - 子元素严格顺序：
    1. `cSld`（**`1..1` 必填**，`CT_CommonSlideData`，详见[公共幻灯片画布数据](./common-slide.md)）；
    2. `clrMap`（**`1..1` 必填**，来自 `EG_TopLevelSlide`，§19.3.1.6，类型为 `a:CT_ColorMapping` §20.1.6.1）：12 个必填颜色槽位映射属性（`bg1`、`tx1`、`bg2`、`tx2`、`accent1`–`accent6`、`hlink`、`folHlink`，取值均为 `a:ST_ColorSchemeIndex`），内可含可选 `<a:extLst>`；
    3. `sldLayoutIdLst`（`0..1`，`CT_SlideLayoutIdList`，§19.3.1.41）：含 `0..*` 个 `<p:sldLayoutId>`（`CT_SlideLayoutIdListEntry`，§19.3.1.40）：
       - `id`（可选 `ST_SlideLayoutId`，§19.7.14：`xsd:unsignedInt`，`minInclusive="2147483648"`，上限 `4294967295`）；
       - `r:id`（必填，对应宿主 Strict/Transitional 关系命名空间）；
       - 可选子元素 `<p:extLst>`（`0..1`，`CT_ExtensionList`）。
    4. `transition`（`0..1`，`CT_SlideTransition`）；
    5. `timing`（`0..1`，`CT_SlideTiming`）；
    6. `hf`（`0..1`，`CT_HeaderFooter`，§19.3.1.25，详见[幻灯片版式](./slide-layout.md)）；
    7. `txStyles`（`0..1`，`CT_SlideMasterTextStyles`，[ECMA-376](https://ecma-international.org/publications-and-standards/standards/ecma-376/) Part 1 §19.3.1.52）；
    8. `extLst`（`0..1`，`CT_ExtensionListModify`，含可选布尔属性 `mod`，默认 `false`）。

`CT_SlideMasterTextStyles` 依次允许 `p:titleStyle`、`p:bodyStyle`、`p:otherStyle` 和 `p:extLst`，各为 `0..1`，因此 `<p:txStyles/>` 合法。前三项均为 [`a:CT_TextListStyle`](../drawingml/main/list-styles.md)，内部扩展为 `a:extLst`。末项 `p:extLst` 的类型为 `CT_ExtensionList`，与根级 `CT_ExtensionListModify` 不同，不定义 `mod` 属性。

## PowerPoint for Mac 16.115.3（16.115.26112915，zh-CN）实测

### 原生写出

复查已入库的三份 PowerPoint 原生样张——[空宽屏样张](../../../packages/pptx/tests/fixtures/powerpoint-native/presentation/empty-widescreen.pptx)、[多页与画布尺寸样张](../../../packages/pptx/tests/fixtures/powerpoint-native/presentation/slides-and-size.pptx)与[形状与背景样张](../../../packages/pptx/tests/fixtures/powerpoint-native/common-slide/shapes-and-background.pptx)，共 3 个原生 `ppt/slideMasters/slideMaster1.xml` 与对应 `ppt/theme/theme1.xml`：

- 3 个母版根节点均为 `<p:sldMaster>`，省略可选 `preserve` 属性；
- 3 个母版均按序写出 `<p:cSld>`（省略 `name` 属性，含 `<p:bg><p:bgRef idx="1001">` 与母版占位符）、`<p:clrMap>`（12 个槽位为 `bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1..6="accent1..6" hlink="hlink" folHlink="folHlink"`，无子元素）、`<p:sldLayoutIdLst>` 与 `<p:txStyles>`（含 `titleStyle`、`bodyStyle`、`otherStyle` 三个子元素），省略 `<p:transition>`、`<p:timing>`、`<p:hf>` 与根级 `<p:extLst>`；
- `<p:sldLayoutIdLst>` 中共列出 11 条（空宽屏与形状背景样张，`id` 为 `2147483649`–`2147483659`）或 12 条（多页与画布尺寸样张，`id` 为 `2147483649`–`2147483660`）`<p:sldLayoutId>`，均带 `id` 与 `r:id` 且无子 `<p:extLst>`；
- `slideMaster1.xml.rels` 均通过 `slideLayout` 关系指向对应全部 `../slideLayouts/slideLayout*.xml`，并通过 `theme` 关系指向 `../theme/theme1.xml`；同时 `presentation.xml.rels` 也以 `theme` 关系指向同一 `theme/theme1.xml`。

[空宽屏样张](../../../packages/pptx/tests/fixtures/powerpoint-native/presentation/empty-widescreen.pptx)的 `slideMaster1.xml` 在 `p:txStyles` 中按序写出三类样式，省略 `p:extLst`。

- `p:titleStyle` 仅含 `a:lvl1pPr`，写出 `a:buNone`、`a:defRPr/@sz="4400"`（44 磅）和 `a:latin/@typeface="+mj-lt"`。
- `p:bodyStyle` 含九级段落。第一级写出 `marL="228600"`、`indent="-228600"`、`<a:buChar char="•"/>` 和 `a:defRPr/@sz="2800"`（28 磅）。
- `p:otherStyle` 的 `a:defPPr/a:defRPr` 声明 `lang="zh-CN"`，九级段落的 `a:defRPr/@sz` 均为 `1800`。

## 未实测范围

空 `p:txStyles` 的重存行为、文本样式继承效果、Windows PowerPoint、PowerPoint for the Web、多母版演示文稿（多个 `slideMaster*.xml` 分别关联不同 `theme*.xml`）、母版 `preserve="1"`、母版 `<p:hf>`、`<p:sldLayoutId>` 省略 `id` 或带子 `<p:extLst>`、母版 `<p:transition>` / `<p:timing>` / 根级 `<p:extLst>`、`presentation.xml.rels` 缺少 `theme` 关系而仅母版携带 `theme` 关系，以及 Strict OOXML 母版的原生写出及重存行为均未实测。
