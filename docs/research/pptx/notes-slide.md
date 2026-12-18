# 演讲者备注页（`ppt/notesSlides/notesSlide*.xml`）

演讲者备注页存放单页幻灯片对应的备注画布与正文文本，由单页幻灯片 `slide*.xml.rels` 中的 `notesSlide` 关系定位，根元素为 `<p:notes>`（`CT_NotesSlide`）。在实测的 macOS PowerPoint 样张中，未填写备注的幻灯片不生成 `notesSlide` 关系与 Part；为某页写入备注后，PowerPoint 生成对应的 `ppt/notesSlides/notesSlide1.xml`（省略可选属性，包含 `sldImg`、`body`、`sldNum` 三个占位符与 `<p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>`），同时在演示文稿主 Part 补写 `<p:notesMasterIdLst>` 并生成独立的 `ppt/notesMasters/notesMaster1.xml` Part。

## 规范

以下条款核对自 ECMA-376 4th Edition Part 1（Strict `pml.xsd` / `dml-main.xsd`）与 Part 4（Transitional `pml.xsd`）；`CT_NotesSlide` 在 Strict 与 Transitional 下的元素顺序与属性定义完全一致，差异仅在命名空间 URI。

- **Part 定位与关系（ECMA-376 Part 1 §13.3.5）**：
  - 由单页幻灯片 Part 的出向关系 `.../relationships/notesSlide`（Transitional / Strict）定位，规范不要求路径固定为 `ppt/notesSlides/notesSlide*.xml`。
  - 备注页自身出向关系通常包含指向所属幻灯片的 `slide` 关系与指向备注母版的 `notesMaster` 关系，也可包含 `chart`、`image`、`hyperlink`、`themeOverride` 等关系。
- **`CT_NotesSlide` 根元素与属性（`<p:notes>`，ECMA-376 Part 1 §19.3.1.26）**：
  - 属性（均来自 `AG_ChildSlide`，可选 `xsd:boolean`）：
    - `showMasterSp`（默认 `true`）：是否显示备注母版上的非占位符图形；
    - `showMasterPhAnim`（默认 `true`）：是否运行备注母版占位符动画。
  - 子元素严格顺序：
    1. `cSld`（**`1..1` 必填**，`CT_CommonSlideData`，详见[公共幻灯片画布数据](./common-slide.md)）；
    2. `clrMapOvr`（`0..1`，来自 `EG_ChildSlide`，`a:CT_ColorMappingOverride`，§19.3.1.7；子元素必填二选一 `<a:masterClrMapping/>` §20.1.6.6 或 `<a:overrideClrMapping>` §20.1.6.8）；
    3. `extLst`（`0..1`，`CT_ExtensionListModify`，含可选布尔属性 `mod`，默认 `false`）。
  - 与 `<p:sld>` 相比，`CT_NotesSlide` 不含 `show` 属性；与 `<p:sld>` 及 `<p:sldLayout>` 相比，均不含 `<p:transition>` 与 `<p:timing>`；与 `<p:sldLayout>` 相比，亦不含 `<p:hf>`。

## PowerPoint for Mac 16.115.3（16.115.26112915，zh-CN）实测

### 原生写出

基于[多页与画布尺寸样张](../../../packages/pptx/tests/fixtures/powerpoint-native/presentation/slides-and-size.pptx)母本，经 PowerPoint 对象模型仅向第 1 页的 `notes page` 备注正文占位符写入两段文本（`Speaker note line 1` 与 `Speaker note line 2`）并保存，第 2 页保持无备注，得到[演讲者备注样张](../../../packages/pptx/tests/fixtures/powerpoint-native/notes-slide/speaker-notes.pptx)：

- **关系结构**：
  - `ppt/slides/_rels/slide1.xml.rels` 新增 `rId2`（`notesSlide` → `../notesSlides/notesSlide1.xml`）；第 2 页 `slide2.xml.rels` 不含 `notesSlide` 关系；
  - `ppt/notesSlides/_rels/notesSlide1.xml.rels` 包含两条出向关系：`rId1`（`notesMaster` → `../notesMasters/notesMaster1.xml`）与 `rId2`（`slide` → `../slides/slide1.xml`）；
  - `ppt/presentation.xml` 同步写入 `<p:notesMasterIdLst><p:notesMasterId r:id="rId4"/></p:notesMasterIdLst>`，并由 `presentation.xml.rels` 指向新增的 `notesMasters/notesMaster1.xml`（其再指向 `../theme/theme2.xml`）。
- **`ppt/notesSlides/notesSlide1.xml` 内容**：
  - 根节点 `<p:notes>` 省略 `showMasterSp` 与 `showMasterPhAnim` 两个可选布尔属性；
  - 根下按序仅写出 `<p:cSld>` 与 `<p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>`，省略根级 `<p:extLst>`；
  - `<p:cSld>` 内 `<p:spTree>` 包含 3 个形状：
    1. `id="2"`（`幻灯片图像占位符 1`）：`<p:ph type="sldImg"/>`，含空 `<p:spPr/>`，无 `<p:txBody>`；
    2. `id="3"`（`备注占位符 2`）：`<p:ph type="body" idx="1"/>`，`<p:txBody>` 含两个 `<a:p>` 段落，分别为 `Speaker note line 1` 与 `Speaker note line 2`；
    3. `id="4"`（`灯片编号占位符 3`，zh-CN PowerPoint 原文如此）：`<p:ph type="sldNum" sz="quarter" idx="5"/>`，`<p:txBody>` 含 `<a:fld type="slidenum">` 字段（文本 `3`，与 `firstSlideNum="3"` 一致）；
  - `<p:cSld>` 内带画布级 `<p:extLst>`，含 `uri="{BB962C8B-B14F-4D97-AF65-F5344CB8AC3E}"` 的 `p14:creationId` 扩展。

## 未实测范围

Windows PowerPoint、PowerPoint for the Web、备注页设置 `showMasterSp="0"` 或 `showMasterPhAnim="0"`、备注页覆写颜色映射（`<a:overrideClrMapping>`）、备注页根级 `<p:extLst>`、备注页包含自定义图形/图片/图表、备注页清空已有文本后 PowerPoint 是否保留空 `notesSlide*.xml` 以及 Strict OOXML 备注页的原生写出及重存行为均未实测。
