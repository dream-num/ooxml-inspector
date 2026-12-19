# 备注母版与讲义母版

演示文稿可分别显式引用一份备注母版和一份讲义母版。备注页通过自身的关系指向备注母版。两类母版都包含公共画布和颜色映射，仅备注母版允许声明备注文本样式。

## 规范

依据 [ECMA-376 第四版](https://ecma-international.org/publications-and-standards/standards/ecma-376/) Part 1 正文、附录 A.3 与 Part 4 的 `pml.xsd`。

### 单个母版的声明

- §19.3.1.24 的 `handoutMaster`（`CT_HandoutMaster`）与 §19.3.1.27 的 `notesMaster`（`CT_NotesMaster`）均无自有属性。Strict 与 Transitional 的子元素顺序和基数相同，命名空间随变体切换，见[演示文稿](./presentation.md)。
- 首先是必填的 [`cSld`](./common-slide.md) 和 `EG_TopLevelSlide` 中必填的 `clrMap`（12 个颜色槽位，见[幻灯片母版](./slide-master.md)），随后是可选的 [`hf`](./slide-layout.md)（§19.3.1.25）。
- 仅 `notesMaster` 在此位置允许可选的 `notesStyle`（§19.3.1.28），类型为 [`a:CT_TextListStyle`](../drawingml/main/list-styles.md)，可为空，也可声明默认段落属性和九级段落样式。
- 最后是可选的 `extLst`（`CT_ExtensionListModify`），可选布尔属性 `mod` 默认为 `false`。各元素至多出现一次，两者均无 `transition`、`timing`、`sldLayoutIdLst` 或 `txStyles`。
- **正文与 XSD 差异**：第四版 §19.3.1.27 的说明重复了讲义母版的描述，但标题和附注指定的是 `notesMaster` 和 `CT_NotesMaster`，与 §13.3.4 和附录 A.3 一致。

### 跨部件关系

§13.3.3 与 §13.3.4 规定包内两种母版各至多一份，分别由主部件的 `handoutMaster` 与 `notesMaster` 内部显式关系定位。`CT_HandoutMasterIdList` 和 `CT_NotesMasterIdList` 各含零或一个引用条目，条目以 `r:id` 指定关系。备注母版也是[备注页](./notes-slide.md)隐式关系的目标，无需在备注页正文声明关系 ID。规范未固定部件路径。

§13.3.3、§13.3.4 和 §14.2.7 允许讲义母版、备注母版各自通过隐式关系引用零或一个主题。关系类型末段为 `theme`，目标必须位于包内。主部件和幻灯片母版也各自允许零或一个主题。

## PowerPoint for Mac 16.115.3（16.115.26112915，zh-CN）实测

### 原生写出

在两页演示文稿的第 1 页写入两段演讲者备注并保存，检查[原生样张 speaker-notes.pptx](../../../packages/pptx/tests/fixtures/powerpoint-native/notes-slide/speaker-notes.pptx) 的 Transitional XML：

- `ppt/presentation.xml` 中的 `notesMasterId` 引用 `presentation.xml.rels` 的 `rId4`，与 `notesSlide1.xml.rels` 的 `rId1` 同指 `ppt/notesMasters/notesMaster1.xml`。第 2 页没有备注页关系，主部件未引用讲义母版。`notesMaster1.xml.rels` 的主题关系指向 `../theme/theme2.xml`。
- 备注母版背景为 `<p:bgRef idx="1001">`，六个占位符依次为 `hdr`、`dt`、`sldImg`、`body`、`ftr`、`sldNum`。`p:clrMap` 将两组背景与文本分别映射到 `lt1/dk1`、`lt2/dk2`，其余八个槽位均映射到同名颜色。未写出 `p:hf`。
- `<p:notesStyle>` 写出第 1 至 9 级段落属性，各级 `a:defRPr/@sz` 为 `1200`（12 磅），`marL` 从 0 逐级增加 457200 EMU，第 9 级为 3657600 EMU。

## 未实测范围

样张未覆盖讲义母版的原生创建与重存、备注母版显式声明 `<p:hf>`、多份备注母版或备注母版主题的实际查找行为。Strict OOXML 原生写出及重存、Windows PowerPoint 和 PowerPoint 网页版均未实测。
