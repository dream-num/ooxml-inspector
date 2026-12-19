# 自定义放映定义与放映范围

PowerPoint 允许同一页在一组放映中重复出现。两组放映的编号相同或名称完全相同时，打开文件会提示修复。仅大小写或首尾空格不同的名称可以共存。

## 规范

[ECMA-376 第四版](https://ecma-international.org/publications-and-standards/standards/ecma-376/) Part 1 §19.2.1.5–7、§19.2.1.31、§19.2.1.35、§19.7.5、附录 A.3 及 Part 4 的 `pml.xsd` 对以下结构的规定在 Strict 和 Transitional 中一致。两版 PresentationML 和关系属性的命名空间见[演示文稿](presentation.md)。

- 演示文稿中的 `custShowLst` 可省略，出现时允许零到多个 `custShow`。每项必须声明 `id`（无符号 32 位整数）和 `name`（`ST_Name`，基于字符串）。正文建议编号唯一，XSD 没有声明编号和名称的唯一性约束。
- 每项依次含必填的 `sldLst` 与可选的 `extLst`。后者为 `CT_ExtensionList`，不含 `mod` 属性。前者允许零到多个 `sld`，按放映顺序排列，各自必须声明关系属性 `r:id`。
- [演示文稿属性](presentation-properties.md)中 `showPr` 的同名子元素是放映范围选择组的一个分支。它只含必填的 `id`，类型为 `CT_CustomShowId`。

## PowerPoint for Mac 16.115.3（16.115.26112915，简体中文）实测

### 原生写出

复制[两页演示文稿](../../../packages/pptx/tests/fixtures/powerpoint-native/presentation/slides-and-size.pptx)，选择“幻灯片放映 → 自定义放映 → 自定义幻灯片放映 → 添加”。名称填 `Reverse`，依次添加 Second Slide、Hello OOXML、Second Slide。确定并关闭，在“设置幻灯片放映”中选择自定义放映，保存为[原生样张](../../../packages/pptx/tests/fixtures/powerpoint-native/presentation/custom-show.pptx)。

`ppt/presentation.xml` 的页序为 `rId2`、`rId3`。唯一的放映定义编号为 0，顺序为 `rId3`、`rId2`、`rId3`。`ppt/presProps.xml` 的 `showPr` 含 `<p:custShow id="0"/>`。直接重存后编号和顺序不变。

### 边界输入读取与重存

分别复制[原生样张](../../../packages/pptx/tests/fixtures/powerpoint-native/presentation/custom-show.pptx)，按表修改 `ppt/presentation.xml`。追加放映时复制原有定义并仅修改表中指定的属性。逐份打开，能直接打开的保存副本并解包核对，出现修复提示时取消。

| 输入 | 结果 |
| --- | --- |
| 名称设为空串 | 保留空串 |
| 用空的 `sldLst` 替换页列表 | 保留空容器 |
| 在 `sldLst` 后追加空的 `extLst` | 保留空扩展列表，原样重存的对照文件仍省略此列表 |
| 删除整个 `sldLst` | 提示修复 |
| 第一个 `sld` 的 `r:id` 改为空串 | 提示修复 |
| 追加编号 1、名称为 `Again`、`reverse` 或 ` Reverse ` 的放映，分三次试验 | 每次均保留两个定义及名称原文 |
| 追加同编号、名称为 `Again` 的放映 | 提示修复 |
| 追加编号 1、名称仍为 `Reverse` 的放映 | 提示修复 |
| 清空 `custShowLst`，保留放映范围对编号 0 的引用 | 提示修复 |

再分别对最后三组输入把 `ppt/presProps.xml` 中的 `<p:custShow id="0"/>` 换成 `<p:sldAll/>`。重复编号或同名的两份仍提示修复。空的 `custShowLst` 此时可以打开，重存后容器消失。

## 未实测范围

未启动实际放映。未验证其他平台、Strict 原生写出、名称的 Unicode 规范化或其他悬空引用情形。
