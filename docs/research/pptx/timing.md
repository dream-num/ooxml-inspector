# 幻灯片动画构建列表

`p:timing` 中的时间节点描述动画行为，构建列表描述形状、段落或图形子元素如何分组。两者可独立省略。

## 规范

[ECMA-376 第四版](https://ecma-international.org/publications-and-standards/standards/ecma-376/) Part 1 §19.3.1.48、§19.5.11–17、§19.5.84–85、§19.5.87、§19.7.38、§20.1.2.2.1–2 及附录 A.3、A.4.1。对照 Part 1 和 Part 4 的 `pml.xsd`、`dml-main.xsd`，下述结构在 Strict 与 Transitional 中一致。

- 幻灯片、版式和幻灯片母版的 `CT_SlideTiming` 依次容纳 `tnLst`、`bldLst` 和带可选 `mod` 的 `extLst`，各至多一次。存在的 `bldLst` 至少含一个条目，可混排。
- 四种条目均有必填无符号 32 位整数 `spid` 和 `grpId`，可选布尔值 `uiExpand` 默认假。正文要求同一形状内组 ID 唯一，XSD 的 `CT_BuildList` 未规定去重。
- `p:bldP` 的 `build` 取 whole（默认）、allAtOnce、p 或 cust。§19.5.16 的 `bldLvl` 说明使用 byParagraph 一词，架构与该节示例使用 p。`bldLvl` 为无符号整数，默认 1。`advAuto` 为无符号整数毫秒或 indefinite（默认）。`animBg`、`rev` 默认假，`autoUpdateAnimBg` 默认真。可选的 `tmplLst` 包含 0 至 9 个 `tmpl`，每个模板有可选无符号整数 `lvl`（默认 0）和必填的 `tnLst`。
- `p:bldDgm` 的 `bld` 取 `ST_TLDiagramBuildType` 的 17 个值之一，默认 whole。`p:bldOleChart` 的 `bld` 默认 allAtOnce，也可按系列、类别或其中的元素构建，`animBg` 默认真。
- `p:bldGraphic` 内的 `p:bldAsOne` 和 `p:bldSub` 必选其一。后者只含一个 `a:bldDgm` 或 `a:bldChart`，二者的 `bld` 默认 allAtOnce。前者还支持 one、lvlOne、lvlAtOnce，`rev` 默认假。后者还支持 series、category、seriesEl、categoryEl，`animBg` 默认真。

Part 3 §10.2.1–3 定义 `mc:AlternateContent` 的选择和回退。一个选择分支的 `Requires` 可以列出多个命名空间前缀。

## PowerPoint for Mac 16.115.3（16.115.26112915，zh-CN）实测

### 原生写出

在[形状与背景样张](../../../packages/pptx/tests/fixtures/powerpoint-native/common-slide/shapes-and-background.pptx)的第 2 页选中文本框，应用“出现”，在效果选项中选择“按段落”，保存为[按段落构建样张](../../../packages/pptx/tests/fixtures/powerpoint-native/timing/paragraph-build.pptx)。第 1 页无时间线。第 2 页 `ppt/slides/slide2.xml` 的 `tnLst` 含 `spTgt spid="2"` 和 `pRg st="0" end="0"`，随后是 `bldLst` 中的 `<p:bldP spid="2" grpId="0" build="p"/>`。

### 边界输入读取与重存

以[按段落构建样张](../../../packages/pptx/tests/fixtures/powerpoint-native/timing/paragraph-build.pptx)为母本，每次只修改第 2 页的构建列表。以下输入均无修复提示，重存后解包核对。

| 输入 | 重存的段落构建 |
| --- | --- |
| 原生声明 | 不变 |
| 删除 `build` | 仍省略 |
| 添加 `bldLvl="4294967295"` | 保留最大值 |
| 紧邻原条目复制同一 `bldP` | 两条变为一条 |

重复组 ID 违反正文而符合架构。

### 兼容分支

将[按段落构建样张](../../../packages/pptx/tests/fixtures/powerpoint-native/timing/paragraph-build.pptx)第 2 页唯一的 `bldP` 包进 `mc:AlternateContent`，在 `mc:Choice Requires="p14"` 与 `mc:Fallback` 内各放一份相同的原始条目，`p14` 绑定到 `http://schemas.microsoft.com/office/powerpoint/2010/main`。另一份输入在包装前再加一份直接条目。两份均无提示打开，重存只剩一条直接的 `bldP`。两分支内容相同，不能据此推断客户端选中了哪一支。

## 未实测范围

此处只观察文件读写，未实测放映顺序、图示、图表、模板、版式或母版动画、Strict 写出、Windows 与网页版。
