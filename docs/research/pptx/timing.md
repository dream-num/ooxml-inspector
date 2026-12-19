# 幻灯片动画时间节点与构建列表

`p:timing` 中的时间节点描述动画行为，构建列表描述形状、段落或图形子元素如何分组。两者可独立省略。

## 规范

[ECMA-376 第四版](https://ecma-international.org/publications-and-standards/standards/ecma-376/) Part 1 §19.3.1.48、§19.5.11–17、§19.5.84–85、§19.5.87、§19.7.38、§20.1.2.2.1–2 及附录 A.3、A.4.1。对照 Part 1 和 Part 4 的 `pml.xsd`、`dml-main.xsd`，下述结构在 Strict 与 Transitional 中一致。

- 幻灯片、版式和幻灯片母版的 `CT_SlideTiming` 依次容纳 `tnLst`、`bldLst` 和带可选 `mod` 的 `extLst`，各至多一次。存在的 `bldLst` 至少含一个条目，可混排。
- 四种条目均有必填无符号 32 位整数 `spid` 和 `grpId`，可选布尔值 `uiExpand` 默认假。正文要求同一形状内组 ID 唯一，XSD 的 `CT_BuildList` 未规定去重。
- `p:bldP` 的 `build` 取 whole（默认）、allAtOnce、p 或 cust。§19.5.16 的 `bldLvl` 说明使用 byParagraph 一词，架构与该节示例使用 p。`bldLvl` 为无符号整数，默认 1。`advAuto` 为无符号整数毫秒或 indefinite（默认）。`animBg`、`rev` 默认假，`autoUpdateAnimBg` 默认真。可选的 `tmplLst` 包含 0 至 9 个 `tmpl`，每个模板有可选无符号整数 `lvl`（默认 0）和必填的 `tnLst`。
- `p:bldDgm` 的 `bld` 取 `ST_TLDiagramBuildType` 的 17 个值之一，默认 whole。`p:bldOleChart` 的 `bld` 默认 allAtOnce，也可按系列、类别或其中的元素构建，`animBg` 默认真。
- `p:bldGraphic` 内的 `p:bldAsOne` 和 `p:bldSub` 必选其一。后者只含一个 `a:bldDgm` 或 `a:bldChart`，二者的 `bld` 默认 allAtOnce。前者还支持 one、lvlOne、lvlAtOnce，`rev` 默认假。后者还支持 series、category、seriesEl、categoryEl，`animBg` 默认真。

Part 3 §10.2.1–3 定义 `mc:AlternateContent` 的选择和回退。一个选择分支的 `Requires` 可以列出多个命名空间前缀。

### 时间节点与条件

对照 ECMA-376 第四版 Part 1 §19.5.7–8、§19.5.22–25、§19.5.29–33、§19.5.37–40、§19.5.49–56、§19.5.64–87、§19.5.91 和两套 `pml.xsd`。

- `tnLst`、`childTnLst`、`subTnLst` 均为 `CT_TimeNodeList`。列表出现时至少有一个节点，可混排并行、顺序、互斥、八种行为（含命令与设置）以及音视频。并行、顺序和互斥节点各有一个 `cTn`。顺序节点在其后还允许前向与后向条件列表。
- `cTn` 的属性均可省略。可选子元素依次为起止条件列表、结束同步、迭代、子节点列表与子时间节点列表。`dur`、`repeatDur`、`repeatCount` 和条件的 `delay` 使用 `ST_TLTime`，取无符号整数或 indefinite。前两者与延迟以毫秒计，重复次数以千分之一次计，默认 1000。`presetID`、`presetSubtype`、`bldLvl` 为有符号整数，`id`、`grpId` 无符号。
- 条件列表至少含一个 `cond`，条件可以省略触发源，或选择目标、时间节点 ID、运行时节点之一。迭代间隔必须选择 `tmAbs` 或 `tmPct`。`spd` 可为负，`tmPct` 为非负百分比，`accel`、`decel` 与媒体音量为固定非负百分比。Strict 使用百分数字面量，Transitional 也允许千分之一百分点整数。
- 行为的 `cBhvr` 和媒体的 `cMediaNode` 均先声明一个 `cTn` 和一个 `tgtEl`。前者可再声明非空属性名列表。目标为幻灯片、声音、墨迹或形状。`spTgt/@spid` 是无符号整数，墨迹和子形状的 `spid` 是 `ST_ShapeID`（token）。文本目标可省略范围，也可选择字符或段落范围，起止索引均必填。
- §20.1.2.2.3、§20.1.2.2.12 和附录 A.4.1 的 `CT_AnimationElementChoice` 要求图形目标二选一。图表的 `bldStep` 必填，系列与类别索引为可选有符号整数，默认 −1。图示可省略 GUID 和 `bldStep`。

### 动画值与关键帧

ECMA-376 第四版 Part 1 §19.5.1、§19.5.3、§19.5.19、§19.5.27、§19.5.42、§19.5.48、§19.5.57、§19.5.66、§19.5.75、§19.5.79–80、§19.5.89、§19.5.92、§19.7.39 及两套 `pml.xsd` 规定了以下结构。

- `p:anim` 的 `by`、`from`、`to` 是可选字符串，独立于内部 `cBhvr` 的同名属性。`calcmode` 可选 discrete、lin、fmla，`valueType` 可选 str、num、clr。可选的 `tavLst` 允许零个或多个 `tav`。
- `tav` 的可选 `tm` 是固定非负百分比或 indefinite（默认），可选 `fmla` 默认为空串。`val` 子元素也可省略。`animEffect` 有可选的 `transition`（in、out、none）、`filter` 和 `prLst`。
- `tav/val`、`set/to` 与 `animEffect/progress` 均为可选 `CT_TLAnimVariant`。容器存在时必须有且仅有一种值。布尔、整数、浮点和字符串分支必填 `val` 属性。颜色分支 `clrVal` 包含 DrawingML 颜色。浮点属性采用 [XML Schema Part 2 §3.2.4](https://www.w3.org/TR/xmlschema-2/#float) 的 float 词法，包括科学计数法、INF、-INF 和 NaN。

### 动画变换与命令

ECMA-376 第四版 Part 1 §19.5.2、§19.5.4–6、§19.5.20–21、§19.5.28、§19.5.43–44、§19.5.62、§19.5.88、§19.5.90 与 Strict、Transitional 两套 `pml.xsd`、`dml-main.xsd` 规定了以下结构。

- `animClr` 可指定颜色空间（rgb 或 hsl）和方向（cw 或 ccw）。在 `cBhvr` 后可依次声明 `by`、`from`、`to`，后两者为 DrawingML 颜色。相对变化 `by` 只能含一个 `rgb` 或 `hsl`，三个分量均必填。色相为角度，其他分量为 −100% 至 100% 的固定百分比。
- `animMotion` 与 `animScale` 可依次声明 `by`、`from`、`to`，每项必填有符号百分比 `x`、`y`，不受固定百分比范围限制。运动动画还可在末尾声明同类型的 `rCtr`，可选的 `origin` 取 parent 或 layout，`pathEditMode` 取 relative 或 fixed，`rAng` 为六万分之一度的有符号角度。可选的 `path` 和 `ptsTypes` 为字符串。缩放另有可选布尔属性 `zoomContents`。
- `animRot` 的 `by`、`from`、`to` 均为可选角度属性。`ST_Angle` 是有符号 32 位整数，单位为六万分之一度。
- `cmd` 有两个可选属性。`type` 可取 evt、call 或 verb。`cmd` 在架构中为字符串，正文对 verb 指定整数形式的嵌入对象动作编号。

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

### 时间节点边界

[按段落构建样张](../../../packages/pptx/tests/fixtures/powerpoint-native/timing/paragraph-build.pptx)第 2 页的并行根节点包含主序列，嵌套的点击效果含 `set`，目标为形状 2 的第 0 段，属性名为 `style.visibility`。每次只修改第 2 页的一处声明并核对重存 XML。

| 输入 | 打开与重存 |
| --- | --- |
| 将 `set/cBhvr/cTn` 的 `dur` 从 1 改为 0 | 无提示，保留 0 |
| 在同一节点添加 `repeatCount="2500"` | 无提示，保留 2500 |
| 在同一节点添加 `accel="100000"` | 无提示，保留 100000 |
| 移除同一节点的 `id="6"` | 无提示，重存补回 6 |
| 将节点 3 开始条件的 `delay` 从 indefinite 改为 750 | 无提示，保留 750 |
| 将整个 `tnLst` 替换为空列表，保留构建列表 | 提示修复，取消，未重存 |

### 飞入动画与关键帧重存

在[形状与背景样张](../../../packages/pptx/tests/fixtures/powerpoint-native/common-slide/shapes-and-background.pptx)第 2 页选中文本框，应用默认“飞入”并保存为[飞入样张](../../../packages/pptx/tests/fixtures/powerpoint-native/timing/fly-in.pptx)。第 2 页先以 `set/to/strVal` 将可见性设为 visible，再用两条 `anim` 声明 500 毫秒的位置变化。两条均为 `calcmode="lin" valueType="num"`，关键帧实际使用 `strVal`。横向起止均为 `#ppt_x`，纵向由 `1+#ppt_h/2` 变为 `#ppt_y`。

每次只修改第 2 页横向动画的首个 `tav`，均无修复提示。以下为解包后的变化。

| 输入 | 重存结果 |
| --- | --- |
| 原生声明 | 保留 `tm="0"` 与 `#ppt_x` |
| 用 `<p:fltVal val="1.25E-1"/>` 替换字符串值 | 仍为浮点分支，值改为 `0.125` |
| 删除 `tm` | 仍省略 |
| 设置 `tm="indefinite"` | 省略 `tm` |
| 新增 `fmla=""` | 省略 `fmla` |

### 动画变换原生写出

基于[形状与背景样张](../../../packages/pptx/tests/fixtures/powerpoint-native/common-slide/shapes-and-background.pptx)，从“动画”选项卡为各对象添加效果，保存为[形状变换样张](../../../packages/pptx/tests/fixtures/powerpoint-native/timing/shape-transforms.pptx)。下列声明在直接重存后保持。

| 对象与操作 | 观察到的 XML |
| --- | --- |
| 第 1 页标题，缩放进入 | 两条 `anim` 和 `animEffect transition="in" filter="fade"` |
| 第 1 页标题，直线路径 | `animMotion` 的 `origin="layout"`、`path="M 0 0 L 0 0.25 E"`、`pathEditMode="relative"`、`ptsTypes=""` |
| 第 1 页副标题，放大/缩小强调 | `animScale/by` 的 x、y 均为 150000 |
| 第 1 页自选形状，填充颜色强调 | `animClr clrSpc="rgb" dir="cw"`，目标色为 `a:schemeClr val="accent2"` |
| 第 2 页文本框，陀螺旋强调 | `animRot by="21600000"` |

### 变换边界与命令重存

每次在[形状变换样张](../../../packages/pptx/tests/fixtures/powerpoint-native/timing/shape-transforms.pptx)上做一项改动，均无修复提示。只打开和重存，未放映或执行命令。

- 分别将第 1 页 `animScale/by/@x` 改为 −50000、0，重存均保留。将第 2 页 `animRot/@by` 改为 −21600000，重存也保留。
- 将第 2 页 `animRot` 替换为 `cmd`，保留原有 `cBhvr` 和文本框目标。固定 `type="verb"`，分别写入 `cmd="1"`、`cmd="abc"`，重存均保留。后一种写法符合架构但超出正文的整数形式。本实验不涉及实际嵌入对象的行为。

## 未实测范围

此处只观察文件读写，未实测公式求值、特殊浮点值重存、颜色关键帧、放映顺序、媒体与墨迹目标、兼容分支中的时间节点、图示、图表、模板、版式或母版动画、Strict 写出、Windows 与网页版。
