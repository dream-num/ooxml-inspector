# 演示文稿视图属性（p:viewPr）

视图属性由主文稿的 `viewProps` 关系定位。窗格比例、视图缩放与原点分别存储。PowerPoint 重存时可能重写这些数值，参考线位置在本次样张中保持不变。

## 规范

[ECMA-376 第四版](https://ecma-international.org/publications-and-standards/standards/ecma-376/) Part 1 §13.3.13 规定 View Properties Part 可选，至多一个，内容类型为 `application/vnd.openxmlformats-officedocument.presentationml.viewProps+xml`。根元素使用 [PresentationML 命名空间](./presentation.md#规范)。

- §19.2.2、Part 1 附录 A.3 与 Part 4 的 `pml.xsd` 中，`viewPr` 依次允许普通、幻灯片、大纲、备注文本、幻灯片浏览、备注六种视图设置以及网格间距和扩展列表，各至多一次。可选 `lastView` 默认 sldView，还可取 sldMasterView、notesView、handoutView、notesMasterView、outlineView、sldSorterView、sldThumbnailView。可选 `showComments` 默认真。
- 普通视图必含 `restoredLeft` 和 `restoredTop`，各自必填 `sz`，可选 `autoAdjust` 默认真。两条分隔条状态可取 minimized、restored、maximized，默认 restored。`showOutlineIcons` 默认真，`snapVertSplitter`、`preferSingleView` 默认假。
- §20.1.10.44 规定 `sz` 为 0 至 100% 的正固定百分比。Strict 要求百分号，Transitional 还允许 0 至 100000 的整数，单位为千分之一百分点。§22.9.2.10 的百分号写法允许一至两位小数，XSD 模式也能匹配 `100.01%`，超出正文范围。
- 其他视图必含公共视图设置。幻灯片与备注通过 `cSldViewPr` 包含 `cViewPr`，另三种直接包含 `cViewPr`。其 `varScale` 默认假，必含 `scale` 和 `origin`。§20.1.2.2.38–39 与附录 A.4.1 中横纵比例 `sx`、`sy` 的 `n`、`d` 均为必填有符号 64 位整数，XSD 未排除零分母。原点的 x、y 为 DrawingML 坐标，网格间距的 cx、cy 为非负 EMU 尺寸。
- `cSldViewPr` 的 `snapToGrid` 默认真，`snapToObjects`、`showGuides` 默认假。可选参考线列表可为空。每条参考线的 `orient` 取 horz 或 vert，默认 vert。位置 `pos` 默认 0，按 §20.1.10.17 可为有符号 32 位整数或带单位的长度。
- 大纲视图可有空的 `sldLst`，每个 `sld` 必填 `r:id`，可选 `collapse` 默认假。幻灯片浏览视图的 `showFormatting` 默认真。各视图末尾可带一个 `extLst`。

## PowerPoint for Mac 16.115.3（16.115.26112915，zh-CN）实测

### 原生写出

[两页演示文稿](../../../packages/pptx/tests/fixtures/powerpoint-native/presentation/slides-and-size.pptx) 的左右、上下窗格比例分别写为 15611、94643。幻灯片视图中 `varScale="1"`，横纵比均为 110/100，原点为 (808, 168)，参考线列表为空。备注文本视图横纵比均为 1/1，原点为 (0, 0)。网格间距两个方向均为 72008。

### 边界输入读取与重存

仅改母本 `ppt/viewProps.xml`，各用独立副本。以下数值为本次窗口环境的结果。

| 修改 | 观察结果 |
| --- | --- |
| 将 `restoredLeft/@sz` 分别改为 `25%`、`100%` | 无提示打开，分别重存为 25016、5266 |
| 将该比例改为 `100.01%` | 弹出内容有问题的修复提示，取消后未重存 |
| 幻灯片视图 `sx/@d` 改为 0 | 无提示打开，重存后横向缩放为 119/100 |
| 幻灯片视图原点 x 改为 -1200 | 无提示打开，重存后原点为 (576, 184) |
| 将空参考线列表改为位置 2880（省略方向）和 2160（horz）的两条线 | 无提示打开，重存保留两条线的顺序、位置和方向省略态 |

## 未实测范围

未验证其他平台、Strict 重存、极端 64 位整数的显示效果、大纲折叠和参考线在界面中的实际位置。
