# SmartArt 颜色与快速样式

PowerPoint 在两种图示定义中都写出有序的样式标签。标签同名的试验文件可无提示打开，重存后两个标签仍在原位。

## 规范

[ECMA-376 第四版](https://ecma-international.org/publications-and-standards/standards/ecma-376/) Part 1 §14.2.3、§14.2.6、§21.4.4、§21.4.5、附录 A.5.3 与 Part 4 的 `dml-diagram.xsd` 对两种定义规定了以下结构。

- 两版的标签和颜色列表约束一致。Strict 使用 `http://purl.oclc.org/ooxml/drawingml/diagram`，Transitional 使用 `http://schemas.openxmlformats.org/drawingml/2006/diagram`。内嵌颜色、场景、形状和文字属性的 Main 子元素使用对应变体的 `main` 命名空间。
- `diagramColors` 和 `diagramQuickStyle` 为内部关系，分别指向 `colorsDef` 和 `styleDef`。两者均可含多项标题和说明，`val` 必填，`lang` 可选。类别的 `type` 和无符号优先级 `pri` 必填。标签要求 `name` 属性。
- 颜色定义允许零个标签。每个标签依次可有图形填充、线条、效果和文字线条、填充、效果颜色列表。每组允许零到多个 Main 颜色，`meth` 可取 `span`（默认）、`cycle`、`repeat`，`hueDir` 可取 `cw`（默认）或 `ccw`。
- 快速样式至少有一个标签。根和标签都可有 `scene3d`。标签另可有 `sp3d`、`txPr`、`style`。文字属性可为空，也可包含一个 `a:sp3d` 或 `a:flatTx`。两种定义的根和标签均允许末尾扩展列表。

## PowerPoint for Mac 16.115.3（16.115.26112915，zh-CN）实测

### 原生写出

[基本列表](../../../packages/pptx/tests/fixtures/powerpoint-native/common-slide/basic-list.pptx) 的 `ppt/diagrams/colors1.xml` 和 `quickStyle1.xml` 各有 49 个标签。两份文件的首个标签都叫 `node0`。其配色以 `repeat` 分配 `accent1` 填充，文字的三个列表均为空。快速样式根与首个标签分别含场景，首个标签有空的 `sp3d` 和 `txPr`，线条样式引用索引为 2。

### 边界输入读取与重存

对[基本列表](../../../packages/pptx/tests/fixtures/powerpoint-native/common-slide/basic-list.pptx) 的颜色和快速样式文件分别进行以下试验。每次仅修改一个 Part 的一个属性，四份输入均无修复提示打开。

| 单项改动 | 重存结果 |
| --- | --- |
| 在首个标题补写 `lang=""` | 两种定义均省略 `lang`，保留空的 `val` |
| 第二个标签从 `alignNode1`（配色）或 `lnNode1`（快速样式）改为 `node0` | 两个列表仍各有 49 项，前两项均名为 `node0` |

## 未实测范围

未实测其他平台、Strict 文件的重存、同名标签的选择策略及配色计算。
