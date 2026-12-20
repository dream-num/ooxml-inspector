# SmartArt 图示关系

规范要求同时声明四个关系属性。PowerPoint for Mac 对单缺 `r:dm` 的文件提示修复，保留 `r:dm` 且缺少其余属性的任意组合时无提示打开并在重存时补回。

## 规范

[ECMA-376 第四版](https://ecma-international.org/publications-and-standards/standards/ecma-376/) Part 1 §21.4.2.22、§22.8.2.1、附录 A.5.3 及 Part 4 的 `dml-diagram.xsd` 中，Strict 和 Transitional 的 `CT_RelIds` 都要求四个关系属性。`r:dm` 指向数据，`r:lo` 指向布局，`r:qs` 指向快速样式，`r:cs` 指向颜色。属性类型 `ST_RelationshipId` 基于字符串。元素没有子元素。

## PowerPoint for Mac 16.115.3（16.115.26112915，zh-CN）实测

### 原生写出

在第一页插入 SmartArt [基本列表](../../../packages/pptx/tests/fixtures/powerpoint-native/common-slide/basic-list.pptx)，保存为 Transitional，替换作者和最后修改人后可无修复提示打开。`ppt/slides/slide1.xml` 的图形框在 `a:graphicData` 下直接写出一个 `dgm:relIds`。同页关系表中的 `rId2` 至 `rId5` 依次指向 `ppt/diagrams/` 下的 `data1.xml`、`layout1.xml`、`quickStyle1.xml`、`colors1.xml`。

### 边界输入读取与重存

分别复制[基本列表](../../../packages/pptx/tests/fixtures/powerpoint-native/common-slide/basic-list.pptx)，每次只删除第一页 `dgm:relIds` 的一个属性，其余 XML 和关系表保持原样。对无修复提示的输入，保存后解包核对第一页。

| 删除的属性 | 打开结果 | 重存后的同名属性 |
| --- | --- | --- |
| `r:dm` | 提示修复，取消 | 未重存 |
| `r:lo` | 无修复提示 | `rId3` |
| `r:qs` | 无修复提示 | `rId4` |
| `r:cs` | 无修复提示 | `rId5` |

三份重存结果都含四个属性，其余三个值不变。

### 多项缺失读取与重存

另取四份[基本列表](../../../packages/pptx/tests/fixtures/powerpoint-native/common-slide/basic-list.pptx)，保留第一页的 `r:dm="rId2"`，分别删除以下属性组合，其余 XML 和关系表保持原样。

- `r:lo` 和 `r:qs`
- `r:lo` 和 `r:cs`
- `r:qs` 和 `r:cs`
- `r:lo`、`r:qs` 和 `r:cs`

四份文件均无修复提示。重存后解包核对，`r:dm`、`r:lo`、`r:qs`、`r:cs` 均为原来的 `rId2` 至 `rId5`，对应关系类型的末段依次为 `diagramData`、`diagramLayout`、`diagramQuickStyle`、`diagramColors`。

## 未实测范围

未实测其他平台、Strict 文件、同时删除 `r:dm` 与其他属性、显式空值或同时删除关系表条目的打开与重存行为。
