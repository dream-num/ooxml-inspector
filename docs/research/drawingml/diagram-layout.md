# SmartArt 布局定义

PowerPoint 原生写出空的形状图片关系和取值为 `NaN` 的数值规则。重存会重新补写这两种声明，也会省略显式指定的默认迭代轴。

## 规范

[ECMA-376 第四版](https://ecma-international.org/publications-and-standards/standards/ecma-376/) Part 1 §14.2.5、§21.4.2、§21.4.7、附录 A.4.1、A.5.3 以及 Part 4 的 `dml-diagram.xsd` 规定了布局结构。Strict 与 Transitional 的布局指令基数一致，`r:blip` 使用对应变体的关系命名空间。

- 内部 `diagramLayout` 关系指向 `layoutDef`。标题、说明与类别之后可依次有 `sampData`、`styleData`、`clrData`。各自的 `useDef` 和内嵌 `dataModel` 可省略。随后必须有一个 `layoutNode`，最后可有扩展列表。
- 布局节点内的算法、形状、展示映射、约束列表、规则列表、变量列表、循环、子节点、条件选择和扩展列表构成可重复的选择组。循环和条件分支不含直接的变量列表。`choose` 至少有一项 `if`，末尾可有一个 `else`。
- `axis`、`ptType`、`hideLastTrans`、`st`、`cnt`、`step` 是以 XML 空白分隔的列表，分别使用轴枚举、点类型枚举、布尔值、有符号整数、无符号整数和有符号整数。`axis` 默认 `none`。条件要求 `func`、`op` 和 `val`，其中 `val` 可为整数、布尔值或布局变量的枚举值。
- 算法与参数均要求枚举 `type`。参数还要求 `val`，其联合类型包含字符串。输出形状取 Main 预设形状或 `none`、`conn`。调整项的必填 `idx` 从 1 开始，必填 `val` 为双精度数。
- 约束和规则均要求 `type`。约束的 `val`、`fact` 默认分别为 0 和 1。规则的 `val`、`fact`、`max` 均为双精度数，默认 `NaN`。

### 布局扩展

- [MS-ODRAWXML §2.28、§5.26](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-odrawxml/8607d4b7-2dc8-45e7-9317-808373935e47) 的 `autoBuNodeInfoLst` 允许零到多个 `autoBuNodeInfo`。每项必须有无符号整数 `lvl`、取值为 `sibTrans` 或 `parTrans` 的 `ptType` 和一个 `buPr`。`buPr` 可有字符串 `prefix` 和布尔值 `leadZeros`，须从 `buNone`、`buChar`、`buAutoNum` 和 `buBlip` 中选择一个。
- [MS-ODRAWXML §2.32、§5.30](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-odrawxml/e2d5dcbc-cb93-40b9-896d-46033bc2711c) 的 `lstStyle` 和 `spPr` 分别使用 `a:CT_TextListStyle` 和 `a:CT_ShapeProperties`。两份扩展 schema 都引用 Transitional Main。

## PowerPoint for Mac 16.115.3（16.115.26112915，zh-CN）实测

### 原生写出

[基本列表](../../../packages/pptx/tests/fixtures/powerpoint-native/common-slide/basic-list.pptx) 的 `ppt/diagrams/layout1.xml` 含三个内嵌数据模型。`sampData` 有六个点。根布局节点依次写出变量、选择、形状、展示映射、约束列表、空规则列表与循环。第一个形状含 `r:blip=""` 和空的调整列表。

### 边界输入读取与重存

每次复制[基本列表](../../../packages/pptx/tests/fixtures/powerpoint-native/common-slide/basic-list.pptx)，仅修改 `layout1.xml` 一个属性。以下文件均无修复提示打开。

| 改动 | 重存后同一位置 |
| --- | --- |
| 删除首个形状的 `r:blip` | 补回空串 |
| 首个 `presOf` 增加 `axis="none"` | 省略该属性 |
| 首个数值规则删除 `fact="NaN"` | 补回 `NaN` |
| 首个数值规则改为 `fact="INF"` | 改写为 `NaN` |

### 布局扩展重存

在[基本列表](../../../packages/pptx/tests/fixtures/powerpoint-native/common-slide/basic-list.pptx) 的 `ppt/diagrams/layout1.xml` 中加入下表三项。GUID 和宿主来自第三方文件。前两项依表中顺序写入根的同一个 `dgm:extLst`，第三项写入第一个形状的 `dgm:extLst`。每个扩展单独使用一个 `a:ext`。

| 宿主 | `uri` | 载荷 |
| --- | --- | --- |
| `layoutDef` | `{68A01E43-0DF5-4B5B-8FA6-DAF915123BFB}` | `lstStyle` 的 `a:lvl1pPr/a:defRPr` 设置 `b="1"` |
| `layoutDef` | `{4F341089-5ED1-44EC-B178-C955D00A3D55}` | `autoBuNodeInfoLst` 的单项设置 `lvl="1" ptType="sibTrans"`，`buPr` 设置 `prefix="" leadZeros="0"` 并含 `a:buAutoNum type="arabicPlain"` |
| `shape` | `{B698B0E9-8C71-41B9-8309-B3DCBF30829C}` | `spPr` 含 `a:noFill` |

文件无修复提示打开。重存后上述三个 GUID、宿主及载荷均保留，根的编号扩展移至列表样式之前。

## 未实测范围

未实测其他平台、Strict 读写、非法扩展载荷、负无穷重存、分支选择或布局计算效果。
