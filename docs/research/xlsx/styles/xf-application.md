# 命名样式、单元格 XF 与 apply 标记

**读取已有格式、应用命名样式、修改命名样式是三个不同的问题。** 在下列样张中，打开文件时可从单元格 XF 读出当前基础格式。即使单元格 XF 显式写了 `applyFont="0"`，也不能据此用命名样式的字体替换当前字体。

## 记录与引用

[ECMA-376 第四版](https://ecma-international.org/wp-content/uploads/ECMA-376_4th_edition_december_2012.zip) Part 1 §18.8.7–10、§18.8.45 定义了两类 [XF](./xfs.md)。[坐标规则](./coordinate-spec.md)先确定单元格使用哪条 `cellXfs` 记录。

| 记录 | 关联 |
| --- | --- |
| `cellStyles/cellStyle` | 名称和内建标识属于这条声明。其 `xfId` 指向 `cellStyleXfs` |
| `cellStyleXfs/xf` | 命名样式的格式定义。自身没有父级 `xfId` |
| `cellXfs/xf` | 单元格的格式记录。可通过 `xfId` 关联命名样式的格式定义 |

两个 `xfId` 指向同一个集合，均不能用作 `cellStyles` 的位置索引。Normal 的内建标识为 0。默认单元格记录是 `cellXfs[0]`，其数字格式可以与 Normal 不同。

## 六组标记的含义

Strict 和 Transitional 的 `CT_Xf` 均允许省略六个布尔属性，架构没有为它们给出统一默认值。[MS-OI29500 §2.1.721](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-oi29500/68362a4b-5589-4504-b566-e8154dce1de3) 区分所在集合。下表同时适用于 `applyFont`、`applyFill`、`applyBorder`、`applyNumberFormat`、`applyAlignment`、`applyProtection`。

| 所在集合 | 省略 | 0 | 1 |
| --- | --- | --- | --- |
| `cellStyleXfs` | 同 1 | 应用命名样式时跳过该组 | 应用该组 |
| `cellXfs` | 同 0 | 基础样式修改时允许更新该组 | 保留单元格自己的该组格式 |

Office 说明还要求单元格与基础样式的某组格式不同时，对应的单元格标记应为 1。格式冲突却写 0 或省略标记的输入不符合这一要求。Excel 如何处理此类文件要与上述约束分开看。

## Excel for Mac 16.115.3（build 16.115.26112915）的行为

下述结论限于 [Transitional 样张](../../../../packages/xlsx/tests/fixtures/README.md) 的基础格式。

### 打开与重存

[`synthetic/styles/apply-flags-conflict.xlsx`](../../../../packages/xlsx/tests/fixtures/synthetic/styles/apply-flags-conflict.xlsx) 中 Probe 为粗体、黄底、中等粗细下边框、两位小数、居中、解锁。第 1–5 行的单元格标记依次为全省略、全 0、全 1、仅字体边框对齐为 1、仅填充数字格式保护为 1。

| 列 | 单元格 XF | 打开时 | 重存件 [`excel-resaved/styles/apply-flags-conflict.xlsx`](../../../../packages/xlsx/tests/fixtures/excel-resaved/styles/apply-flags-conflict.xlsx) |
| --- | --- | --- | --- |
| A | 六组与 Probe 相同 | 同 Probe | 六个标记均省略，包括原来全 1 的 A3 |
| B | 六组均不同 | 普通字体、无填充、无下边框、General、左对齐、锁定 | 六个标记均为 1，包括原来全 0 的 B2 |
| C | 只保留父级引用与对应行的标记，省略组件 | 普通字体、无填充、无下边框、General、非居中、锁定 | 四个组件索引补为 0，六个标记均为 1 |
| D | 增加斜体、改为百分比 | 保留这两项差异，其余同 Probe | 仅字体与数字格式标记为 1 |
| E、F | 省略 `xfId` 或显式引用 0 | 样式名均为 Normal，仍保留单元格所写格式 | 两者均写为 `xfId="0"` |

上述标记归一化针对父级启用全部组件的情形。禁用父级某组后，即使组件相同，单元格对应标记也可能保留 1。不能从重存后的标记反推原始声明或用户的编辑历史。

### Normal 的 xfId 不为 0 时

ECMA-376 第四版 Part 1 §18.8.45、附录 A.2 中，单元格 XF 的 `xfId` 可省略，XSD 没有给出默认值。下面的索引 0 行为来自 Excel 实测。

[人工输入](../../../../packages/xlsx/tests/fixtures/synthetic/styles/normal-nonzero-xf.xlsx) 以 Excel 原生 Probe 工作簿为母本，交换两条 `cellStyleXfs` 记录并同步修改命名样式声明。Probe 指向 0，常规（builtinId 0）指向 1。A1:C1 分别用三条单元格 XF，除 `xfId` 外内容相同，均为粗体、黄底、百分比。D1 未写 `s`，使用默认单元格 XF。

| 坐标 | 输入单元格 XF 的 xfId | Excel 打开时的样式名 | 数字格式 | [直接重存件](../../../../packages/xlsx/tests/fixtures/excel-resaved/styles/normal-nonzero-xf.xlsx)的 xfId |
| --- | --- | --- | --- | --- |
| A1 | 省略 | Probe | 0% | 1 |
| B1 | 0 | Probe | 0% | 1 |
| C1 | 1 | Normal | 0% | 0 |
| D1 | 1 | Normal | General | 0 |

重存后常规移到 0，Probe 移到 1，A1 和 B1 共用一条单元格 XF。只交换名称声明顺序，结果不变。在索引 1 插入百分比命名样式、常规及其引用移到 2 后，A1、B1 仍为 Probe，C1 仍为 Normal。重存后的 Probe、常规分别指向 2、0。

**默认格式重合的对照。** 仅将 `cellXfs[0]` 替换为 C1 的 XF，A1:C1 的原始声明保持不变。此时四格均读作 Normal、百分比。[重存件](../../../../packages/xlsx/tests/fixtures/excel-resaved/styles/normal-nonzero-xf-matching-default.xlsx)中 A1、B1 的 `s` 被省略，默认 XF 引用常规。仅将默认 XF 的数字格式改为百分比、保留其他组件时，A1、B1 仍读作 Probe。

在改变常规位置、声明顺序、组件、应用标记或默认 XF 的 27 组对照中，A1 省略和 B1 显式 0 的样式名及重存后关联索引逐组相同。省略时直接认定为 Normal 会误判首个样张。按原件索引 0 查找可以描述引用关系，但无法保证复现 Excel 对重合格式的处理。

### 应用命名样式

[`excel-resaved/styles/named-style-selected-components.xlsx`](../../../../packages/xlsx/tests/fixtures/excel-resaved/styles/named-style-selected-components.xlsx) 中 Probe 只启用字体、边框和对齐。将它应用到空白 G1，得到粗体、下边框和居中，仍然无填充、General、锁定。将同一命名样式应用到已有百分比的 D1，百分比保留。六组全禁用时，目标仍可关联 Probe，六组格式均保持原值。

### 修改命名样式

[`excel-native/styles/named-style-local-overrides.xlsx`](../../../../packages/xlsx/tests/fixtures/excel-native/styles/named-style-local-overrides.xlsx) 与 [`excel-native/styles/named-style-edited.xlsx`](../../../../packages/xlsx/tests/fixtures/excel-native/styles/named-style-edited.xlsx) 中，A1:C1 都关联 Probe。将 Probe 改为蓝字、绿底、三位小数、右对齐和锁定后，三格的更新情况如下。

| 单元格 | 原有局部修改 | 改动 Probe 后 |
| --- | --- | --- |
| A1 | 无 | 五组均更新 |
| B1 | 只增加斜体 | 保留原字体颜色和斜体，其余四组更新 |
| C1 | 百分比 | 保留百分比，其余四组更新 |

B1 表明这次更新以字体组为单位。在 [`synthetic/styles/apply-flags-conflict.xlsx`](../../../../packages/xlsx/tests/fixtures/synthetic/styles/apply-flags-conflict.xlsx) 和对应的修改件 [`excel-resaved/styles/apply-flags-conflict-style-edited.xlsx`](../../../../packages/xlsx/tests/fixtures/excel-resaved/styles/apply-flags-conflict-style-edited.xlsx) 中，B2 的六组标记虽为 0，实际仍保留不同的格式。A3 的六组标记虽为 1，实际仍跟随同值父级的后续修改。单独保留全 1 的一行时结果相同。

[`excel-resaved/styles/apply-flags-conflict-normal-edited.xlsx`](../../../../packages/xlsx/tests/fixtures/excel-resaved/styles/apply-flags-conflict-normal-edited.xlsx) 还说明了共享组件的影响。修改 Normal 的字体颜色与数字格式后，字体 0 变为蓝色。B1 仍关联 Probe 并引用字体 0，也显示蓝色，但其数字格式保持 General。不能仅从颜色变化推断 B1 已改用 Normal。

### 删除与重新应用

以 Excel 原生的 [Probe 样张](../../../../packages/xlsx/tests/fixtures/excel-native/styles/named-style-local-overrides.xlsx) 为母本，分别在独立副本执行以下操作。读出样式名称、字体、填充、数字格式、水平对齐、保护状态后保存并再次打开。

| 操作 | A1 原样 | B1 局部斜体 | C1 局部百分比 |
| --- | --- | --- | --- |
| [删除 Probe](../../../../packages/xlsx/tests/fixtures/excel-native/styles/named-style-deleted.xlsx) | 回到 Normal | 回到 Normal，保留粗体与斜体 | 回到 Normal，保留百分比 |
| [向 A1:C1 重新应用 Probe](../../../../packages/xlsx/tests/fixtures/excel-native/styles/named-style-reapplied.xlsx) | 不变 | 恢复粗体，无斜体 | 恢复两位小数 |

删除后三格都失去黄底、居中和解锁设置。B1 的粗体最初来自 Probe，局部修改斜体后整个字体组得以保留。重新应用后三格引用同一个单元格 XF。

### 共享与越界引用

[MS-OI29500 §2.1.697](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-oi29500/dff6242b-ddbe-4a76-8d65-67496b074576) 要求不同 cellStyle 的 xfId 唯一。以下属于异常输入的容错观察。

- 在 [共享引用样张](../../../../packages/xlsx/tests/fixtures/synthetic/styles/shared-style-xf.xlsx) 中，Twin 与 Probe 都引用样式 XF 1。两种声明顺序下，A1:C1 的样式名均读作 Probe。把 Twin 改名为 Alpha 后，两种顺序下均读作 Alpha。只据这两对名称不能推断任意语言的排序规则。
- [将 Twin 的数字格式改为四位小数](../../../../packages/xlsx/tests/fixtures/excel-resaved/styles/shared-style-xf-edited.xlsx)，A1、B1 的名称仍为 Probe，格式均变为四位小数。C1 保留百分比。重存的两个名称仍引用同一 XF。在原共享输入上单独删除 Twin，重存后只剩 Normal，三格表现与删除 Probe 的单名称对照相同。
- 在原生 Probe 母本中仅把 A1 所用的单元格 XF 的 xfId 从 1 改为 99，父级表仍为两项。A1 的样式名变为 Normal，粗体、黄底、两位小数、居中和解锁仍保留。重存把 xfId 改为 0。B1、C1 仍指向 Probe。

## 适用边界

已核对六组组件的读取、应用与重存。修改命名样式后对现有单元格的传播实测了字体、填充、数字格式、对齐和保护。边框已验证启用与禁用后应用到新目标的区别，直接修改命名样式边框线型的对象模型调用失败，未验证该修改的传播。未实测 Windows、Web、Strict 文件、条件格式、表格样式或屏幕渲染。
