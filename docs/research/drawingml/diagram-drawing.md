# SmartArt 绘图缓存

图示数据的扩展声明绘图缓存的关系 ID，关系记录在幻灯片上。PowerPoint 能重建缺失的缓存关系，但对保留扩展且缺少标识符或最低版本的输入提示修复。

## 规范

- [MS-ODRAWXML §2.1.3](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-odrawxml/ec96c9e0-757a-4f24-9725-c52d3c34e310) 定义上次成功布局的绘图缓存。来源关系为 `http://schemas.microsoft.com/office/2007/relationships/diagramDrawing`，可由幻灯片等宿主发出。根为 [`drawing`](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-odrawxml/44da4385-43e1-4c9e-9061-71557d17155a)。
- [§2.10.1.1](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-odrawxml/052211cd-4f97-4860-aeb1-3fee41317937) 和 [§2.10.3.1](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-odrawxml/66cc6c59-45c6-438e-82ba-7d67de771f68) 将 `dataModelExt` 放在图示数据的扩展列表中。扩展 URI 和 `dsp:` 命名空间均为 `http://schemas.microsoft.com/office/drawing/2008/diagram`。XSD 中无前缀的 `relId` 是字符串，`minVer` 是 URI，两者均未标为必填。
- 同规范 §2.10.3.2–6、§5.6 的扩展架构导入 Transitional Main。根要求一个 `spTree`。组合要求 `nvGrpSpPr` 和 `grpSpPr`，随后可交错出现形状与组合。形状要求整数或 GUID 类型的 `modelId`、`nvSpPr` 和 `spPr`，其后依次可有 `style`、`txBody`、`txXfrm`。形状与组合末尾允许扩展列表。

## PowerPoint for Mac 16.115.3（16.115.26112915，zh-CN）实测

### 原生写出

[基本列表](../../../packages/pptx/tests/fixtures/powerpoint-native/common-slide/basic-list.pptx) 的 `ppt/diagrams/data1.xml` 在根扩展中写出 `relId="rId6"`，`minVer` 为 Transitional 图示命名空间。`ppt/slides/_rels/slide1.xml.rels` 中的 `rId6` 指向 `../diagrams/drawing1.xml`。缓存含五个形状，组和五个形状的 `cNvPr/@id` 都为 0。

### 扩展属性与关系

每次单独复制[基本列表](../../../packages/pptx/tests/fixtures/powerpoint-native/common-slide/basic-list.pptx)，保留绘图文件，只在数据 XML 或第一页关系表做表中改动。可直接打开的文件均独立重存并解包。

| 改动 | 打开与重存结果 |
| --- | --- |
| 单删 `relId`、单删 `minVer` 或同时删除两者 | 三种输入均提示修复，取消，未重存 |
| `minVer` 改为空串 | 无修复提示，重存仍为空串 |
| `relId` 改为空串或 `other` | 均无修复提示，重存均为 `rId6` |
| 删除数据根的整个扩展列表 | 无修复提示，重存补回扩展及两个属性 |
| 仅删除幻灯片的绘图关系，或仅将该关系 ID 改为 `rId7` | 均无修复提示，重存后扩展及幻灯片绘图关系均使用 `rId6` |

### 缓存形状

从[基本列表](../../../packages/pptx/tests/fixtures/powerpoint-native/common-slide/basic-list.pptx) 的 `drawing1.xml` 删除首个形状的 `modelId`，打开时提示无法读取并已删除部分内容。重存后首个形状再次带有原来的标识符。

### 兼容包装

按 [ECMA-376 第四版 Part 3 §10.2.1–3](https://ecma-international.org/publications-and-standards/standards/ecma-376/)，`mc:AlternateContent` 包含至少一个 `Choice`，末尾可有 `Fallback`。`Choice` 的 `Requires` 列出所需的命名空间前缀。

在[基本列表](../../../packages/pptx/tests/fixtures/powerpoint-native/common-slide/basic-list.pptx) 的缓存中，将首个形状放入 `Requires="dsp"` 的唯一 Choice，后接空 Fallback。文件无修复提示打开，重存后缓存仍有五个形状，兼容包装消失。未据此判定应用是否选择了该分支。

## 未实测范围

未实测其他平台、Strict 宿主、非幻灯片宿主、重复扩展的选择行为或缓存与实际渲染的一致性。
