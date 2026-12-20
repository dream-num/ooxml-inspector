# SmartArt 数据模型

PowerPoint 对同一列表内重复的点或连接标识符发出警告，但允许点和连接共用标识符。它能打开属性集末尾含扩展列表的文件，重存时会移除该列表。

## 规范

[ECMA-376 第四版](https://ecma-international.org/publications-and-standards/standards/ecma-376/) Part 1 §14.2.4、§21.4.2.10、§21.4.3、§21.4.5.4、§21.4.7.43、§21.4.7.66、附录 A.5.3 及 Part 4 的 `dml-diagram.xsd` 规定了以下结构。

- 内部关系 `diagramData` 指向 `dgm:dataModel`。必需的 `ptLst` 和可选的 `cxnLst` 均允许零项。其后依次可有 `bg`、`whole`、`extLst`。
- `pt` 和 `cxn` 都要求 `modelId`。正文描述标识符的唯一性，XSD 仅限定为有符号整数或 GUID。连接另需 `srcId`、`destId` 及无符号整数 `srcOrd`、`destOrd`。`presId` 是字符串。点类型默认 `node`，连接类型默认 `parOf`。
- 点可按顺序含 `prSet`、`spPr`、`t`、`extLst`。`CT_ElemPropSet` 只列出两个可选子元素 `presLayoutVars` 与 `style`。布局变量的 `val` 可省略。`ST_PrSetCustVal` 在 Strict 使用百分数字符串，Transitional 另允许整数。

## PowerPoint for Mac 16.115.3（16.115.26112915，zh-CN）实测

### 原生写出

[基本列表](../../../packages/pptx/tests/fixtures/powerpoint-native/common-slide/basic-list.pptx) 的 `ppt/diagrams/data1.xml` 含 26 个点、20 条连接、16 个文本体和 6 组布局变量。第二个点没有 `type`，其 `prSet` 写有 `phldrT="[文本]"` 和 `phldr="1"`。根的 `bg` 和 `whole` 为空元素。

### 标识符边界

每次复制[基本列表](../../../packages/pptx/tests/fixtures/powerpoint-native/common-slide/basic-list.pptx)，只改 `data1.xml` 指定位置。独立重存后核对同一 Part。

| 单项改动 | 打开与重存结果 |
| --- | --- |
| 在点列表末尾增加仅有 `modelId="42"` 的点 | 无警告，重存后 31 个点、24 条连接 |
| 同一位置增加仅有首点标识符的点 | 提示已删除部分内容，重存后 26 个点、20 条连接，首点标识符仅出现于一个点 |
| 第一条连接的标识符改为第二条连接的标识符 | 提示修复，取消，未重存 |
| 第二条连接的标识符改为首点标识符 | 无警告，重存后点和连接仍共用该值 |

### 声明与重存

分别复制[基本列表](../../../packages/pptx/tests/fixtures/powerpoint-native/common-slide/basic-list.pptx)，每次只改第二个点的一处声明。各文件均无修复提示打开。

- 补写 `type="node"`，重存后该属性省略。给首段增加文字运行 `SmartArt`，重存后仍可在 `dgm:t` 中读到这段文字。
- 在 `prSet` 分别添加 `custScaleX="75%"` 和 `custScaleX="75000"`，重存后都写作 `75000`。
- 在 `prSet` 末尾插入下列扩展列表，或将其中的 `a:ext` 换为 `<a:ext uri="urn:test"><x:v xmlns:x="urn:test"/></a:ext>`，两次重存后该列表均消失。

```xml
<dgm:extLst>
  <a:ext uri="{C7F2D5A4-9E3B-4C8F-A7D2-1F8E9B6C4A30}">
    <msodIdLoc:phldrLoc xmlns:msodIdLoc="http://schemas.microsoft.com/office/drawing/2026/04/diagram/placeholderloc" id="msoidsIgxTimelineAddEvent"/>
  </a:ext>
</dgm:extLst>
```

## 未实测范围

未实测其他平台、Strict 写出、图示布局计算与上述扩展的显示效果。未单独验证悬空端点的处理。
