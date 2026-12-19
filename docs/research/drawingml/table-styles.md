# DrawingML 表格样式列表

演示文稿可以只有默认表格样式 ID 而没有样式定义。即使幻灯片中的表格引用了该 ID，PowerPoint 重存也未必会补写定义。

## 规范

[ECMA-376 第四版](https://ecma-international.org/publications-and-standards/standards/ecma-376/) Part 1 §14.2.9 规定每个 Presentation Part 至多经一条隐式内部关系关联表格样式 Part，根为 `a:tblStyleLst`。Strict 关系类型为 `http://purl.oclc.org/ooxml/officeDocument/relationships/tableStyles`，Transitional 为 `http://schemas.openxmlformats.org/officeDocument/2006/relationships/tableStyles`。根命名空间见[表格](main/table.md#规范)。

§20.1.4.2、§A.4.1 和 Part 4 的 `dml-main.xsd` 对下列结构的约束一致。

- `CT_TableStyleList` 要求 `def` 为 GUID，子元素 `tblStyle` 可有零到多个。每项必须有 GUID 类型的 `styleId` 与字符串 `styleName`。§20.1.4.2.27 说明默认标识的用途，XSD 未要求它匹配列表中的某一项。
- `CT_TableStyle` 按序可含背景、全表、水平和垂直条带、末列、首列、末行、右下角、左下角、首行、右上角、左上角与扩展列表。各位置至多一次。
- 区域的可选文字样式在单元格样式之前。文字的粗体和斜体均取 `on`、`off` 或默认的 `def`。字体集合依次要求 latin、ea、cs，允许附加补充字体和末尾扩展列表。字体集合与字体引用互斥，其后的颜色独立于字体引用内的颜色。
- 单元格样式按序可含边框、填充或填充引用、三维属性。边框依次可含左、右、上、下、内部水平、内部垂直和两条对角线，最后可带扩展列表。每条边线须声明 `ln` 或 `lnRef` 之一。表格背景可先声明填充，再声明效果，两者分别可用直接格式或主题引用。

## PowerPoint for Mac 16.115.3（16.115.26112915，原生样张 zh-CN）实测

### 原生写出

[原生画布样张](../../../packages/pptx/tests/fixtures/powerpoint-native/common-slide/shapes-and-background.pptx) 的主 Part 通过 `rId7` 指向 `tableStyles.xml`。默认 ID 为 `{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}`。同 ID 的“中度样式 2 - 强调 1”声明全表字体引用 `minor`、文字颜色 `dk1`、内部水平线宽 12700 EMU 和填充色 `accent1`。[空演示文稿](../../../packages/pptx/tests/fixtures/powerpoint-native/presentation/empty-widescreen.pptx) 的列表仅有同一默认 ID。

### 边界输入读取与重存

以原生画布样张制作两份独立副本，各自只修改 `ppt/tableStyles.xml`，用桌面 PowerPoint 打开并保存。两份均无需人工确认修复即可重存。

1. 删除唯一的 `tblStyle`，保留根属性与幻灯片上的表格引用。重存后仍为空列表，默认 ID 不变。
2. 在全表 `tcTxStyle` 上显式设置 `b="on" i="off"`。重存后两项均保留。

## 未实测范围

仅对比 XML 与重存行为。未实测界面效果、样式继承、Strict 原生写出、其他平台、非法关系与非法词法的应用处理。
