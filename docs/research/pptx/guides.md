# PowerPoint 扩展参考线

开启参考线后，PowerPoint 在演示文稿与视图属性中分别写出两条参考线。仅清空演示文稿中的列表，保留视图属性时，重存又写出了两条参考线。

## 规范

[ECMA-376 第四版](https://ecma-international.org/publications-and-standards/standards/ecma-376/) Part 1 §19.2.1.11、附录 A 和 Part 4 的 `pml.xsd` 在 Strict 与 Transitional 中均允许演示文稿、版式和母版的根级扩展列表。外层 `extLst` 与 `ext` 属于各自的 PresentationML 命名空间。每个 `ext` 必须声明 `uri`。

[MS-PPTX §2.2.11](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-pptx/8337099d-6e28-412e-a45d-4c9710931d70) 规定以下根级扩展。载荷命名空间为 `http://schemas.microsoft.com/office/powerpoint/2012/main`。

| 宿主 | URI | 载荷 |
| --- | --- | --- |
| presentation | `{EFAFB233-063F-42B5-8137-9DF3F51BA10A}` | sldGuideLst |
| presentation | `{2D200454-40CA-4A62-9FC3-DE9A4176ACB9}` | notesGuideLst |
| sldLayout | `{DCECCB84-F9BA-43D5-87BE-67443E8EF086}` | sldGuideLst |
| sldMaster | `{27BBF7A9-308A-43DC-89C8-2F10F3537804}` | sldGuideLst |
| handoutMaster | `{56416CCD-93CA-4268-BC5B-53C4BB910035}` | sldGuideLst |
| notesMaster | `{620B2872-D7B9-4A21-9093-7833F8D536E1}` | sldGuideLst |

[MS-PPTX](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-pptx/) §2.4.1.3、[§2.4.1.6](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-pptx/2b8e62b7-e8e4-4795-a7a6-394c2295edaf)、§2.4.3.3–4 与 §5.2 规定两类列表使用同一结构。

- 列表允许零到多个 `guide`，每条参考线必须含一个 `clr`。列表和参考线末尾各允许一个 `extLst`。颜色和扩展列表的类型分别引用 Transitional DrawingML 与 PresentationML。
- `id` 必填，类型为无符号 32 位整数，正文要求列表内唯一，XSD 未声明唯一性约束。其余属性可省略。`name` 默认为空串，`orient` 为 `horz` 或 `vert`，默认后者。`userDrawn` 为布尔值，默认假。
- `pos` 默认为 0，正文以母版单位描述相对上边或左边的位置。类型 `ST_Coordinate32` 允许有符号 32 位整数或带单位量值。

## PowerPoint for Mac 16.115.3（16.115.26112915，简体中文）实测

### 原生写出

在[两页演示文稿](../../../packages/pptx/tests/fixtures/powerpoint-native/presentation/slides-and-size.pptx)的副本中勾选“视图 → 参考线”并保存，得到[原生样张](../../../packages/pptx/tests/fixtures/powerpoint-native/presentation/slide-guides.pptx)。

`ppt/presentation.xml` 的 `p15:sldGuideLst` 依次声明标识 1、2，位置 2160、2880，前者方向为 `horz`，后者省略方向。两者均声明 `userDrawn="1"`，颜色为 `A4A3A4`。`ppt/viewProps.xml` 的 `p:guideLst` 中两项的位置与方向声明相同，无标识和颜色。

### 边界输入读取与重存

每次复制[原生样张](../../../packages/pptx/tests/fixtures/powerpoint-native/presentation/slide-guides.pptx)，只改 `ppt/presentation.xml` 的根级参考线扩展，保留视图属性。逐份打开、保存副本并解包。除缺少颜色外均直接重存。

| 输入 | 重存结果 |
| --- | --- |
| 不改动 | 仍有标识 1、2 的两条参考线 |
| 第二条标识改为 1 | 重新写为 1、2 |
| 第一条位置改成 -120，增加名称 `test` | 保留位置与名称，另加标识 3、位置 2160 的水平线 |
| 第一条属性仅保留 `id="0"` | 保留 0，另加标识 3、位置 2160 的水平线 |
| 清空列表 | 写出位置 2160、2880 的两项，均省略 `userDrawn` |
| 改成备注参考线的 URI 和 `notesGuideLst` | 保留两条备注参考线，另写出两条幻灯片参考线 |
| 删除第一条的 `clr` | 提示修复，取消后未重存 |

### 版式与母版

分别复制[原生样张](../../../packages/pptx/tests/fixtures/powerpoint-native/presentation/slide-guides.pptx)，把演示文稿根级扩展列表复制到 `ppt/slideLayouts/slideLayout1.xml` 或 `ppt/slideMasters/slideMaster1.xml` 的根节点末尾，替换为对应宿主的 URI。两份均可直接打开并重存，目标 Part 中仍有标识 1、2 的两条参考线。

## 未实测范围

未实测备注母版、讲义母版、带单位的位置、Strict 原生写出、跨平台行为和界面中多组参考线的合并规则。
