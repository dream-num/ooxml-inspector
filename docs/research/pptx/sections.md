# 演示文稿的节

PowerPoint 将节及其页标识列表保存在演示文稿的扩展中。空节可以打开，空的节列表会触发修复。节名可重复，同一列表内节标识重复时会触发修复。根级有两个节列表扩展时，即使节标识和页标识均不重叠，PowerPoint for Mac 16.118.1 也提示修复。

## 规范

[MS-PPTX](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-pptx/8337099d-6e28-412e-a45d-4c9710931d70) §2.2.5、§2.3.1.25、[§2.3.3.24–27](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-pptx/b499c39b-7c50-4a58-88e6-f86e6046be50) 与 §5.1 规定演示文稿根级扩展 `{521415D9-36F7-43E2-AB2F-B90AF26B5E84}` 的载荷为 `p14:sectionLst`。前缀 p14 对应 `http://schemas.microsoft.com/office/powerpoint/2010/main`。

- [§2.2.5](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-pptx/1f21a089-944d-410b-bd47-4f5e692c2532) 规定了扩展 URI 与子元素的对应关系。[§2.3.1.25](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-pptx/db88eca9-e5d0-4fc6-b1c9-5387557998bd) 和 [§5.1 的 XSD](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-pptx/cc915728-85a4-46a0-a07c-eb5416a5762e) 定义单个节列表的结构。这些条款未说明同一根级 `p:extLst` 中多个节列表扩展的取舍或合并规则。
- 列表包含一个或多个 `p14:section`。正文说明 `id` 唯一标识列表中的节，XSD 未对 `id` 和 `name` 声明必填或唯一约束。
- 每节依次包含必填的 `p14:sldIdLst` 与可选的 `p14:extLst`。前者含零个或多个 `p14:sldId`，每项须提供 `id`。后者类型为 Transitional 的 `p:CT_ExtensionList`。
- [ECMA-376 第四版](https://ecma-international.org/publications-and-standards/standards/ecma-376/) Part 4 的 `shared-commonSimpleTypes.xsd` 与 `pml.xsd` 中，节标识类型 `ST_Guid` 派生自 `xsd:token`，先折叠 XML 空白并去除首尾空白，再要求花括号内为 8-4-4-4-12 格式的大写十六进制数。页标识类型 `ST_SlideId` 为 256 至 2147483647 的整数，与演示文稿页列表中的数字标识对应。

## PowerPoint for Mac 16.115.3（16.115.26112915，简体中文）实测

### 原生写出

在[两页演示文稿](../../../packages/pptx/tests/fixtures/powerpoint-native/presentation/slides-and-size.pptx)中选中第二页的缩略图，选择“开始 → 节 → 添加节”并保存。缩略图窗格出现两个节，每节一页。[原生样张](../../../packages/pptx/tests/fixtures/powerpoint-native/presentation/sections.pptx)的 `ppt/presentation.xml` 中，“默认节”和“无标题节”各有一个 GUID，分别引用页 256 和 257。脱敏后打开重存保留这两节。

### 边界输入读取与重存

以[原生样张](../../../packages/pptx/tests/fixtures/powerpoint-native/presentation/sections.pptx)为母本，每次仅改动 `ppt/presentation.xml` 中的节列表。打开无提示时重存后解包比较，遇修复提示则取消。

| 输入 | 观察结果 |
| --- | --- |
| 第一节删去名称或删去标识 | 两例均提示修复 |
| 第一节名称置空串，或改为与第二节同名 | 都能打开，重存后两节都叫“无标题节” |
| 第一节 GUID 改用小写 | 打开无提示，重存恢复大写 |
| 第二节使用第一节的 GUID | 提示修复 |
| 删除两节，保留空的节列表 | 提示修复 |
| 第一节清空页列表，或将 256 换成不存在的 258 | 都能打开，重存后第一节又引用 256 |
| 第一节重复引用 256 | 提示修复 |
| 第一节在 256 前或后插入 257，保留第二节的 257 | 两例均提示修复 |

## PowerPoint for Mac 16.118.1（16.118.26121929，简体中文）实测

### 多个根级节列表扩展

以[原生样张](../../../packages/pptx/tests/fixtures/powerpoint-native/presentation/sections.pptx)为对照，打开无提示，对象模型返回 2 页。重存后 `ppt/presentation.xml` 仍有一个节列表，两节的名称、GUID 和页标识均未改变。

两份合成输入仅改动 `ppt/presentation.xml` 的根级 `p:extLst`。两个相邻的 `p:ext` 均沿用原节列表 URI，各含一个 `p14:sectionLst`，后面的参考线扩展保持不变。

| 输入 | 打开结果 |
| --- | --- |
| A：按原顺序拆分两节，第一个扩展仅含“默认节”（256），第二个仅含“无标题节”（257），保留各自的 GUID | 提示修复 |
| B：紧接原节列表扩展插入其完整副本，两节 GUID 和页标识 256、257 均跨扩展重复 | 提示修复 |

[重存脚本](../../../.agents/skills/verify-ooxml-rule/scripts/powerpoint-roundtrip.sh)使用 `--probe-dialogs` 打开独立副本。两例均等待打开超时，核对 PowerPoint 主窗口内嵌提示中的副本路径，均显示“PowerPoint 可尝试修复此演示文稿。”两次均选择“取消”，未读取到页数，也没有重存输出。

## 未实测范围

未实测仅跨扩展重复 GUID 或仅重复页标识的输入，也未观察接受修复后的节列表。未验证 Strict 文件在 PowerPoint 中的读写、其他平台及节内扩展的重存行为。
