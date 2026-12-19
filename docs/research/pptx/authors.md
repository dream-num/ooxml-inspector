# 现代批注作者

现代批注与回复通过同一类 GUID 引用演示文稿的作者。PowerPoint 能打开空作者列表和重复作者声明，重存时会删除空列表对应的 Part，保留重复条目。

## 规范

[MS-PPTX](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-pptx/8337099d-6e28-412e-a45d-4c9710931d70) §2.1.6、§2.16.1.1、[§2.16.3.1](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-pptx/aaddcddb-47d6-434f-ab9c-9feca81ff776)、§2.16.3.2、§2.16.4.1 和 §5.14 规定以下结构。

- 一个包允许零个或一个 Author Part。存在时由演示文稿通过隐式内部关系 `http://schemas.microsoft.com/office/2018/10/relationships/authors` 指向，内容类型为 `application/vnd.ms-powerpoint.authors+xml`。该 Part 不得再关联规范所列的其他 Part。
- 根 `authorLst` 和零到多个子项 `author` 的命名空间是 `http://schemas.microsoft.com/office/powerpoint/2018/8/main`。每个作者允许一个可选的 `extLst`，类型为 Transitional 的 `p:CT_ExtensionList`。
- 作者的 `id` 必填，类型为 `ST_AuthorId`，派生自 [ST_Guid](sections.md#规范)。字符串 `name`、`userId` 和 `providerId` 必填，`initials` 可选。XSD 未声明列表内的唯一性约束。
- [ECMA-376 第四版](https://ecma-international.org/publications-and-standards/standards/ecma-376/) Part 1 §13.3.1 的传统批注作者使用 `commentAuthors` 关系及 `cmAuthorLst` 根元素。

## PowerPoint for Mac 16.115.3（16.115.26112915，简体中文）实测

### 原生写出

在[本地两页演示文稿](../../../packages/pptx/tests/fixtures/powerpoint-native/presentation/slides-and-size.pptx)第一页选择“审阅 → 新建批注”，输入 `Sample note 1`，再回复 `Reply 1` 并保存。演示文稿关系表中新增指向 `authors.xml` 的内部关系，第一页通过单独的关系指向现代批注。批注与回复的 `authorId` 均等于唯一作者的 `id`。归档的[合成副本](../../../packages/pptx/tests/fixtures/synthetic/comments/thread.pptx)替换了作者的五个属性及两处引用。

### 边界输入读取与重存

以[合成副本](../../../packages/pptx/tests/fixtures/synthetic/comments/thread.pptx)为母本，仅修改 `ppt/authors.xml`。以下各例均无提示打开，重存后核对关系与目标文件。

| 输入 | 重存结果 |
| --- | --- |
| 原样打开 | 仍有一个作者，标识及缩写不变 |
| 删除 `initials` | 写为显式空字符串 |
| 作者 GUID 改为小写，保持批注中引用不变 | 作者 GUID 恢复大写 |
| 复制完整的作者条目 | 保留两条，标识相同 |
| 清空作者列表 | 作者 Part 和关系消失，批注 Part 仍在 |

## 未实测范围

删除 `userId` 的副本打开超时，未能确认是否出现修复提示。未验证 Strict 宿主、其他平台、作者嵌套扩展或外部关系的 PowerPoint 行为。
