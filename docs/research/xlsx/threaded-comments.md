# 线程批注与人员目录（`xl/threadedComments/threadedComment*.xml`、`xl/persons/person.xml`）

- 对应规范：`[MS-XLSX]`（Excel Extensions to the Office Open XML SpreadsheetML File Format）Threaded Comments 扩展（命名空间 `http://schemas.microsoft.com/office/spreadsheetml/2018/threadedcomments`）：`CT_PersonList`、`CT_Person`、`CT_ThreadedComments`、`CT_ThreadedComment`、`CT_ThreadedCommentMentions`、`CT_Mention`
- 实测环境：Microsoft Excel for Mac `16.115.3`（build `16.115.26112915`）
- 黄金样张：`packages/xlsx/tests/fixtures/excel-resaved/worksheet/threaded-comments.xlsx`

## 1. 规范定义摘要

1. **关系类型与 ContentType**：
   - 人员目录 Part（`xl/persons/person.xml`）：
     - 工作簿隐式关系类型：`http://schemas.microsoft.com/office/2017/10/relationships/person`；
     - ContentType：`application/vnd.ms-excel.person+xml`；
     - 根元素：`<personList xmlns="http://schemas.microsoft.com/office/spreadsheetml/2018/threadedcomments">`；
     - 子元素：0..n 个 `<person displayName="..." id="{GUID}" userId="..." providerId="..."/>` 与可选 `<extLst>`；`displayName` 与 `id` 必填且 `id` 在列表内唯一。
   - 线程批注 Part（`xl/threadedComments/threadedComment*.xml`）：
     - 工作表隐式关系类型：`http://schemas.microsoft.com/office/2017/10/relationships/threadedComment`；
     - ContentType：`application/vnd.ms-excel.threadedcomments+xml`；
     - 根元素：`<ThreadedComments xmlns="http://schemas.microsoft.com/office/spreadsheetml/2018/threadedcomments">`（注意首字母大写）；
     - 子元素：0..n 个 `<threadedComment ref="..." dT="..." personId="{GUID}" id="{GUID}" parentId="{GUID}" done="..."/>` 与可选 `<extLst>`；内部按序包含可选 `<text>`、可选 `<mentions>`（0..n 个 `<mention mentionpersonId="{GUID}" mentionId="{GUID}" startIndex="..." length="..."/>`）与可选 `<extLst>`。

## 2. 真机 Excel 实测观察（`excel-resaved/worksheet/threaded-comments.xlsx`）

1. **与旧式 `comments1.xml` 的 `tc={GUID}` 配对机制**：
   - 若仅注入 `threadedComment1.xml` 而不配对带 `<author>tc={ROOT_COMMENT_GUID}</author>` 的旧式 `comments1.xml` 降级批注，Mac Excel `16.115.3` 打开后重存会丢弃未关联的线程批注并将 `person.xml` 裁剪为空 `<personList/>`。
   - 当 `comments1.xml` 包含对应根批注 `tc={GUID}` 作者项时，Mac Excel `16.115.3` 无修复提示完整识别线程、回复、`@mention` 与 `done="1"` 已解决状态，并在重存时自动重新生成含线程正文与回复的降级 `comments1.xml`。
2. **`PeoplePicker` 提及人员分离**：
   - 原样张中 `Bob` 以 `providerId="None"` 同时作为回复作者与 `@Bob` 提及对象；Mac Excel 重存时自动克隆出一条新的 `<person displayName="Bob" id="{0689DE24-6CF1-FD48-8234-8DE880F73B83}" userId="bob@example.com" providerId="PeoplePicker"/>`，并将 `<mention mentionpersonId="..."/>` 重指向该 `PeoplePicker` 条目。
3. **时间戳格式**：
   - Excel 保留不含时区后缀的 `xsd:dateTime`（如 `dT="2026-06-15T10:00:00.00"`）。

## 3. 未实测项

以下分支已按 `[MS-XLSX]` XSD 实现并通过合成单元测试覆盖，但未在真机 Mac Excel 中触发保存验证：
- `<threadedComment>` 省略 `ref` / `dT` / `personId` / `id`、`ref` 为多格区域引用、`dT` 带显式 `Z` 或 `±hh:mm` 时区偏移；
- `<personList>` / `<person>` / `<ThreadedComments>` / `<threadedComment>` 内部的 `<extLst>` 扩展节点（例如已分配任务评论扩展）；
- 同一工作簿多张工作表各自关联独立 `threadedComment*.xml` 的往返保存。
