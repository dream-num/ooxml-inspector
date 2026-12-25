# `@ooxml-inspector/pptx` 功能地图

状态图例：`✅ 已支持` · `🟡 部分支持` · `⬜ 未支持` · `— 无独立门面`

本表仅反映当前主干的实现现状，按独立规范模块拆行，同时对照 **Part Model** 与 **Facade** 两层。

> 概览（共 15 个模块）：
> - **Part Model**：`✅ 15`
> - **Facade**：`✅ 6` ｜ `🟡 2` ｜ `⬜ 2` ｜ `— 5`

- 总览：[./README.md](./README.md)
- 模块设计：[../design/pptx/README.md](../design/pptx/README.md) · Facade 设计：[../design/pptx/facade.md](../design/pptx/facade.md)

## 演示文稿与模板

| 模块 | Part Model | Facade | 说明与边界 |
| --- | :---: | :---: | --- |
| 演示文稿主结构与属性（`presentation` / `presProps` / `viewProps` / 节 / 自定义放映 / 相册 / 参考线） | ✅ | ✅ | — |
| 母版与版式（`slideMaster` / `slideLayout` / `notesMaster` / `handoutMaster`） | ✅ | 🟡 | `FSlideMaster` 与 `FSlideLayout` 支持双向导航和各自的画布对象。备注母版与讲义母版仅提供 Part Model，不计算占位符继承 |
| 主题与主题覆盖（`theme` / `themeOverride`） | ✅ | — | 保留独立声明，不自动合并覆盖 |

## 幻灯片内容对象

| 模块 | Part Model | Facade | 说明与边界 |
| --- | :---: | :---: | --- |
| 幻灯片画布与形状（`slide` / `notesSlide` / 背景 / 形状 / 文本框 / 占位符 / 组合 / 连接线 / MCE） | ✅ | ✅ | `FSlide` 与 `FNotesSlide` 各自展开 MCE，可按占位符读取备注形状文本 |
| 超链接与动作（`hlinkClick` / `hlinkHover` / `hlinkMouseOver`） | ✅ | ✅ | 四类画布的五类可视化对象、形状和表格单元格的文本片段均可读取链接。按需定位指定页，不猜测缺省关系或执行动作 |
| 图片与 SVG（`pic` / `a:blip` / `asvg:svgBlip`） | ✅ | ✅ | — |
| 表格与表格样式（`a:tbl` / `tableStyles`） | ✅ | 🟡 | `FGraphicFrame.table()` 提供表格、行和单元格门面，可读取单元格文本，尚未解析 `tableStyles.xml` 中的表格样式继承 |
| 图表与扩展图表（`chart` / `chartEx` / 样式配色 / 主题覆盖 / 内嵌绘图 / 外部数据） | ✅ | ✅ | — |
| SmartArt 图示（`dgm:*` / `dsp:drawing`） | ✅ | ⬜ | 仅 Part Model |

## 动效与媒体

| 模块 | Part Model | Facade | 说明与边界 |
| --- | :---: | :---: | --- |
| 切换与动画（`transition` / `timing`） | ✅ | — | 仅 Part Model |
| 音视频媒体（`audio` / `video` / `p14:media`） | ✅ | — | 仅 Part Model |

## 协作、元数据与嵌入资源

| 模块 | Part Model | Facade | 说明与边界 |
| --- | :---: | :---: | --- |
| 批注与作者（传统批注 / 现代批注） | ✅ | ✅ | `FSlide` 分别提供传统批注、现代批注与回复，`FPresentation` 按编号或 GUID 查询作者。现代批注的任务属性和锚点保留在 `partModel` |
| 文档属性与用户标签（`core` / `app` / `custom` / `custData` / `tags`） | ✅ | — | `custData` 仅保留引用，不推断 `customXml` 目标 |
| 嵌入字体、OLE 与控件（`embeddedFonts` / `oleObj` / `controls`） | ✅ | ⬜ | 仅 Part Model，不加载或激活外部载荷 |
| 其余可选区块（`smartTags` / `kinsoku` / `modifyVerifier`） | ✅ | — | 保留智能标记关系 ID、行首行尾禁则和修改验证声明，不加载关系目标或验证密码 |
