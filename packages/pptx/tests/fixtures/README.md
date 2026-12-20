# PPTX 测试样张

## 归档规则

新增或替换文件先确认被验证的内容由谁写出，再选择目录。移动文件时同步更新清单、测试和研究文档。

| 来源目录 | 判定条件 |
| --- | --- |
| `powerpoint-native` | 由 PowerPoint 创建并写出目标内容，包括通过 PowerPoint 对象模型制样。后续只用 PowerPoint 编辑仍归原生 |
| `powerpoint-resaved` | 合成或第三方输入经 PowerPoint 实际保存后的输出。保留原输入来源、母本和编辑动作 |
| `synthetic` | 直接构造 OOXML 或编辑任何母本的 XML、关系、包结构。重存后再次手改也归此类 |
| `third-party` | 由其他库或软件直接生成。注明生成工具及版本，外部取得的文件另记上游出处和复用许可 |

只用 PowerPoint 打开、读取或截图不改变来源。仅脱敏与验证无关的信息也不改变分类。下载渠道、文件名和文档属性都不足以证明生成器。新文件先核实再入库。

### 路径和命名

- 按 `来源/功能域/场景.pptx` 归档。跨域样张只存一份，其他测试复用。保留原始扩展名。
- 场景名用小写英文和连字符，写清对象与区分条件。省去来源后缀、临时编号、日期和无说明的缩写。
- 输入与直接重存件保持同一功能域和文件名，如 `synthetic/presentation/swapped-slide-order.pptx` 和 `powerpoint-resaved/presentation/swapped-slide-order.pptx`。同名冲突时追加编辑动作、生成器短名或其他区分条件。
- 优先保留原生件、有独立证据价值的重存件和可复用的边界输入。单属性变化优先在测试中基于母本构造。

### 登记与核对

每个文件在对应来源表中占一行，首列链接到样张。记录生成工具与版本、母本与主要改动、覆盖规则。同组共用信息可在表前说明。库内母本使用相对链接，未入库的母本说明构造方式。测试核对首列路径与实际文件一一对应。

以下 PowerPoint 制样与重存使用 Microsoft PowerPoint for Mac 16.115.3（build 16.115.26112915，zh-CN）。脱敏范围包括 `docProps/core.xml` 中的作者与最后修改人（替换为 `fixture`），除另有脱敏说明的样张外，其余 Part 与原始写出字节一致。

## PowerPoint 原生（`powerpoint-native`）

| 文件 | 覆盖规则 | 研究档案 |
| --- | --- | --- |
| [`powerpoint-native/common-slide/basic-list.pptx`](./powerpoint-native/common-slide/basic-list.pptx) | 在 [slides-and-size.pptx](./powerpoint-native/presentation/slides-and-size.pptx) 第一页插入 SmartArt 基本列表，覆盖图示关系 | [diagram.md](../../../../docs/research/pptx/diagram.md) |
| [`powerpoint-native/common-slide/embedded-workbook.pptx`](./powerpoint-native/common-slide/embedded-workbook.pptx) | 在 [slides-and-size.pptx](./powerpoint-native/presentation/slides-and-size.pptx) 第一页以图标方式插入[无宏工作簿](../../../xlsx/tests/fixtures/excel-native/styles/named-style-deleted.xlsx)。内嵌工作簿另脱敏作者、最后修改人和 `xl/workbook.xml` 中的绝对目录。覆盖 OLE 兼容分支和预览图 | [ole.md](../../../../docs/research/pptx/ole.md) |
| [`powerpoint-native/common-slide/shapes-and-background.pptx`](./powerpoint-native/common-slide/shapes-and-background.pptx) | PowerPoint 原生 2 页演示文稿：第 1 页含居中标题/副标题占位符（`<p:ph>`）、圆角矩形自选形状（`<p:sp>` 含 `<p:style>` 与 `<p:txBody>`）及直线连接符（`<p:cxnSp>`）；第 2 页含纯色背景（`<p:bg>/<p:bgPr>`）、独立文本框（`<p:cNvSpPr txBox="1"/>`）与 2×2 表格框架（`<p:graphicFrame>`）；母版含 `<p:bg>/<p:bgRef idx="1001">` | [common-slide.md](../../../../docs/research/pptx/common-slide.md)、[slide.md](../../../../docs/research/pptx/slide.md)、[slide-layout.md](../../../../docs/research/pptx/slide-layout.md)、[slide-master.md](../../../../docs/research/pptx/slide-master.md) |
| [`powerpoint-native/timing/fly-in.pptx`](./powerpoint-native/timing/fly-in.pptx) | 在[形状与背景样张](./powerpoint-native/common-slide/shapes-and-background.pptx)第 2 页选中文本框并应用默认“飞入”效果，含可见性设置与两组位置关键帧 | [timing.md](../../../../docs/research/pptx/timing.md) |
| [`powerpoint-native/timing/shape-transforms.pptx`](./powerpoint-native/timing/shape-transforms.pptx) | 在[形状与背景样张](./powerpoint-native/common-slide/shapes-and-background.pptx)的标题、副标题、自选形状和文本框上应用缩放进入、直线路径、放大/缩小、填充颜色与陀螺旋 | [timing.md](../../../../docs/research/pptx/timing.md) |
| [`powerpoint-native/timing/paragraph-build.pptx`](./powerpoint-native/timing/paragraph-build.pptx) | 在[形状与背景样张](./powerpoint-native/common-slide/shapes-and-background.pptx)第 2 页选中文本框，应用“出现”动画并选择“按段落”，保留时间节点和段落构建列表 | [timing.md](../../../../docs/research/pptx/timing.md) |
| [`powerpoint-native/notes-slide/speaker-notes.pptx`](./powerpoint-native/notes-slide/speaker-notes.pptx) | 以 [slides-and-size.pptx](./powerpoint-native/presentation/slides-and-size.pptx) 为母本，仅向第 1 页添加两段演讲者备注，生成第 1 页的 `notesSlide1.xml` 与备注母版 `notesMaster1.xml`，第 2 页无备注 | [notes-slide.md](../../../../docs/research/pptx/notes-slide.md)、[notes-handout-master.md](../../../../docs/research/pptx/notes-handout-master.md)、[presentation.md](../../../../docs/research/pptx/presentation.md) |
| [`powerpoint-native/presentation/sections.pptx`](./powerpoint-native/presentation/sections.pptx) | 在 [slides-and-size.pptx](./powerpoint-native/presentation/slides-and-size.pptx) 的第二页添加节，保留两节的名称、GUID 和页标识 | [sections.md](../../../../docs/research/pptx/sections.md) |
| [`powerpoint-native/presentation/custom-show.pptx`](./powerpoint-native/presentation/custom-show.pptx) | 在 [slides-and-size.pptx](./powerpoint-native/presentation/slides-and-size.pptx) 新建自定义放映 Reverse，依次添加第二、第一、第二页，放映范围选中该定义 | [custom-shows.md](../../../../docs/research/pptx/custom-shows.md) |
| [`powerpoint-native/presentation/slide-guides.pptx`](./powerpoint-native/presentation/slide-guides.pptx) | 在 [slides-and-size.pptx](./powerpoint-native/presentation/slides-and-size.pptx) 的“视图”选项卡勾选“参考线”并保存，演示文稿与视图属性分别写出两条参考线 | [guides.md](../../../../docs/research/pptx/guides.md) |
| [`powerpoint-native/presentation/empty-widescreen.pptx`](./powerpoint-native/presentation/empty-widescreen.pptx) | PowerPoint 原生新建的 0 页宽屏演示文稿（省略 `<p:sldIdLst>`、`<p:sldSz cx="12192000" cy="6858000"/>` 省略 `type`、`saveSubsetFonts="1"`、`autoCompressPictures="0"`） | [presentation.md](../../../../docs/research/pptx/presentation.md)、[slide-layout.md](../../../../docs/research/pptx/slide-layout.md)、[slide-master.md](../../../../docs/research/pptx/slide-master.md) |
| [`powerpoint-native/presentation/show-settings.pptx`](./powerpoint-native/presentation/show-settings.pptx) | 在 [slides-and-size.pptx](./powerpoint-native/presentation/slides-and-size.pptx) 设置窗口循环放映、范围和指针颜色，覆盖放映设置及扩展 | [presentation-properties.md](../../../../docs/research/pptx/presentation-properties.md) |
| [`powerpoint-native/presentation/slides-and-size.pptx`](./powerpoint-native/presentation/slides-and-size.pptx) | PowerPoint 原生 2 页演示文稿、4:3 屏幕尺寸（`type="screen4x3"`）与 `firstSlideNum="3"` | [presentation.md](../../../../docs/research/pptx/presentation.md)、[slide.md](../../../../docs/research/pptx/slide.md)、[slide-layout.md](../../../../docs/research/pptx/slide-layout.md)、[slide-master.md](../../../../docs/research/pptx/slide-master.md) |
| [`powerpoint-native/transition/fade-and-wipe.pptx`](./powerpoint-native/transition/fade-and-wipe.pptx) | 以 [slides-and-size.pptx](./powerpoint-native/presentation/slides-and-size.pptx) 为母本，在 PowerPoint 设置第一页经黑色淡化与自动换页、第二页向左擦除，覆盖兼容分支和直接切换 | [transition.md](../../../../docs/research/pptx/transition.md) |

## 合成输入（`synthetic`）

| 文件 | 覆盖规则 | 研究档案 |
| --- | --- | --- |
| [`synthetic/comments/thread.pptx`](./synthetic/comments/thread.pptx) | 用 PowerPoint 在 [slides-and-size.pptx](./powerpoint-native/presentation/slides-and-size.pptx) 第一页添加本地批注和回复，用 Python 3.9.6 替换作者 GUID、姓名、缩写、用户和提供方标识，同步替换两处作者引用 | [authors.md](../../../../docs/research/pptx/authors.md) |
| [`synthetic/common-slide/hidden-formatting.pptx`](./synthetic/common-slide/hidden-formatting.pptx) | 在 [shapes-and-background.pptx](./powerpoint-native/common-slide/shapes-and-background.pptx) 第一页关闭圆角矩形填充和轮廓，用 Python 3.9.6 为其添加隐藏填充与隐藏线条扩展 | [hidden-formatting.md](../../../../docs/research/drawingml/main/hidden-formatting.md) |
| [`synthetic/media/audio-relationships.pptx`](./synthetic/media/audio-relationships.pptx) | 用 Python 3.9.6 编辑 [slides-and-size.pptx](./powerpoint-native/presentation/slides-and-size.pptx)，在第一页添加图片、静音 WAV 和两条指向该 WAV 的关系 | [common-slide.md](../../../../docs/research/pptx/common-slide.md) |

## PowerPoint 重存（`powerpoint-resaved`）

| 文件 | 覆盖规则 | 研究档案 |
| --- | --- | --- |
| [`powerpoint-resaved/media/audio-relationships.pptx`](./powerpoint-resaved/media/audio-relationships.pptx) | PowerPoint 直接重存[合成输入](./synthetic/media/audio-relationships.pptx)，两条音频关系均重新编号，仍指向同一文件 | [common-slide.md](../../../../docs/research/pptx/common-slide.md) |
