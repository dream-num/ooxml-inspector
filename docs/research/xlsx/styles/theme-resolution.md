# 工作簿默认主题、字体与颜色

同一份主题 XML 在不同工作簿中可以产生不同的颜色和字体。核对颜色时先读工作簿的 `workbookPr@defaultThemeVersion`，再区分包内主题、Excel 打开时采用的主题和重存时写出的主题。

## 规范

ECMA-376 第四版 Part 1 §18.2.28 规定默认主题版本是可选的无符号整数，具体版本由应用决定。[MS-OI29500 §2.1.585](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-oi29500/a251e7c6-7b8a-4e2f-b284-025f9f09ba3e) 补充，Excel 省略时取 0，表示不应用默认主题。主题的颜色、字体方案见 [DrawingML 主题](../../drawingml/theme.md)。§18.8.35 规定字体可通过 `scheme` 参与主题切换。颜色引用与调色板见 [CT_Color](./colors.md)。

## Excel for Mac 16.115.3（16.115.26112915，中文环境）实测

以下为该版本对 Transitional 文件的读数。通过对象模型读取单元格字体的 color 和 name，对比副本重存后的工作簿、主题和样式表。版本取值仅覆盖表中和下文列出的样本。

### 默认版本会改变主题选择

[合成输入](../../../../packages/xlsx/tests/fixtures/synthetic/styles/theme-version.xlsx) 基于 [Excel 原生工作簿](../../../../packages/xlsx/tests/fixtures/excel-native/styles/named-style-local-overrides.xlsx)。包内主题把 accent1 改为 8030A0，拉丁字体改为 Georgia / Arial，简体中文字体改为宋体 / 黑体。各行均为数值。仅改变默认版本，A5 引用主题 4，A17 另加 tint 0.4，A30、A31 的 name 均为 Courier New，scheme 分别为 major、minor。

| 输入版本及重存件 | A5 | A17 | A30 / A31 字体读数 | 重存主题的拉丁字体 |
| --- | --- | --- | --- | --- |
| [0](../../../../packages/xlsx/tests/fixtures/excel-resaved/styles/theme-version-0.xlsx) | 8030A0 | BA73D5 | 宋体 / 黑体 | Georgia / Arial |
| [124226](../../../../packages/xlsx/tests/fixtures/excel-resaved/styles/theme-version-124226.xlsx) | 4F81BD | 95B3D7 | 宋体 / 宋体 | Cambria / Calibri |
| [153223](../../../../packages/xlsx/tests/fixtures/excel-resaved/styles/theme-version-153223.xlsx) | 4472C4 | 8EA9DB | 宋体 / 宋体 | Calibri Light / Calibri |
| [166925](../../../../packages/xlsx/tests/fixtures/excel-resaved/styles/theme-version-166925.xlsx) | 4472C4 | 8EA9DB | 等线 Light / 等线 | Calibri Light / Calibri |
| [202300](../../../../packages/xlsx/tests/fixtures/excel-resaved/styles/theme-version.xlsx) | 156082 | 44B3E1 | 等线 Light / 等线 | Aptos Display / Aptos Narrow |

- 省略版本、164011、表中四个非零版本各自减一和加一，均得到 0 组的 A5、A17、A30、A31 读数，重存省略版本属性。表中四个非零版本均保留版本号，重写主题。相邻编号不能按大小或就近匹配推断。
- 重存后 A5 和 A17 仍引用主题 4，A30、A31 的字体名与重存主题的 Hans 字体一致。153223 与 166925 的 12 个主题色读数相同，简体中文字体不同。A32 显式 scheme=none、A33 省略 scheme，均保留 Courier New。该结果不能外推到混合文字逐字形选字。
- A1:A12 按索引 0–11 取色，顺序为 lt1、dk1、lt2、dk2、accent1–6、hlink、folHlink。以 202300 为例，前四项为 FFFFFF、000000、E8E8E8、0E2841。直接按主题 XML 中 dk1、lt1、dk2、lt2 的位置取值会交换明暗色。

规则状态：默认主题版本仅对特定精确编号覆盖包内主题属于**规范未说明且为 Excel 特殊行为**，涉及按默认版本替换包内主题时需维护者确认。

### 颜色声明与最终读数

| 单元格 | 声明 | 对象模型 RGB 与重存 |
| --- | --- | --- |
| A13:A21 | 主题 4，tint 依次为 −1、−0.5、−0.25、0.2、0.4、0.5、0.6、0.8、1 | 版本 202300 依次读出 000000、0B3040、104861、1F8EBE、44B3E1、64BEE6、83CCEB、C0E6F5、FFFFFF |
| A22:A23 | indexed 10、12 | 无自定义调色板时为 FF0000、0000FF。[自定义调色板](../../../../packages/xlsx/tests/fixtures/synthetic/styles/indexed-font-palette.xlsx) 第 i 项为 FF 11 i 44（i 从 0 起，单字节），得到 110A44、110C44 |
| A24:A25 | indexed 64、auto=1 | 本环境均为黑色。重存保留 64，自动色省略颜色节点 |
| A26:A27 | 00123456、FF123456 | 均读出 123456，重存均写 FF123456 |
| A28 | FF156082，tint 0.4 | 各版本均读出 44B3E1。A17 随主题改变，A28 保持不变 |
| A29 | indexed 10，tint 0.4 | 默认调色板为 FF6666，自定义调色板为 3720DB |

A17、A28、A29 的 tint 重存为 0.39997558519241921。脱敏重存件再次打开时，读数保持一致。颜色相同并不意味着原始引用相同。

### 字体 tint 的取整边界

ECMA-376 第四版 Part 1 §18.3.1.15 描述在 HLS 空间调整亮度，示例刻度上限为 255；本批样本与规范刻度不一致，推导并验证得到如下 0–240 整数 HLS 量化取整规则（规则状态：**规范与 Excel 实测不一致**，且仅覆盖字体颜色样本，是否采用该取整规则需维护者确认）：

[408 条字体读数](./font-tint.csv) 来自三份合成输入。复现时使用上述 Excel 原生母本，按 sample 分别重建工作表数据，每行一个数值 45293.5，按 cell 定位。为每格建立单独的 XF，启用 applyFont，引用 12 磅 Arial 字体，颜色写为八位 FF 加 rgb 列，tint 按同名列写入。excelRgb 来自打开时的字体颜色，savedTint 来自重存后沿单元格 XF 查得的字体，省略记为 0。tints 覆盖 16 种颜色与 10 个系数，edges 覆盖 4 种颜色与 30 个边界系数。确定规则后用 holdout 另测 128 组，RGB 均逐通道相同，重存系数误差小于 1e-12。

1. 令 q 为 tint × 32767 向零截断的整数。该批重存系数与 q / 32767 一致。q 为 0 时直接保留输入 RGB。
2. RGB 转换为 0–240 的整数 HLS，各分量就近取整。令 L 为亮度，定义 f(x) = floor(x × (32767 − |q|) / 32767)。
3. 变暗时新亮度为 f(L)，变亮时为 f(L) + 240 − f(240)。两个乘积分别取整。色相和饱和度保持不变，转回整数 RGB。

| 输入 RGB | tint | Excel RGB |
| --- | --- | --- |
| 000000 | 0.00003 / 0.00004 | 000000 / 010101 |
| 000000 | 0.4 / 0.40001 | 666666 / 676767 |
| FFFFFF | −0.50001 / −0.50004 | 808080 / 7E7E7E |
| 156082 | 0 / 0.00004 | 156082 / 156182 |

此处比较的是字体对象颜色，未验证渐变、图形变换、打印效果或透明度合成。

### 颜色来源冲突与缺少主题

[字体颜色组合](../../../../packages/xlsx/tests/fixtures/synthetic/styles/font-color-priority.xlsx) 在 A1:A15 写入 theme=4、rgb=FF22CC88、indexed=10、auto=1 的所有非空组合，A16:A26 对多属性组合反转属性顺序。Excel 打开时取色与重存时保留的来源如下。仅覆盖给定的有效颜色值，未验证非法索引或多属性同时带 tint 的情况。

| 存在的属性（从上往下首个匹配） | 字体读数 | 重存 |
| --- | --- | --- |
| theme | 156082 | 只保留主题 4 |
| rgb | 22CC88 | 只保留 FF22CC88 |
| indexed | FF0000 | 只保留索引 10 |
| auto | 000000 | 省略字体颜色节点 |

反转属性顺序后，各组读数与重存的来源保持一致。在副本中同时删除主题 Part、对应关系、内容类型覆盖项和 defaultThemeVersion，26 格读数不变。重存补入主题和版本 202300。

[跨组件对照](../../../../packages/xlsx/tests/fixtures/synthetic/styles/automatic-component-colors.xlsx) 给字体、实心填充的前景和细下边框设置相同的颜色声明。以下为对象模型读数，不能用黑色或白色倒推自动色。

| 行 | 声明 | 字体 | 填充 | 下边框 |
| --- | --- | --- | --- | --- |
| 1–3 | 依次为 auto=1、auto=0、indexed=64 | 000000 | FFFFFF | 000000 |
| 4 | indexed=65 | FFFFFF | FFFFFF | FFFFFF |
| 5 | indexed=10 | FF0000 | FF0000 | FF0000 |
| 6、8 | 主题 4 单独出现或四种来源并存 | 156082 | 156082 | 156082 |
| 7、9 | FF22CC88 单独出现或同时指定索引 10 | 22CC88 | 22CC88 | 22CC88 |
| 10 | FF7F8081，tint 0.4 | B1B3B4 | B1B3B4 | B1B3B4 |

规则状态：多来源并存优先级属于**规范未说明**，自动色与 `indexed="64"/"65"` **依赖运行环境与组件上下文**，涉及对应语义推导时需维护者确认。

### 字体名、字符集与文字内容

[文字对照](../../../../packages/xlsx/tests/fixtures/synthetic/styles/theme-font-scripts.xlsx) 在未指定默认主题版本的工作簿中设置显式字体 Courier New。字符集依次省略或为 0、128、134、136，每组交叉 major、minor、none 与四种文本（Latin、中文、あいう、測試Ab），共 60 格。

- 保留主题中两个 Hans 映射时，三个方案分别读出宋体、黑体、Courier New。仅删除两个 Hans 节点后，全部读作 Courier New，major 和 minor 的方案标记仍在。上述字符集和文本变化没有改变整格字体名。
- 对另一组八格数值对照，字符集省略或为 134，各组使用 major、minor、none 或省略 scheme。移除主题、关系、内容类型覆盖和默认版本属性后，分别读作等线 Light、等线、Courier New、Courier New，重存补入版本 202300 和主题。

这些是中文环境下整格字体属性的结果（规则状态：**依赖运行环境与区域文化**，涉及按主题与语言环境替换字体名时需维护者确认）。字体缺字时的实际绘制、不同语言环境的选择以及富文本片段的处理仍未验证。

## 未实测范围

Windows、Web、Strict 文件、非中文语言环境与屏幕渲染均未实测；`defaultThemeVersion` 仅覆盖上文样本列出的版本取值。字体 tint 的亮度取整规则仅针对字体对象颜色验证，未实测渐变、图形变换、打印效果或透明度合成。颜色来源冲突仅覆盖有效颜色值，未实测非法索引或多属性同时带 tint 的情况。字体缺字时的实际绘制、其他语言环境的主题字体选择及富文本片段处理均未实测。
