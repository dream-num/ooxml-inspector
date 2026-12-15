---
name: verify-ooxml-rule
description: 结合 OOXML 规范与真实 Microsoft Excel 样张验证解析规则。在设计、新增或修改任何 OOXML、OPC、SpreadsheetML/WordprocessingML/PresentationML/DrawingML 解析规则、属性映射或边界行为前加载。
---

# OOXML 规则双源验证流程

每条解析规则都必须经过**规范核对**与**真实 Excel 样张实测**双重验证后，再定稿设计文档与代码实现。

## 执行步骤

### 1. 核对规范一手条款
定位待定规则在公开标准中的对应章节（ECMA-376 Part 1/2/3/4、`[MS-XLSX]`、`[MS-OI29500]`），逐项记录：
- 元素与属性名称、命名空间（含 Strict 与 Transitional 差异）；
- 省略属性时的规范默认值、合法枚举与数据类型；
- 规范中留白、模糊或标注为实现相关的边界。

**完成标准**：每条待定规则均具备对应规范出处，且明确列出所有待实测的边界分支。

### 2. 用真实 Excel 造样张并实测
为每条规则的正常路径与边界分支构造**最小可复现样张**（正例与边界/异常反例），用真实 Microsoft Excel 验证两类一手输出：
- **Excel 写出事实**：在 Excel 中新建并保存最小样张，解包检查 Excel 实际写出的 XML 结构、属性、命名空间与默认值省略行为。
- **Excel 读取与重存事实**：用 Excel 打开自构造或微调后的样张，记录是否无修复弹窗打开、界面/对象模型读出的真实值与类型；需要观察重存差异时，复制独立副本后对副本原位保存，保留原件用于前后 XML 对比。

若当前环境无法运行真实 Excel，保留原样张或生成脚本并在文档中显式标注 `未实测` 及受限原因，把未实测项与实测结论分开记录。

**完成标准**：每条规则均记录对应的最小样张（或确定性生成脚本）、真实 Excel 读数/XML 观察结果以及被测 Excel 平台与版本号；无法实测的维度均显式标明 `未实测`。

### 3. 调研与设计解耦落盘并沉淀测试
- **客观调研入 `docs/research/<domain>/`（按 OOXML Part 与元素层级分目录，如 `xlsx/worksheet/<element>.md`、`xlsx/styles/<section>.md`）**：只记录与本项目代码无关的客观事实，并显式区分三类证据——**规范条款**、**Excel 实测（含平台与版本号）**、**未实测范围**。
- **模块设计入 `docs/design/`**：只记录本项目架构与 API 决策，通过相对链接引用 `docs/research/` 的结论，不复制考证细节。
- **测试沉淀**：将最小真 Excel 样张（登记于 `tests/fixtures/README.md`）与对应单测/集成用例落盘到目标包，确保 `check`、`typecheck`、`test` 与 `build` 全部通过。

**完成标准**：`docs/research/` 中每条规则均附清晰证据标注且不含项目代码耦合；`docs/design/` 链接准确；每条已验证分支均有对应测试并全部通过。

## 本机实测注意事项（macOS Excel）

- **沙盒打开授权**：打开工作簿前先通过 `open -g -a "Microsoft Excel" <path>` 经 LaunchServices 授权，再用 `osascript` 读取对象模型，避免 AppleScript 直接 `open workbook` 阻塞。
- **原件与重存副本隔离**：测试重存 XML 差异时，先复制一份独立副本并仅对副本执行原位 `save`，保留原始输入件用于逐项 diff。
- **异常样张单独运行**：可能触发修复弹窗的异常 XML 放在独立工作簿中单独执行并设明确超时，避免弹窗卡住后续正常样张。
