# Excel 真机实测与样张脱敏操作参考

供 [`verify-ooxml-rule`](../SKILL.md) 在实测（步骤 2–3）与入库前脱敏（步骤 4）按需读取。

## 1. 制样与对象模型读数

- **命令行与对象模型优先**：先用脚本批量生成最小样张并读取对象模型的值、类型与地址。macOS 优先用 `osascript` 调用 Microsoft Excel 对象模型，Windows 可用 PowerShell COM。
- **缺少脚本接口时用独立 VBA**：对象模型缺少所需成员时，用可审阅的自编 VBA 在独立测试工作簿中执行，保持宏安全设置不变。
- **显式取值与 XML 核对**：AppleScript 读取属性时显式使用 `get`（如 `get value of ...`、`get number format of ...`），避免日志仅打印对象引用。验证原生写出行为时，由 Excel 保存后用 ZIP/XML 工具按命名空间检查目标 Part。

## 2. macOS 重存与只读探测（`excel-roundtrip.sh`）

对自己构造、已检查且无外部连接的可信无宏 `.xlsx` 样张，运行配套脚本：

```bash
# 标准重存：保留 before.xlsx 与重存后的 after.xlsx
bash .agents/skills/verify-ooxml-rule/scripts/excel-roundtrip.sh <样张.xlsx>

# 只读探测：验证能否无修复弹窗打开并输出版本与页签统计，不保存
bash .agents/skills/verify-ooxml-rule/scripts/excel-roundtrip.sh --no-save <样张.xlsx>

# 探测预期会弹修复/密码/错误框的边界样张（改为前台打开，检测到弹窗时以非零退出并尽力捕获与清理）
bash .agents/skills/verify-ooxml-rule/scripts/excel-roundtrip.sh --probe-dialogs --timeout 15 <边界样张.xlsx>

# 冷启动或大工作簿调大超时（默认 30 秒，也可用 EXCEL_ROUNDTRIP_TIMEOUT 覆盖）
bash .agents/skills/verify-ooxml-rule/scripts/excel-roundtrip.sh --timeout 60 <样张.xlsx>
```

- **脚本行为与输出约定**：
  - 标准输出首行固定为 `scratch=<dir>`，随后打印本机 Excel 完整版本号与构建号（如 `excel_version=16.115.3 (16.115.26112915)`）；
  - 默认通过 LaunchServices 后台打开（`open -g -a "Microsoft Excel" "<副本路径>"`），不主动 `activate` 抢焦点；仅传入 `--probe-dialogs` 时改用前台 `open -a`（仅改变前后台打开方式，检测到预期弹窗时仍返回非零状态，须查看 stderr 并确认无残留弹窗）。核对完整路径后执行保存与关闭，不修改原件；
  - 构造原生样张与临时文件清理遵循 [`SKILL.md`](../SKILL.md) 中的 macOS 自动化安全红线；
  - 打开前须确保目标 Office 进程没有无关弹窗或未保存的提示框（脚本会先做预检，发现既有弹窗即中止不自动点击）；等待打开期间对 Excel 存在性查询施加单次 2 秒短超时，并交替通过 System Events 尽最大努力轮询模态弹窗与 sheet，捕获后尝试循环按安全按钮顺序关闭并向标准错误输出 `dialog_status` / `dialog_action` / `dialog_text`（可能出现 `unhandled`、`system_events_error` 或 `loop_limit` 等未完全清理状态，失败后仍须确认无残留弹窗再继续）；
  - 目录内保留原件 `before.xlsx` 与重存件 `after.xlsx`（`--no-save` 模式下仅保留 `before.xlsx`）。
- **事后核对**：脚本退出成功仍须按命名空间比较 `before.xlsx` 与 `after.xlsx` 的目标节点及属性。需要附带对象模型读数时，可连同同目录 `_office-dialog-lib.sh` 一并复制（或设置 `OFFICE_DIALOG_LIB` 指向该文件），再在 `save targetBook` 前插入显式 `get` 查询。

## 3. 并发互斥、异步刷新与异常隔离

- **单机 Excel 独占与串行**：同一时间只允许一个任务或 worktree 操作本机 Excel 实例，同一实例内串行执行；可能触发修复弹窗的异常样张单独运行。
- **异步刷新与重算哨兵**：涉及 `refreshOnLoad="1"`、透视表刷新或公式重算的场景，打开后先检查可观测哨兵值（如目标单元格汇总值或缓存记录数）确认刷新已生效，再执行读数与保存；不要假设刚打开即完成刷新。
- **权限、弹窗与界面兜底**：
  - 超时或保存失败时，先核对测试副本路径、只读状态与 Excel 模态窗口；遇到未预期的授权/权限报错或未知弹窗时按 [`SKILL.md`](../SKILL.md) 立即停止并上报，不自行绕路；
  - 仅在需要核实预期内的修复提示原文、视觉表现或对象模型无法验证的状态时借助界面观测，记录弹窗原文与选择后立即返回脚本；
  - 仅处理本次测试副本，保留失败现场以便排查，不关闭用户自有工作簿，不全局关闭提示。

## 4. 样张入库前脱敏核查清单

确认原件未改动，入库任何新样张（含重存件）前解包检查以下常见泄密点，替换后重新验证目标行为与 XML 结构：

| 常见位置 | 需核查字段 / 内容 |
| --- | --- |
| `docProps/core.xml` | `dc:creator`、`cp:lastModifiedBy`（可用 `fixture` 等占位名替换） |
| `docProps/app.xml` | `Company`、`Manager`（除非该字段本身属于测试目标） |
| `xl/comments*.xml` | `<author>` 与批注正文中的真实人名 |
| `xl/persons/person.xml`、`xl/threadedComments/*.xml` | `displayName`、`userId`、邮箱或目录账号标识 |
| `xl/pivotCache/pivotCacheDefinition*.xml` | `refreshedBy` |
| `xl/externalLinks/*` 与所有 `_rels/*.rels` | 本机绝对路径（`/Users/...`、`C:\...`、`file://...`）与内部域名/URL（可用 `/fixture/...` 等占位路径替换） |

未观察到的界面或平台状态显式标为 `未实测`。调研脚本与实测数据的入库约定见 [研究档案规范](../../../../docs/research/README.md)。
