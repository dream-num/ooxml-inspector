# 透视缓存记录、共享索引与重算

工作表中的透视表汇总值可以与缓存记录不一致。一个只改了共享索引的样张在 Excel 打开后仍显示原汇总，切换汇总函数再切回时才按新索引更新。排查这类差异时，需要分别检查工作表单元格、缓存定义和记录。

## 规范

依据 [ECMA-376 第四版](https://ecma-international.org/wp-content/uploads/ECMA-376_4th_edition_december_2012.zip) Part 1、附录 A.2 和 Part 4 的 Transitional Schema。下列记录结构在两套 Schema 中相同。命名空间和关系见[缓存引用](pivot-caches.md)与[缓存定义](pivot-cache-definition.md)。

- §12.3.13、§18.10.1.68 规定记录 Part 由缓存定义的显式内部关系 `pivotCacheRecords` 指向。`CT_PivotCacheRecords` 的 `count` 是可选无符号整数。根节点可含零条或多条 `r`，最后允许一个 `extLst`。
- §18.10.1.77 和 `CT_Record` 要求每条 `r` 至少有一项。可混用空值 `m`、数值 `n`、布尔 `b`、错误 `e`、字符串 `s`、日期时间 `d` 和共享项索引 `x`。六类内联值与字段共享项使用相同的 Schema 类型。除空值外都需要 `v`。日期见 [XML Schema Part 2 §3.2.7](https://www.w3.org/TR/xmlschema-2/#dateTime)。
- §18.10.1.97 的 `r/x` 使用 `CT_Index`，`v` 必填且为无符号整数。Office 要求索引小于相应字段的共享项数，见 [MS-OI29500 §2.1.802](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-oi29500/a74ed3e7-cea5-463b-a1ca-57c2d1428a00)。§18.10.1.96 的内联值子元素 `x` 使用 `CT_X`，其 `v` 是可省略的有符号整数，默认值为 0。
- `CT_Missing`、`CT_Number`、`CT_String` 可含多组 `tpls`，`CT_Error` 至多一组，`CT_Boolean` 和 `CT_DateTime` 不含该元素。元组组位于成员属性索引之前。

## Excel for Mac 16.115.3（16.115.26112915）实测

### 原生写出

[原生三表样张](../../../packages/xlsx/tests/fixtures/excel-native/workbook/pivot-cache-references.xlsx)的首份缓存中，第一条记录是 `<r><x v="0"/><s v="Tea"/><n v="7"/></r>`。Region 共享项依次为 East、West、North。四条记录的首项依次指向 0、1、0、2。另一份缓存有三条记录。[关闭保存数据的样张](../../../packages/xlsx/tests/fixtures/excel-native/workbook/pivot-cache-no-records.xlsx)仍声明四条记录，包内没有记录 Part。

### 边界输入读取与重存

以下三个输入均从[单表原件](pivot-caches.md#原生制样)复制。将 C2 改为 −1.5，修改 B2:B5，设置 `refreshOnLoad="1"` 和 `missingItemsLimit="0"`。通过 AppleScript 等待 B13 从 26 变为 17.5，读取源单元格、记录数、刷新选项和汇总值，再保存副本。三个文件脱敏后均用 Excel 再次打开、保存，四行的项目类型和值均未改变。

| 样张与 B2:B5 输入 | 对象读数与记录文件中的第二项 |
| --- | --- |
| [混合值](../../../packages/xlsx/tests/fixtures/excel-resaved/workbook/pivot-records-inline.xlsx)，布尔真、假、错误 #N/A、空白 | AppleScript 的范围值日志中后两格都显示为空。记录分别为 `<b v="1"/>`、`<b v="0"/>`、`<e v="#N/A"/>`、`<m/>` |
| [日期时间](../../../packages/xlsx/tests/fixtures/excel-resaved/workbook/pivot-records-dates.xlsx)，45002.25 至 45005.25，格式 ID 22 | 对象和记录都对应 2023 年 3 月 17 日至 20 日早上六点。首项为 `<d v="2023-03-17T06:00:00"/>` |
| [日期边界](../../../packages/xlsx/tests/fixtures/excel-resaved/workbook/pivot-records-serial.xlsx)，59.25 至 62.25，格式 ID 22 | 工作表 XML 保留原序列号。AppleScript 依次读到 1900 年 2 月 28 日、3 月 1 日、3 月 1 日、3 月 2 日。缓存的四个 `d` 依次写出 2 月 27 日、2 月 28 日、3 月 1 日、3 月 2 日，时间均为 06:00 |

### 关闭打开时刷新

从混合值和日期时间副本移除 `refreshOnLoad`。重开后确认缓存的 `refresh on file open` 为 false，读到四条记录，总计 17.5。以下各组均在单独副本上操作。

| 修改 | Excel 打开与重存结果 |
| --- | --- |
| 用 openpyxl 3.1.3 的 `load_workbook` 和 `save` 分别重存两份文件 | 再用 Excel 打开，两份的汇总读数未变。Excel 重存前后的记录类型、值和顺序一致 |
| 混合值副本省略记录根节点的 `count` | 对象仍报告四条记录，重存后仍未写出 `count` |
| 将记录文件改名为 `rows.xml`，同步内容类型和关系目标，将定义中的关系 ID 与其关系表一同改为 `rowsRel` | 重存后记录文件名恢复为 `pivotCacheRecords1.xml`，记录内容一致 |
| 只将第一条记录的索引从 0 改为 1，将金额 −1.5 从 East 移到 West | 打开时表中仍为 East 1.5、West 12。直接保存保留修改后的索引。另开同一输入，将汇总切换为平均值后读到 East 3、West 5.25，切回求和后读到 East 3、West 10.5 |

对照副本保持索引为 0，切换到平均值后读到 East 0.75、West 12，切回求和后为 East 1.5、West 12。两组的总计均为 17.5。操作使用同一个工作簿内的首张透视表，未调用刷新命令。

```applescript
tell application "Microsoft Excel"
    set sh to worksheet "Sales" of targetBook
    set pt to pivot table 1 of sh
    log (get value of range "A9:B13" of sh)
    set function of data field 1 of pt to do average
    log (get value of range "A9:B13" of sh)
    set function of data field 1 of pt to do sum
    log (get value of range "A9:B13" of sh)
end tell
```

### 大样张复现

在仓库根目录用 Python 3.9 或更高版本运行以下命令。[复现脚本](probe-pivot-records.py)只依赖标准库，从混合值样张生成新文件，保留原来的四行缓存，将数据源指向 H1:J100001。文件名须未被占用。

```sh
python3 docs/research/xlsx/probe-pivot-records.py generate large-input.xlsx
```

在 Excel 中打开该文件的独立副本，等待 Sales!B13 变为 5050000，确认记录数为 100000，保存为 large-output.xlsx 并关闭。运行以下命令逐行核对索引对应的地区、产品、金额和合计。

```sh
python3 docs/research/xlsx/probe-pivot-records.py verify large-output.xlsx
```

本机实测得到 East 2500000、North 1300000、West 1250000。独立核对通过。另一份以 E1:G100001 为来源的 10 万行样张重存前后，记录项目的类型和值逐项相同。

## 未实测范围

未实测 Windows、Web、Excel 原生 Strict 输出、1904 日期系统、OLAP、损坏文件修复和共享索引越界时的处理。元组、成员属性与格式的边界只核对了 Schema。上述日期差异只对应列出的四个序列号。
