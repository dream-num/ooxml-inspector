# 功能属性包与单元格复选框

样式表的扩展记录映射索引，功能属性包记录映射数组和控件声明。XlsxWriter 写出的勾选和未勾选单元格共用一条复选框样式。

## 规范

[MS-XLSX §2.1.22](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/19ef002a-0b33-45b3-aa01-fcae807602ff) 指定关系类型 `http://schemas.microsoft.com/office/2022/11/relationships/FeaturePropertyBag`、内容类型 `application/vnd.ms-excel.featurepropertybag+xml` 与根元素 `FeaturePropertyBags`。扩展命名空间为 `http://schemas.microsoft.com/office/spreadsheetml/2022/featurepropertybag`。

- [§2.6.234](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/c36ae2cb-267b-4ee9-9d22-9928e65a1e8c) 与 [§5.36 XSD](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/9e45d09d-206b-4134-a90e-b5be9c08b2fa) 依次允许多个 `bagExt`、多个 `bag` 和一个可选的 `extLst`。可选的 `count` 统计 `bag`。`bagExt` 也允许一个扩展列表。
- [§2.6.233](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/8383a417-7cb1-4324-af63-99dd77ffebd5) 要求包声明 `type`，可附 `extRef`、`att` 和指向扩展表的零基索引 `bagExtId`。属性由键 `k` 和一个标量或[有序数组](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/26b90ad3-8365-4976-9c1c-1c7cd62d661f)组成。标量有无符号包索引、无界整数、字符串、布尔、双精度数和关系 ID 六类。数组项可混用这些类型，不带键。[§2.6.230](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/24b32f3e-c178-4728-b4f7-82ab08c57e0b) 要求直接作为键值的 `bagId` 引用排在当前包之前的包。
- [§2.2.4.9](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/d8afb021-974d-403a-84de-21af334d3d1d) 将 `cellXfs/xf` 上的 `{C7286773-470A-42A8-94C5-96B5CB345126}` 与 `dxfs/dxf` 上的 `{0417FA29-78FA-4A13-93AC-8FF0FAFDF519}` 分别对应到 [xfComplement](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/d6ffbc21-ef11-4546-9a07-95885e2fd497) 和 [DXFComplement](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/64a2efa6-7c97-4447-9d65-95b11f7de015)。两者均要求包内存在功能属性部件。[XF 索引](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/09ecc2fe-7df7-48dd-a306-41c576c1a91f) 和 [DXF 索引](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/688bbeba-af31-42a9-bdbb-2bddb7657a2a) 的 `i` 都是必需的零基无符号整数。
- [XFComplements](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/cb97d7fc-1434-498c-9bd3-aa5fae4e677c) 和 [DXFComplements](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/6f826926-a32c-47c4-a279-187e0959c74e) 的 `MappedFeaturePropertyBags` 数组至少包含一个 `bagId`。两种映射都指向 [XFComplement](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/a076e46c-c832-4ea5-bc67-8f69a98eba7e)，后者的 `XFControls` 键指向 [XFControls](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/3fc90597-a4e9-49d8-bd0a-896b674ed9b4)，再由 `CellControl` 键指向 [Checkbox](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/00b82621-5aa1-4ea8-b251-7b7a51242610)。正文列出可选整数键 `default` 的三种值，0 表示假，1 表示真，2 表示空，缺省为 0。通用 XSD 只约束整数类型。

## XlsxWriter 3.2.9 生成样例

在同一张表写入两种复选框状态和一个普通布尔值。

```python
import xlsxwriter

with xlsxwriter.Workbook("checkbox.xlsx") as book:
    sheet = book.add_worksheet()
    sheet.insert_checkbox("A1", True)
    sheet.insert_checkbox("A2", False)
    sheet.write_boolean("A3", True)
```

解压后，工作簿关系指向 `xl/featurePropertyBag/featurePropertyBag.xml`。根省略 `count`，依次写出空的 `Checkbox`、引用 0 的 `XFControls`、引用 1 的 `XFComplement` 和映射数组为 `[2]` 的 `XFComplements`。最后一项还写出 `extRef="XFComplementsMapperExtRef"`。样式表中只有一个 `xfComplement`，索引为 0。工作表 A1 和 A2 使用同一样式，A3 省略样式。

## 未实测范围

第三方生成样例仅覆盖 Transitional 的 XF 引用。桌面会话锁屏，未实测 Excel 桌面端写出和重存、Strict、差量格式引用、显式默认值（含边界 0、2 及范围外的 -1、3）、其他标量、扩展表及错误输入。
