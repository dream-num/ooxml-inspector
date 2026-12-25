# 易失依赖（`xl/volatileDependencies.xml`）

Excel for Mac 会将 RTD 和 CUBE 函数的参数、主题缓存值及单元格引用写入同一部件。RTD 的空服务器参数占一个 `<stp/>`。没有可用服务器时，重存会将本次测试中的非错误缓存值改写为 `#N/A`。

## 规范

[ECMA-376](https://ecma-international.org/publications-and-standards/standards/ecma-376/) Part 1 §12.3.22 规定，一个工作簿至多有一个易失依赖部件，由工作簿的隐式关系指向。内容类型为 `application/vnd.openxmlformats-officedocument.spreadsheetml.volatileDependencies+xml`。

| 变体 | 工作簿关系类型 | SpreadsheetML 主命名空间 |
| --- | --- | --- |
| Transitional | `http://schemas.openxmlformats.org/officeDocument/2006/relationships/volatileDependencies` | `http://schemas.openxmlformats.org/spreadsheetml/2006/main` |
| Strict | `http://purl.oclc.org/ooxml/officeDocument/relationships/volatileDependencies` | `http://purl.oclc.org/ooxml/spreadsheetml/main` |

Part 1 §18.15 描述易失依赖。Part 1（Strict）与 Part 4（Transitional）的 `sml.xsd` 对下列元素顺序、基数和属性的规定相同。

| 元素 | 按序出现的内容 | 属性 |
| --- | --- | --- |
| `volTypes` | 至少一个 `volType`，末尾可有一个 `extLst` | — |
| `volType` | 至少一个 `main` | 必填 `type`，限 `realTimeData` 和 `olapFunctions` |
| `main` | 至少一个 `tp` | 必填 `first`，类型为 `ST_Xstring` |
| `tp` | 一个 `v`、零到多个 `stp`、至少一个 `tr` | 可选 `t`，限 `b`、`n`、`e`、`s`，默认 `n` |
| `v`、`stp` | `ST_Xstring` 文本，可为空串 | — |
| `tr` | 空 | 必填单元格引用 `r`（`ST_CellRef`）和工作表标识 `s`（`xsd:unsignedInt`） |

## Excel for Mac 16.118.1（16.118.26121929，zh-CN）实测

### 原生写出

以[工作簿文档属性样张](../../../packages/xlsx/tests/fixtures/excel-native/workbook/document-properties.xlsx)为母本，在 `sheetId="1"` 的工作表输入下列公式并保存。

| 单元格 | 公式 |
| --- | --- |
| A1 | `=RTD("prog.rtd","srv1","topic1","topic2")` |
| A2 | `=RTD("prog.rtd","","topic3")` |
| A3 | `=CUBEVALUE("ThisWorkbookDataModel","[Measures].[Sales]")` |

Excel 新增 `xl/volatileDependencies.xml`，在 `[Content_Types].xml` 中以 `Override` 声明上述内容类型，在 `xl/_rels/workbook.xml.rels` 中新增上表的 Transitional 关系，目标为 `Target="volatileDependencies.xml"`。以下摘录按层级排版，A2 的空服务器参数位于 `topic3` 之前。

```xml
<volTypes xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <volType type="realTimeData">
    <main first="prog.rtd">
      <tp t="e"><v>#N/A</v><stp/><stp>topic3</stp><tr r="A2" s="1"/></tp>
      <tp t="e"><v>#N/A</v><stp>srv1</stp><stp>topic1</stp><stp>topic2</stp><tr r="A1" s="1"/></tp>
    </main>
  </volType>
  <volType type="olapFunctions">
    <main first="ThisWorkbookDataModel">
      <tp t="e"><v>#N/A</v><stp>1</stp><tr r="A3" s="1"/></tp>
    </main>
  </volType>
</volTypes>
```

### 边界输入读取与重存

以同份[工作簿文档属性样张](../../../packages/xlsx/tests/fixtures/excel-native/workbook/document-properties.xlsx)的副本为母本，在 `sheetId="1"` 的工作表写入四个公式：`A1` 为 `=RTD("prog.rtd","srv1","t1")`、`A2` 为 `=RTD("prog.rtd","srv1","t2")`、`A3` 为 `=RTD("prog.rtd","","t3")`、`A4` 为 `=CUBEVALUE("ThisWorkbookDataModel","[Measures].[Sales]")`，经 Excel 重存得到含 `xl/volatileDependencies.xml` 的基准件。再在独立副本中分别改写对应 `<tp>` 的 `t` 与 `<v>`，以下四组输入均无修复弹窗：

| 修改目标 | `tp/@t` | `v` 文本 |
| --- | --- | --- |
| `t1` 主题 | 省略 | `42.5` |
| `t1` 主题 | `n` | `42.5` |
| `t2` 主题与 `t3` 主题（同一副本） | `b` / `s` | `1` / `hello` |

在没有可用 RTD 或 OLAP 服务器的 macOS 环境下，Excel 重算并在重存时写回 `t="e"` 和 `<v>#N/A</v>`。两类 `volType`、`main/@first`、空 `<stp/>`、其余子主题字符串以及各 `tr` 的坐标和 `s="1"` 均保留。重存结果无法区分输入时省略 `t` 与显式声明 `t="n"`。

另以[工作簿文档属性样张](../../../packages/xlsx/tests/fixtures/excel-native/workbook/document-properties.xlsx)的副本在 `A1` 写入 `=RTD("test.rtd","","TopicA")` 并注入含 `<tr r="A1" i="1"/>`（将属性 `s` 写为 `i`）的 `xl/volatileDependencies.xml`，Excel 打开时弹出修复提示，取消后未保存。

## 未实测范围

- 未实测 Windows Excel 连接可用 RTD 或 OLAP 服务器后重存非错误值、Excel 网页版及 Strict OOXML 原生写出。
- 未实测根元素下的 `extLst`，也未实测空 `volTypes`、空 `volType`、空 `main`、缺少 `v`、缺少 `tr`、非法单元格引用 `r` 或 `s` 指向不存在的工作表时的修复行为。
