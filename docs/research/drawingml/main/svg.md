# SVG 图片关系

SVG 原图和主图片各有自己的关系属性。PowerPoint for Mac 重存测试中的两份有效文件时保留了 SVG 引用，没有在主图片上写出 PNG 引用。SVG 扩展内两个关系属性均省略或为空串时，打开时提示删除了部分内容。

## 规范

[MS-ODRAWXML §2.26.1.1](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-odrawxml/2451f45e-5d77-4661-86d1-0a017fced779) 和 [§2.26.3.1](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-odrawxml/68e0150d-6a01-4ba5-ac4d-5a18d685229b) 定义 `http://schemas.microsoft.com/office/drawing/2016/SVG/main` 下的 `svgBlip`。嵌入数据由 `r:embed` 标识，链接由 `r:link` 标识。[§5.24 的 XSD](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-odrawxml/cc083f6d-bc38-4ff4-b32a-5bc97df8addc) 引用 Transitional Main 的 `AG_Blob`，关系命名空间为 `http://schemas.openxmlformats.org/officeDocument/2006/relationships`。

[ECMA-376 第四版](https://ecma-international.org/publications-and-standards/standards/ecma-376/) Part 4 的 `dml-main.xsd` 中，`AG_Blob` 两个属性均可选，默认值均为空串。XSD 没有要求至少一个非空值。

[MS-ODRAWXML §1.3.3](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-odrawxml/7e1f1524-1569-4aa2-a6c9-aab2d855bd48) 描述的兼容写法是在主图片上引用栅格化的 PNG 副本。下列 Mac 重存样张未保留该引用。

## PowerPoint for Mac 16.115.3（16.115.26112915，简体中文）实测

### 边界输入读取与重存

在[基本列表](../../../../packages/pptx/tests/fixtures/powerpoint-native/common-slide/basic-list.pptx)副本中以一个 `p:pic` 替换第一页的图形框，移除原图示及其关系。第一页的 `rId2` 与 `rId3` 分别通过内部 `image` 关系指向 1 × 1 红色 PNG 与 96 × 96 红色矩形 SVG。将下列扩展放在 `p:blipFill/a:blip` 内，按表调整主图片与扩展上的关系属性，关系表保持不变。

```xml
<a:extLst xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
  <a:ext uri="{96DAC541-7B7A-43D3-8B79-37D633B846F1}">
    <asvg:svgBlip xmlns:asvg="http://schemas.microsoft.com/office/drawing/2016/SVG/main"
                  xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"
                  r:embed="rId3"/>
  </a:ext>
</a:extLst>
```

| 主图片 `r:embed` | 扩展关系属性 | 打开结果 |
| --- | --- | --- |
| `rId2` | `r:embed="rId3"` | 无提示 |
| 省略 | `r:embed="rId3"` | 无提示 |
| `rId2` | 均省略 | 提示删除了部分内容 |
| `rId2` | 仅 `r:embed=""` | 同上 |
| `rId2` | 仅 `r:link=""` | 同上 |
| `rId2` | `r:embed="" r:link=""` | 同上 |

无提示的两份文件重存后，扩展 GUID 保持不变，`svgBlip` 的 `r:embed` 均改为 `rId2`，该关系指向 `ppt/media/image1.svg`，外层 `a:blip` 没有 `r:embed`。另外四份文件在确认警告并重存后仍含 `p:pic`，其中 `a:blip` 为空，SVG 扩展消失。

## 未实测范围

未实测 Strict、其他平台、Excel 读写、小写或不带花括号的 GUID、非空链接、悬空引用或多条 SVG 扩展的重存行为。
