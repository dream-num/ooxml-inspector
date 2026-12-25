# 演示文稿入口（`ppt/presentation.xml`）

演示文稿主 Part 通过包级根关系 `/_rels/.rels` 的 `officeDocument` 关系定位，规范不要求路径固定为 `ppt/presentation.xml`。与工作簿不同，合法演示文稿允许包含 0 张幻灯片并省略 `<p:sldIdLst>`；幻灯片播放顺序由 `<p:sldIdLst>` 中 `<p:sldId>` 的文档顺序决定，而非 `id` 数值或 `r:id` 编号。

## 规范

- **Part 定位与命名空间（ECMA-376 Part 1 §13.3.6、§19.2.1.26；Part 4 §13.3.6）**：
  - 主 Part 由 `/_rels/.rels` 的 `officeDocument` 关系定位，根元素为 `<presentation>`（`CT_Presentation`）。
  - PresentationML 主命名空间：
    - Transitional：`http://schemas.openxmlformats.org/presentationml/2006/main`
    - Strict：`http://purl.oclc.org/ooxml/presentationml/main`
  - 关系属性与关系类型命名空间：
    - Transitional：`http://schemas.openxmlformats.org/officeDocument/2006/relationships`
    - Strict：`http://purl.oclc.org/ooxml/officeDocument/relationships`
- **`CT_Presentation` 子元素顺序与基数（`pml.xsd`）**：
  - 严格按以下顺序出现：
    1. `sldMasterIdLst`（`0..1`，含 `0..*` 个 `<sldMasterId id? r:id>`，内可含 `extLst`）；`id` 为 `ST_SlideMasterId`（无符号 32 位整数，`>= 2147483648`），`r:id` 必填。
    2. `notesMasterIdLst`（`0..1`，含 `0..1` 个 `<notesMasterId r:id>`，内可含 `extLst`）。
    3. `handoutMasterIdLst`（`0..1`，含 `0..1` 个 `<handoutMasterId r:id>`，内可含 `extLst`）。
    4. `sldIdLst`（`0..1`，含 `0..*` 个 `<sldId id r:id>`，内可含 `extLst`）；`id` 为 `ST_SlideId`（无符号整数，`256 <= id < 2147483648`），`r:id` 必填。
    5. `sldSz`（`0..1`，`CT_SlideSize`）：`cx`、`cy` 必填，类型为 `ST_SlideSizeCoordinate`（EMU 整数，`914400 <= v <= 51206400`，即 1–56 英寸）；可选 `type` 为 `ST_SlideSizeType`（16 个枚举值：`screen4x3`、`letter`、`A4`、`35mm`、`overhead`、`banner`、`custom`、`ledger`、`A3`、`B4ISO`、`B5ISO`、`B4JIS`、`B5JIS`、`hagakiCard`、`screen16x9`、`screen16x10`，XSD 默认 `custom`）。
    6. `notesSz`（**`1..1` 必填**，`a:CT_PositiveSize2D`）：`cx`、`cy` 必填，类型为 `a:ST_PositiveCoordinate`（非负整数，`0 <= v <= 27273042316900`）。
    7. `smartTags`（`0..1`）、`embeddedFontLst`（`0..1`）、`custShowLst`（`0..1`）、`photoAlbum`（`0..1`）、`custDataLst`（`0..1`）、`kinsoku`（`0..1`）、`defaultTextStyle`（`0..1`）、`modifyVerifier`（`0..1`）。
    8. `extLst`（`0..1`，`CT_ExtensionList`）：含 `0..*` 个 `<ext uri="...">`（`CT_Extension`：`uri` 为必填 `xsd:token`，子元素基数为 `0..*`）。
- **`CT_Presentation` 可选属性（`pml.xsd`）**：
  - `serverZoom`（`a:ST_Percentage`，XSD 默认 `50%`；Transitional 接受 1/1000 百分点整数或带 `%` 字面量，Strict 仅接受带 `%` 的 `s:ST_Percentage` 字面量）；
  - `firstSlideNum`（`xsd:int`，默认 `1`）；
  - `showSpecialPlsOnTitleSld`（`xsd:boolean`，默认 `true`）；
  - `rtl`（`xsd:boolean`，默认 `false`）；
  - `removePersonalInfoOnSave`（`xsd:boolean`，默认 `false`）；
  - `compatMode`（`xsd:boolean`，默认 `false`）；
  - `strictFirstAndLastChars`（`xsd:boolean`，默认 `true`）；
  - `embedTrueTypeFonts`（`xsd:boolean`，默认 `false`）；
  - `saveSubsetFonts`（`xsd:boolean`，默认 `false`）；
  - `autoCompressPictures`（`xsd:boolean`，默认 `true`）；
  - `bookmarkIdSeed`（`ST_BookmarkIdSeed`，`1 <= v < 2147483648`，默认 `1`）；
  - `conformance`（`s:ST_ConformanceClass`：`strict` 或 `transitional`）。
- **默认文本样式（[ECMA-376](https://ecma-international.org/publications-and-standards/standards/ecma-376/) Part 1 §19.2.1.8）**：Strict 与 Transitional 的 `pml.xsd` 均将 `p:defaultTextStyle` 定义为 `a:CT_TextListStyle`，其内部元素顺序与约束见[绘图文本列表样式](../drawingml/main/list-styles.md)。

### 智能标记、禁则与修改验证

[ECMA-376 第四版](https://ecma-international.org/publications-and-standards/standards/ecma-376/) Part 1 与 Part 4 的 `pml.xsd` 均将以下三项定义为仅含属性的可选元素，各至多出现一次。

- `smartTags`（Part 1 §19.2.1.40，`CT_SmartTags`）仅有必填的 `r:id`，采用对应变体的关系命名空间。
- `kinsoku`（Part 1 §19.2.1.17，`CT_Kinsoku`）声明东亚文字换行禁则。行首禁用字符 `invalStChars` 和行尾禁用字符 `invalEndChars` 必填，语言 `lang` 可选。三者均为 `xsd:string`，无最短长度限制，允许空串。
- `modifyVerifier`（Part 1 §19.2.1.19、Part 4 §16.2.1.3，`CT_ModifyVerifier`）声明修改保护设置。Strict 的四项属性均可选，Transitional 另有十二项可选属性。

| 属性类型 | Strict 与 Transitional 共有 | 仅 Transitional |
| --- | --- | --- |
| `xsd:string` | `algorithmName` | `cryptProvider`、`algIdExtSource`、`cryptProviderTypeExtSource` |
| `xsd:base64Binary` | `hashValue`、`saltValue` | `saltData`、`hashData` |
| `xsd:unsignedInt` | `spinValue` | `cryptAlgorithmSid`、`spinCount`、`algIdExt`、`cryptProviderTypeExt` |
| `s:ST_CryptProv` | — | `cryptProviderType`（`rsaAES`、`rsaFull`、`custom`） |
| `s:ST_AlgClass` | — | `cryptAlgorithmClass`（`hash`、`custom`） |
| `s:ST_AlgType` | — | `cryptAlgorithmType`（`typeAny`、`custom`） |

后三项枚举见 Part 4 §20.1.2.4、§20.1.2.1、§20.1.2.2 及 `shared-commonSimpleTypes.xsd`。三者均允许 `custom`，均未列出 `invalid`。

### 相册设置

[ECMA-376 第四版 Part 1 §19.2.1.24](https://ecma-international.org/publications-and-standards/standards/ecma-376/) 及 Part 1、Part 4 的 `pml.xsd` 定义了 `photoAlbum`。可选的 `bw` 与 `showCaptions` 默认均为假。`layout` 默认为 `fitToSlide`，另有 `1pic`、`2pic`、`4pic` 及其带 `Title` 后缀的形式。`frame` 的范围为 `frameStyle1` 至 `frameStyle7`，默认第一种。唯一可选子项为 `extLst`（`CT_ExtensionList`）。

解包 [Open XML SDK 的 Strict 相册](https://github.com/dotnet/Open-XML-SDK/blob/431ab05cf160248cc3885a4a766026d4f8243792/test/DocumentFormat.OpenXml.Tests.Assets/assets/TestDataStorage/O14ISOStrict/PowerPoint/Photo%20Album3.pptx)，检查 `ppt/presentation.xml`。该文件通过第四版 Part 1 的 `pml.xsd` 校验，包含 `<p:photoAlbum layout="4pic" frame="frameStyle3"/>`，未声明两个开关。仅核对主部件，未实测 PowerPoint 重存或相册排版。

## PowerPoint for Mac 16.115.3（16.115.26112915，zh-CN）实测

### 原生写出

- **空白 0 页宽屏演示文稿**：在[空白宽屏样张](../../../packages/pptx/tests/fixtures/powerpoint-native/presentation/empty-widescreen.pptx)中，PowerPoint 写出 0 页幻灯片：包内不存在 `ppt/slides/` 目录，`<p:presentation>` 省略 `<p:sldIdLst>`，仅写出 `<p:sldMasterIdLst>`（`id="2147483648"`）、`<p:sldSz cx="12192000" cy="6858000"/>`（13.333 × 7.5 英寸宽屏，省略 `type` 属性）、`<p:notesSz cx="6858000" cy="9144000"/>` 与 `<p:defaultTextStyle>`，顶层属性仅显式写出 `saveSubsetFonts="1"` 与 `autoCompressPictures="0"`（`firstSlideNum="1"` 省略）。
- 同一空白宽屏样张的 `<p:defaultTextStyle>` 先写出 `<a:defPPr><a:defRPr lang="zh-CN"/></a:defPPr>`，再写出全部九级段落。各级 `a:defRPr/@sz` 均为 `1800`（18 磅），`a:latin/@typeface` 均为 `+mn-lt`。`marL` 从第一级的 `0` 开始，逐级增加 `457200` EMU，第九级为 `3657600`。
- **多页 4:3 与起始页码**：在[多页与画布尺寸样张](../../../packages/pptx/tests/fixtures/powerpoint-native/presentation/slides-and-size.pptx)中，添加两页幻灯片、将画布设为 4:3 标准屏幕并将起始页码设为 `3` 后，写出：

```xml
<p:presentation firstSlideNum="3" saveSubsetFonts="1" autoCompressPictures="0">
  <p:sldMasterIdLst>
    <p:sldMasterId id="2147483648" r:id="rId1"/>
  </p:sldMasterIdLst>
  <p:sldIdLst>
    <p:sldId id="256" r:id="rId2"/>
    <p:sldId id="257" r:id="rId3"/>
  </p:sldIdLst>
  <p:sldSz cx="9144000" cy="6858000" type="screen4x3"/>
  <p:notesSz cx="6858000" cy="9144000"/>
  ...
</p:presentation>
```

观察结果：
- 4:3 标准画布显式写出 `type="screen4x3"`，而默认 16:9 宽屏（13.333 × 7.5 英寸）省略 `type`（规格上 10 × 5.625 英寸才对应 `screen16x9`）。
- 增删幻灯片时，`ppt/_rels/presentation.xml.rels` 中既有关系的 `rId` 会重新编号（例如 `presProps` 在[空白宽屏样张](../../../packages/pptx/tests/fixtures/powerpoint-native/presentation/empty-widescreen.pptx)中为 `rId2`，在 2 页的[多页与画布尺寸样张](../../../packages/pptx/tests/fixtures/powerpoint-native/presentation/slides-and-size.pptx)中变为 `rId4`），不能假定 `rId` 与目标路径固定对应。
- 为演示文稿添加演讲者备注后（见[演讲者备注样张](../../../packages/pptx/tests/fixtures/powerpoint-native/notes-slide/speaker-notes.pptx)），`ppt/presentation.xml` 在 `<p:sldMasterIdLst>` 与 `<p:sldIdLst>` 之间补写 `<p:notesMasterIdLst><p:notesMasterId r:id="rId4"/></p:notesMasterIdLst>`，并经 `presentation.xml.rels` 的 `notesMaster` 关系指向 `notesMasters/notesMaster1.xml`。

### 边界输入读取与重存

以下均基于[多页与画布尺寸样张](../../../packages/pptx/tests/fixtures/powerpoint-native/presentation/slides-and-size.pptx)做单变量合成改动，经 PowerPoint 无修复弹窗打开、读取对象模型并原位重存：

- **文档顺序决定幻灯片顺序**：将 `<p:sldIdLst>` 调整为 `id="257"` 在 `id="256"` 之前，对象模型读出 `count of slides = 2`、第 1 页 `slide ID = 257`、第 2 页 `slide ID = 256`、`first slide number = 3`；重存后仍保持 `[257, 256]` 顺序与各自原 `id`，关系号重排为 `rId2`、`rId3`。
- **非标准主 Part 路径**：将 `ppt/presentation.xml` 移至 `ppt/custom-deck.xml` 并同步更新 `_rels/.rels`、`[Content_Types].xml` 与 `ppt/_rels/custom-deck.xml.rels`，PowerPoint 无弹窗正常打开并读出 `count = 2`、`ids = [256, 257]`、`firstSlideNum = 3`；原位重存时将主 Part 路径规范化写回 `ppt/presentation.xml`。
- **Strict OOXML 读取与重存**：将包内 XML 与 `.rels` 切换为 Strict 命名空间并在 `<p:presentation>` 标注 `conformance="strict"`，PowerPoint 无弹窗打开并读出 `count = 2`、`ids = [256, 257]`、`firstSlideNum = 3`；原位重存后保留 Strict 命名空间与 `conformance="strict"`。

以下两项针对未入库第三方样本与 16:9 单变量合成探测，在同版本 PowerPoint for Mac 中验证：

- **第三方 `<p:notesMasterIdLst>` 乱序**：在含备注母版的未入库第三方 `.pptx` 样本中，`<p:notesMasterIdLst>` 位于 `<p:sldIdLst>` 之后（常见于 `python-pptx` 工作流），PowerPoint **无修复弹窗打开**，重存后重排回 `<p:sldIdLst>` 之前。
- **第三方非标 `<p:sldSz type="wide"/>`**：基于 16:9 画布单变量探测将 `<p:sldSz type>` 改为非标值 `"wide"`，PowerPoint **无修复弹窗打开**，重存后按 `cx`/`cy` 规范化写回 `type="screen16x9"`。

## PowerPoint for Mac 16.118.1（16.118.26121929）实测

### 边界输入读取与重存

以[空白宽屏样张](../../../packages/pptx/tests/fixtures/powerpoint-native/presentation/empty-widescreen.pptx)为母本，在 `ppt/presentation.xml` 的 `<p:defaultTextStyle>` 前插入以下禁则声明。PowerPoint 打开该合成输入时未提示修复，重存后原样保留该元素及其属性。

```xml
<p:kinsoku lang="ja-JP" invalStChars="。、" invalEndChars="（「"/>
```

## 未实测范围

- 桌面 PowerPoint 打开与重存 `smartTags` 和 `modifyVerifier` 的行为（包括 Strict 的 `modifyVerifier`）未实测。`kinsoku` 仅验证上述合成输入，未实测属性缺失或非法时的行为及实际换行效果。
- Windows PowerPoint 与 PowerPoint for the Web 均未实测。
- 默认文本样式的 Strict 原生写出与继承效果、省略必填 `<p:notesSz>` 时的修复行为、`handoutMasterIdLst`、`embeddedFontLst` / `custShowLst` / `photoAlbum` / `custDataLst`、`serverZoom` 百分比往返，以及其余 `ST_SlideSizeType` 枚举和布尔属性的重存行为均未实测。
