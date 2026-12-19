# 幻灯片切换与自动换页

切换时长与自动换页等待时间可以同时声明。PowerPoint 既可直接写出切换，也可将带扩展时长的切换和兼容回退分别写入两个分支。

## 规范

[ECMA-376 第四版](https://ecma-international.org/publications-and-standards/standards/ecma-376/) Part 1 §19.3.1.50、§19.5、附录 A.3 与 Part 4 的两套 `pml.xsd` 对 `CT_SlideTransition` 的结构一致。幻灯片、版式、母版均可声明一次 `transition`，位于 `timing` 之前。Part 3 §10.2.1–3 规定兼容选择和回退结构。

- `spd` 可取 slow、med、fast，默认 fast。`advClick` 为布尔值，默认真。`advTm` 为无符号 32 位整数毫秒，省略时无自动换页时间。
- 可选的 21 种互斥效果中，blinds、checker、comb、randomBar 的方向取 horz 或 vert，默认 horz。边方向取 l、u、r、d，角方向取 lu、ru、ld、rd。cover、pull 支持边和角，push、wipe 只支持边，默认均为 l。strips 只支持角，默认 lu。split 的 orient 取 horz 或 vert，split 和 zoom 的 dir 取 in 或 out。split 默认 horz 和 out，zoom 默认 out。fade、cut 的 thruBlk 默认假。wheel 的 spokes 是无符号 32 位整数，默认 4。其他七种标准效果无参数。
- 可选声音操作 `sndAc` 位于效果之后。结束声音用 `endSnd`，开始用 `stSnd`，二选一。后者的 loop 默认假，必含 `snd`。按附录 A.4.1 的 `CT_EmbeddedWAVAudioFile`，其 `r:embed` 必填，name 默认空串。最后可带支持 mod 的扩展列表。
- [MS-PPTX §2.3.2.3](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-pptx/9032bdb2-b273-470b-8ac4-c98a8c944494) 将 `dur` 定义在 `http://schemas.microsoft.com/office/powerpoint/2010/main` 下。[§2.3.4.6](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-pptx/a3ead080-d9cb-4b4a-8014-6d815248c23b) 的 XSD 基型为字符串，正文要求非负十进制数字，可含小数部分，单位可为 h、min、s、ms、µs 或 ns，省略单位表示毫秒。依照 [RFC 5234 §2.3](https://www.rfc-editor.org/rfc/rfc5234.html#section-2.3)，ABNF 引号内的 ASCII 字母不区分大小写。无命名空间的同名属性不属于该声明。

## PowerPoint for Mac 16.115.3（16.115.26112915，zh-CN）实测

### 原生写出

以[两页演示文稿](../../../packages/pptx/tests/fixtures/powerpoint-native/presentation/slides-and-size.pptx) 为母本，通过 PowerPoint 的 slide show transition 对象设置以下属性并保存[原生样张](../../../packages/pptx/tests/fixtures/powerpoint-native/transition/fade-and-wipe.pptx)。

1. 第一页选 fade black，时长 1.25 秒，关闭单击换页并设 3.5 秒后自动换页。根下 `mc:AlternateContent` 的 `Choice Requires="p14"` 和 Fallback 均含 `spd="slow" advClick="0" advTm="3500"` 及 `fade thruBlk="1"`。仅 Choice 带 `p14:dur="1250"`，前缀在 Choice 上声明。
2. 第二页选 wipe left，时长 0.75 秒。直接写出 `<p:transition spd="med"><p:wipe/></p:transition>`，未显式写出方向和时长。

脱敏后仅核心属性 Part 的内容变化。独立副本重新打开成功，对象模型返回两页。

### 边界输入读取与重存

分别只替换第一页 Choice 的时长属性。将 1250 改为 `1.25s`，PowerPoint 可打开，重存后恢复为 `1250`。改为 `bad` 则弹出内容存在问题并询问修复的对话框，取消后未保存。该输入满足 XSD 字符串基型，但不符合正文的时间语法。

## 未实测范围

未实测其他平台、Strict 原生写出、声音播放、版式和母版切换的应用行为，也未逐一操作其他效果和时间单位。上述观察限于文件结构和打开行为。
