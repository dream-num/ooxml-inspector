# 三维场景的相机、光照与背景平面

同一 `scene3d` 中，相机和光照各有独立的旋转。Excel for Mac 的正交相机样张中，对象模型读出 45° 的视野，文件却省略了 `fov`。透视相机样张显式写出了 35° 对应的 `2100000`。

## 规范

[ECMA-376 第四版](https://ecma-international.org/wp-content/uploads/ECMA-376_4th_edition_december_2012.zip) Part 1 §20.1.2.2.22、§20.1.2.2.35、§20.1.4.1.11、§20.1.4.1.26 及 Part 1、Part 4 的 `dml-main.xsd` 规定，`grpSpPr`、`spPr` 和主题 `effectStyle` 均可在效果列表或效果图后声明一个 DrawingML Main 的 `scene3d`。场景与形状自身的 `sp3d` 是不同元素。

Strict 与 Transitional 的 `CT_Scene3D` 子元素顺序和基数相同。下表按文件顺序列出各项，依据为 Part 1 §20.1.5.1–2、§20.1.5.5、§20.1.5.9–11、§20.1.5.13 和 §A.4.1。

| 元素 | 次数 | 声明 |
| --- | --- | --- |
| `camera` | 1 | 必填 `prst`，取自 62 个相机预设。可选 `fov`、`zoom` 及一个 `rot` |
| `lightRig` | 1 | 必填 `rig` 和 `dir`，分别取自 27 个光照预设和 8 个方向。可含一个 `rot` |
| `backdrop` | 0 或 1 | 依次含一个锚点 `anchor`、一个法向量 `norm`、一个向上向量 `up`，最后可含一个 `extLst` |
| `extLst` | 0 或 1 | 场景级扩展列表。两处 `extLst` 的 `ext` 均须声明 `uri` |

- 角度以 1/60000 度表示。`fov` 的整数范围为 0 到 10800000，包含两端。每个 `rot` 必填 `lat`、`lon`、`rev`，取值均为 0 到 21599999 的整数。角度及各预设枚举见 §20.1.10.26、§20.1.10.29–30、§20.1.10.43、§20.1.10.46。
- `zoom` 默认 `100%`。根据 §20.1.10.45、§22.9.2.11 和两版 Schema，Strict 只允许带百分号的非负数，Transitional 还允许非负的 `xsd:int`，单位为千分之一百分点。
- `anchor` 必填 `x`、`y`、`z`，两个向量各自必填 `dx`、`dy`、`dz`。按 §20.1.10.16 与 §22.9.2.15，各分量均为 EMU 整数（−27273042329600 到 27273042316900）或带 `mm`、`cm`、`in`、`pt`、`pc`、`pi` 的度量值。

## Excel for Mac 16.115.3（16.115.26112915，简体中文）实测

### 原生写出

在[绘图母本](../../../../packages/xlsx/tests/fixtures/excel-native/drawing/shapes-chart-picture.xlsx)中复制第一张工作表两次。用 AppleScript 修改各表 `Shape_1` 的 `threeD format`，保存为[三维旋转样张](../../../../packages/xlsx/tests/fixtures/excel-native/drawing/scene-rotation.xlsx)。三份绘图均写出 `lightRig rig="threePt" dir="t"`，均省略 `camera@zoom`。

| 绘图文件 | 设置 | 相机预设与视野 | 相机旋转（lat、lon、rev） | 光照旋转 |
| --- | --- | --- | --- | --- |
| `drawing1.xml` | X 轴 25°、Y 轴 30° | `orthographicFront`，省略 `fov` | 1800000、20100000、0 | 省略 |
| `drawing2.xml` | 深度 12 磅、X 轴 18°、Z 轴 15°、光照角 45° | `orthographicFront`，省略 `fov` | 0、20520000、20700000 | 0、0、2700000 |
| `drawing3.xml` | 启用透视、视野 35°、Y 轴 10° | `legacyPerspectiveFront`，`fov="2100000"` | 600000、0、0 | 省略 |

保存前及脱敏后重新打开，三组旋转与光照角读数不变，`field of view` 依次为 45°、45°、35°。再保存后，三份绘图 XML 逐字节相同。[默认主题版本 124226 的重存件](../../../../packages/xlsx/tests/fixtures/excel-resaved/styles/theme-version-124226.xlsx)在[第三项主题效果样式](../theme.md#边界输入读取与重存)中也声明了场景，相机旋转三个角度全为 0，光照的 `rev` 为 1200000。

### 边界输入读取与重存

从三维旋转样张分别复制四份，只改 `drawing1.xml` 中的场景。四份均能打开并保存。

- 前三份分别在 `camera` 添加 `zoom="125000"`、`zoom="125%"`、`zoom="100%"`。重存后前两份均为 `125000`，第三份省略 `zoom`。
- 第四份在 `lightRig` 后添加 `backdrop`，`anchor` 为 (0, 0, 12700)，`norm` 为 (0, 0, 100000)，`up` 为 (0, 100000, 0)。重存保留三组分量。

## 未实测范围

Windows、Web、Strict 原生写出、组合形状和图表的场景、带单位的背景平面分量、场景扩展及实际绘制均未实测。
