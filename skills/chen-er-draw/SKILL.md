---
name: chen-er-draw
description: 使用 draw.io (.drawio) 绘制标准陈氏（Chen）概念 E-R 图并渲染为高清 PNG：矩形表示实体、菱形表示联系、椭圆表示属性（主键带下划线）、无向连线标注基数 (1/n/m)，默认采用纯白底黑线学术教材风格（无标题、无图例、零连线穿椭圆）。当用户要求画 E-R 图、概念模型图、矩形实体+菱形关系+椭圆属性（主键下划线）图、生成 .drawio E-R 源文件或将 E-R 图导出高清图片时触发。
---

# 陈氏（Chen）概念 E-R 图绘制技能

本技能用于生成结构合法、可在 draw.io（VS Code 插件 / 桌面端 / 网页端）直接编辑的标准陈氏概念 E-R 图 `.drawio` 文件，并通过精确轮廓交点渲染为高清晰度 PNG。

## 默认视觉与建模准则

除非用户明确要求彩色配色或附带标题/图例，一律遵循以下教材级默认规范（细节参见 [references/chen-er-layout-rules.md](references/chen-er-layout-rules.md)）：

1. **纯黑白经典线框风**：纯白画布 `#FFFFFF`、纯白填充 `#FFFFFF`、纯黑边框与连线 `#000000`、纯黑文字 `#000000`（中文字体 `SimSun`，基数数字/字母 `Times New Roman`）。
2. **画面极简纯净**：**默认不添加顶部标题、副标题和右下角图例框**，画面只包含 E-R 图主体。
3. **标准陈氏四大要素**：
   - **实体**：直角矩形（`rounded=0;strokeWidth=1.8;fontStyle=1;`）。
   - **联系**：菱形（`rhombus;strokeWidth=1.6;`），实线无箭头连线两端标注基数 `1`、`n`、`m`。
   - **属性**：椭圆（`ellipse;strokeWidth=1.3;`），**主键**在文字外包 `<u>...</u>` 并确保样式含 `html=1`。
   - **多对多联系处理**：概念 E-R 图中**不画外键**；多对多联系（`m:n`）的自身属性直接用椭圆挂接在菱形联系上。

## 标准 4 步出图与验收工作流

### 第 1 步：提炼实体、联系、基数与属性

梳理业务模型并确认以下四项（若用户只给 SQL 或表清单，自动还原为概念模型）：
- 列出全部核心实体及其主键属性（剔除外键字段与逻辑拆分中间表的外键列）；
- 识别 1:1、1:n、m:n 联系名称与基数，把多对多中间表的业务属性还原挂在 `m:n` 菱形联系上；
- 确认字段语言（中文/英文）及是否只需画一张总 E-R 图。

### 第 2 步：无重叠几何布局与生成 `.drawio`

参考 [references/chen-er-layout-rules.md](references/chen-er-layout-rules.md) 中的坐标分区与防穿线规律编写生成脚本，输出未压缩的标准 mxGraph XML（含必需根单元格 `id="0"` 与 `id="1"`）：
- **分区规划**：将核心枢纽实体（如订单/预约单）置中，上下游实体分布在左右两侧，菱形联系居中置于相连实体之间。
- **单层弧形防穿线铁律**：每个实体或菱形联系周边的椭圆属性必须呈**单层舒展圆弧**排列，切忌双层叠放，确保每条属性连线均为短直无交叉线段、绝不穿过相邻椭圆。
- **紧凑画布**：根据最外侧图形包围盒留 `35–50px` 均匀白边设置 `pageWidth` 与 `pageHeight`，避免四周留白过大导致嵌入文档时文字偏小。

### 第 3 步：结构校验与高清 PNG 渲染

执行自带校验与渲染脚本：

```bash
python scripts/validate_er_drawio.py <输出.drawio>
python scripts/render_er_drawio.py <输出.drawio> <输出.png> --scale 2
```

- `validate_er_drawio.py` 检查 XML 合法性、唯一 ID、`id=0/1` 顺序及每条边的 `source`/`target` 有效性（不强制要求 title 节点，适配无标题需求）。
- `render_er_drawio.py` 直接读取 `.drawio` XML，按矩形/菱形/椭圆精确轮廓求连线端点，经 Playwright 无头渲染 2x 高清 PNG。

### 第 4 步：强制肉眼审图与迭代微调

用图片读取工具查看导出的 PNG，逐项核对：
1. 是否有任何一条连线穿过其他椭圆、菱形或文字；
2. 是否有椭圆过窄导致属性名折行或压边（4 字属性宽 ≥ `98px`，5–6 字属性宽 ≥ `110–124px`）；
3. 主键下划线与基数 `1/n/m` 是否清晰可辨、无遮挡。

发现任何碰撞或截断时，立即调整对应节点坐标或宽度并重跑校验与渲染，直至零瑕疵。

## 捆绑资源导航

- **[scripts/render_er_drawio.py](scripts/render_er_drawio.py)**：1:1 解析 `.drawio` 并按形状外轮廓精准连线导出 2x/3x 高清 PNG。
- **[scripts/validate_er_drawio.py](scripts/validate_er_drawio.py)**：校验无标题 `.drawio` E-R 图的 mxGraph XML 结构与边引用完整性。
- **[references/chen-er-layout-rules.md](references/chen-er-layout-rules.md)**：陈氏 E-R 图 mxGraph 样式模板、坐标分区范式、尺寸换算表与常见穿线修复示例。
