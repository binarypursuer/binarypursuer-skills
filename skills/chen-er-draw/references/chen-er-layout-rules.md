# 陈氏（Chen）E-R 图 mxGraph 样式与无碰撞布局规范

## 1. 标准纯黑白 mxGraph 样式速查

以下样式直接用于 `mxCell` 的 `style` 属性，在 draw.io 与 `render_er_drawio.py` 中效果一致：

| 图形要素 | 推荐 `style` 字符串 | 典型宽高 (`w × h`) |
|---|---|---|
| **实体（矩形）** | `rounded=0;whiteSpace=wrap;html=1;fillColor=#FFFFFF;strokeColor=#000000;strokeWidth=1.8;fontSize=15;fontStyle=1;fontFamily=SimSun;fontColor=#000000;` | 2–3字 `114×52`；4–5字 `134×54` |
| **联系（菱形）** | `rhombus;whiteSpace=wrap;html=1;fillColor=#FFFFFF;strokeColor=#000000;strokeWidth=1.6;fontSize=14;fontStyle=0;fontFamily=SimSun;fontColor=#000000;` | 2字 `108×64`；3–4字 `124×68` |
| **普通属性（椭圆）** | `ellipse;whiteSpace=wrap;html=1;fillColor=#FFFFFF;strokeColor=#000000;strokeWidth=1.3;fontSize=13;fontFamily=SimSun;fontColor=#000000;` | 2字 `86×40`；4字 `102×42`；6字 `124×42` |
| **主键属性（椭圆+下划线）** | 同普通属性，`strokeWidth=1.4`，`value` 写为 `<u>主键名</u>`（须启用 `html=1`） | 4字 `108×42`；5字 `118×42` |
| **属性连线（无箭头）** | `endArrow=none;startArrow=none;html=1;rounded=0;strokeColor=#000000;strokeWidth=1.4;` | — |
| **实体-联系基数连线** | `endArrow=none;startArrow=none;html=1;rounded=0;strokeColor=#000000;strokeWidth=1.6;fontSize=15;fontStyle=0;fontFamily=Times New Roman;fontColor=#000000;labelBackgroundColor=#FFFFFF;` | `value="1"` / `"n"` / `"m"` |

## 2. 防线条交叉与防穿椭圆分区范式

适用于典型 3–5 实体系统总 E-R 图（参考基准画布 `1710 × 860`）：

1. **三列横向主骨架**：
   - **左列**（`x ≈ 310`）：上下放置 2 个主实体（如 `会员` `y=215`、`场地` `y=615`），中间留 ≥ `350px` 垂直间隙防止属性碰撞；
   - **左中过渡**（`x ≈ 545`）：放置连向中央枢纽实体的两个菱形联系（`y=295` 与 `y=520`）；
   - **中列核心枢纽**（`x ≈ 770, y ≈ 415`）：放置核心业务单据实体（如 `场地预约单` / `订单`）；
   - **右中多对多联系**（`x ≈ 1045, y ≈ 409`）：放置 `m:n` 菱形联系（如 `租借`），其联系属性对称挂在其正上方（`y ≈ 225–290`）与正下方（`y ≈ 575–590`）；
   - **右列**（`x ≈ 1320, y ≈ 415`）：放置另一端主实体（如 `器材` / `商品`）。

2. **单层扇弧属性排布（核心避坑）**：
   - **切忌把一个实体的 4 个上方属性摆成“上 3 下 1”的双层结构**——外层属性连向实体中心的直线大概率穿过内层椭圆！
   - 正确做法是将上下两侧属性分别沿**单层宽圆弧**均匀展开（例如 4 个上方属性 `x` 依次递增 `120–130px`，中间两个 `y` 略高于两端 `35–40px`，形成自然拱弧）。
   - 左右两端实体分别只向**外侧**（左+上、左+下、或右侧半圆）展开属性，完全让出中央通道给实体-联系主干线。

3. **文字宽度防折行经验值（`fontSize=13` 宋体）**：
   - 2 个汉字：椭圆宽 `84–88px`
   - 3 个汉字：椭圆宽 `94–96px`
   - 4 个汉字：椭圆宽 `102–108px`
   - 5 个汉字：椭圆宽 `112–116px`
   - 6 个汉字：椭圆宽 `124–128px`

4. **多对多联系与外键规范**：
   - 概念 E-R 图只表达现实实体与联系，**不把外键画成实体的椭圆属性**；
   - 物理表中的多对多拆分中间表（如 `器材租借明细表`），在概念 E-R 图中还原为 `m:n` 菱形联系，原中间表的业务字段（如数量、赔付金、核验人）作为椭圆属性连到菱形上。
