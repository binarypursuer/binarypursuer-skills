# binarypursuer-skills

面向 AI 编程助手（支持 [skills.sh](https://skills.sh) / Claude Code / Antigravity / Cursor / Codex 等）的数据库建模与桌面自动化技能集合。

## 包含技能

| 技能名称 | 说明 |
| :--- | :--- |
| `chen-er-draw` | 使用 draw.io (`.drawio`) 绘制标准陈氏（Chen）概念 E-R 图并渲染高清 PNG（纯白底黑线学术教材风格、主键下划线、零连线穿椭圆） |
| `powerdesigner-modeling` | 基于 Windows 本机 PowerDesigner 16.5 COM 自动化完成全链路建模（BPM / OOM / CDM / LDM / PDM）、300-DPI 矢量出图、正向工程 DDL 与 SQL Server 建库 |
| `access-database-dev` | 基于 Windows 本机 Microsoft Access COM (`win32com` + DAO) 全链路自动化创建与操作 `.accdb` 数据库、窗体、报表、条件宏与 VBA |

## 安装方式（skills.sh）

安装本仓库全部技能：

```bash
npx skills add binarypursuer/binarypursuer-skills
```

按需安装单个技能：

```bash
npx skills add binarypursuer/binarypursuer-skills --skill chen-er-draw
npx skills add binarypursuer/binarypursuer-skills --skill powerdesigner-modeling
npx skills add binarypursuer/binarypursuer-skills --skill access-database-dev
```

查看仓库技能列表：

```bash
npx skills add binarypursuer/binarypursuer-skills --list
```

## 成品效果示例

### 1. `chen-er-draw` — 陈氏（Chen）概念 E-R 图

纯白底黑线学术教材风格、主键下划线、单层扇弧防穿线布局，输出可编辑 `.drawio` 与 2x/3x 高清 PNG：

| 校园羽毛球馆预约与器材租借系统（4 实体枢纽 + `m:n` 联系属性） |
| :---: |
| ![校园羽毛球馆系统 E-R 图](images/chen-er-draw/sports-venue-er.png) |

| 景区管理系统（6 实体复杂环网拓扑） | 旅游预订系统（3 实体经典链式拓扑） |
| :---: | :---: |
| ![景区管理系统 E-R 图](images/chen-er-draw/scenic-spot-er.png) | ![旅游预订系统 E-R 图](images/chen-er-draw/travel-booking-er.png) |

### 2. `powerdesigner-modeling` — PowerDesigner 16.5 全链路建模

原生 COM 驱动生成 `.bpm` / `.oom` / `.cdm` / `.ldm` / `.pdm` 源文件，矢量 EMF 光栅化输出 300-DPI 高清图：

| BPM 业务流程图（门诊全流程 + 数据资源库） | OOM 面向对象类图（抽象基类、组合与多重性） |
| :---: | :---: |
| ![BPM 业务流程图](images/powerdesigner-modeling/bpm-outpatient-flow.png) | ![OOM 面向对象类图](images/powerdesigner-modeling/oom-class-diagram.png) |
| LDM 逻辑数据模型（`<pi>`/`<fi>` 外键迁移） | PDM 物理数据模型（物理表 + SQL Server 视图） |
| ![LDM 逻辑数据模型](images/powerdesigner-modeling/ldm-logical-model.png) | ![PDM 物理数据模型](images/powerdesigner-modeling/pdm-physical-model.png) |

### 3. `access-database-dev` — Microsoft Access 全链路自动化开发

零弹窗自动化构建 `.accdb` 关系表、查询、双层导航主控窗体、分组汇总报表、条件宏/子宏组与 VBA：

| 双层导航主控窗体与主/子表联动录入 | 综合查询筛选窗体与高对比度按钮 |
| :---: | :---: |
| ![双层导航主控窗体](images/access-database-dev/access-nav-form.png) | ![综合查询筛选窗体](images/access-database-dev/access-query-form.png) |
| 分组汇总统计报表（横向单页排版） | Submacro 子宏组设计视图与对象导航 |
| ![分组汇总统计报表](images/access-database-dev/access-grouped-report.png) | ![Submacro 子宏组设计视图](images/access-database-dev/access-submacro.png) |
