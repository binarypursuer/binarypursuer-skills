---
name: powerdesigner-modeling
description: 基于 Windows 本机 PowerDesigner 16.5 COM 自动化完成信息系统全链路建模（BPM 业务流程、OOM 面向对象 UML 四图、CDM 概念数据模型、LDM 逻辑数据模型、PDM 物理数据模型）、300-DPI 高清矢量图导出、正向工程 SQL DDL 生成、SQL Server 物理建库并分离导出 .mdf/.ldf 源文件，以及配套规范 Word 课程设计报告排版。当用户需要用 PowerDesigner 画图/建模、生成 .bpm/.oom/.cdm/.ldm/.pdm 源文件、正向工程生成 SQL/SQL Server .mdf/.ldf 数据库，或完成《信息系统开发与管理》/数据库建模课程设计时触发。
---

# PowerDesigner 16.5 全链路自动化建模技能

本技能封装了在 Windows 环境下通过 Python `win32com` 驱动本机 **SAP/Sybase PowerDesigner 16.5**（`PowerDesigner.Application`）的实测可靠工作流，覆盖从业务分析、UML 建模、三层数据建模到 SQL Server 物理落库与高清出图的端到端交付。

## 前置环境探针

开工前先用一条命令核查本机环境（无需弹窗）：

1. 检查 PowerDesigner 安装路径与 `ShellNew` 模板目录（典型位置：`D:\PowerDesigner\PowerDesigner 16.5\ShellNew`，含 `pdmodel16.{bpm,oom,cdm,ldm,pdm}`）。
2. 检查 Python 已装 `pywin32`（`win32com.client`、`pythoncom`）、`Pillow`；若涉及 SQL Server 落库，检查 `sqlcmd -S . -E -Q "SELECT @@VERSION"`；若涉及 Word 报告视觉审校，检查 `python-docx`、`PyMuPDF (fitz)` 与 `Word.Application`。
3. 确认用户是否已指定选题、目标 DBMS（如 `Microsoft SQL Server 2012`、`MySQL 5.0`）、个人信息/封面模板与数据库文件格式需求；若选题或交付细节缺失，先向用户简短澄清再动工。

## 标准全链路建模工作流

严格按以下 6 步推进，切勿跳过视觉核查：

### 第 1 步：统一领域架构设计

先设计单一事实源（Single Source of Truth）的实体与业务规范字典，确保后续 5 套模型在角色、实体、属性、主外键与状态枚举上 100% 同源：
- 明确 4 类核心视图的映射关系：`BPM 业务资源库` → `CDM 实体` → `LDM 逻辑实体（外键迁移）` → `PDM 物理表（索引/视图/触发器/存储过程）`；`BPM 流程节点与分支` → `OOM 用例/类/时序/活动图`。
- 实体设计严格满足 **第三范式（3NF）**，必要时做“抽象主数据—物理实例”解耦（如书目 vs 馆藏复本、商品 SPU vs SKU），并规划可落地的统计视图、触发器与带事务锁的存储过程。

### 第 2 步：导入实测 COM 工具库

直接复用随附的 [scripts/pd_helpers.py](scripts/pd_helpers.py)，避免重复踩 PowerDesigner 16.5 COM 陷阱：
- **静默模式**：`connect_pd()` 强制设置 `pd.InteractiveMode = False`（实测 `1` 会弹模态框导致 COM 永久挂起）。
- **文件绑定保存**：PowerDesigner 16.5 对未保存模型无 `SaveAs`。必须用 `open_from_template(pd, ext, target_path)` 从 `ShellNew\pdmodel16.<ext>` 复制模板并 `OpenModel`，收尾用 `safe_save_and_close()` 处理 PD 偶发生成的无扩展名偏离文件并清理 `.cdb/.ldb/.pdb/.bpb/.oob` 备份。
- **原始 IDispatch 调用**：对 `AttachLinkObject`、`CompleteLinks`、`AutoLayout`、`GenerateDatabase` 必须经由 `invoke_no_arg()` / `attach_link_raw()` 调用，绕过 `pywin32` 动态绑定可选对象参数报错。

### 第 3 步：构建 5 套真实 PowerDesigner 源文件

按模型类别查阅 [references/com-api-pitfalls.md](references/com-api-pitfalls.md) 中的实测元类常量、集合名与坐标规范，分两个串行脚本依次构建（**切勿并发向同一个 COM 实例发起调用**）：

1. **数据建模三层（CDM → LDM → PDM）**：
   - **CDM (`.cdm`)**：属性数据类型必须使用 PD 概念词汇（`Integer`、`Variable characters(n)`、`Decimal(p,s)`、`Date & Time` 等），绝不直接传 SQL 语法；显式创建 `Identifiers` 并赋 `Entity.PrimaryIdentifier`；1:N 联系基数用逗号格式（`"1,1"`、`"0,n"`）。
   - **LDM / PDM (`.ldm` / `.pdm`)**：**必须先建完所有列与外键列（References + Joins），最后再调用 `diagram.AttachObject(tbl)`**，否则表符号框高不会自动包裹后续新增的 `<fk>` 列！
   - **PDM 物理强化**：`pdm.ChangeDBMS("Microsoft SQL Server 2012")`（兼容 SQL Server 2012–2022），挂载命名 PK/FK/UQ、非聚集索引、统计视图（置于表区下方 `y <= -50000` 防重叠）、触发器与存储过程。
   - **原生正向工程**：设置 `opts.GenerateODBC = False` 且 `opts.GenerationPathName` **必须带尾部反斜杠 `\`**，调用 `generate_database_ddl(pdm, out_dir, filename)` 导出标准 `.sql`。
2. **业务与面向对象建模（BPM + OOM）**：
   - **BPM (`.bpm`)**：配置 `OrganizationUnits`、`Resources`、`Processes`、`ProcessStarts`/`ProcessEnds`、`ProcessDecisions`、`Flows`、`ResourceFlows`。
   - **OOM (`.oom`)**：在同一个 `.oom` 内创建多张图（`UseCaseDiagrams`、`ClassDiagrams`、`SequenceDiagrams`、`ActivityDiagrams`）。
   - **活动图避坑**：PowerDesigner 活动图会自动给 `ConditionAlias` 套上方括号 `[...]`，传值时**切勿自带中括号**（传 `"逾期"` 而非 `"[逾期]"`，否则会显示 `[[逾期]]`）。

### 第 4 步：300-DPI 高清矢量出图与强制视觉验收

- PowerDesigner 直接导 `.png` 仅 96 DPI 且锯齿明显。始终调用 `export_diagram_hires(diagram, img_dir, base_name, scale=2.6)`：先 `diagram.ExportImage(emf_path)` 导出矢量 EMF，再通过 Windows GDI+ `System.Drawing.Imaging.Metafile` 抗锯齿光栅化为 300-DPI 高清 PNG。
- **强制视觉检查**：用图片读取工具逐张查看全部导出 PNG，重点排查：
  1. 实体/表/用例框是否被截断或相互重叠（尤其是 PDM 下方视图区与底层数据表）；
  2. 联系线标签（如 `<<include>>` / `<<extend>>`、活动图条件、`[在架可借]`）是否相互压字或骑在框边；
  3. 若发现碰撞，直接微调对应符号 `(x, y)` 逻辑坐标（宽松网格步长建议水平 28000–34000、垂直 22000–26000）后重导并复检，直至零重叠。

### 第 5 步：SQL Server 物理建库、实测与 `.mdf` / `.ldf` 交付

若任务要求交付数据库源文件（`.mdf` + `.ldf` / `.log`）或验证可运行性，严格遵循 [references/sqlserver-and-docx.md](references/sqlserver-and-docx.md) 第 1 节：
1. 编写与 PDM 100% 同步的完整建库与初始化测试数据脚本（兼容 SQL Server 2012–2022，防实验室低版本无法附加高版本 `.mdf`）。
2. 在本机 SQL Server 建库并执行全场景验证查询（行数、视图、触发器联动、正常事务、异常规则拦截）。
3. 执行 `CHECKPOINT` → `SET SINGLE_USER WITH ROLLBACK IMMEDIATE` → `sp_detach_db` → 复制 `.mdf` 与 `_log.ldf` 至交付目录 → **重新 `FOR ATTACH` 挂回本机 SQL Server** 方便现场 SSMS 演示。

### 第 6 步：配套 Word 课程设计报告排版与视觉审校

若任务同时要求输出高标准 Word 报告，严格遵循 [references/sqlserver-and-docx.md](references/sqlserver-and-docx.md) 第 2 节中的 OOXML 避坑准则（特别是消除图片/表序前 `keepNext` 黑点、禁用 `updateFields` 弹窗、克隆评分标准尾页时清除断链域与 `w14` 扩展属性），并用本机 `Word.Application` 转 PDF 渲染缩略图逐页验收页数、页眉页脚与版面。

## 捆绑资源导航

- **[scripts/pd_helpers.py](scripts/pd_helpers.py)**：开箱即用的 PowerDesigner 16.5 COM 连接、元类常量、模板绑定保存、原始 IDispatch 调用、坐标定位、DDL 生成与 EMF→300DPI PNG 导出模块（支持直接 `import` 或 `--self-test` 检查本机环境）。
- **[references/com-api-pitfalls.md](references/com-api-pitfalls.md)**：PowerDesigner 16.5 全套 5 模型（BPM/OOM/CDM/LDM/PDM）实测元类 ID、集合/属性速查表、概念数据类型映射与无重叠布局坐标规范。
- **[references/sqlserver-and-docx.md](references/sqlserver-and-docx.md)**：SQL Server `.mdf`/`.ldf` 安全分离交付流水线与 Word 课程设计报告 OOXML 常见故障排查清单。
