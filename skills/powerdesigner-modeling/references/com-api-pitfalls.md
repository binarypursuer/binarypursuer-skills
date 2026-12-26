# PowerDesigner 16.5 COM 自动化接口与防坑速查

## 目录
1. [核心 COM 陷阱与对策](#1-核心-com-陷阱与对策)
2. [概念与物理数据类型映射](#2-概念与物理数据类型映射)
3. [五大模型集合与连线属性速查](#3-五大模型集合与连线属性速查)
4. [防重叠网格坐标与视觉美化经验](#4-防重叠网格坐标与视觉美化经验)

---

## 1. 核心 COM 陷阱与对策

| 陷阱现象 | 根因 | 实测有效对策 |
| :--- | :--- | :--- |
| 脚本在 `CreateModel` / `Close` 处永久挂起 | `InteractiveMode = 1` 或 `2` 触发了后台模态确认框 | 启动后立刻设置 `pd.InteractiveMode = False` |
| 新建模型 `Save()` 后磁盘无文件 | PD 16.5 无 `SaveAs`，未绑定路径的模型 `Save()` 静默返回 | 从 `<HomeDirectory>\ShellNew\pdmodel16.<ext>` 复制模板至目标路径，再 `pd.OpenModel(target_path)` 绑定编辑并 `Save()` |
| 请求路径仅留 1.9 KB 模板壳，真实数据落在无扩展名文件 | PD 16.5 保存时偶发将 `FileName` 规范化为无扩展名 | `Close(False)` 释放句柄后检查同级无扩展名文件，若更大则覆回目标路径并删多余文件与 `.cdb/.ldb/.pdb/.bpb/.oob` 备份 |
| `GenerateDatabase()` / `AttachLinkObject()` / `CompleteLinks()` 报 COM 类型转换错误 | `pywin32` 动态绑定无法为可选 COM 对象参数构造 `VT_EMPTY` | 直接用 `obj._oleobj_.GetIDsOfNames(0, name)` + `ole.Invoke(dispid, 0, pythoncom.DISPATCH_METHOD, False, ...)` |
| `GenerateDatabase()` 生成错位文件名如 `outscript.sql` | `GenerationPathName` 缺少尾部反斜杠 `\` | 强制写成 `out_dir.rstrip("\\/") + "\\"` |
| PDM / LDM 图中表框不显示 `<fk>` 外键列 | 先调用 `diag.AttachObject(tbl)` 后再往表里追加外键列，符号框高未自动重算 | **先创建全部表、基础列、外键列与 Reference Joins，最后再统一 `AttachObject(tbl)` 和 `attach_link_raw(diag, ref)`** |
| 活动图条件文字显示为双括号 `[[逾期]]` | PowerDesigner 活动图自动给 `ConditionAlias` 套 `[...]` | `flow.ConditionAlias = "逾期"`，切勿自己加方括号 |
| `GetAttribute` 误判模型类型 | PD 的 `GetAttribute` 对不存在属性也返回非 `None` | 探测属性存在性一律用 Python 原生 `getattr` / `hasattr` |
| 进程退出时报 `CO_E_NOTINITIALIZED` | 跨线程操作或未在同一套间释放 COM 代理 | 单线程串行操作 PowerDesigner，`CoInitialize()` 与 `CoUninitialize()` 成对收尾 |

---

## 2. 概念与物理数据类型映射

CDM 与 LDM **禁止**使用 SQL 语法（如 `VARCHAR(20)`、`INT`、`DATETIME`），否则 `CheckModel()` 会报未知数据类型错误；必须使用 PowerDesigner 内置概念类型词汇：

| SQL Server 物理类型 | PowerDesigner CDM/LDM 概念类型 | 备注 |
| :--- | :--- | :--- |
| `INT` | `Integer` | 主键在 PDM 中配 `col.Identity = True` |
| `BIGINT` | `Long integer` | 大流水主键 |
| `SMALLINT` | `Short integer` | 年份等短整型 |
| `TINYINT` | `Byte` | 状态枚举（1字节） |
| `BIT` | `Boolean` | 布尔标志 |
| `CHAR(n)` / `NCHAR(n)` | `Characters(n)` | 定长编码/性别 |
| `VARCHAR(n)` / `NVARCHAR(n)` | `Variable characters(n)` | 变长字符串（中文在 SQL Server 用 `NVARCHAR`） |
| `DECIMAL(p,s)` | `Decimal(p,s)` | 金额、费率（禁止用 Float） |
| `DATE` | `Date` | 日期 |
| `DATETIME` / `DATETIME2` | `Date & Time` | 日期时间 |
| `NVARCHAR(MAX)` / `TEXT` | `Text` | 长文本简介 |

---

## 3. 五大模型集合与连线属性速查

### 3.1 业务流程模型 BPM（`.bpm`，默认 ProcessLanguage = `Analysis`）
- **图集合**：`bpm.BusinessProcessDiagrams`（默认已有 1 张 `Item(0)`，多图用 `.CreateNew()`）
- **对象集合**：`OrganizationUnits`、`Resources`、`Processes`（设 `p.OrganizationUnit = ou`）、`ProcessStarts`、`ProcessEnds`、`ProcessDecisions`
- **流程流向**：`fl = bpm.Flows.CreateNew()` → `fl.Object1 = src; fl.Object2 = dst; fl.ConditionAlias = "分支条件"`
- **资源流向**：`rf = bpm.ResourceFlows.CreateNew()` → `rf.Process = proc; rf.Resource = res; rf.ReadAccess / UpdateAccess / CreateAccess = True`

### 3.2 面向对象模型 OOM（`.oom`，默认 ObjectLanguage = `Java`）
同一 `.oom` 文件可共存 4 类 UML 图：`UseCaseDiagrams`、`ClassDiagrams`（模板自带 1 张）、`SequenceDiagrams`、`ActivityDiagrams`。
- **用例图**：
  - `Actors`、`UseCases`
  - 关联：`uca = oom.UseCaseAssociations.CreateNew()` → `uca.Object1 = actor; uca.Object2 = uc`
  - 包含/扩展：`dep = oom.Dependencies.CreateNew()` → `dep.DependentObject = src; dep.InfluentObject = dst; dep.Stereotype = "include"`（或 `"extend"`）
  - 泛化：`gen = oom.Generalizations.CreateNew()` → `gen.ParentObject = parent; gen.ChildObject = child`
- **类图**：
  - `Classes`（`c.Abstract = True` 标抽象类）、`c.Attributes`（`Visibility` 取 `"-"`/`"#"`/`"+"`）、`c.Operations`（`ReturnType`）
  - 关联与组合：`asc = oom.Associations.CreateNew()` → `ClassA`/`ClassB`、`RoleAMultiplicity`/`RoleBMultiplicity`（如 `"1"`、`"0..*"`）、组合设 `asc.RoleAIndicator = "C"`
- **时序图**：
  - 生命线对象：`oom.Objects.CreateNew()`（顶部按固定 `y = 14000`、`x` 间隔 `15000–16000` 排开）
  - 消息：`m = oom.Messages.CreateNew()` → `m.Sender = o1; m.Receiver = o2; m.ControlFlow = "C"`（同步调用）或 `"R"`（虚线返回）；挂载后遍历 `sqd.Symbols` 按消息顺序自上而下均匀设 `y = 9500 - idx * 2400` 避免压线
- **活动图**：
  - `Starts`、`Ends`、`Activities`、`Decisions`
  - 流转：`f = oom.Flows.CreateNew()` → `f.Object1 = o1; f.Object2 = o2; f.ConditionAlias = "条件"`（**不加中括号**）

### 3.3 概念数据模型 CDM（`.cdm`）
- **实体与属性**：`Entities.CreateNew(509178226)` → `ent.Attributes.CreateNew(509178228)`
- **主标识符**：CDM 属性无 `Primary` 布尔生效语义！必须 `ident = ent.Identifiers.CreateNew(509178229)` → `ident.Attributes.Add(attr)` → `ent.PrimaryIdentifier = ident`
- **联系与基数**：`rel = cdm.Relationships.CreateNew(509178231)` → `rel.Entity1 = parent; rel.Entity2 = child; rel.Entity1ToEntity2RoleCardinality = "0,n"; rel.Entity2ToEntity1RoleCardinality = "1,1"; rel.Entity2ToEntity1RoleMandatory = True`

### 3.4 逻辑数据模型 LDM（`.ldm`）
- 与 CDM 接口对称，但 `Relationships.CreateNew(-621676637)` 建立后会自动在子实体生成迁移外键；可通过 `rel.Joins.Item(0).ChildEntityAttribute` 重命名中英文名与设置 `Mandatory`。

### 3.5 物理数据模型 PDM（`.pdm`）
- **切 DBMS**：`pdm.ChangeDBMS("Microsoft SQL Server 2012")`（对应 `sqlsv2012.xdb`，兼容 2012–2022；MySQL 用 `"MySQL 5.0"`）
- **主键与唯一约束**：显式 `pk = tbl.Keys.CreateNew(940288580)` → `pk.ConstraintName = "PK_..."` → `pk.Columns.Add(col)` → `pk.Primary = True`（唯一约束不设 `Primary=True`）
- **外键参照**：先建子表 FK 列，再 `ref = pdm.References.CreateNew(1852601152)` → 设 `ParentTable`/`ChildTable`/`ParentKey`/`ForeignKeyConstraintName` → 清空自动生成的默认 Join 后建精准 `ReferenceJoin(1852601153)` 绑定 `ParentTableColumn` 与 `ChildTableColumn`
- **索引**：`idx = tbl.Indexes.CreateNew(940288578)` → `ic = idx.IndexColumns.CreateNew(940288579)` → `ic.Column = col`（注意集合名是 `IndexColumns` 而非 `Columns`）
- **视图 / 触发器 / 存储过程**：`pdm.Views.CreateNew(1433731648)`（设 `.SQLQuery`）、`tbl.Triggers.CreateNew(-726474941)`（设 `.Text`）、`pdm.Procedures.CreateNew(-726474944)`（设 `.Text`）

---

## 4. 防重叠网格坐标与视觉美化经验

PowerDesigner 原始 `AutoLayout` 在 8+ 实体时会产生大量长折线和标签互压，建议始终**按业务域分栏手工设定逻辑坐标**再调用 `CompleteLinks`：

1. **CDM / LDM / PDM（10–14 实体）**：
   - 采用 4 列 × 3 行宽松网格，水平步长 **32,000–34,000**，垂直步长 **24,000–27,000**；关联最密集的枢纽实体放在中列，避免跨两列长连线穿越中间实体标签。
   - 若右下角实体与左下角实体存在横向连线，将右下角实体纵坐标下错 5,000 单位，让横线从中间实体正下方绕过，彻底消除文字重叠。
   - PDM 视图（Views）统一排成一行放在表区最下方（如 `y = -52000`），与底行数据表留出至少 20,000 逻辑单位净空。
2. **用例图（OOM）**：
   - 左侧参与者 `x = -40000`，主用例 `x = -17000`，`<<include>>`/`<<extend>>` 子用例 `x = +6500`，后台管理用例 `x = +27000`，右侧参与者 `x = +46000`；相邻同侧子用例纵坐标至少拉开 10,000–12,000，避免构造型标签重叠。
3. **BPM / 活动图**：
   - 采用“上行从左到右 + 下行从右到左”的 S 形回环主干，异常分支统一向上或向下弹出并汇入终点，数据资源库置于上下留白区，流程一眼可读。
