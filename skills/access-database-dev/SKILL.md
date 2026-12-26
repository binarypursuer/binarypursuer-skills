---
name: access-database-dev
description: 基于 Windows 本机 Microsoft Access COM (win32com + DAO) 全链路自动化创建与操作 .accdb 数据库系统，覆盖数据表、主键/索引、有效性规则、参照完整性、多对多拆中间表、选择/计算/参数/分组汇总查询、高对比度业务窗体与双层导航主控界面、分组汇总统计报表与单页调优、条件宏与子宏组、实用 VBA 模块、矢量报表出图及真机高清界面截图。当用户需要创建、编辑或调试 Access (.accdb) 数据库、通过 Python 自动化操作本机 Access、实现导航窗体/条件宏/VBA 或排查 Access COM 故障时触发。
---

# Microsoft Access 全链路自动化开发技能

本技能封装了在 Windows 环境下通过 Python `win32com` + `DAO` 驱动本机 **Microsoft Access**（实测覆盖 Access 16.0 / Office 365）的零弹窗自动化建库与操作工作流。

## 前置核查

开工前执行两项核查：

1. **环境探针**：运行 `python scripts/access_helpers.py --self-test`，确认本机已注册 `Access.Application`、模板资产齐全，且已安装 `pywin32`、`Pillow`、`PyMuPDF (fitz)`。
2. **业务与约束确认**：若用户未明确业务场景、中/英文命名偏好、表数量/记录量要求、加分项（导航窗体、条件宏、VBA）或需植入的个人信息（如学号/姓名），先简短澄清后再动工。

## 标准 4 步自动化构建与验证工作流

### 第 1 步：数据模型与关系落库（DAO）

通过 `app.NewCurrentDatabase(db_path)` + `db = app.CurrentDb()` 构建底层数据结构：
- **表结构与约束**：使用 `CreateTableDef`、`CreateField`、`CreateIndex` 建立主键、唯一索引与多处字段级有效性规则（`ValidationRule` + `ValidationText`，如范围 `>=0 And <=100`、枚举 `"男" Or "女"`、正则模式 `Like "1##########"`）。
- **多对多拆分**：将多对多联系拆为独立中间表，除自增主键外建立 `(外键1, 外键2)` 组合唯一索引防重录。
- **参照完整性**：通过 `db.CreateRelation` 建立外键关系，默认强制实施参照完整性并配置级联更新（`256`），对强依附子明细表可额外开启级联删除（`4096`）。
- **测试数据**：每张表录入充足且真实的测试记录，覆盖正常、边界、取消/异常等状态，支撑后续查询与报表展示。

### 第 2 步：查询、宏、VBA、窗体与报表全量构建

直接复用 [scripts/access_helpers.py](scripts/access_helpers.py) 与 `assets/` 零弹窗模板，关键 COM 避坑细则见 [references/access-com-pitfalls.md](references/access-com-pitfalls.md)：
- **多类型查询**：用 `db.CreateQueryDef` 构建选择查询、带计算字段查询（`IIf`/`Round`/`CCur`）、模糊参数查询（`Like "*" & [提示语：] & "*"`）与分组汇总查询（`GROUP BY` + `Count/Sum/Avg`）；营收类统计查询须过滤作废/已取消记录。
- **零弹窗建窗体与报表**：切勿对未保存的 `CreateForm()` / `CreateReport()` 直接调 `Close(..., acSaveYes)`（会弹“另存为”挂起）。统一调用 `open_form_from_template()` / `open_report_from_template()` 基于 `assets/` UTF-16LE 骨架导入已命名对象后再进设计视图加控件。
- **动态 COM 节访问与按钮配色**：
  - 用 `get_section(obj, idx)` 经 `DISPATCH_PROPERTYGET` 访问窗体/报表各节；若遇 `gen_py` 早绑污染 `_Control`，先调用 `clear_gen_py_cache()`。
  - 全部命令按钮须经 `style_readable_button()` 开启 `UseTheme=True`、清除主题索引并采用“淡彩底 + 深色粗体字”，避免 Win11/Office 365 下按钮变“白底白字”隐身。
  - 批量设字体时跳过 `acCheckBox` 与 `acRectangle`。
- **条件宏、子宏组与 VBA**：
  - 宏经 `load_macro_utf16()` 以 UTF-16LE 导入；`Condition` 内部字符串参数必须写 `\"` 转义并回读校验；多入口交互可按 `Submacro`（`MacroName`）归组。
  - 标准 VBA 模块经 `load_vba_module_gbk()` 以 GBK 导入（绕过 Trust Center 权限限制，自动规避半角 `¥`）；窗体事件通过 `frm.HasModule = True` + `frm.Module.InsertLines` 写入。
- **双层导航主控窗体**：采用“水平一级模块按钮 + 左侧垂直二级菜单 + 右侧嵌入式 `acSubform` + VBA 动态联动 + 宏弹出报表/参数查询”构建稳定主控界面，并经 `set_dao_prop(db, "StartUpForm", ...)` 设为启动自动打开。
- **统计报表**：使用 `CreateGroupLevel` 建分组页眉与组页脚小计，横向布局（`Printer.Orientation = 2`），宽 ≤ `14800 twips`。

### 第 3 步：底层规则与业务逻辑自动断言

在关闭数据库前编写自动化断言校验：
1. 统计各表记录数及全部查询返回行数（参数查询经 `qd.Parameters(0).Value = ...` 赋值测试）。
2. 调用 `app.Eval(...)` 验证自定义 VBA 函数计算结果与手算一致。
3. **传 `dbFailOnError = 128`** 执行违例 SQL（`db.Execute(bad_sql, 128)`），确保有效性规则与参照完整性真正抛出异常并拦截非法写入（不传 `128` 会静默吞错）。

### 第 4 步：矢量报表导出与真机高清截图验收

若需要界面演示、验收或留档截图：
- **统计报表高清出图**：调用 `export_report_png()` 将报表先矢量导出为 PDF 再由 PyMuPDF 220 DPI 转 PNG；若发现总计行跨到第 2 页，紧缩页边距与主体/组节高度使之单页完整呈现。
- **Access 真机截图**：调用 `capture_access_window()`（自动开启 DPI 感知、将鼠标移至 `(12, 12)` 防任务栏预览遮挡、温和置顶截取）；**务必将 `关系` 视图 (`acCmdRelationships = 133`) 排在最后一步截取**，防止关系窗口阻塞后续对象打开。
- **收尾验收**：逐张查看输出图片排查文字截断、按钮隐身或弹窗遮挡，完成后关闭所有 `MSACCESS.EXE` 进程确保无 `.laccdb` 锁文件残留。

## 捆绑资源导航

- **[scripts/access_helpers.py](scripts/access_helpers.py)**：实测可靠的 Access COM 辅助库（零弹窗模板加载、`get_section`、`style_readable_button`、`load_macro_utf16`、`load_vba_module_gbk`、`export_report_png`、`capture_access_window`、`--self-test`）。
- **[references/access-com-pitfalls.md](references/access-com-pitfalls.md)**：Access 16.0 COM、DAO、宏引号转义、VBA 编码、按钮主题、导航窗体与截图的完整避坑速查手册。
- **[assets/](assets/)**：零弹窗 UTF-16LE 窗体/子窗体/报表骨架模板（`min_form_hdr.txt`、`min_subform.txt`、`min_report_hdr.txt`）。
