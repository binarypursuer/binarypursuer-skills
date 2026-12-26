# Microsoft Access 16.0 COM 自动化避坑速查表

## 目录
1. [新建窗体/报表“另存为”弹窗死锁](#1-新建窗体报表另存为弹窗死锁)
2. [动态 COM 访问 Section 与 gen_py 污染](#2-动态-com-访问-section-与-gen_py-污染)
3. [DAO 建表、有效性规则与参照完整性验证](#3-dao-建表有效性规则与参照完整性验证)
4. [按钮“白底白字隐身”与控件属性陷阱](#4-按钮白底白字隐身与控件属性陷阱)
5. [条件宏、子宏组与 VBA 模块编码陷阱](#5-条件宏子宏组与-vba-模块编码陷阱)
6. [教材例 9-2 / 例 9-3 主控导航窗体实践](#6-教材例-9-2--例-9-3-主控导航窗体实践)
7. [报表分页调校与真机自动化截图要点](#7-报表分页调校与真机自动化截图要点)

---

## 1. 新建窗体/报表“另存为”弹窗死锁

- **踩坑现象**：通过 `app.CreateForm()` / `app.CreateReport()` 创建未命名新对象后，无论 `app.Visible` 是 `True` 还是 `False`，只要调用 `DoCmd.Close(..., acSaveYes)`、`DoCmd.Save()` 或 `SaveAsText()`，Access 中文版均可能弹出模态对话框 `另存为 (窗体名称)` 导致脚本永久挂起。
- **根治方案**：永不对未命名对象走保存流程。改用 `assets/` 中预置的 UTF-16LE 最小骨架文件，直接调用：
  - `open_form_from_template(app, "正式中文窗体名", "min_form_hdr.txt")`（或 `"min_subform.txt"`）
  - `open_report_from_template(app, "正式中文报表名", "min_report_hdr.txt")`
  因对象从导入一刻起就具备正式名称，修改完毕后调用 `DoCmd.Close(acForm/acReport, name, 1)` 100% 静默保存，零弹窗。
- **报表模板节关键字**：在 Access `SaveAsText` / `LoadFromText` 文本格式中，`Begin Report` 内的报表页眉与报表页脚关键字仍写作 `Begin FormHeader` 与 `Begin FormFooter`（不是 `ReportHeader` / `ReportFooter`）。

## 2. 动态 COM 访问 Section 与 gen_py 污染

- **Section 报错 `找不到成员`**：在 `win32com` 晚绑下，`frm.Section(0)` 会按 `DISPATCH_METHOD` 调用而失败，但 Access 的 `Section` 是带参属性。务必使用 `access_helpers.get_section(obj, idx)`（内部以 `pythoncom.DISPATCH_PROPERTYGET` 调用）。
- **gen_py 早绑缓存污染**：若此前调用过 `gencache.EnsureModule` 生成了 Access 类型库缓存，`CreateControl` 返回对象会被早绑成抽象基类 `_Control`，导致赋值 `.Caption` / `.BackColor` 报 `AttributeError`。调用 `clear_gen_py_cache()` 清空 `%TEMP%\gen_py` 即可恢复干净的动态派发。

## 3. DAO 建表、有效性规则与参照完整性验证

- **静默吞错陷阱**：DAO 的 `db.Execute(sql)` 默认不抛异常——即使 INSERT 违反有效性规则或外键参照完整性，也只静默拒绝写入（影响 0 行）。自检违规拦截时**必须传第 2 参数 `dbFailOnError = 128`**：
  ```python
  db.Execute(bad_sql, 128)  # 违反 ValidationRule 或 Relation 时必抛 com_error
  ```
- **多对多中间表防重录**：除自动编号主键外，应为 `(外键1, 外键2)` 创建唯一索引（`idx.Unique = True`），防止同一主单重复录入同一明细项。
- **中文 SQL 语法**：表名/字段名加方括号 `[字段名]`；日期字面量用 `#2026-04-01#`；计算查询中使用 `CCur(...)`、`Round(..., 2)`、`IIf(...)`；营收汇总查询务必过滤 `WHERE [状态] <> "已取消"`，避免作废订单混入营业额。

## 4. 按钮“白底白字隐身”与控件属性陷阱

- **白底白字隐身**：在 Win11 + Office 365 下，设置 `btn.UseTheme = False` 会退回经典 Win32 系统按钮（强制白灰底、忽略 `BackColor`），若同时设 `ForeColor = 白色`，文字会完全隐身。
- **安全解法**：通过 `style_readable_button()` 设置 `UseTheme = True`、全部 `*ThemeColorIndex = -1`、`Gradient = 0`，并采用**淡彩底 + 深色粗体字**（如淡蓝底 `#DAECFB` + 深海蓝字 `#133E62`）。即使放到低版本 Office 退回灰按钮，深色文字依然清晰锐利。
- **复选框无字体属性**：批量为控件设置 `FontName`/`FontSize` 时，必须跳过 `acCheckBox (106)` 与 `acRectangle (101)`，否则触发 `Property 'CreateControl.FontName' can not be set`。

## 5. 条件宏、子宏组与 VBA 模块编码陷阱

- **条件宏引号丢失**：使用 `LoadFromText(4, ...)` 导入 UTF-16LE 宏文本时，`Condition ="..."` 内部的字符串参数**必须用 `\"` 转义**，绝不能用 `""`（`""` 会被解析器剥掉，导致宏设计视图中 `DCount(*,表名,...)` 缺少引号而运行报错）。导入后用 `SaveAsText` 回读校验 `Condition` 行。
  ```text
  Condition ="DCount(\"*\",\"场地预约表\",\"预约状态<>'已取消'\")>0 And MsgBox(\"确认预览？\",36,\"提示\")=6"
  ```
- **Submacro 子宏组（参照教材例 9-4）**：在同一宏文件中使用多个带 `MacroName ="子宏名"` 的 `Begin ... End` 块，Access 宏设计器会自动呈现标准折叠子宏块；窗体按钮 `OnClick` 绑定格式为 `"宏组名.子宏名"`。
- **VBA 模块导入与字符编码**：`LoadFromText(5, 模块名, path)` 可免除 Trust Center “信任对 VBA 工程对象模型的访问”权限报错；中文 Windows 下须以 `gbk` 编码写入，**禁止出现半角 `¥` (`\xa5`)**（GBK 编码会报 `UnicodeEncodeError`，统一用全角 `￥` 或 `元`）。

## 6. 教材例 9-2 / 例 9-3 主控导航窗体实践

- **原生两级 `NavigationControl` 局限**：虽然 `DoCmd.RunCommand(693)` (`acCmdNewObjectNavigationTopLeft`) 可创建水平+左侧垂直原生导航窗体，但 COM 中 `NavigationButton.NavigationParentButton` 为只读，手工正则改 `SaveAsText` 容易破坏内部 `LayoutGroup`/`GroupTable` 导致整页空白；且中文 Access 报表目标前缀容易误识别为 `窗体.`。
- **推荐高稳健方案**：用普通窗体骨架打造融合例 9-2（水平一级栏 + 左侧垂直二级栏）与例 9-3（个人风格按钮与嵌入式工作区 `sub主工作区`）的《系统导航主窗体》，通过精炼 VBA 动态高亮一级/二级按钮并切换 `Me.sub主工作区.SourceObject`（支持 `"窗体.xxx"`、`"查询.xxx"`、`"表.xxx"`），报表与参数查询直接由 `DoCmd.RunMacro` 弹出预览，并将该窗体写入数据库属性 `StartUpForm`。

## 7. 报表分页调校与真机自动化截图要点

- **报表横向单页适配**：设置 `rpt.Printer.Orientation = 2`（横向），宽度控制在 `14800 twips` 以内；用 `export_report_png()` 经 PDF 导出后检查页数，若 `page_count > 1`（常见于总计行掉到第 2 页），收窄 `TopMargin`/`BottomMargin` 至 `320 twips` 并调紧 `Detail.Height`（如 `335 twips`）与各节高度即可完美单页落盘。
- **截图顺序与防遮挡铁律**：
  1. 截屏前调用 `SetCursorPos(12, 12)` 移走光标，防止 Windows 任务栏缩略图或悬停提示入镜；
  2. 用 `SetWindowPos(HWND_TOPMOST -> HWND_NOTOPMOST)` 替代 `SetForegroundWindow` 避免无权限异常；
  3. **`关系` 视图 (`acCmdRelationships = 133`) 必须放在所有截图的最后一步**，否则关系视图占用焦点且关闭时易触发保存提示，导致后续表/查询/窗体报 `命令或操作当前不可用`；
  4. 截取宏设计视图时，`DoCmd.SelectObject(4, 宏名, True)` 后若 `RunCommand(183)` 不可用，可先聚焦主窗体再发送 `Ctrl+Enter` 进入设计视图；
  5. 截取表设计视图展示有效性规则时，打开后按方向下键选中目标字段行，使底部字段属性栏清晰露出 `验证规则` 与 `验证文本`。
