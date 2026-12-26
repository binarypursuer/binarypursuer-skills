# SQL Server 数据库交付与 Word 报告排版防坑指南

## 目录
1. [SQL Server 物理建库与 .mdf/.ldf 安全导出流水线](#1-sql-server-物理建库与-mdfldf-安全导出流水线)
2. [课程设计 Word 报告（python-docx / OOXML）避坑清单](#2-课程设计-word-报告python-docx--ooxml避坑清单)

---

## 1. SQL Server 物理建库与 `.mdf`/`.ldf` 安全导出流水线

课程设计或实训常要求提交 SQL Server 数据库源文件（`.mdf` 主数据文件 + `.ldf` 事务日志文件，常被口头简称为 `.mdf + .log`）。标准交付必须兼顾**真机附加可用**与**跨版本兼容**：

### 1.1 获取默认数据目录（防多列分隔符拼接 Bug）
用 `sqlcmd` 查询 `InstanceDefaultDataPath` 与 `InstanceDefaultLogPath` 时，**务必分两条单列查询执行**，避免 `-s` 分隔符被空白折叠导致两路径拼成非法路径：
```sql
SET NOCOUNT ON;
SELECT CAST(SERVERPROPERTY('InstanceDefaultDataPath') AS NVARCHAR(400));
```

### 1.2 标准建库 → 灌数 → 实测 → 分离 → 拷贝 → 重挂闭环
1. **洁净重建**：若同名库已存在，先 `ALTER DATABASE [DB] SET SINGLE_USER WITH ROLLBACK IMMEDIATE; DROP DATABASE [DB];`，再用 `CREATE DATABASE [DB] ON PRIMARY (FILENAME='...DB.mdf') LOG ON (FILENAME='...DB_log.ldf')` 显式建库。
2. **UTF-8 脚本执行**：用 `sqlcmd -S . -E -f 65001 -i full_build_and_seed.sql -b` 执行建表、索引、视图、触发器、存储过程与模拟数据，`-b` 保证任一报错即返回非零退出码。
3. **端到端业务实测**：执行 4 类验证并将真实输出记录进报告验收表——各表行数汇总、统计视图查询、正常业务存储过程（验证触发器联动库存/状态）、异常边界拦截（如冻结/欠费/超额事务回滚）。
4. **安全分离与复挂**：
   ```sql
   USE [DB]; CHECKPOINT;
   USE master;
   ALTER DATABASE [DB] SET SINGLE_USER WITH ROLLBACK IMMEDIATE;
   EXEC master.dbo.sp_detach_db @dbname = N'DB', @skipchecks = 'false';
   ```
   复制 `.mdf` 与 `_log.ldf` 至交付目录后，**务必立刻 `CREATE DATABASE [DB] ON (FILENAME=...), (FILENAME=...) FOR ATTACH;` 重新附加回本机 SQL Server**，确保用户在 SSMS 中可直接打开演示。
5. **跨版本双保险**：高版本 SQL Server（如 2022）生成的 `.mdf` 无法直接附加到低版本（如实验室 SQL Server 2012/2016/2019）。始终随附一份不依赖高版本语法的完整 `.sql` 建库+数据脚本（使用标准 `NVARCHAR`、`DATETIME`、`THROW`/`RAISERROR`、`TRY/CATCH`）。

---

## 2. 课程设计 Word 报告（`python-docx` / OOXML）避坑清单

### 2.1 杜绝 Microsoft Word 报“文件可能已经损坏”
直接操作底层 XML 时必须保证：
- **严格元素顺序**：`<w:pPr>`、`<w:tcPr>`、`<w:tblPr>` 子节点须按 OOXML Schema 顺序重排（如 `<w:tcPr>` 中必须 `tcW` → `tcBorders` → `shd` → `tcMar` → `vAlign`），且同一属性（如 `tcW`、`tblBorders`）**绝不能重复插入两个同名节点**。
- **克隆外部模板页（如原格式《评分标准》尾页）**：深拷贝 `src_doc._body._body` 节点前，必须剥离非 `w:` / `xml:` 命名空间的扩展属性（如 `w14:paraId`、`w15:*`、`w16:*`），并移除指向目标文档中不存在的自定义 `<w:pStyle>` / `<w:tblStyle>` 引用，仅保留显式 `rPr`/`spacing`/`ind`/`tblBorders`，即可 100% 还原原版视觉且零损坏警告。

### 2.2 消除 4 个高频 Word 打开/展示瑕疵
1. **图片与表序左侧出现小黑点 `▪`**：
   - 根因：段落设置了 `<w:keepNext/>`（“与下段同页”）或 `<w:keepLines/>` / `<w:pageBreakBefore/>`，在 Word 开启编辑标记时会显示黑色方块。
   - 对策：**图片段落和表题段落均不设 `keep_with_next`**；若某表题恰好落在页尾，微调段前间距（`beforeLines`）使其自然流至下一页顶即可。
2. **双击打开弹出“该文档包含的域可能引用了其他文件。是否更新该文档中的这些域？”**：
   - 根因：在 `word/settings.xml` 写入了 `<w:updateFields w:val="true"/>`，或克隆的原模板中残留外部 `<w:hyperlink>` / 断链域。
   - 对策：**绝不添加 `<w:updateFields w:val="true"/>`**（页脚 `PAGE` 域 Word 原生自动渲染），并在克隆外部页时清除所有 `<w:fldSimple>`、`<w:hyperlink>` 及含 `<w:fldChar>`/`<w:instrText>` 的孤立域，替换回干净纯文本（同时防止原模板中残留断链更新后变成 `错误!超链接引用无效。`）。
3. **中英混排字体与两汉字缩进**：
   - 宋体 + Times New Roman 必须同时设置 `w:ascii="Times New Roman"`、`w:hAnsi="Times New Roman"`、`w:cs="Times New Roman"`、`w:eastAsia="宋体"`。
   - 首行缩进 2 汉字同时设置 `w:firstLineChars="200"` 与 `w:firstLine="480"`（对应小四 12pt）。
4. **独立分节页眉页脚隔离**：
   - 封面（Section 1）、正文（Section 2，设 `<w:pgNumType w:start="1"/>`，页脚 `- 1 -`）、尾页评分标准（Section 3）三节必须全部设 `header.is_linked_to_previous = False`、`footer.is_linked_to_previous = False`，并显式清除 Section 3 页眉下边框（`<w:bottom w:val="none"/>`）。

### 2.3 必做真机视觉验收
脚本生成 `.docx` 后，用本机 `Word.Application` COM 打开转 PDF（不调用 `Fields.Update` 模拟真实用户打开），再以 PyMuPDF (`fitz`) 渲染页面缩略拼图核查：
- 核对总页数（封面 1 页、正文严格落入要求页数区间、尾页不溢出）；
- 核对封面日期是否置底不溢出至第 2 页；
- 核对表内英文表名/字段名列宽是否充裕，避免难看的单词中途折行；
- 核对所有图与图题、表题与表体同页展示。
