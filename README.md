# binarypursuer-skills

面向 AI 编程助手（支持 [skills.sh](https://skills.sh) / Claude Code / Antigravity / Cursor / Codex 等）的数据库建模与桌面自动化技能集合。

## 包含技能

| 技能名称 | 说明 |
| :--- | :--- |
| `chen-er-draw` | 使用 draw.io (`.drawio`) 绘制标准陈氏（Chen）概念 E-R 图并渲染高清 PNG（纯白底黑线学术教材风格、主键下划线、零连线穿椭圆） |
| `powerdesigner-modeling` | 基于 Windows 本机 PowerDesigner 16.5 COM 自动化完成全链路建模（BPM / OOM / CDM / LDM / PDM）、300-DPI 矢量出图、正向工程 DDL 与 SQL Server 建库 |
| `access-database-dev` | 基于 Windows 本机 Microsoft Access COM (`win32com` + DAO) 全链路自动化创建与操作 `.accdb` 数据库、窗体、报表、条件宏、VBA 及高清截图 |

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
