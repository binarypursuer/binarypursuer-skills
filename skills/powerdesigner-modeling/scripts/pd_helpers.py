# -*- coding: utf-8 -*-
"""
PowerDesigner 16.5 COM 自动化实测工具库
封装连接、静默模式、ShellNew 模板文件绑定保存、原始 IDispatch 调用、
坐标定位、原生 DDL 导出及 EMF -> 300-DPI 高清 PNG 渲染。
"""

import os
import shutil
import subprocess
import sys

# --- PowerDesigner 16.5 实测元类 ID (源自 VBScriptConstants.vbs) ---
PD_CDM_MODEL = 509178224
PD_CDM_ENTITY = 509178226
PD_CDM_ENTITY_ATTRIBUTE = 509178228
PD_CDM_IDENTIFIER = 509178229
PD_CDM_RELATIONSHIP = 509178231
PD_CDM_DOMAIN = 509178230

PD_LDM_MODEL = 1598421368
PD_LDM_ENTITY = -664074415
PD_LDM_ENTITY_ATTRIBUTE = -513212376
PD_LDM_IDENTIFIER = 67637410
PD_LDM_RELATIONSHIP = -621676637

PD_PDM_MODEL = -840675807
PD_PDM_TABLE = 940288576
PD_PDM_COLUMN = 940288577
PD_PDM_INDEX = 940288578
PD_PDM_INDEX_COLUMN = 940288579
PD_PDM_KEY = 940288580
PD_PDM_REFERENCE = 1852601152
PD_PDM_REFERENCE_JOIN = 1852601153
PD_PDM_VIEW = 1433731648
PD_PDM_TRIGGER = -726474941
PD_PDM_PROCEDURE = -726474944

PD_BPM_MODEL = 1027358876
PD_OOM_MODEL = 403775584


def find_shellnew_dir(pd=None):
    """自动定位 PowerDesigner 16.5 ShellNew 模板目录"""
    candidates = []
    if pd is not None:
        try:
            home = getattr(pd, "HomeDirectory", "")
            if home:
                candidates.append(os.path.join(home, "ShellNew"))
        except Exception:
            pass
    candidates.extend([
        r"D:\PowerDesigner\PowerDesigner 16.5\ShellNew",
        r"C:\Program Files (x86)\Sybase\PowerDesigner 16\ShellNew",
        r"C:\Program Files\SAP\PowerDesigner 16\ShellNew",
        r"C:\Program Files (x86)\SAP\PowerDesigner 16\ShellNew",
    ])
    for path in candidates:
        if os.path.isdir(path) and os.path.exists(os.path.join(path, "pdmodel16.cdm")):
            return path
    raise FileNotFoundError(f"未找到 PowerDesigner ShellNew 模板目录，已排查: {candidates}")


def connect_pd():
    """连接本机 PowerDesigner 16.5 并强制关闭交互弹窗 (InteractiveMode = False)"""
    import pythoncom
    import win32com.client

    pythoncom.CoInitialize()
    pd = win32com.client.Dispatch("PowerDesigner.Application")
    pd.InteractiveMode = False
    return pd


def open_from_template(pd, ext, target_path, shellnew_dir=None):
    """
    通过复制 ShellNew 模板并 OpenModel 实现文件绑定，规避 PD 16.5 无 SaveAs 的限制。
    ext: 'bpm' | 'oom' | 'cdm' | 'ldm' | 'pdm'
    """
    ext = ext.lower().lstrip(".")
    os.makedirs(os.path.dirname(os.path.abspath(target_path)), exist_ok=True)
    # 清理旧文件与备份文件 (.cdb/.ldb/.pdb/.bpb/.oob)
    for p in (target_path, target_path[:-1] + "b"):
        if os.path.exists(p):
            try:
                os.remove(p)
            except OSError:
                pass
    sdir = shellnew_dir or find_shellnew_dir(pd)
    # 兼容大小写模板文件名 (如 PDModel16.ldm)
    tpl = None
    for fn in os.listdir(sdir):
        if fn.lower() == f"pdmodel16.{ext}":
            tpl = os.path.join(sdir, fn)
            break
    if not tpl:
        raise FileNotFoundError(f"模板目录 {sdir} 中缺少 pdmodel16.{ext}")
    shutil.copyfile(tpl, target_path)
    return pd.OpenModel(target_path)


def safe_save_and_close(model, target_path):
    """保存并关闭模型；自动修正 PD 16.5 偶发写向无扩展名文件的陷阱并清理备份文件"""
    model.Save()
    model.Close(False)
    no_ext = os.path.splitext(target_path)[0]
    if os.path.exists(no_ext) and os.path.isfile(no_ext):
        if os.path.getsize(no_ext) > os.path.getsize(target_path):
            shutil.copyfile(no_ext, target_path)
        try:
            os.remove(no_ext)
        except OSError:
            pass
    bak = target_path[:-1] + "b"
    if os.path.exists(bak):
        try:
            os.remove(bak)
        except OSError:
            pass
    return os.path.getsize(target_path)


def invoke_no_arg(obj, method_name):
    """通过原始 IDispatch 无参调用方法 (适配 GenerateDatabase / CompleteLinks / AutoLayout)"""
    import pythoncom

    ole = obj._oleobj_
    dispid = ole.GetIDsOfNames(0, method_name)
    ole.Invoke(dispid, 0, pythoncom.DISPATCH_METHOD, False)


def attach_link_raw(diagram, link_obj):
    """通过原始 IDispatch 调用 Diagram.AttachLinkObject，绕过 pywin32 可选参数绑定错误"""
    import pythoncom

    ole = diagram._oleobj_
    dispid = ole.GetIDsOfNames(0, "AttachLinkObject")
    try:
        ole.Invoke(dispid, 0, pythoncom.DISPATCH_METHOD, False, link_obj._oleobj_)
    except Exception:
        diagram.AttachLinkObject(link_obj)


def set_symbol_pos(sym, x, y):
    """精确定位图形符号中心点 (PowerDesigner 逻辑单位)"""
    pos = sym.Position
    pos.x = int(x)
    pos.y = int(y)
    sym.Position = pos


def generate_database_ddl(pdm, out_dir, script_name):
    """从 PDM 原生正向工程导出 SQL 脚本（自动确保目录尾部含反斜杠）"""
    os.makedirs(out_dir, exist_ok=True)
    opts = pdm.GetPackageOptions()
    opts.GenerateODBC = False
    opts.GenerationPathName = out_dir.rstrip("\\/") + "\\"
    opts.GenerationScriptName = script_name
    invoke_no_arg(pdm, "GenerateDatabase")
    sql_path = os.path.join(out_dir, script_name)
    if not os.path.exists(sql_path) or os.path.getsize(sql_path) == 0:
        raise RuntimeError(f"GenerateDatabase 未生成有效 SQL 文件: {sql_path}")
    return sql_path


def export_diagram_hires(diagram, out_dir, base_name, scale=2.6, max_side=4400, pad=45):
    """
    先导出 PowerDesigner 矢量 EMF，再通过 Windows GDI+ 渲染为 300-DPI 抗锯齿高清 PNG。
    返回 (emf_path, png_path)。
    """
    os.makedirs(out_dir, exist_ok=True)
    emf_path = os.path.join(out_dir, f"{base_name}.emf")
    png_path = os.path.join(out_dir, f"{base_name}.png")
    diagram.ExportImage(emf_path)

    ps = f"""
Add-Type -AssemblyName System.Drawing
$mf = New-Object System.Drawing.Imaging.Metafile("{emf_path}")
$w = [Math]::Max(900, [int]($mf.Width * {scale}))
$h = [Math]::Max(550, [int]($mf.Height * {scale}))
if ($w -gt {max_side} -or $h -gt {max_side}) {{
    $ratio = [Math]::Min({max_side} / $w, {max_side} / $h)
    $w = [int]($w * $ratio)
    $h = [int]($h * $ratio)
}}
$bmp = New-Object System.Drawing.Bitmap(($w + 2*{pad}), ($h + 2*{pad}))
$bmp.SetResolution(300, 300)
$g = [System.Drawing.Graphics]::FromImage($bmp)
$g.Clear([System.Drawing.Color]::White)
$g.SmoothingMode = [System.Drawing.Drawing2D.SmoothingMode]::HighQuality
$g.InterpolationMode = [System.Drawing.Drawing2D.InterpolationMode]::HighQualityBicubic
$g.TextRenderingHint = [System.Drawing.Text.TextRenderingHint]::AntiAliasGridFit
$g.DrawImage($mf, (New-Object System.Drawing.Rectangle({pad}, {pad}, $w, $h)))
$bmp.Save("{png_path}", [System.Drawing.Imaging.ImageFormat]::Png)
$g.Dispose(); $bmp.Dispose(); $mf.Dispose()
Write-Output "$($w + 2*{pad})x$($h + 2*{pad})"
"""
    res = subprocess.run(["pwsh", "-NoProfile", "-Command", ps], capture_output=True, text=True)
    if res.returncode != 0:
        raise RuntimeError(f"GDI+ EMF->PNG 转换失败: {res.stderr}")
    return emf_path, png_path


def self_test():
    """非破坏性环境自检：验证 PowerDesigner COM 连接、版本与 ShellNew 模板"""
    import pythoncom

    pd = connect_pd()
    try:
        ver = pd.Version
        sdir = find_shellnew_dir(pd)
        tpls = sorted(f for f in os.listdir(sdir) if f.lower().startswith("pdmodel16."))
        print(f"PowerDesigner Version : {ver}")
        print(f"InteractiveMode       : {pd.InteractiveMode}")
        print(f"ShellNew Directory    : {sdir}")
        print(f"Available Templates   : {', '.join(tpls)}")
    finally:
        pythoncom.CoUninitialize()


if __name__ == "__main__":
    if "--self-test" in sys.argv:
        self_test()
    else:
        print("用法: python pd_helpers.py --self-test")
