# -*- coding: utf-8 -*-
"""
Microsoft Access 16.0+ COM 自动化可靠工具库 (Windows)
封装零弹窗骨架建窗体/报表、DISPATCH_PROPERTYGET 节访问、高对比跨版本按钮样式、
UTF-16 条件宏/子宏导入、GBK VBA 模块导入、矢量报表出图与真机高清截图。

用法：
  python access_helpers.py --self-test   # 检查本机 Access COM 与依赖环境
"""
import argparse
import ctypes
import os
import shutil
import sys
import time

try:
    import pythoncom
    import win32com.client
except ImportError:
    pythoncom = None
    win32com = None

ASSETS_DIR = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "assets")

# DAO 常用字段类型与关系常量
DB_BOOLEAN = 1
DB_INTEGER = 3
DB_LONG = 4
DB_CURRENCY = 5
DB_SINGLE = 6
DB_DATE = 8
DB_TEXT = 10
DB_AUTOINCR = 16
DB_FAIL_ON_ERROR = 128
DB_REL_UPDATE_CASCADE = 256
DB_REL_DELETE_CASCADE = 4096

# Access 对象类型与节常量
AC_TABLE = 0
AC_QUERY = 1
AC_FORM = 2
AC_REPORT = 3
AC_MACRO = 4
AC_MODULE = 5

AC_DETAIL = 0
AC_HEADER = 1
AC_FOOTER = 2
AC_PAGE_HEADER = 3
AC_PAGE_FOOTER = 4
AC_GROUP1_HEADER = 5
AC_GROUP1_FOOTER = 6

# Access 常用控件类型
AC_LABEL = 100
AC_RECTANGLE = 101
AC_LINE = 102
AC_COMMAND_BUTTON = 104
AC_CHECKBOX = 106
AC_TEXTBOX = 109
AC_COMBOBOX = 111
AC_SUBFORM = 112
AC_TABCTL = 123


def rgb(r: int, g: int, b: int) -> int:
    """将 RGB 转换为 Access 使用的 BGR 整数值"""
    return r + (g << 8) + (b << 16)


# 跨 Office 版本高对比安全配色（浅色底 + 深色粗体字，杜绝 Win11/老版 Office 白底白字）
PALETTE_BTN_BLUE = (rgb(218, 236, 251), rgb(19, 62, 98), rgb(127, 179, 213))
PALETTE_BTN_GREEN = (rgb(209, 242, 235), rgb(11, 83, 69), rgb(118, 215, 196))
PALETTE_BTN_GOLD = (rgb(254, 245, 212), rgb(125, 80, 12), rgb(245, 198, 95))
PALETTE_BTN_RED = (rgb(250, 219, 216), rgb(146, 43, 33), rgb(230, 176, 170))
PALETTE_BTN_GRAY = (rgb(235, 239, 242), rgb(52, 73, 94), rgb(189, 195, 199))


def clear_gen_py_cache() -> None:
    """清理 win32com gen_py 早绑缓存，防止 _Control 抽象基类拒绝动态设置子类属性"""
    import win32com
    gen_path = getattr(win32com, "__gen_path__", None)
    if gen_path and os.path.isdir(gen_path):
        shutil.rmtree(gen_path, ignore_errors=True)


def get_section(obj, section_idx: int):
    """通过 COM DISPATCH_PROPERTYGET 安全获取 Access 窗体或报表的 Section(idx)"""
    dispid = obj._oleobj_.GetIDsOfNames("Section")
    res = obj._oleobj_.Invoke(dispid, 0, pythoncom.DISPATCH_PROPERTYGET, True, section_idx)
    return win32com.client.Dispatch(res)


def set_dao_prop(obj, name: str, value, prop_type: int = DB_TEXT) -> None:
    """设置或创建 DAO 对象属性（如 Format、AppTitle、StartUpForm）"""
    try:
        obj.Properties(name).Value = value
    except Exception:
        p = obj.CreateProperty(name, prop_type, value)
        obj.Properties.Append(p)


def open_form_from_template(app, form_name: str, template_file: str = "min_form_hdr.txt"):
    """使用预命名 UTF-16 骨架零弹窗创建窗体并进入设计视图（避免 CreateForm 弹另存为框）"""
    tpl_path = os.path.join(ASSETS_DIR, template_file)
    if not os.path.exists(tpl_path):
        raise FileNotFoundError(f"缺少窗体模板文件: {tpl_path}")
    app.LoadFromText(AC_FORM, form_name, tpl_path)
    app.DoCmd.OpenForm(form_name, 1)  # acDesign = 1
    return app.Forms(form_name)


def open_report_from_template(app, report_name: str, template_file: str = "min_report_hdr.txt"):
    """使用预命名 UTF-16 骨架零弹窗创建报表并进入设计视图"""
    tpl_path = os.path.join(ASSETS_DIR, template_file)
    if not os.path.exists(tpl_path):
        raise FileNotFoundError(f"缺少报表模板文件: {tpl_path}")
    app.LoadFromText(AC_REPORT, report_name, tpl_path)
    app.DoCmd.OpenReport(report_name, 1)  # acDesign = 1
    return app.Reports(report_name)


def style_readable_button(btn, palette=PALETTE_BTN_BLUE, hover_bg=None) -> None:
    """
    为 Access 命令按钮应用跨版本高可读配色：
    保持 UseTheme=True 并把各 *ThemeColorIndex 设为 -1、Gradient=0，
    避免 UseTheme=False 退回无背景色 Win32 系统按钮导致白字隐身。
    """
    bg, fg, bd = palette
    if hover_bg is None:
        hover_bg = rgb(195, 224, 247)
    for prop, val in [
        ("UseTheme", True),
        ("BackThemeColorIndex", -1),
        ("ForeThemeColorIndex", -1),
        ("BorderThemeColorIndex", -1),
        ("HoverThemeColorIndex", -1),
        ("HoverForeThemeColorIndex", -1),
        ("PressedThemeColorIndex", -1),
        ("PressedForeThemeColorIndex", -1),
        ("Gradient", 0),
        ("BackColor", bg),
        ("ForeColor", fg),
        ("BorderColor", bd),
        ("HoverColor", hover_bg),
        ("HoverForeColor", fg),
        ("PressedColor", hover_bg),
        ("PressedForeColor", fg),
        ("FontBold", True),
        ("BorderStyle", 1),
    ]:
        try:
            setattr(btn, prop, val)
        except Exception:
            pass


def load_macro_utf16(app, macro_name: str, content: str, scratch_dir: str) -> str:
    """
    以 UTF-16LE 写入并导入 Access 宏，随后 SaveAsText 回读返回校验文本。
    注意：Condition 字符串内部的双引号必须写成 \\\" 转义，切勿写 ""（会被剥离）。
    """
    os.makedirs(scratch_dir, exist_ok=True)
    mp = os.path.join(scratch_dir, f"macro_{macro_name}.txt")
    with open(mp, "w", encoding="utf-16") as f:
        f.write(content)
    app.LoadFromText(AC_MACRO, macro_name, mp)
    chk = os.path.join(scratch_dir, f"chk_macro_{macro_name}.txt")
    app.SaveAsText(AC_MACRO, macro_name, chk)
    return open(chk, "rb").read().decode("utf-16")


def load_vba_module_gbk(app, module_name: str, code: str, scratch_dir: str) -> None:
    """
    以 GBK 编码经 LoadFromText 导入标准 VBA 模块（绕过 Trust Center VBAOM 权限限制）。
    自动将不兼容 GBK 的半角人民币符号 ¥ 替换为全角 ￥。
    """
    os.makedirs(scratch_dir, exist_ok=True)
    safe_code = code.replace("¥", "￥")
    mp = os.path.join(scratch_dir, f"mod_{module_name}.txt")
    with open(mp, "w", encoding="gbk") as f:
        f.write(safe_code)
    app.LoadFromText(AC_MODULE, module_name, mp)


def export_report_png(app, report_name: str, out_png: str, scratch_dir: str, dpi: int = 220) -> int:
    """将 Access 报表矢量导出为 PDF 后渲染为高清晰度 PNG，返回报表总页数"""
    import fitz

    os.makedirs(scratch_dir, exist_ok=True)
    os.makedirs(os.path.dirname(os.path.abspath(out_png)), exist_ok=True)
    pdf_path = os.path.join(scratch_dir, f"{report_name}.pdf")
    if os.path.exists(pdf_path):
        os.remove(pdf_path)
    app.DoCmd.OutputTo(AC_REPORT, report_name, "PDF Format (*.pdf)", pdf_path, False)
    doc = fitz.open(pdf_path)
    page_count = len(doc)
    doc[0].get_pixmap(dpi=dpi).save(out_png)
    doc.close()
    return page_count


def enable_dpi_awareness() -> None:
    """开启高分屏 DPI 感知，防止截图坐标偏移或模糊"""
    try:
        ctypes.windll.shcore.SetProcessDpiAwareness(2)
    except Exception:
        try:
            ctypes.windll.user32.SetProcessDPIAware()
        except Exception:
            pass


def capture_access_window(out_png: str, wait: float = 0.9, trim_shadow: int = 8) -> bool:
    """
    安全置顶并截取当前可见 Access 主窗口 (OMain)：
    - 截屏前将鼠标停泊至 (12, 12)，杜绝任务栏缩略图或悬停提示入镜；
    - 使用 HWND_TOPMOST/NOTOPMOST 置顶，避免 SetForegroundWindow 抛出权限异常。
    """
    import win32con
    import win32gui
    from PIL import ImageGrab

    enable_dpi_awareness()
    try:
        ctypes.windll.user32.SetCursorPos(12, 12)
    except Exception:
        pass
    time.sleep(wait)

    hwnds = []
    win32gui.EnumWindows(
        lambda h, _: hwnds.append(h) if win32gui.IsWindowVisible(h) and win32gui.GetClassName(h) == "OMain" else None,
        None,
    )
    if not hwnds:
        return False
    hwnd = hwnds[0]
    try:
        win32gui.ShowWindow(hwnd, win32con.SW_MAXIMIZE)
        win32gui.SetWindowPos(hwnd, win32con.HWND_TOPMOST, 0, 0, 0, 0, win32con.SWP_NOMOVE | win32con.SWP_NOSIZE)
        win32gui.SetWindowPos(hwnd, win32con.HWND_NOTOPMOST, 0, 0, 0, 0, win32con.SWP_NOMOVE | win32con.SWP_NOSIZE)
    except Exception:
        pass
    try:
        ctypes.windll.user32.SetCursorPos(12, 12)
    except Exception:
        pass
    time.sleep(0.35)
    left, top, right, bottom = win32gui.GetWindowRect(hwnd)
    bbox = (max(0, left + trim_shadow), max(0, top + trim_shadow), right - trim_shadow, bottom - trim_shadow)
    os.makedirs(os.path.dirname(os.path.abspath(out_png)), exist_ok=True)
    ImageGrab.grab(bbox=bbox, all_screens=True).save(out_png)
    return True


def self_test() -> int:
    print("=== access-database-dev 环境自检 ===")
    ok = True
    for tpl in ("min_form_hdr.txt", "min_subform.txt", "min_report_hdr.txt"):
        p = os.path.join(ASSETS_DIR, tpl)
        exists = os.path.exists(p)
        print(f"  [asset] {tpl}: {'OK' if exists else 'MISSING'}")
        ok = ok and exists

    for mod_name in ("win32com.client", "pythoncom", "win32gui", "PIL", "fitz"):
        try:
            __import__(mod_name)
            print(f"  [py]    {mod_name}: OK")
        except Exception as e:
            print(f"  [py]    {mod_name}: MISSING ({e})")
            ok = False

    if win32com is not None:
        try:
            app = win32com.client.Dispatch("Access.Application")
            ver = app.Version
            app.Quit()
            print(f"  [COM]   Access.Application: OK (Version {ver})")
        except Exception as e:
            print(f"  [COM]   Access.Application: ERR ({e})")
            ok = False
    print("自检结果:", "PASS" if ok else "FAIL")
    return 0 if ok else 1


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description="Access 自动化工具库与环境探针")
    parser.add_argument("--self-test", action="store_true", help="检查本机 Access COM 与依赖环境")
    args = parser.parse_args()
    if args.self_test:
        sys.exit(self_test())
