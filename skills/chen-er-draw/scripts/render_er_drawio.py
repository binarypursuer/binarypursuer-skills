# -*- coding: utf-8 -*-
"""
直接解析未压缩的 .drawio mxGraphModel XML，通过 Playwright 精确渲染为 2x 高清 PNG。
特性：
- 严格按矩形/菱形/椭圆外轮廓求射线交点，保证连线精准停在图形边界，绝不穿过文字；
- 完整支持 <u>主键下划线</u>、纯黑白学术线条、紧致画布输出。

用法：
  python render_er_drawio.py <input.drawio> <output.png> [--scale 2]
"""
import argparse
import math
import os
import re
import xml.etree.ElementTree as ET
from playwright.sync_api import sync_playwright


def parse_style(style_str: str) -> dict:
    d = {}
    if not style_str:
        return d
    for part in style_str.split(";"):
        part = part.strip()
        if not part:
            continue
        if "=" in part:
            k, v = part.split("=", 1)
            d[k.strip()] = v.strip()
        else:
            d[part] = "1"
    return d


def intersect_shape(cx: float, cy: float, w: float, h: float, tx: float, ty: float, shape_type: str):
    """计算从中心 (cx, cy) 指向目标 (tx, ty) 的射线与形状外轮廓的交点"""
    dx = tx - cx
    dy = ty - cy
    if abs(dx) < 1e-6 and abs(dy) < 1e-6:
        return cx, cy
    rx = w / 2.0
    ry = h / 2.0
    if shape_type == "ellipse":
        scale = 1.0 / math.sqrt((dx / rx) ** 2 + (dy / ry) ** 2)
        return cx + dx * scale, cy + dy * scale
    if shape_type == "rhombus":
        scale = 1.0 / (abs(dx) / rx + abs(dy) / ry)
        return cx + dx * scale, cy + dy * scale
    t_x = rx / abs(dx) if abs(dx) > 1e-6 else 1e9
    t_y = ry / abs(dy) if abs(dy) > 1e-6 else 1e9
    t = min(t_x, t_y)
    return cx + dx * t, cy + dy * t


def render_drawio_to_png(drawio_path: str, out_png: str, scale: float = 2.0) -> None:
    tree = ET.parse(drawio_path)
    root_el = tree.getroot()
    gm = root_el.find(".//mxGraphModel")
    if gm is None:
        raise ValueError("未找到未压缩的 <mxGraphModel> 节点")
    pw = int(gm.get("pageWidth", "1710"))
    ph = int(gm.get("pageHeight", "860"))

    vertices = {}
    edges = []
    for cell in gm.findall(".//mxCell"):
        cid = cell.get("id")
        if cid in ("0", "1"):
            continue
        st = parse_style(cell.get("style", ""))
        val = cell.get("value", "")
        if cell.get("vertex") == "1":
            g = cell.find("mxGeometry")
            x = float(g.get("x", 0))
            y = float(g.get("y", 0))
            w = float(g.get("width", 100))
            h = float(g.get("height", 40))
            if "ellipse" in st:
                stype = "ellipse"
            elif "rhombus" in st:
                stype = "rhombus"
            elif "text" in st:
                stype = "text"
            else:
                stype = "rect"
            vertices[cid] = {
                "id": cid, "val": val, "x": x, "y": y, "w": w, "h": h,
                "cx": x + w / 2.0, "cy": y + h / 2.0, "style": st, "type": stype,
            }
        elif cell.get("edge") == "1":
            edges.append({
                "id": cid, "val": val,
                "src": cell.get("source"), "tgt": cell.get("target"),
                "style": st,
            })

    svg_edges = []
    svg_edge_labels = []
    for e in edges:
        s = vertices.get(e["src"])
        t = vertices.get(e["tgt"])
        if not s or not t:
            continue
        x1, y1 = intersect_shape(s["cx"], s["cy"], s["w"], s["h"], t["cx"], t["cy"], s["type"])
        x2, y2 = intersect_shape(t["cx"], t["cy"], t["w"], t["h"], s["cx"], s["cy"], t["type"])
        st = e["style"]
        sc = st.get("strokeColor", "#000000")
        sw = st.get("strokeWidth", "1.4")
        svg_edges.append(
            f'<line x1="{x1:.1f}" y1="{y1:.1f}" x2="{x2:.1f}" y2="{y2:.1f}" stroke="{sc}" stroke-width="{sw}" />'
        )
        if e["val"]:
            mx = (x1 + x2) / 2.0
            my = (y1 + y2) / 2.0
            fc = st.get("fontColor", "#000000")
            fs = st.get("fontSize", "15")
            fw_e = "bold" if (int(st.get("fontStyle", "0")) & 1) else "normal"
            svg_edge_labels.append(
                f'<rect x="{mx-11:.1f}" y="{my-11:.1f}" width="22" height="22" rx="3" fill="#FFFFFF" />'
                f'<text x="{mx:.1f}" y="{my+5:.1f}" text-anchor="middle" font-family="Times New Roman, serif" '
                f'font-size="{fs}" font-weight="{fw_e}" fill="{fc}">{e["val"]}</text>'
            )

    svg_nodes = []
    for v in vertices.values():
        x, y, w, h, cx, cy = v["x"], v["y"], v["w"], v["h"], v["cx"], v["cy"]
        st = v["style"]
        fill = st.get("fillColor", "#FFFFFF")
        stroke = st.get("strokeColor", "#000000")
        sw = st.get("strokeWidth", "1.4")
        fs = int(st.get("fontSize", "13"))
        fstyle = int(st.get("fontStyle", "0"))
        fw = "bold" if (fstyle & 1) else "normal"
        fc = st.get("fontColor", "#000000")
        ff = st.get("fontFamily", "SimSun")
        font_css = '"Microsoft YaHei", "SimHei", sans-serif' if ff == "SimHei" else '"SimSun", "Microsoft YaHei", serif'

        if v["type"] == "ellipse":
            svg_nodes.append(
                f'<ellipse cx="{cx:.1f}" cy="{cy:.1f}" rx="{w/2:.1f}" ry="{h/2:.1f}" '
                f'fill="{fill}" stroke="{stroke}" stroke-width="{sw}" />'
            )
        elif v["type"] == "rhombus":
            pts = f"{cx:.1f},{y:.1f} {x+w:.1f},{cy:.1f} {cx:.1f},{y+h:.1f} {x:.1f},{cy:.1f}"
            svg_nodes.append(
                f'<polygon points="{pts}" fill="{fill}" stroke="{stroke}" stroke-width="{sw}" />'
            )
        elif v["type"] == "rect":
            rx_r = "8" if st.get("rounded") == "1" else "0"
            svg_nodes.append(
                f'<rect x="{x:.1f}" y="{y:.1f}" width="{w:.1f}" height="{h:.1f}" rx="{rx_r}" '
                f'fill="{fill}" stroke="{stroke}" stroke-width="{sw}" />'
            )

        if v["val"]:
            is_u = "<u>" in v["val"]
            clean_txt = re.sub(r"</?u>", "", v["val"])
            deco = ' text-decoration="underline"' if is_u else ""
            align = st.get("align", "center")
            if align == "left":
                tx, anchor = x + 4, "start"
            elif align == "right":
                tx, anchor = x + w - 4, "end"
            else:
                tx, anchor = cx, "middle"
            ty = cy + fs * 0.36
            svg_nodes.append(
                f'<text x="{tx:.1f}" y="{ty:.1f}" text-anchor="{anchor}" font-family=\'{font_css}\' '
                f'font-size="{fs}" font-weight="{fw}" fill="{fc}"{deco}>{clean_txt}</text>'
            )

    html = f"""<!DOCTYPE html>
<html><head><meta charset="utf-8">
<style>html, body {{ margin: 0; padding: 0; background: #ffffff; }}</style>
</head><body>
<svg xmlns="http://www.w3.org/2000/svg" width="{pw}" height="{ph}" viewBox="0 0 {pw} {ph}">
  <rect x="0" y="0" width="{pw}" height="{ph}" fill="#FFFFFF" />
  {''.join(svg_edges)}
  {''.join(svg_nodes)}
  {''.join(svg_edge_labels)}
</svg>
</body></html>"""

    os.makedirs(os.path.dirname(os.path.abspath(out_png)), exist_ok=True)
    with sync_playwright() as p:
        browser = p.chromium.launch()
        page = browser.new_page(viewport={"width": pw, "height": ph}, device_scale_factor=scale)
        page.set_content(html)
        page.locator("svg").screenshot(path=out_png)
        browser.close()
    print(f"Rendered {drawio_path} -> {out_png} ({pw}x{ph} @{scale}x)")


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description="将 .drawio 陈氏 E-R 图渲染为高清 PNG")
    parser.add_argument("input", help="输入的 .drawio 文件路径")
    parser.add_argument("output", help="输出的 .png 文件路径")
    parser.add_argument("--scale", type=float, default=2.0, help="缩放倍率，默认 2.0")
    args = parser.parse_args()
    render_drawio_to_png(args.input, args.output, args.scale)
