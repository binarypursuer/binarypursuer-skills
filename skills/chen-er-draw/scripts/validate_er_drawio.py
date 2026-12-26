# -*- coding: utf-8 -*-
"""
校验陈氏 E-R 图 .drawio XML 结构合法性（适配无标题纯净 E-R 图规范）：
- 检查 <mxfile> / <diagram> / <mxGraphModel> / <root> 结构
- 检查 id="0"、id="1" 顺序与唯一 ID
- 检查每个 vertex 具有 mxGeometry，每个 edge 的 source/target 有效且连线指向合法节点
- 检查包含 <u> 下划线标签的节点均开启了 html=1
"""
import sys
import xml.etree.ElementTree as ET
from pathlib import Path


def validate_er_drawio(path: Path) -> list:
    errors = []
    try:
        tree = ET.parse(path)
    except ET.ParseError as exc:
        return [f"XML 解析失败: {exc}"]

    root = tree.getroot()
    if root.tag != "mxfile":
        return [f"根节点必须为 <mxfile>，实际为 <{root.tag}>"]

    diagrams = root.findall("diagram")
    if not diagrams:
        return ["缺少 <diagram> 节点"]

    for d_idx, diagram in enumerate(diagrams):
        dname = diagram.get("name", f"page-{d_idx}")
        gm = diagram.find("mxGraphModel")
        if gm is None:
            errors.append(f"[{dname}] 缺少未压缩的 <mxGraphModel>")
            continue
        r = gm.find("root")
        if r is None:
            errors.append(f"[{dname}] 缺少 <root>")
            continue

        cells = r.findall("mxCell")
        ids = {}
        for c in cells:
            cid = c.get("id")
            if not cid:
                errors.append(f"[{dname}] 存在缺少 id 的 mxCell")
                continue
            if cid in ids:
                errors.append(f"[{dname}] 重复 id='{cid}'")
            ids[cid] = c

        if len(cells) < 2 or cells[0].get("id") != "0" or cells[1].get("id") != "1":
            errors.append(f"[{dname}] 前两个 mxCell 必须依次为 id='0' 和 id='1'")
        elif cells[1].get("parent") != "0":
            errors.append(f"[{dname}] id='1' 的 parent 必须为 '0'")

        vertex_cnt = 0
        edge_cnt = 0
        pk_cnt = 0
        for c in cells:
            cid = c.get("id", "")
            if cid == "0":
                continue
            parent = c.get("parent")
            if parent not in ids:
                errors.append(f"[{dname}] cell id='{cid}' 引用了不存在的 parent='{parent}'")
            val = c.get("value", "")
            st = c.get("style", "")
            if "<u>" in val:
                pk_cnt += 1
                if "html=1" not in st:
                    errors.append(f"[{dname}] 主键节点 id='{cid}' 使用了 <u> 但 style 缺少 html=1")
            if c.get("vertex") == "1":
                vertex_cnt += 1
                if c.find("mxGeometry") is None:
                    errors.append(f"[{dname}] 节点 id='{cid}' 缺少 <mxGeometry>")
            if c.get("edge") == "1":
                edge_cnt += 1
                src, tgt = c.get("source"), c.get("target")
                if src not in ids:
                    errors.append(f"[{dname}] 连线 id='{cid}' 的 source='{src}' 不存在")
                if tgt not in ids:
                    errors.append(f"[{dname}] 连线 id='{cid}' 的 target='{tgt}' 不存在")

        print(f"  [{dname}] vertices={vertex_cnt}, edges={edge_cnt}, underlined_pk={pk_cnt}")

    return errors


if __name__ == "__main__":
    if len(sys.argv) < 2:
        print("用法: python validate_er_drawio.py <file.drawio>")
        sys.exit(1)
    p = Path(sys.argv[1])
    errs = validate_er_drawio(p)
    if errs:
        for e in errs:
            print("  ERROR:", e)
        sys.exit(1)
    print(f"PASS — {p.name} 结构校验通过！")
