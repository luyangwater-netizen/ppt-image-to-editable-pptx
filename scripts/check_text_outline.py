#!/usr/bin/env python3
"""只读检查 PPTX 显式文字描边。Python 3.8+，无需安装依赖。

python3 check_text_outline.py input.pptx --slides 1,2
python3 check_text_outline.py input.pptx --slides 4 --json

统计非空文字片段的直接格式，分列默认格式和相关母版风险。未模拟字体替换、
主题色解析或样式继承。退出码 0 表示所选页无显式文字描边，1 表示存在描边
（含页内默认及段尾），2 表示参数或文件错误。母版提示不单独触发失败。
"""
import argparse
import json
import posixpath as path
import sys
from urllib.parse import unquote
from xml.etree import ElementTree as ET
from zipfile import BadZipFile, ZipFile


def local(node):
    return node.tag.rsplit("}", 1)[-1]


def relations(z, part):
    folder, name = path.split(part)
    rels = path.join(folder, "_rels", name + ".rels")
    if rels not in z.namelist():
        return {}
    return {
        e.attrib["Id"]: (e.attrib["Type"].rsplit("/", 1)[-1],
                         path.normpath(path.join(folder, unquote(e.attrib["Target"]))).lstrip("/"))
        for e in ET.fromstring(z.read(rels)) if e.get("TargetMode") != "External"
    }


def visible_line(props):
    line = props.find("{*}ln")
    if line is None or line.find("{*}noFill") is not None or int(line.get("w", 1)) <= 0:
        return False
    fills = [c for c in line if local(c) in {"solidFill", "gradFill", "pattFill"}]
    colors = [c for f in fills for c in f.iter()
              if local(c) in {"srgbClr", "scrgbClr", "schemeClr", "sysClr", "prstClr", "hslClr"}]
    for color in colors:
        alpha = 1.0
        for op in color:
            if local(op) not in {"alpha", "alphaMod", "alphaOff"}:
                continue
            raw = op.attrib["val"]
            value = float(raw[:-1]) / 100 if raw.endswith("%") else float(raw) / 100000
            alpha = {"alpha": value, "alphaMod": alpha * value, "alphaOff": alpha + value}[local(op)]
            alpha = max(0.0, min(1.0, alpha))
        if alpha:
            return True
    return not colors and bool(fills)


def solid_key(props):
    c = props.find("{*}solidFill/*")
    if c is None:
        return None
    return [(local(n), sorted((k, v.upper()) for k, v in n.attrib.items())) for n in c.iter()]


def inspect(root):
    a = ("{http://purl.oclc.org/ooxml/drawingml/main}" if root.tag.startswith("{http://purl.oclc.org/")
         else "{http://schemas.openxmlformats.org/drawingml/2006/main}")
    runs = bold = 0
    hits = []
    for run in root.iter():
        if run.tag not in (a+"r", a+"fld"):
            continue
        text = (run.findtext(a+"t") or "").strip()
        if not text:
            continue
        runs += 1
        props = run.find(a+"rPr")
        if props is None:
            continue
        heavy = props.get("b") in ("1", "true", "on")
        bold += int(heavy)
        if not visible_line(props):
            continue
        line = props.find(a+"ln")
        key = solid_key(line)
        fonts = [f.get("typeface") for tag in ("ea", "latin", "cs")
                 for f in props.findall(a+tag) if f.get("typeface")]
        hits.append(dict(run=runs, text=text, font=" / ".join(dict.fromkeys(fonts)) or None,
                         font_pt=int(props.get("sz"))/100 if "sz" in props.attrib else None,
                         width_pt=round(int(line.get("w"))/12700, 5) if "w" in line.attrib else None,
                         bold=heavy, same_color=bool(key and key == solid_key(props))))
    defaults = sum(visible_line(e) for e in root.iter(a+"defRPr"))
    ends = sum(visible_line(e) for e in root.iter(a+"endParaRPr"))
    return dict(runs=runs, bold=bold, outlined=len(hits),
                same_color=sum(h["same_color"] for h in hits),
                bold_same_color=sum(h["bold"] and h["same_color"] for h in hits),
                defaults=defaults, paragraph_ends=ends, details=hits)


def check(z, selected):
    main = "ppt/presentation.xml"
    presentation = ET.fromstring(z.read(main))
    refs = relations(z, main)
    ids = presentation.findall("./{*}sldIdLst/{*}sldId")
    if not ids or selected and (min(selected) < 1 or max(selected) > len(ids)):
        raise ValueError(f"页码无效，文稿共 {len(ids)} 页")
    slides, risks = [], []
    styles = {main}
    for num, e in enumerate(ids, 1):
        if selected and num not in selected:
            continue
        rid = next((v for k, v in e.attrib.items() if k.endswith("}id")), None)
        kind, part = refs[rid]
        if kind != "slide":
            raise ValueError(f"第 {num} 页的引用无效")
        info = inspect(ET.fromstring(z.read(part)))
        slides.append(dict(slide=num, part=part, **info))
        pending = [part]
        while pending:
            for kind, target in relations(z, pending.pop()).values():
                if kind in ("slideLayout", "slideMaster", "theme", "themeOverride") and target not in styles:
                    styles.add(target)
                    pending.append(target)
    for part in sorted(styles):
        root = presentation if part == main else ET.fromstring(z.read(part))
        counts = {tag: sum(visible_line(p) for p in root.findall(".//{*}"+tag))
                  for tag in ("rPr", "defRPr", "endParaRPr")}
        if any(counts.values()):
            risks.append(dict(part=part, **counts))
    failed = any(s["outlined"] or s["defaults"] or s["paragraph_ends"] for s in slides)
    return dict(status="fail" if failed else "pass", slides=slides, style_risks=risks)


def main():
    parser = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    parser.add_argument("pptx")
    parser.add_argument("--slides", help="按放映顺序指定页码，如 4 或 1,2，默认全部")
    parser.add_argument("--json", action="store_true", help="向标准输出写入含全部描边片段的 JSON")
    args = parser.parse_args()
    try:
        selected = None if args.slides is None else {int(n) for n in args.slides.split(",")}
        with ZipFile(args.pptx) as z:
            result = check(z, selected)
    except (BadZipFile, ET.ParseError, OSError, ValueError, KeyError) as err:
        parser.error(str(err))
    if args.json:
        print(json.dumps(result, ensure_ascii=False, indent=2))
    else:
        for s in result["slides"]:
            print("第{slide}页  文字片段 {runs}  粗体 {bold}  描边 {outlined}  同色 {same_color}"
                  "  粗体且同色 {bold_same_color}  默认描边 {defaults}  段尾描边 {paragraph_ends}".format(**s))
            for h in s["details"][:3]:
                print(f"  #{h['run']} {h['text'][:32]}  {h['font'] or '继承字体'} "
                      f"{h['font_pt'] or '?'} pt  描边 {h['width_pt'] or '?'} pt")
            if s["outlined"] > 3:
                print(f"  另有 {s['outlined'] - 3} 个描边片段，完整列表请用 --json")
        for risk in result["style_risks"]:
            print("  样式风险 {part}  片段 {rPr}  默认 {defRPr}  段尾 {endParaRPr}".format(**risk))
    return int(result["status"] == "fail")


if __name__ == "__main__":
    sys.exit(main())
