#!/usr/bin/env python3
"""只读检查 PowerPoint 导出 PDF 的文字层。按 PDF 页码计数，第一页为 1。

示例  python3 check_rendered_fonts.py slides.pdf --slides 1,2 --expected "Microsoft YaHei"
退出码  0 完成，1 字体不符或无法验证，2 参数或读取错误。
"""
import argparse
import re
import unicodedata
from collections import Counter

import pdfplumber


def clean_name(name):
    return re.sub(r"^(?:[A-Z]{6}\+)+", "", name or "") or "（未知字体）"


def family(name):
    key = re.sub(r"[\s_.-]", "", clean_name(name).casefold())
    key = re.sub(r"(?:semibold|demibold|extrabold|bold|regular|medium|light|italic|oblique)+$", "", key)
    return {
        "msyh": "microsoftyahei", "msyhbd": "microsoftyahei",
        "msyhl": "microsoftyahei", "微软雅黑": "microsoftyahei",
        "微軟雅黑": "microsoftyahei", "msyhui": "microsoftyaheiui",
    }.get(key, key)


def slide_numbers(value):
    try:
        pages = list(dict.fromkeys(int(item) for item in value.split(",")))
        if min(pages) < 1:
            raise ValueError
    except ValueError:
        raise argparse.ArgumentTypeError("请提供逗号分隔的正整数页码") from None
    return pages


def check_page(page, expected):
    counts = {"汉字": Counter(), "拉丁字母": Counter(), "数字": Counter()}
    bad = set()
    undecoded = 0
    for glyph in page.chars:
        font = clean_name(glyph.get("fontname"))
        text = glyph.get("text") or ""
        if not text or re.fullmatch(r"\(cid:\d+\)", text) or "\ufffd" in text:
            undecoded += 1
            continue
        for char in text:
            name = unicodedata.name(char, "")
            if name.startswith(("CJK UNIFIED IDEOGRAPH-", "CJK COMPATIBILITY IDEOGRAPH-")):
                group = "汉字"
            elif char.isalpha() and "LATIN" in name:
                group = "拉丁字母"
            elif char.isdecimal():
                group = "数字"
            else:
                continue
            counts[group][font] += 1
            if expected and family(font) not in expected:
                bad.add(font)
    print(f"第 {page.page_number} 页")
    for label, counter in counts.items():
        items = "，".join(f"{font} × {n}" for font, n in counter.most_common())
        print(f"  {label} {sum(counter.values())}  {items}".rstrip())
    if bad:
        print("  警告  以下字体不在预期范围内  " + "，".join(sorted(bad)))
    if undecoded:
        print(f"  警告  有 {undecoded} 个字符无法解码，无法验证其字体")
    if not any(counts.values()):
        print("  警告  未检出可识别的汉字、拉丁字母或数字，无法验证字体")
        return True
    return bool(bad or undecoded)


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("pdf", help="PowerPoint 导出的 PDF 文件")
    parser.add_argument("--slides", type=slide_numbers, help="例如 1,2，默认检查所有页")
    parser.add_argument("--expected", action="append", default=[], help="允许的字体家族，可重复传入")
    args = parser.parse_args()
    expected = {family(font) for font in args.expected}
    if args.expected:
        print("预期字体  " + "，".join(args.expected))
    warning = False
    try:
        with pdfplumber.open(args.pdf) as doc:
            total = len(doc.pages)
            if not total:
                print("未检出页面，无法验证字体")
                return 1
            pages = args.slides or range(1, total + 1)
            if max(pages) > total:
                parser.error(f"页码超出范围，PDF 共有 {total} 页")
            for number in pages:
                warning |= check_page(doc.pages[number - 1], expected)
    except Exception as exc:
        parser.error(f"读取 PDF 失败  {exc}")
    return int(warning)


if __name__ == "__main__":
    raise SystemExit(main())
