# -*- coding: utf-8 -*-
"""Strict package-level validation that catches what verify_docx.py misses:
duplicate core-properties elements, OOXML child ordering, and unknown parts.
"""
import re
import sys
import zipfile
from lxml import etree

W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"

RPR_ORDER = [
    "rStyle", "rFonts", "b", "bCs", "i", "iCs", "caps", "smallCaps", "strike",
    "dstrike", "outline", "shadow", "emboss", "imprint", "noProof", "snapToGrid",
    "vanish", "webHidden", "color", "spacing", "w", "kern", "position", "sz",
    "szCs", "highlight", "u", "effect", "bdr", "shd", "fitText", "vertAlign",
    "rtl", "cs", "em", "lang", "eastAsianLayout", "specVanish", "oMath",
]
PPR_ORDER = [
    "pStyle", "keepNext", "keepLines", "pageBreakBefore", "framePr", "widowControl",
    "numPr", "suppressLineNumbers", "pBdr", "shd", "tabs", "suppressAutoHyphens",
    "kinsoku", "wordWrap", "overflowPunct", "topLinePunct", "autoSpaceDE",
    "autoSpaceDN", "bidi", "adjustRightInd", "snapToGrid", "spacing", "ind",
    "contextualSpacing", "mirrorIndents", "suppressOverlap", "jc", "textDirection",
    "textAlignment", "textboxTightWrap", "outlineLvl", "divId", "cnfStyle", "rPr",
    "sectPr", "pPrChange",
]
SECTPR_ORDER = [
    "headerReference", "footerReference", "footnotePr", "endnotePr", "type", "pgSz",
    "pgMar", "paperSrc", "pgBorders", "lnNumType", "pgNumType", "cols", "formProt",
    "vAlign", "noEndnote", "titlePg", "textDirection", "bidi", "rtlGutter",
    "docGrid", "printerSettings", "sectPrChange",
]

# core.xml / app.xml: these may appear at most once
CORE_SINGLETON = ["title", "subject", "creator", "keywords", "description",
                  "lastModifiedBy", "revision", "category", "contentStatus"]

problems = []


def local(el):
    t = el.tag
    return t.split("}", 1)[1] if isinstance(t, str) and "}" in t else str(t)


def check_order(tree, partname):
    for tag, order in (("rPr", RPR_ORDER), ("pPr", PPR_ORDER), ("sectPr", SECTPR_ORDER)):
        for parent in tree.iter():
            if local(parent) != tag:
                continue
            names = [local(c) for c in parent if isinstance(c.tag, str)]
            idx = [order.index(n) for n in names if n in order]
            unknown = [n for n in names if n not in order]
            if idx != sorted(idx):
                problems.append(f"{partname}: <w:{tag}> child order violation: {names}")
            if unknown:
                problems.append(f"{partname}: <w:{tag}> unknown children: {unknown}")


def main(path):
    z = zipfile.ZipFile(path)

    # 1. zip integrity + XML well-formedness
    bad = z.testzip()
    if bad is not None:
        problems.append(f"zip corrupt member: {bad}")
    for n in z.namelist():
        if n.endswith((".xml", ".rels")):
            try:
                etree.fromstring(z.read(n))
            except Exception as e:
                problems.append(f"{n}: XML not well-formed: {e}")

    # 2. core.xml duplicate singletons (this is what broke Word)
    if "docProps/core.xml" in z.namelist():
        core = z.read("docProps/core.xml").decode("utf-8")
        for name in CORE_SINGLETON:
            cnt = len(re.findall(rf"<(?:dc|cp):{name}\b", core))
            if cnt > 1:
                problems.append(f"docProps/core.xml: <{name}> appears {cnt} times (max 1)")

    # 3. OOXML child ordering in document / footnotes / footer
    for n in z.namelist():
        if re.match(r"word/(document|footnotes|endnotes|footer\d*|header\d*)\.xml$", n):
            check_order(etree.fromstring(z.read(n)), n)

    # 4. footnote id correspondence
    doc = z.read("word/document.xml").decode("utf-8")
    refs = sorted(int(x) for x in re.findall(r'<w:footnoteReference w:id="(\d+)"/>', doc))
    ids = sorted(int(x) for x in re.findall(r'<w:footnote w:id="(\d+)"', z.read("word/footnotes.xml").decode("utf-8")))
    if refs != ids:
        problems.append(f"footnote refs/ids mismatch: refs={len(refs)} ids={len(ids)}")

    print(f"strict check: {path}")
    if problems:
        for p in problems:
            print("  [FAIL]", p)
        print(f"\n结果：{len(problems)} 个问题")
        sys.exit(1)
    print("  [PASS] core.xml 无重复元素")
    print("  [PASS] OOXML 元素顺序全部合规")
    print("  [PASS] 全部 XML 部件格式良好")
    print("  [PASS] 脚注 refs/ids 一一对应 (%d)" % len(refs))
    print("\n结果：0 个问题")
    sys.exit(0)


if __name__ == "__main__":
    main(sys.argv[1])
