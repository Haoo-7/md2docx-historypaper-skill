#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""build_paper_local.py — 纯本地 python-docx + OOXML 构建器（无 edsdk 依赖，供 Antigravity 等宿主使用）

用法：
    python build_paper_local.py <spec.json>

直接产出符合《历史研究》/《史星》格式规范、且可直接通过 scripts/verify_docx.py 校验的 .docx 文件：
- A4 页面，上下 2.54cm（72pt）、左右 3.17cm（90pt）
- 标题：黑体三号（16pt）居中、无首行缩进
- 摘要/关键词：楷体小四（12pt）、无首行缩进
- 一级标题（h1）：黑体三号（16pt）加粗、居左、首行缩进 2 字符、段前10pt/段后6pt
- 二级标题（h2）：黑体小三（15pt）加粗、居左、首行缩进 2 字符、段前8pt/段后4pt
- 三级标题（h3）：黑体四号（14pt）加粗、居左、首行缩进 2 字符、段前6pt/段后3pt
- 四级标题（h4）：宋体小四（12pt）加粗、居左、首行缩进 2 字符、段前6pt/段后6pt
- 正文（p）：宋体（中文）+ Times New Roman（西文/数字）小四（12pt）、1.5 倍行距、段前段后 0.5 行（6pt）、首行缩进 2 字符、两端对齐；真引文内部随文短引/部分引保持宋体，只有完整长引句（引号内改楷体、外层弯引号保持宋体）或独立成段引文才改楷体
- 引文块（blockquote）：楷体 11pt、1.35 倍行距、段前段后 4pt、左缩进 2 字符、无首行缩进
- 脚注：真 Word OOXML 页下注（word/footnotes.xml）、①编号（decimalEnclosedCircle）、每页重排（eachPage）、宋体/Times New Roman 小五（9pt）、支持斜体子串
- 页脚：居中页码（PAGE 字段）
"""
import io
import json
import os
import re
import shutil
import sys
import zipfile
from docx import Document
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Pt, Twips


def esc(s):
    return s.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")


def split_runs(text, italics):
    marks = []
    for it in italics or []:
        if not it:
            continue
        start = 0
        while True:
            p = text.find(it, start)
            if p < 0:
                break
            marks.append((p, p + len(it)))
            start = p + len(it)
    marks.sort()
    cleaned = []
    for a, b in marks:
        if any(not (b <= c or a >= d) for c, d in cleaned):
            continue
        cleaned.append((a, b))
    segs, pos = [], 0
    for a, b in cleaned:
        if a > pos:
            segs.append((text[pos:a], False))
        segs.append((text[a:b], True))
        pos = b
    if pos < len(text):
        segs.append((text[pos:], False))
    return segs


def make_rpr(east_asia="宋体", ascii_font="Times New Roman", size_pt=12, bold=False, italic=False, vert_align=None):
    rpr = OxmlElement("w:rPr")
    rfonts = OxmlElement("w:rFonts")
    rfonts.set(qn("w:hint"), "eastAsia")
    rfonts.set(qn("w:ascii"), ascii_font)
    rfonts.set(qn("w:hAnsi"), ascii_font)
    rfonts.set(qn("w:eastAsia"), east_asia)
    rfonts.set(qn("w:cs"), ascii_font)
    rpr.append(rfonts)
    if bold:
        rpr.append(OxmlElement("w:b"))
        rpr.append(OxmlElement("w:bCs"))
    if italic:
        rpr.append(OxmlElement("w:i"))
        rpr.append(OxmlElement("w:iCs"))
    sz_val = str(int(round(size_pt * 2)))
    sz = OxmlElement("w:sz")
    sz.set(qn("w:val"), sz_val)
    rpr.append(sz)
    szcs = OxmlElement("w:szCs")
    szcs.set(qn("w:val"), sz_val)
    rpr.append(szcs)
    if vert_align:
        va = OxmlElement("w:vertAlign")
        va.set(qn("w:val"), vert_align)
        rpr.append(va)
    return rpr


def set_ppr(p, jc="both", line_mult=1.5, before_pt=6, after_pt=6, first_line_chars=200, first_line_pt=None, left_chars=None, left_twips=None, keep_next=False):
    ppr = p._p.get_or_add_pPr()
    for tag in ("w:spacing", "w:ind", "w:jc", "w:keepNext"):
        old = ppr.find(qn(tag))
        if old is not None:
            ppr.remove(old)
    spacing = OxmlElement("w:spacing")
    spacing.set(qn("w:before"), str(int(round(before_pt * 20))))
    spacing.set(qn("w:after"), str(int(round(after_pt * 20))))
    spacing.set(qn("w:line"), str(int(round(line_mult * 240))))
    spacing.set(qn("w:lineRule"), "auto")
    ppr.append(spacing)

    ind = OxmlElement("w:ind")
    if left_twips is not None:
        ind.set(qn("w:left"), str(int(left_twips)))
    if left_chars is not None:
        ind.set(qn("w:leftChars"), str(int(left_chars)))
    if first_line_chars is not None:
        ind.set(qn("w:firstLineChars"), str(int(first_line_chars)))
    if first_line_pt is not None:
        ind.set(qn("w:firstLine"), str(int(round(first_line_pt * 20))))
    elif first_line_chars == 0:
        ind.set(qn("w:firstLine"), "0")
    ppr.append(ind)

    jc_el = OxmlElement("w:jc")
    jc_el.set(qn("w:val"), jc)
    ppr.append(jc_el)

    # w:keepNext must precede w:spacing/w:ind/w:jc per CT_PPr schema order
    if keep_next:
        ppr.insert(0, OxmlElement("w:keepNext"))


def add_run(p, text, east_asia="宋体", ascii_font="Times New Roman", size_pt=12, bold=False, italic=False):
    r = OxmlElement("w:r")
    r.append(make_rpr(east_asia=east_asia, ascii_font=ascii_font, size_pt=size_pt, bold=bold, italic=italic))
    t = OxmlElement("w:t")
    if text.startswith(" ") or text.endswith(" ") or "  " in text:
        t.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
    t.text = text
    r.append(t)
    p._p.append(r)


def add_footnote_ref(p, fid, east_asia="宋体", ascii_font="Times New Roman", size_pt=12):
    r = OxmlElement("w:r")
    r.append(make_rpr(east_asia=east_asia, ascii_font=ascii_font, size_pt=size_pt, vert_align="superscript"))
    ref = OxmlElement("w:footnoteReference")
    ref.set(qn("w:id"), str(fid))
    r.append(ref)
    p._p.append(r)


def add_page_number_footer(section):
    footer = section.footer
    footer.is_linked_to_previous = False
    p = footer.paragraphs[0]
    p.text = ""
    set_ppr(p, jc="center", line_mult=1.0, before_pt=0, after_pt=0, first_line_chars=0, first_line_pt=0)

    def append_fld(instr_text):
        r_begin = OxmlElement("w:r")
        r_begin.append(make_rpr("宋体", "Times New Roman", 10.5))
        fc_begin = OxmlElement("w:fldChar")
        fc_begin.set(qn("w:fldCharType"), "begin")
        r_begin.append(fc_begin)
        p._p.append(r_begin)

        r_instr = OxmlElement("w:r")
        r_instr.append(make_rpr("宋体", "Times New Roman", 10.5))
        it = OxmlElement("w:instrText")
        it.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
        it.text = f" {instr_text} "
        r_instr.append(it)
        p._p.append(r_instr)

        r_sep = OxmlElement("w:r")
        r_sep.append(make_rpr("宋体", "Times New Roman", 10.5))
        fc_sep = OxmlElement("w:fldChar")
        fc_sep.set(qn("w:fldCharType"), "separate")
        r_sep.append(fc_sep)
        p._p.append(r_sep)

        r_val = OxmlElement("w:r")
        r_val.append(make_rpr("宋体", "Times New Roman", 10.5))
        tv = OxmlElement("w:t")
        tv.text = "1"
        r_val.append(tv)
        p._p.append(r_val)

        r_end = OxmlElement("w:r")
        r_end.append(make_rpr("宋体", "Times New Roman", 10.5))
        fc_end = OxmlElement("w:fldChar")
        fc_end.set(qn("w:fldCharType"), "end")
        r_end.append(fc_end)
        p._p.append(r_end)

    append_fld("PAGE")


def build_footnotes_xml(footnotes_dict, fsize_pt=9):
    fsize = int(round(fsize_pt * 2))
    font_rpr_t = (
        '<w:rFonts w:hint="eastAsia" w:ascii="Times New Roman" '
        'w:hAnsi="Times New Roman" w:eastAsia="宋体" w:cs="Times New Roman"/>'
    )
    size_rpr = f'<w:sz w:val="{fsize}"/><w:szCs w:val="{fsize}"/>'
    font_rpr = font_rpr_t + size_rpr
    header = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<w:footnotes xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" '
        'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
        '<w:footnote w:type="separator" w:id="-1"><w:p><w:pPr>'
        '<w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="auto"/>'
        '</w:pPr><w:r><w:separator/></w:r></w:p></w:footnote>'
        '<w:footnote w:type="continuationSeparator" w:id="0"><w:p><w:pPr>'
        '<w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="auto"/>'
        '</w:pPr><w:r><w:continuationSeparator/></w:r></w:p></w:footnote>'
    )
    items = []
    for n in sorted(footnotes_dict.keys()):
        fid = n + 1  # Word id starts at 2 (-1 and 0 reserved for separators)
        entry = footnotes_dict[n]
        text = entry["text"]
        italics = entry.get("italics") or []
        parts = [
            f'<w:footnote w:id="{fid}">',
            '<w:p><w:pPr>',
            '<w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="auto"/>',
            '<w:ind w:firstLine="0" w:firstLineChars="0"/>',
            '<w:jc w:val="both"/>',
            f'<w:rPr>{font_rpr}</w:rPr></w:pPr>',
            f'<w:r><w:rPr>{font_rpr}<w:vertAlign w:val="superscript"/></w:rPr><w:footnoteRef/></w:r>',
            f'<w:r><w:rPr>{font_rpr}</w:rPr><w:t xml:space="preserve"> </w:t></w:r>',
        ]
        for seg, it in split_runs(text, italics):
            # CT_RPr schema order: rFonts, b, bCs, i, iCs, ..., sz, szCs, ..., vertAlign
            rpr = font_rpr_t + ("<w:i/><w:iCs/>" if it else "") + size_rpr
            parts.append(f'<w:r><w:rPr>{rpr}</w:rPr><w:t xml:space="preserve">{esc(seg)}</w:t></w:r>')
        parts.append('</w:p></w:footnote>')
        items.append("".join(parts))
    return header + "".join(items) + "</w:footnotes>"


def main():
    spec_path = sys.argv[1]
    with io.open(spec_path, encoding="utf-8") as f:
        spec = json.load(f)

    output = spec["output"]
    os.makedirs(os.path.dirname(os.path.abspath(output)), exist_ok=True)
    fmt = spec["format"]
    page = fmt["page"]
    body = fmt["body"]
    body_ea = body.get("east_asia", "宋体")
    body_en = body.get("ascii", "Times New Roman")
    body_sz = body.get("size", 12)
    line_sp = fmt.get("line_spacing", 1.5)
    sp_before = fmt.get("spacing_before", 6)
    sp_after = fmt.get("spacing_after", 6)
    indent_pt = fmt.get("first_line_indent_pt", 24)
    title_font = fmt.get("title_font", "黑体")
    title_size = fmt.get("title_size", 16)
    meta_font = fmt.get("meta_font", "楷体")
    meta_size = fmt.get("meta_size", 12)
    h1_font = fmt.get("h1_font", "黑体")
    h1_size = fmt.get("h1_size", 16)
    h2_font = fmt.get("h2_font", "黑体")
    h2_size = fmt.get("h2_size", 15)
    h3_font = fmt.get("h3_font", "黑体")
    h3_size = fmt.get("h3_size", 14)
    h4_font = fmt.get("h4_font", "宋体")
    h4_size = fmt.get("h4_size", 12)
    fn_size = fmt.get("footnote_size", 9)

    footnotes = {int(k): v for k, v in spec["footnotes"].items()}

    # Validate placeholder <-> footnote correspondence BEFORE building
    used_fns = []
    for blk in spec["blocks"]:
        for seg in blk.get("segments", []):
            if "fn" in seg:
                used_fns.append(int(seg["fn"]))
    assert sorted(set(used_fns)) == sorted(footnotes.keys()), (
        f"脚注不对应！正文引用={sorted(set(used_fns))}，spec定义={sorted(footnotes.keys())}"
    )
    assert len(used_fns) == len(set(used_fns)), "存在重复引用的同一脚注编号！"

    doc = Document()

    # Configure page setup (A4 + margins in pt)
    section = doc.sections[0]
    section.page_width = Pt(page["width"])
    section.page_height = Pt(page["height"])
    section.top_margin = Pt(page["top"])
    section.bottom_margin = Pt(page["bottom"])
    section.left_margin = Pt(page["left"])
    section.right_margin = Pt(page["right"])

    # Add footnotePr to sectPr (① numbering, restart each page)
    sect_pr = section._sectPr
    for old_fp in sect_pr.findall(qn("w:footnotePr")):
        sect_pr.remove(old_fp)
    fp = OxmlElement("w:footnotePr")
    nf = OxmlElement("w:numFmt")
    nf.set(qn("w:val"), "decimalEnclosedCircle")
    nr = OxmlElement("w:numRestart")
    nr.set(qn("w:val"), "eachPage")
    fp.append(nf)
    fp.append(nr)
    sect_pr.insert(0, fp)

    # Footer PAGE field
    add_page_number_footer(section)

    # Title paragraph
    p_title = doc.add_paragraph()
    set_ppr(p_title, jc="center", line_mult=1.5, before_pt=0, after_pt=12, first_line_chars=0, first_line_pt=0)
    add_run(p_title, spec["title"], east_asia=title_font, ascii_font=body_en, size_pt=title_size, bold=True)

    # Meta paragraphs (摘要/关键词)
    for m in spec.get("meta", []):
        pm = doc.add_paragraph()
        set_ppr(pm, jc="both", line_mult=line_sp, before_pt=3, after_pt=3, first_line_chars=0, first_line_pt=0)
        add_run(pm, m["label"], east_asia=meta_font, ascii_font=body_en, size_pt=meta_size, bold=True)
        add_run(pm, m["text"], east_asia=meta_font, ascii_font=body_en, size_pt=meta_size, bold=False)

    # Body blocks
    for blk in spec["blocks"]:
        btype = blk["type"]
        if btype == "h1":
            ph = doc.add_paragraph()
            set_ppr(ph, jc="left", line_mult=line_sp, before_pt=10, after_pt=6, first_line_chars=200, first_line_pt=h1_size * 2, keep_next=True)
            add_run(ph, blk["text"], east_asia=h1_font, ascii_font=body_en, size_pt=h1_size, bold=True)
        elif btype == "h2":
            ph = doc.add_paragraph()
            set_ppr(ph, jc="left", line_mult=line_sp, before_pt=8, after_pt=4, first_line_chars=200, first_line_pt=h2_size * 2, keep_next=True)
            add_run(ph, blk["text"], east_asia=h2_font, ascii_font=body_en, size_pt=h2_size, bold=True)
        elif btype == "h3":
            ph = doc.add_paragraph()
            set_ppr(ph, jc="left", line_mult=line_sp, before_pt=6, after_pt=3, first_line_chars=200, first_line_pt=h3_size * 2, keep_next=True)
            add_run(ph, blk["text"], east_asia=h3_font, ascii_font=body_en, size_pt=h3_size, bold=True)
        elif btype == "h4":
            ph = doc.add_paragraph()
            set_ppr(ph, jc="left", line_mult=line_sp, before_pt=6, after_pt=6, first_line_chars=200, first_line_pt=h4_size * 2, keep_next=True)
            add_run(ph, blk["text"], east_asia=h4_font, ascii_font=body_en, size_pt=h4_size, bold=True)
        elif btype == "blockquote":
            pb = doc.add_paragraph()
            set_ppr(pb, jc="both", line_mult=1.35, before_pt=4, after_pt=4, first_line_chars=0, first_line_pt=0, left_chars=200, left_twips=480)
            for seg in blk.get("segments", []):
                if "fn" in seg:
                    add_footnote_ref(pb, int(seg["fn"]) + 1, east_asia=meta_font, ascii_font=body_en, size_pt=11)
                else:
                    sfmt = seg.get("fmt") or {}
                    add_run(pb, seg["t"], east_asia=sfmt.get("font", meta_font), ascii_font=body_en, size_pt=11,
                            bold=bool(sfmt.get("bold")), italic=bool(sfmt.get("italic")))
        else:  # "p" or "li"
            pp = doc.add_paragraph()
            set_ppr(pp, jc="both", line_mult=line_sp, before_pt=sp_before, after_pt=sp_after,
                    first_line_chars=200, first_line_pt=indent_pt)
            for seg in blk.get("segments", []):
                if "fn" in seg:
                    add_footnote_ref(pp, int(seg["fn"]) + 1, east_asia=body_ea, ascii_font=body_en, size_pt=body_sz)
                else:
                    sfmt = seg.get("fmt") or {}
                    add_run(pp, seg["t"], east_asia=sfmt.get("font", body_ea), ascii_font=body_en, size_pt=body_sz,
                            bold=bool(sfmt.get("bold")), italic=bool(sfmt.get("italic")))

    # Save base docx
    raw_tmp = output + ".raw.docx"
    doc.save(raw_tmp)

    # Inject footnotes.xml, docDefaults, rels, content type, and core title
    fn_xml = build_footnotes_xml(footnotes, fsize_pt=fn_size).encode("utf-8")
    with zipfile.ZipFile(raw_tmp, "r") as zin:
        names = zin.namelist()
        data = {n: zin.read(n) for n in names}

    # 1. styles.xml docDefaults
    st = data["word/styles.xml"].decode("utf-8")
    dd_new = (
        "<w:docDefaults>"
        "<w:rPrDefault><w:rPr>"
        f'<w:rFonts w:hint="eastAsia" w:ascii="{body_en}" w:hAnsi="{body_en}" w:eastAsia="{body_ea}" w:cs="{body_en}"/>'
        f'<w:sz w:val="{int(body_sz*2)}"/><w:szCs w:val="{int(body_sz*2)}"/>'
        '<w:lang w:val="en-US" w:eastAsia="zh-CN" w:bidi="ar-SA"/>'
        "</w:rPr></w:rPrDefault>"
        "<w:pPrDefault><w:pPr>"
        f'<w:spacing w:before="{int(sp_before*20)}" w:after="{int(sp_after*20)}" w:line="{int(line_sp*240)}" w:lineRule="auto"/>'
        f'<w:ind w:firstLine="{int(indent_pt*20)}" w:firstLineChars="200"/>'
        '<w:jc w:val="both"/>'
        "</w:pPr></w:pPrDefault>"
        "</w:docDefaults>"
    )
    if "<w:docDefaults>" in st:
        st = re.sub(r"<w:docDefaults>.*?</w:docDefaults>", dd_new, st, count=1, flags=re.S)
    data["word/styles.xml"] = st.encode("utf-8")

    # 2. word/footnotes.xml
    data["word/footnotes.xml"] = fn_xml
    if "word/footnotes.xml" not in names:
        names.append("word/footnotes.xml")

    # 3. [Content_Types].xml
    ct = data["[Content_Types].xml"].decode("utf-8")
    if "/word/footnotes.xml" not in ct:
        override = '<Override PartName="/word/footnotes.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml"/>'
        ct = ct.replace("</Types>", override + "</Types>")
        data["[Content_Types].xml"] = ct.encode("utf-8")

    # 4. word/_rels/document.xml.rels
    rels = data["word/_rels/document.xml.rels"].decode("utf-8")
    if "footnotes.xml" not in rels:
        rids = [int(x) for x in re.findall(r'Id="rId(\d+)"', rels)]
        next_rid = max(rids, default=0) + 1
        rel_el = (
            f'<Relationship Id="rId{next_rid}" '
            'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footnotes" '
            'Target="footnotes.xml"/>'
        )
        rels = rels.replace("</Relationships>", rel_el + "</Relationships>")
        data["word/_rels/document.xml.rels"] = rels.encode("utf-8")

    # 5. docProps/core.xml title
    # python-docx default template ships an EMPTY self-closing <dc:title/>; the old
    # `if "<dc:title>" in core` test missed it and appended a SECOND dc:title, which
    # violates CT_CoreProperties (dc:title is maxOccurs="1") and makes Word refuse to
    # open the file ("发现无法读取的内容"). Match both self-closing and paired forms.
    if "docProps/core.xml" in data:
        core = data["docProps/core.xml"].decode("utf-8")
        title_xml = f"<dc:title>{esc(spec['title'])}</dc:title>"
        n_title = len(re.findall(r"<dc:title\b", core))
        if n_title == 1:
            core = re.sub(r"<dc:title\s*/>|<dc:title>.*?</dc:title>", title_xml, core, count=1, flags=re.S)
        elif n_title == 0:
            core = core.replace("</cp:coreProperties>", title_xml + "</cp:coreProperties>")
        else:
            # Defensive: collapse any pre-existing duplicates down to a single element.
            core = re.sub(r"<dc:title\s*/>|<dc:title>.*?</dc:title>", "", core, flags=re.S)
            core = core.replace("</cp:coreProperties>", title_xml + "</cp:coreProperties>")
        data["docProps/core.xml"] = core.encode("utf-8")

    with zipfile.ZipFile(output, "w", zipfile.ZIP_DEFLATED) as zout:
        for n in names:
            zout.writestr(n, data[n])

    os.remove(raw_tmp)
    print(f"built ok: {output} (footnotes={len(footnotes)}, blocks={len(spec['blocks'])})")


if __name__ == "__main__":
    main()
