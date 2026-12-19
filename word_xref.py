#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""Word 文档批量建立交叉引用。

两种模式：
  --mode field  原生交叉引用域（REF 域，默认）：{ REF 书签 \\h }
  --mode link   书签 + 内部超链接（w:hyperlink）

用法：
  python word_xref.py input.docx -o output.docx --mode field
  python word_xref.py input.docx --dry-run

识别四类：
  参考文献 [n]   -> 书签 refN（包数字），正文 [ + REF + ]（列表/范围逐项）
  图 Fig. N      -> 书签 figN（包 "Fig. N"），正文 REF 显示 "Fig. N"
  表 Table N     -> 书签 tabN（包 "Table N"），正文 REF 显示 "Table N"
  公式 Eq. (N)   -> 补编号 "(N)" + 书签 eqN（包 "(N)"），正文 "Eq. " + REF 显示 "(N)"

只加格式和公式编号，不改其他文字；已有书签/域/链接不重复加。
依赖：python-docx、lxml。
"""
import argparse
import copy
import os
import re

import docx
from lxml import etree

W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
M = "http://schemas.openxmlformats.org/officeDocument/2006/math"
XML_SPACE = "{http://www.w3.org/XML/1998/namespace}space"
TEXT_WIDTH_TWIPS = 10800


def w(tag):
    return "{%s}%s" % (W, tag)


def m(tag):
    return "{%s}%s" % (M, tag)


CAP_FIG = re.compile(r"^(?:Fig\.?|Figure)\s*(\d+)\b")
CAP_TAB = re.compile(r"^Table\s*(\d+)\b")
REF_PAT = re.compile(
    r"(?P<fig>(?:Figs?\.?|Figures?)\s*\d+)"
    r"|(?P<tab>Tables?\s*\d+)"
    r"|(?P<eqrange>Eq(?:uation)?s?\.?\s*\((?P<eqn1>\d+)\)\s*(?:--|[–-])\s*\((?P<eqn2>\d+)\))"
    r"|(?P<eqmulti>Eq(?:uation)?s?\.?\s*(?:\(\d+\)){2,})"
    r"|(?P<eq>Eq(?:uation)?s?\.?\s*\((?P<eqnum>\d+)\))"
    r"|(?P<cite>\[(?P<citenum>\d+(?:\s*[,\-\u2013\u2014\u2011\u2012\u2013\u2015\uff0d]\s*\d+)*)\])"
)


def make_rpr():
    r = etree.Element(w("r"))
    rPr = etree.SubElement(r, w("rPr"))
    rf = etree.SubElement(rPr, w("rFonts"))
    rf.set(w("ascii"), "Times New Roman")
    rf.set(w("hAnsi"), "Times New Roman")
    rf.set(w("cs"), "Times New Roman")
    return r


def text_run(template, text):
    r = etree.Element(w("r"))
    rPr = template.find(w("rPr"))
    if rPr is not None:
        r.append(copy.deepcopy(rPr))
    t = etree.SubElement(r, w("t"))
    t.text = text
    if text != text.strip() or "  " in text:
        t.set(XML_SPACE, "preserve")
    return r


def link_run(template, anchor, text):
    h = etree.Element(w("hyperlink"))
    h.set(w("anchor"), anchor)
    h.set(w("history"), "1")
    h.append(text_run(template, text))
    return h


def field_runs(template, bookmark, display, color=None, switch=""):
    """构造 Word REF 域：{ REF bookmark \\h }，显示文本 display。

    域代码 run（begin/instrText/separate/end）与显示 run 都继承 template 的
    rPr（Times New Roman）；color 非空时给显示文本加颜色。
    switch 为附加域开关（如 \\* MERGEFORMAT 或 \\* Charformat）；Charformat
    时域代码 run 也加 color，使更新后按首字符格式保持颜色。
    """
    rPr = template.find(w("rPr"))
    code_color = bool(color and switch and "Charformat" in switch)

    def add_color(r):
        if not code_color:
            return
        rp = r.find(w("rPr"))
        if rp is None:
            rp = etree.Element(w("rPr"))
            r.insert(0, rp)
        c = etree.SubElement(rp, w("color"))
        c.set(w("val"), color)

    def code_r():
        r = etree.Element(w("r"))
        if rPr is not None:
            r.append(copy.deepcopy(rPr))
        add_color(r)
        return r

    r1 = code_r()
    fc = etree.SubElement(r1, w("fldChar"))
    fc.set(w("fldCharType"), "begin")
    fc.set(w("dirty"), "true")
    r2 = code_r()
    it = etree.SubElement(r2, w("instrText"))
    it.set(XML_SPACE, "preserve")
    it.text = (" REF %s \\h %s " % (bookmark, switch)) if switch else (" REF %s \\h " % bookmark)
    r3 = code_r()
    fc = etree.SubElement(r3, w("fldChar"))
    fc.set(w("fldCharType"), "separate")
    r4 = text_run(template, display)
    if color:
        rp = r4.find(w("rPr"))
        if rp is None:
            rp = etree.Element(w("rPr"))
            r4.insert(0, rp)
        c = etree.SubElement(rp, w("color"))
        c.set(w("val"), color)
    r5 = code_r()
    fc = etree.SubElement(r5, w("fldChar"))
    fc.set(w("fldCharType"), "end")
    return [r1, r2, r3, r4, r5]


def split_run_with_bookmark(r_el, mid_len, name, bid):
    """把 <w:r> 的 <w:t> 开头 mid_len 个字符拆成带书签的独立 run。"""
    t = r_el.find(w("t"))
    txt = t.text or ""
    mid, rest = txt[:mid_len], txt[mid_len:]
    rPr = r_el.find(w("rPr"))
    parent = r_el.getparent()
    idx = list(parent).index(r_el)
    elems = []
    has_other = any(etree.QName(c).localname != "t" for c in r_el if c is not rPr)
    if has_other:  # 保留 <w:br/> 等非文本子元素
        pre = copy.deepcopy(r_el)
        for tt in pre.findall(w("t")):
            pre.remove(tt)
        elems.append(pre)
    bs = etree.Element(w("bookmarkStart"))
    bs.set(w("id"), str(bid))
    bs.set(w("name"), name)
    be = etree.Element(w("bookmarkEnd"))
    be.set(w("id"), str(bid))
    nr = etree.Element(w("r"))
    if rPr is not None:
        nr.append(copy.deepcopy(rPr))
    nt = etree.SubElement(nr, w("t"))
    nt.text = mid
    elems += [bs, nr, be]
    if rest:
        sr = etree.Element(w("r"))
        if rPr is not None:
            sr.append(copy.deepcopy(rPr))
        st = etree.SubElement(sr, w("t"))
        st.text = rest
        if rest != rest.strip():
            st.set(XML_SPACE, "preserve")
        elems.append(sr)
    parent.remove(r_el)
    for k, e in enumerate(elems):
        parent.insert(idx + k, e)


def bookmark_ref_number(r_el, n, bid):
    """参考文献 run（<w:t> 以 "[n]" 开头）：书签只包数字，拆成 [ + 书签(n) + ]。"""
    t = r_el.find(w("t"))
    txt = t.text or ""
    mm = re.match(r"\[(\d+)\]", txt)
    rest = txt[mm.end():]
    rPr = r_el.find(w("rPr"))
    parent = r_el.getparent()
    idx = list(parent).index(r_el)
    elems = []
    has_other = any(etree.QName(c).localname != "t" for c in r_el if c is not rPr)
    if has_other:
        pre = copy.deepcopy(r_el)
        for tt in pre.findall(w("t")):
            pre.remove(tt)
        elems.append(pre)

    def mk(text):
        r = etree.Element(w("r"))
        if rPr is not None:
            r.append(copy.deepcopy(rPr))
        tt = etree.SubElement(r, w("t"))
        tt.text = text
        return r

    bs = etree.Element(w("bookmarkStart"))
    bs.set(w("id"), str(bid))
    bs.set(w("name"), "ref" + n)
    be = etree.Element(w("bookmarkEnd"))
    be.set(w("id"), str(bid))
    elems += [mk("["), bs, mk(n), be, mk("]")]
    if rest:
        sr = mk(rest)
        if rest != rest.strip():
            sr.find(w("t")).set(XML_SPACE, "preserve")
        elems.append(sr)
    parent.remove(r_el)
    for k, e in enumerate(elems):
        parent.insert(idx + k, e)


def ensure_right_tab(p_el, pos=TEXT_WIDTH_TWIPS):
    pPr = p_el.find(w("pPr"))
    if pPr is None:
        pPr = etree.Element(w("pPr"))
        p_el.insert(0, pPr)
    if pPr.find(w("tabs")) is not None:
        return
    tabs = etree.Element(w("tabs"))
    tab = etree.SubElement(tabs, w("tab"))
    tab.set(w("val"), "right")
    tab.set(w("pos"), str(pos))
    pStyle = pPr.find(w("pStyle"))
    idx = list(pPr).index(pStyle) + 1 if pStyle is not None else 0
    pPr.insert(idx, tabs)


def find_equation_paras(ps):
    """找公式段：OMML、行内公式，或 OLE 对象且段落文本为 \\t\\t(N)。"""
    eq_paras = []
    for i, p in enumerate(ps):
        xml = etree.tostring(p._p, encoding="unicode")
        if p._p.findall(".//" + m("oMathPara")):
            eq_paras.append(i)
        elif p._p.findall(".//" + m("oMath")) and re.fullmatch(r"[\s()\t]*", p.text or ""):
            eq_paras.append(i)
        elif "<w:object" in xml and re.fullmatch(r"[\s()\t]*\(\d+\)", p.text or ""):
            eq_paras.append(i)
    return eq_paras


def add_equation_numbers(ps, existing, bid):
    """补公式编号 "(N)" 并加书签 eqN，返回 (编号数, 新 bid)。"""
    count = 0
    for seq, i in enumerate(find_equation_paras(ps), 1):
        name = "eq%d" % seq
        if name in existing:
            continue
        p = ps[i]
        p_el = p._p
        target_run = None
        for r in p.runs:
            if r.text.strip() == "()":
                target_run = r._element
                break
        if target_run is None:
            # 已有编号如 \t\t(1) 或 (1)：直接给编号 run 加书签，不补号
            for r in p.runs:
                if re.fullmatch(r"[\s]*\(\d+\)", r.text or ""):
                    target_run = r._element
                    break
            if target_run is None:
                # 编号跨 run（如 "(" / "8" / ")"）：给第一个含编号数字的 run 加书签
                for r in p.runs:
                    if re.search(r"\d", r.text or ""):
                        target_run = r._element
                        break
        bs = etree.Element(w("bookmarkStart"))
        bs.set(w("id"), str(bid))
        bs.set(w("name"), name)
        be = etree.Element(w("bookmarkEnd"))
        be.set(w("id"), str(bid))
        if target_run is not None:
            if target_run.find(w("t")) is not None and target_run.find(w("t")).text == "()":
                target_run.find(w("t")).text = "(%d)" % seq
            idx = list(p_el).index(target_run)
            p_el.insert(idx, bs)
            p_el.insert(idx + 2, be)
        else:
            omp = p_el.find(m("oMathPara"))
            if omp is None:
                continue
            idx = list(p_el).index(omp)
            tpl = make_rpr()
            rPr = tpl.find(w("rPr"))
            tab_r = etree.Element(w("r"))
            if rPr is not None:
                tab_r.append(copy.deepcopy(rPr))
            etree.SubElement(tab_r, w("tab"))
            num_r = etree.Element(w("r"))
            if rPr is not None:
                num_r.append(copy.deepcopy(rPr))
            nt = etree.SubElement(num_r, w("t"))
            nt.text = "(%d)" % seq
            for k, e in enumerate([tab_r, bs, num_r, be]):
                p_el.insert(idx + 1 + k, e)
        ensure_right_tab(p_el)
        existing.add(name)
        bid += 1
        count += 1
    return count, bid


def add_bookmarks(doc, mode):
    """给参考文献、图注、表注加书签；field 模式还补公式编号。"""
    ps = doc.paragraphs
    existing = {b.get(w("name")) for b in doc.element.findall(".//" + w("bookmarkStart"))}
    ids = [int(b.get(w("id"))) for b in doc.element.findall(".//" + w("bookmarkStart"))]
    bid = max(ids) + 1 if ids else 1
    counts = {"ref": 0, "fig": 0, "tab": 0, "eq": 0}

    # 1) 参考文献
    ref_idx = set()
    ref_start = None
    for i, p in enumerate(ps):
        if p.text.strip().lower() in ("references", "reference", "参考文献"):
            ref_start = i + 1
            break
    if ref_start is not None:
        for i in range(ref_start, len(ps)):
            st = ps[i].style.name if ps[i].style else ""
            if st and st.startswith("Heading"):
                break
            ref_idx.add(i)
            for r in list(ps[i].runs):
                t = r._element.find(w("t"))
                if t is None or not t.text:
                    continue
                mm = re.match(r"\[(\d+)\]", t.text)
                if not mm:
                    continue
                name = "ref" + mm.group(1)
                if name in existing:
                    continue
                if mode == "field":
                    bookmark_ref_number(r._element, mm.group(1), bid)
                else:
                    split_run_with_bookmark(r._element, len(mm.group(0)), name, bid)
                existing.add(name)
                bid += 1
                counts["ref"] += 1

    # 2) 图注、表注
    for p in ps:
        mt = p.text.strip()
        mf = CAP_FIG.match(mt)
        mtb = CAP_TAB.match(mt)
        if not mf and not mtb:
            continue
        if mf:
            kind, num = "fig", mf.group(1)
            pat2 = re.compile(r"^(?:Fig\.?|Figure)\s*" + num + r"\b")
        else:
            kind, num = "tab", mtb.group(1)
            pat2 = re.compile(r"^Table\s*" + num + r"\b")
        name = kind + num
        if name in existing:
            continue
        done = False
        for r in p.runs:
            t = r._element.find(w("t"))
            if t is None or not t.text:
                continue
            mm = pat2.match(t.text)
            if mm:
                split_run_with_bookmark(r._element, len(mm.group(0)), name, bid)
                existing.add(name)
                bid += 1
                counts[kind] += 1
                done = True
                break
        if not done:
            # 图注跨 run（如 "Fig " + "2 "）：给含编号数字的 run 加书签
            for r in p.runs:
                if re.fullmatch(r"\s*\d+\s*", r.text or ""):
                    bs = etree.Element(w("bookmarkStart"))
                    bs.set(w("id"), str(bid)); bs.set(w("name"), name)
                    be = etree.Element(w("bookmarkEnd")); be.set(w("id"), str(bid))
                    el = r._element
                    idx = list(el.getparent()).index(el)
                    el.getparent().insert(idx, bs)
                    el.getparent().insert(idx + 2, be)
                    existing.add(name); bid += 1; counts[kind] += 1
                    break

    # 3) 公式
    if mode == "field":
        counts["eq"], bid = add_equation_numbers(ps, existing, bid)
    else:
        for seq, i in enumerate(find_equation_paras(ps), 1):
            name = "eq%d" % seq
            if name in existing:
                continue
            p = ps[i]._p
            el = p.find(m("oMathPara"))
            if el is None:
                el = p.find(m("oMath"))
            if el is None:
                continue
            idx = list(p).index(el)
            bs = etree.Element(w("bookmarkStart"))
            bs.set(w("id"), str(bid))
            bs.set(w("name"), name)
            be = etree.Element(w("bookmarkEnd"))
            be.set(w("id"), str(bid))
            p.insert(idx, bs)
            p.insert(idx + 2, be)
            existing.add(name)
            bid += 1
            counts["eq"] += 1

    return counts, ref_idx


def iter_free_runs(p_el):
    """按文档顺序 yield 不在域（fldChar begin..end）内部的直接 <w:r>。"""
    depth = 0
    for child in p_el:
        if child.tag != w("r"):
            continue
        fc = child.find(w("fldChar"))
        if fc is not None:
            t = fc.get(w("fldCharType"))
            if t == "begin":
                depth += 1
            elif t == "end":
                depth = max(0, depth - 1)
            continue
        if depth == 0:
            yield child


def _make_pieces(mm, mode, counts):
    """把一个正则匹配转成 pieces：("t",text) / ("l",anchor,text) / ("f",anchor,text)。"""
    pieces = []
    if mm.group("fig"):
        num = re.search(r"\d+", mm.group("fig")).group()
        pieces.append(("L" if mode == "link" else "F", "fig" + num, mm.group()))
        counts["fig"] += 1
    elif mm.group("tab"):
        num = re.search(r"\d+", mm.group("tab")).group()
        pieces.append(("L" if mode == "link" else "F", "tab" + num, mm.group()))
        counts["tab"] += 1
    elif mm.group("eqrange"):
        a, b = mm.group("eqn1"), mm.group("eqn2")
        whole = mm.group()
        prefix = whole[:whole.find("(")]
        dash = whole[whole.find(")") + 1:whole.rfind("(")]
        if prefix:
            pieces.append(("t", prefix))
        tag = "L" if mode == "link" else "F"
        disp_a = "(%s)" % a if "(" in whole else a
        pieces.append((tag, "eq" + a, disp_a))
        if dash:
            pieces.append(("t", dash))
        pieces.append((tag, "eq" + b, "(%s)" % b))
        counts["eq"] += 2
    elif mm.group("eqmulti"):
        whole = mm.group()
        prefix = whole[:whole.find("(")]
        if prefix:
            pieces.append(("t", prefix))
        nums = re.findall(r"\((\d+)\)", whole)
        tag = "L" if mode == "link" else "F"
        for k, n in enumerate(nums):
            if k:
                pieces.append(("t", ")(" ))
            pieces.append((tag, "eq" + n, "(%s)" % n))
        counts["eq"] += len(nums)
    elif mm.group("eq"):
        num = mm.group("eqnum")
        whole = mm.group()
        prefix = whole[:whole.rfind("(")]
        if prefix:
            pieces.append(("t", prefix))
        pieces.append(("L" if mode == "link" else "F", "eq" + num, "(%s)" % num))
        counts["eq"] += 1
    else:
        inner = mm.group("citenum")
        pieces.append(("t", "["))
        j = 0
        tag = "L" if mode == "link" else "F"
        while j < len(inner):
            if inner[j].isdigit():
                k = j
                while k < len(inner) and inner[k].isdigit():
                    k += 1
                a = inner[j:k]
                if (k < len(inner) and inner[k] in "-\u2011\u2012\u2013\u2014\u2015\uff0d"
                        and k + 1 < len(inner) and inner[k + 1].isdigit()):
                    k2 = k + 1
                    while k2 < len(inner) and inner[k2].isdigit():
                        k2 += 1
                    b = inner[k + 1:k2]
                    pieces.append((tag, "ref" + a, a))
                    pieces.append(("t", inner[k]))
                    pieces.append((tag, "ref" + b, b))
                    j = k2
                else:
                    pieces.append((tag, "ref" + a, a))
                    j = k
            else:
                k = j
                while k < len(inner) and not inner[k].isdigit():
                    k += 1
                pieces.append(("t", inner[j:k]))
                j = k
        pieces.append(("t", "]"))
        counts["cite"] += 1
    return pieces


def _pieces_to_elements(template, pieces, color, switch):
    out = []
    for pc in pieces:
        if pc[0] == "t":
            out.append(text_run(template, pc[1]))
        elif pc[0] == "L":
            out.append(link_run(template, pc[1], pc[2]))
        else:
            out.extend(field_runs(template, pc[1], pc[2], color, switch))
    return out


def add_links(doc, ref_idx, mode, color=None, switch=""):
    """把正文引用改成内部超链接或 REF 域，支持跨 run 的引用，返回统计。"""
    ps = doc.paragraphs
    counts = {"fig": 0, "tab": 0, "eq": 0, "cite": 0}
    for i, p in enumerate(ps):
        if i in ref_idx:
            continue
        mt = p.text.strip()
        if CAP_FIG.match(mt) or CAP_TAB.match(mt):
            continue
        # 收集段落内所有自由 run 的文本，拼起来做全局匹配
        runs = list(iter_free_runs(p._p))
        if not runs:
            continue
        texts = ["".join(t.text or "" for t in r.findall(w("t"))) for r in runs]
        full = "".join(texts)
        matches = list(REF_PAT.finditer(full))
        if not matches:
            continue
        # 每个 run 的全局起止
        spans = []
        acc = 0
        for r, t in zip(runs, texts):
            spans.append((acc, acc + len(t), r, t))
            acc += len(t)
        # 按 run 重建：普通文本沿用该 run 的 rPr；引用跨 run 时在起始 run 处生成
        new_children = []
        mi = 0
        for child in p._p:
            sp = next((x for x in spans if x[2] is child), None)
            if sp is None:
                new_children.append(child)
                continue
            gs, ge, el, txt = sp
            cursor = gs
            while cursor < ge:
                while mi < len(matches) and matches[mi].end() <= cursor:
                    mi += 1
                m = matches[mi] if mi < len(matches) else None
                if m is not None and m.start() < ge and m.end() > gs:
                    ms, me = m.start(), m.end()
                    local_s, local_e = max(ms, gs), min(me, ge)
                    if local_s > cursor:
                        new_children.append(text_run(el, full[cursor:local_s]))
                    if ms >= gs:
                        pieces = _make_pieces(m, mode, counts)
                        new_children.extend(_pieces_to_elements(el, pieces, color, switch))
                    cursor = local_e
                    if me <= ge:
                        mi += 1
                else:
                    new_children.append(text_run(el, full[cursor:ge]))
                    cursor = ge
        for child in list(p._p):
            p._p.remove(child)
        for child in new_children:
            p._p.append(child)
    return counts


def main():
    ap = argparse.ArgumentParser(description="Word 交叉引用：书签 + REF 域 / 内部超链接")
    ap.add_argument("input", help="输入 docx")
    ap.add_argument("-o", "--output", default=None, help="输出 docx（默认 input_xref.docx）")
    ap.add_argument("--mode", choices=("field", "link"), default="field",
                    help="field=原生交叉引用域（默认），link=书签+内部超链接")
    ap.add_argument("--color", default="", help="REF 域显示文本颜色（如 0563C1），默认不改")
    g = ap.add_mutually_exclusive_group()
    g.add_argument("--mergeformat", action="store_true", help="REF 域加 \\* MERGEFORMAT 开关（更新保留结果格式）")
    g.add_argument("--charformat", action="store_true", help="REF 域加 \\* Charformat 开关（更新按首字符格式）")
    ap.add_argument("--dry-run", action="store_true", help="只统计，不保存")
    args = ap.parse_args()

    doc = docx.Document(args.input)
    bm, ref_idx = add_bookmarks(doc, args.mode)
    switch = "\\* MERGEFORMAT" if args.mergeformat else ("\\* Charformat" if args.charformat else "")
    ln = add_links(doc, ref_idx, args.mode, args.color or None, switch)
    out = args.output or (os.path.splitext(args.input)[0] + "_xref.docx")
    if not args.dry_run:
        doc.save(out)
    print("Mode:", args.mode)
    print("Bookmarks: ref %d, fig %d, tab %d, eq %d" % (bm["ref"], bm["fig"], bm["tab"], bm["eq"]))
    print("Refs: fig %d, tab %d, eq %d, cite %d" % (ln["fig"], ln["tab"], ln["eq"], ln["cite"]))
    if not args.dry_run:
        print("Saved:", out)


if __name__ == "__main__":
    main()
