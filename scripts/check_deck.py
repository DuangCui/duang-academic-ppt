#!/usr/bin/env python3
"""按 Duang 的PPT规范检查 pptx。

用法: python check_deck.py deck.pptx [--author 姓名] [--affil 单位] [--allow-extra] [--background 颜色]
与模板无关，任何配色的PPT都能查。
返回码: 0 没有“必须改”的问题；1 有。
第一页按封面处理，标题含“提纲/目录”的按提纲处理，最后一页按致谢处理。
"""
import argparse, re, sys, zipfile
from pptx import Presentation
from pptx.enum.shapes import PP_PLACEHOLDER

EMU = 914400
A = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
P = "{http://schemas.openxmlformats.org/presentationml/2006/main}"

BANNED = re.compile(
    r"不是[^，。；]{0,14}而是|不仅|更是|本质上|众所周知|值得注意的是|赋能|闭环|抓手|护城河|"
    r"好比|就像|如同|仿佛|犹如|一句话总结|undefined|NaN")
TITLE_BAD = re.compile(r"[？?！!。；;]|怎么|怎样|如何|为什么|是什么|哪些|走法|玩法|秘密|故事|旅程|密码")
EXTRA = re.compile(r"总结与展望|小结与展望|未来展望|人工智能|\bAI\b")
FOOTNOTE = re.compile(r"为示意图|为计算结果|独立模拟|合作完成|(?:[A-Z][A-Za-z]{1,6}：[^；]{2,20}；){2,}")
CITE = re.compile(r"\b(?:19|20)\d{2}\b.*\d{2,}|Under Review|Submitted to|To be submitted", re.I)


WHOLE_DECK = {"没有标题占位符", "标题没有按 1.1 格式编号", "内容页出现姓名", "内容页出现单位", "没有讲者备注",
              "文献行应为 Times New Roman 加下划线"}


def walk(shapes):
    for sh in shapes:
        if sh.shape_type == 6:
            yield from walk(sh.shapes)
        else:
            yield sh


def title_shape(s):
    """按类型找标题占位符；pptxgenjs 生成的标题编号不是 0，shapes.title 找不到。"""
    for sh in s.placeholders:
        if sh.placeholder_format.type in (PP_PLACEHOLDER.TITLE, PP_PLACEHOLDER.CENTER_TITLE):
            return sh
    return None


def text_of(sh):
    if sh.has_text_frame:
        return sh.text_frame.text
    if getattr(sh, "has_table", False) and sh.has_table:
        return " ".join(c.text for r in sh.table.rows for c in r.cells)
    return ""


def theme_colors(path):
    z = zipfile.ZipFile(path)
    for n in sorted(z.namelist()):
        if re.match(r"ppt/theme/theme\d+\.xml$", n):
            t = z.read(n).decode("utf8")
            out = {}
            for k in ("dk1", "lt1", "dk2", "lt2", *[f"accent{i}" for i in range(1, 7)]):
                m = re.search(rf"<a:{k}>.*?(?:lastClr|srgbClr val)=\"([0-9A-Fa-f]{{6}})\"", t, re.S)
                if m:
                    out[k] = m.group(1).upper()
            out.update(tx1=out.get("dk1"), bg1=out.get("lt1"), tx2=out.get("dk2"), bg2=out.get("lt2"))
            return out
    return {}


def run_color(rpr, theme):
    if rpr is None:
        return None
    f = rpr.find(A + "solidFill")
    if f is None:
        return None
    s, c = f.find(A + "srgbClr"), f.find(A + "schemeClr")
    if s is not None:
        return s.get("val").upper()
    if c is not None and len(c) == 0:
        return theme.get(c.get("val"))
    return None


def luminance(hexcolor):
    v = []
    for i in (0, 2, 4):
        c = int(hexcolor[i:i + 2], 16) / 255
        v.append(c / 12.92 if c <= 0.03928 else ((c + 0.055) / 1.055) ** 2.4)
    return 0.2126 * v[0] + 0.7152 * v[1] + 0.0722 * v[2]


def background(slide, theme):
    """页面背景色：依次看页面、版式、母版。图片背景无法判断，返回 None。"""
    for x in (slide, slide.slide_layout, slide.slide_layout.slide_master):
        bg = x._element.find(".//" + P + "bg")
        if bg is None:
            continue
        pr, ref = bg.find(P + "bgPr"), bg.find(P + "bgRef")
        if pr is not None:
            return run_color(pr, theme)
        if ref is not None and ref.find(A + "schemeClr") is not None:
            return theme.get(ref.find(A + "schemeClr").get("val"))
    return "FFFFFF"


def too_faint(hexcolor, bg):
    """与背景反差小的说明文字（浅灰、浅紫等）。橙、蓝等鲜明的标注色只在反差很小时才算；与背景几乎同色的视为压在色块上的字。"""
    a, b = luminance(hexcolor), luminance(bg)
    c = (max(a, b) + 0.05) / (min(a, b) + 0.05)
    rgb = [int(hexcolor[i:i + 2], 16) for i in (0, 2, 4)]
    vivid = (max(rgb) - min(rgb)) / max(rgb) > 0.5 if max(rgb) else False
    return 1.3 < c < (2.5 if vivid else 4.5)


def filled(sh):
    sp = getattr(sh._element, "spPr", None)
    return sp is not None and sp.find(A + "solidFill") is not None


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("deck")
    ap.add_argument("--author", default="")
    ap.add_argument("--affil", default="")
    ap.add_argument("--allow-extra", action="store_true", help="允许总结展望、AI等附加内容")
    ap.add_argument("--background", default="FFFFFF", help="背景是图片时按此颜色判断文字反差，深色背景图填深色，如 101828")
    a = ap.parse_args()
    prs, theme = Presentation(a.deck), theme_colors(a.deck)
    W, H, n = prs.slide_width, prs.slide_height, len(prs.slides)
    must, look, toc, numbers = [], [], [], []

    bad_parts = [x for x in zipfile.ZipFile(a.deck).namelist() if re.search(r"[^\x00-\x7f]", x)]
    if bad_parts:
        must.append((0, "包内有中文文件名，PowerPoint 可能打不开", bad_parts[0]))

    for i, s in enumerate(prs.slides, 1):
        ts = title_shape(s)
        t = ts.text_frame.text.replace("\n", "").strip() if ts is not None else ""
        kind = "封面" if i == 1 else "致谢" if i == n else "提纲" if re.search("提纲|目录", t) else "内容"
        toc.append(f"{i:>3} {kind} {t or '（没有标题占位符）'}")
        if not t:
            must.append((i, "没有标题占位符", ""))
        body = " ".join(text_of(x) for x in walk(s.shapes))
        notes = s.notes_slide.notes_text_frame.text if s.has_notes_slide and s.notes_slide.notes_text_frame else ""

        if kind == "内容":
            m = re.match(r"(\d+)\.(\d+)[\s\u3000]", t)
            if m:
                numbers.append((i, int(m.group(1)), int(m.group(2))))
            else:
                must.append((i, "标题没有按 1.1 格式编号", t))
            name = re.sub(r"^\d+\.\d+\s*", "", t)
            if TITLE_BAD.search(name) or re.search(r"[：:].{5,}", name) or name.count("，") > 0:
                must.append((i, "标题像句子，应改为名词短语", t))
            if a.author and a.author in body:
                must.append((i, "内容页出现姓名", a.author))
            if a.affil and a.affil in body:
                must.append((i, "内容页出现单位", a.affil))
            if not notes.strip():
                look.append((i, "没有讲者备注", ""))
        for where, txt in (("页面", body), ("备注", notes)):
            for m in BANNED.finditer(txt):
                must.append((i, f"{where}用语", m.group(0)))
        if not a.allow_extra and kind in ("内容", "提纲") and EXTRA.search(body):
            look.append((i, "含总结展望或AI话题，确认用户是否需要", EXTRA.search(body).group(0)))

        big, bg = set(), background(s, theme) or a.background
        for sh in walk(s.shapes):
            if sh.left is None or sh.width is None:
                continue
            if sh.left < -9144 or sh.top < -9144 or sh.left + sh.width > W + 9144 or sh.top + sh.height > H + 9144:
                must.append((i, "对象超出页面", sh.name))
            if not sh.has_text_frame or not sh.text_frame.text.strip():
                continue
            txt = sh.text_frame.text.strip()
            low = sh.top > H * 0.76
            for p in sh.text_frame.paragraphs:
                for r in p.runs:
                    if not r.text.strip():
                        continue
                    size, rp = (r.font.size.pt if r.font.size else None), r._r.find(A + "rPr")
                    col = run_color(rp, theme)
                    if size and size < 11:
                        must.append((i, f"字号 {size:g} pt 过小", r.text[:24]))
                    if kind == "提纲" and size and size < 16 and not sh.is_placeholder:
                        must.append((i, "提纲里有小号说明文字", r.text[:24]))
                    if col and not filled(sh) and kind in ("内容", "提纲") and too_faint(col, bg) and (size or 16) < 20:
                        look.append((i, f"文字与背景反差小 {col}", r.text[:24]))
                    if kind == "提纲" and size and size >= 18 and col and not sh.is_placeholder and len(r.text.strip()) > 3:
                        big.add(col)
            if low and kind == "内容":
                if FOOTNOTE.search(txt) and not CITE.search(txt):
                    look.append((i, "页底补充说明，建议移到讲稿", txt[:40]))
                elif CITE.search(txt) and sh.height < 0.6 * EMU and not filled(sh):
                    x = sh._element.txBody
                    fonts = {e.get("typeface") for e in x.iter(A + "latin")}
                    under = any(e.get("u") == "sng" for e in x.iter())
                    if "Times New Roman" not in fonts or not under:
                        look.append((i, "文献行应为 Times New Roman 加下划线", txt[:40]))
        if len(big) > 1:
            must.append((i, "提纲标题用了多种颜色", ",".join(sorted(big))))
        if kind == "提纲":
            fills = {run_color(sh._element.spPr, theme) for sh in walk(s.shapes) if filled(sh) and sh.has_text_frame and sh.text_frame.text.strip()} - {None}
            if len(fills) > 1:
                must.append((i, "提纲用了多种颜色的色块", ",".join(sorted(fills))))
        if kind == "内容" and re.match(r"([2-9]|\d{2,})\.1[\s\u3000]", t):
            if not re.search("意义|为什么重要|重要性|背景", body):
                look.append((i, "每项研究的第一页应说明研究意义", t))
            if not re.search("问题|目标", body):
                look.append((i, "每项研究的第一页应点明科学问题", t))

    prev = None
    for i, c, k in numbers:
        if prev and not ((c == prev[0] and k == prev[1] + 1) or (c == prev[0] + 1 and k == 1)):
            must.append((i, "标题编号不连续", f"{prev[0]}.{prev[1]} → {c}.{k}"))
        prev = (c, k)

    print("\n".join(toc))
    for title, items in (("必须改", must), ("请确认", look)):
        seen = list(dict.fromkeys(items))
        print(f"\n【{title}】{len(seen)} 处")
        pages = {}
        for i, why, what in seen:
            pages.setdefault(why, []).append((i, what))
        for why, lst in pages.items():
            if why in WHOLE_DECK and len(lst) > 3:  # 全篇性问题合并成一行
                print(f"  {why}：共 {len(lst)} 页（" + "、".join(str(i) for i, _ in lst) + "）")
                continue
            for i, what in lst:
                print(f"  第{i}页 {why}" + (f"：{what}" if what else ""))
    return 1 if must else 0


if __name__ == "__main__":
    sys.exit(main())
