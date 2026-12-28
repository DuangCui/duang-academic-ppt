#!/usr/bin/env python3
"""逐页对比两版 pptx，列出增删、移动、文字、字体和备注的变化。

用法: python compare_decks.py 旧版.pptx 新版.pptx
"""
import hashlib, sys
from collections import defaultdict
from pptx import Presentation
from pptx.enum.shapes import PP_PLACEHOLDER

A = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
LABEL = dict(x="左", y="上", w="宽", h="高", text="文字", size="字号", font="字体", under="下划线",
             bold="加粗", ital="斜体", img="图片", crop="裁剪")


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


def info(sh):
    d = dict(name=sh.name, **{k: round((getattr(sh, a) or 0) / 914400, 2)
                              for k, a in (("x", "left"), ("y", "top"), ("w", "width"), ("h", "height"))})
    d.update(text="", size="", font="", under="", bold="", ital="", img="", crop="")
    body = getattr(sh._element, "txBody", None)
    if sh.has_text_frame and body is not None and sh.text_frame.text.strip():
        d["text"] = sh.text_frame.text
        props = [e for e in body.iter() if e.tag in (A + "rPr", A + "defRPr")]
        d["size"] = "/".join(sorted({f"{int(e.get('sz')) / 100:g}" for e in props if e.get("sz")}))
        d["font"] = "/".join(sorted({e.get("typeface") for e in body.iter(A + "latin")}))
        d["under"] = "有" if any(e.get("u") == "sng" for e in props) else ""
        d["bold"] = "有" if any(e.get("b") == "1" for e in props) else ""
        d["ital"] = "有" if any(e.get("i") == "1" for e in props) else ""
    if getattr(sh, "has_table", False) and sh.has_table:
        d["text"] = " | ".join(c.text for r in sh.table.rows for c in r.cells)
        d["h"] = 0  # PowerPoint 打开后会重算表格高度，不算改动
    if sh.shape_type == 13:
        try:
            d["img"] = hashlib.md5(sh.image.blob).hexdigest()[:8]
            d["crop"] = "/".join(f"{v:.3f}" for v in (sh.crop_left, sh.crop_right, sh.crop_top, sh.crop_bottom))
        except Exception:
            d["img"] = "无法读取"
    return d


def notes(s):
    return s.notes_slide.notes_text_frame.text if s.has_notes_slide and s.notes_slide.notes_text_frame else ""


def title(s):
    sh = title_shape(s)
    return sh.text_frame.text.replace("\n", "") if sh is not None else ""


def short(v, n=60):
    v = str(v).replace("\n", " ")
    return v if len(v) <= n else v[:n] + "…"


def main(old, new):
    a, b = Presentation(old), Presentation(new)
    left = {s.slide_id: (i, s) for i, s in enumerate(b.slides, 1)}
    print(f"页数 {len(a.slides)} → {len(b.slides)}")
    changed = 0
    for i, s in enumerate(a.slides, 1):
        if s.slide_id not in left:
            print(f"\n第{i}页已删除：{title(s)}")
            changed += 1
            continue
        j, q = left.pop(s.slide_id)
        pool, out = defaultdict(list), []
        for h in walk(q.shapes):
            pool[h.name].append(info(h))
        for h in walk(s.shapes):
            d = info(h)
            same = pool[d["name"]]
            if not same:
                out.append(f"  删除 {short(d['text'] or d['name'])}")
                continue
            e = min(same, key=lambda e: (e["text"] != d["text"], abs(e["x"] - d["x"]) + abs(e["y"] - d["y"])))
            same.remove(e)
            diff = [f"{LABEL[k]} {d[k]}→{e[k]}" for k in ("x", "y", "w", "h") if abs(d[k] - e[k]) > 0.02]
            diff += [f"{LABEL[k]}「{short(d[k])}」→「{short(e[k])}」" for k in ("text", "size", "font", "under", "bold", "ital", "img", "crop") if d[k] != e[k]]
            if diff:
                out.append(f"  修改 {short(d['text'] or d['name'], 24)}：" + "；".join(diff))
        for rest in pool.values():
            for e in rest:
                out.append(f"  增加 {short(e['text'] or e['name'])}（左{e['x']} 上{e['y']}，{e['font'] or '主题字体'}{'，下划线' if e['under'] else ''}）")
        if notes(s) != notes(q):
            out.append(f"  备注有改动（{len(notes(s))}→{len(notes(q))} 字）")
        if out or i != j:
            changed += 1
            print(f"\n第{i}页" + (f"→第{j}页" if i != j else "") + f" {title(q)}")
            print("\n".join(out))
    for j, q in left.values():
        changed += 1
        print(f"\n新增第{j}页：{title(q)}")
    print(f"\n共 {changed} 页有变化")


if __name__ == "__main__":
    if len(sys.argv) != 3:
        sys.exit(__doc__)
    main(*sys.argv[1:])
