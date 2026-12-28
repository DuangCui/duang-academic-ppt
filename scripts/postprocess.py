#!/usr/bin/env python3
"""修正 pptxgenjs 生成的 pptx：主题色、中文字体、版式显示名、占位符边距、重复段落属性。

用法: python postprocess.py raw.pptx out.pptx templates/<名称>/template.json
一般不单独运行，由 build.py 调用。
"""
import json, re, sys, zipfile


LAYOUTS = {"cover": "封面", "agenda": "提纲", "content": "内容", "closing": "致谢"}


def one_ppr(m):
    p = m.group(0)
    for q in reversed(list(re.finditer(r"<a:pPr\b[^>]*?(?:/>|>.*?</a:pPr>)", p, re.S))[1:]):
        p = p[:q.start()] + p[q.end():]
    return p


def theme(t, cfg):
    for k, v in cfg["colors"].items():
        t = re.sub(rf"<a:{k}>.*?</a:{k}>", f'<a:{k}><a:srgbClr val="{v}"/></a:{k}>', t, flags=re.S)
    t = re.sub(r'(<a:font script="Han[st]" typeface=")[^"]*', rf'\g<1>{cfg["font"]}', t)
    return re.sub(r'(<a:latin typeface="[^"]*"[^>]*/>)<a:ea typeface="[^"]*"\s*/>', rf'\1<a:ea typeface="{cfg["font"]}"/>', t)


def layout(t, names):
    for en, cn in names.items():
        if f'<p:cSld name="{en}">' not in t:
            continue
        t = t.replace(f'<p:cSld name="{en}">', f'<p:cSld name="{cn}">')

        def fix(m):
            s = m.group(0)
            if "<p:ph" not in s:
                return s
            anchor = "b" if 'type="title"' in s and en in ("agenda", "content") else "ctr"
            return s.replace('<a:bodyPr wrap="square" rtlCol="0">',
                             f'<a:bodyPr wrap="square" lIns="0" tIns="0" rIns="0" bIns="0" rtlCol="0" anchor="{anchor}">', 1)
        t = re.sub(r"<p:sp>.*?</p:sp>", fix, t, flags=re.S)
    return t


def main(src, dst, cfg):
    cfg = json.load(open(cfg, encoding="utf-8"))
    with zipfile.ZipFile(src) as zi, zipfile.ZipFile(dst, "w", zipfile.ZIP_DEFLATED) as zo:
        for it in zi.infolist():
            if it.is_dir():
                continue
            b, f = zi.read(it.filename), it.filename
            if f.endswith(".xml"):
                t = b.decode("utf-8")
                if f.startswith("ppt/theme/"):
                    t = theme(t, cfg)
                if f.startswith(("ppt/slides/", "ppt/slideLayouts/", "ppt/notesSlides/")):
                    t = t.replace('lang="en-US"', 'lang="zh-CN" altLang="en-US"')
                    t = re.sub(r"<a:p>.*?</a:p>", one_ppr, t, flags=re.S)
                if f.startswith("ppt/slideLayouts/"):
                    t = layout(t, cfg.get("layouts") or LAYOUTS)
                if f.startswith("ppt/charts/chart"):  # 空数据点会让 PowerPoint 报错
                    t = re.sub(r'<c:pt idx="\d+"><c:v></c:v></c:pt>', "", t)
                b = t.encode("utf-8")
            zo.writestr(it.filename, b)


if __name__ == "__main__":
    if len(sys.argv) != 4:
        sys.exit(__doc__)
    main(*sys.argv[1:])
