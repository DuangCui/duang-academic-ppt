#!/usr/bin/env python3
"""把一份现成的 pptx/potx 登记为模板：提取配色、字体和版式清单，写入 templates/<名称>/。

用法: python register_template.py 模板.pptx 名称
只提取参数，不复制原文件，避免把标志、姓名或未发表内容带进仓库。
"""
import io, json, re, sys, zipfile
from pathlib import Path
from pptx import Presentation

ROOT = Path(__file__).resolve().parent.parent / "templates"
KEYS = ["dk1", "lt1", "dk2", "lt2", *[f"accent{i}" for i in range(1, 7)], "hlink", "folHlink"]


def as_pptx(path):
    """potx 与 pptx 只差一个内容类型，改掉后 python-pptx 才能打开。"""
    buf = io.BytesIO()
    with zipfile.ZipFile(path) as zi, zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as zo:
        for n in zi.namelist():
            b = zi.read(n)
            if n == "[Content_Types].xml":
                b = b.replace(b"presentationml.template.main+xml", b"presentationml.presentation.main+xml")
            zo.writestr(n, b)
    buf.seek(0)
    return buf


def mix(hexcolor, k):
    """与白色混合，k 为原色所占比例。"""
    return "".join(f"{round(255 - (255 - int(hexcolor[i:i + 2], 16)) * k):02X}" for i in (0, 2, 4))


def main(src, name):
    if not re.fullmatch(r"[a-z0-9][a-z0-9-]*", name):
        sys.exit("名称只用小写英文、数字和连字符")
    out = ROOT / name
    if out.exists():
        sys.exit(f"{out} 已存在，换一个名称，或先确认旧模板不再需要")
    buf = as_pptx(src)
    prs = Presentation(buf)
    master = prs.slide_masters[0]
    part = next(r.target_part for r in master.part.rels.values() if r.reltype.endswith("/theme"))
    t = part.blob.decode("utf-8")
    colors = {}
    for k in KEYS:
        m = re.search(rf"<a:{k}>.*?(?:lastClr|srgbClr val)=\"([0-9A-Fa-f]{{6}})\"", t, re.S)
        colors[k] = m.group(1).upper() if m else "000000"
    minor = re.search(r"<a:minorFont>.*?</a:minorFont>", t, re.S)
    minor = minor.group(0) if minor else ""
    font = next((m.group(1) for m in (re.search(r'script="Hans" typeface="([^"]+)"', minor),
                                      re.search(r'<a:ea typeface="([^"]+)"', minor)) if m), "Microsoft YaHei")
    latin = re.search(r'<a:latin typeface="([^"]+)"', minor)
    cfg = {"name": name, "font": font, "numberFont": latin.group(1) if latin else font, "colors": colors,
           "style": {"tint": mix(colors["accent1"], 0.1), "chart": colors["accent1"], "titleRule": "single", "coverPanel": "tint"}}
    inch = lambda v: "继承" if v is None else f"{v / 914400:.2f}"
    rows = []
    for lay in prs.slide_layouts:
        phs = "；".join(f"{p.placeholder_format.type.name.lower()}#{p.placeholder_format.idx}（{inch(p.left)}, {inch(p.top)}, {inch(p.width)}, {inch(p.height)}）"
                       for p in lay.placeholders if p.placeholder_format.type is not None)
        rows.append(f"| {lay.name} | {phs or '无'} |  |")
    out.mkdir(parents=True)
    (out / "template.json").write_text(json.dumps(cfg, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
    (out / "template.md").write_text(f"""# {name}

**适用**：待填写

**来源**：待填写（原文件由谁提供、存放在哪里不写进仓库）

**画布**：{inch(prs.slide_width)} × {inch(prs.slide_height)} 英寸

| 角色 | 颜色 |
|---|---|
| 主色 | `{colors['accent1']}` |
| 页标题 | `{colors['dk2']}` |
| 正文 | `{colors['dk1']}` |
| 强调 | `{colors['accent2']}` |

**版式清单**（占位符类型#编号，括号内为左、上、宽、高，单位英寸）

| 版式 | 占位符 | 用在哪种页面 |
|---|---|---|
""" + "\n".join(rows) + "\n\n**注意**：待填写\n", encoding="utf-8")
    print(f"已写入 {out}\n主题色 {colors['accent1']}，强调色 {colors['accent2']}，字体 {font}，版式 {len(rows)} 个")
    print("接下来：看一遍页面图片，核对各颜色的实际用途，补全 template.md 中“待填写”的部分。")


if __name__ == "__main__":
    if len(sys.argv) != 3:
        sys.exit(__doc__)
    main(*sys.argv[1:])
