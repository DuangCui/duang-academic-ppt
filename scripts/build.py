#!/usr/bin/env python3
"""用指定模板生成PPT：运行 deck.js，修正主题与字体，再做规则检查。

用法: python build.py deck.js out.pptx [--template violet] [检查参数，如 --author 姓名]
--template 为 templates/ 下的名称，或含 template.json 的文件夹路径。
"""
import argparse, os, shutil, subprocess, sys, tempfile
from pathlib import Path

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE))
import postprocess


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("deck")
    ap.add_argument("out")
    ap.add_argument("--template", default="violet")
    a, rest = ap.parse_known_args()
    names = sorted(p.parent.name for p in (HERE.parent / "templates").glob("*/template.json"))
    tpl = next((d for d in (Path(a.template), HERE.parent / "templates" / a.template) if (d / "template.json").exists()), None)
    if tpl is None:
        sys.exit(f"找不到模板 {a.template}，现有模板：{'、'.join(names)}")
    env = dict(os.environ, PPT_TEMPLATE=str(tpl.resolve()), PYTHONUTF8="1")
    npm = shutil.which("npm")
    if npm and not env.get("NODE_PATH"):
        env["NODE_PATH"] = subprocess.run([npm, "root", "-g"], capture_output=True, text=True).stdout.strip()
    with tempfile.TemporaryDirectory() as d:
        raw = Path(d) / "raw.pptx"
        subprocess.run(["node", a.deck, str(raw)], check=True, env=env, stdout=subprocess.DEVNULL)
        postprocess.main(raw, a.out, tpl / "template.json")
    print(f"已生成 {a.out}（模板 {tpl.name}）", flush=True)
    sys.exit(subprocess.run([sys.executable, str(HERE / "check_deck.py"), a.out, *rest], env=env).returncode)


if __name__ == "__main__":
    main()
