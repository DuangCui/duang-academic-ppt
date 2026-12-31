# duang-academic-ppt

个人学术PPT制作规范，整理成 Claude 技能（skill）的形式，也可以当作普通的检查清单使用。

内容主要来自多轮实际改稿：明确提出过的要求，以及手动修改稿件时体现出来的习惯。少数补充的常规做法标有“默认”，可随时改。

## 结构

规范分成两层，互不影响：

| 层 | 内容 | 位置 |
|---|---|---|
| 通用规范 | 标题写法、讲述顺序、数据呈现、文献行、演讲稿、检查流程 | `SKILL.md`、`references/`、`scripts/`、`kit/` |
| 模板 | 配色、字体、背景、装饰线、封面版面 | `templates/<名称>/` |

增加一种配色或版面，只需在 `templates/` 下加一个文件夹，见 [templates/README.md](templates/README.md)。

| violet | navy-amber |
|---|---|
| ![violet](templates/violet/preview.png) | ![navy-amber](templates/navy-amber/preview.png) |

两张预览图由同一份示例页面生成，只换了模板。

## 安装

把整个文件夹放到 Claude Code 的技能目录 `~/.claude/skills/duang-academic-ppt/`。之后提到制作或修改学术PPT时会自动启用，也可以输入 `/duang-academic-ppt` 直接调用。

## 单独使用脚本

需要 Python 3.9 以上和 `python-pptx`；从头生成还需要 Node.js 和 `pptxgenjs`；导出图片需要 Windows 和 PowerPoint。

```
python scripts/check_deck.py 报告.pptx --author 姓名 --affil 单位
python scripts/compare_decks.py 旧版.pptx 新版.pptx
python scripts/build.py kit/deck.js 示例.pptx --template violet
python scripts/register_template.py 模板.pptx 新名称
powershell -NoProfile -ExecutionPolicy Bypass -File scripts/export_slides.ps1 报告.pptx 输出文件夹
```

## 目录

```
SKILL.md                         主文件：常见问题、内容结构、模板选择、工作流程
references/page-rules.md         版面、字号、颜色用法、文献行
references/data-presentation.md  页面类型、照片、图表、表格
references/wording.md            用语对照表
references/talk-script.md        演讲稿与试讲
references/build-and-check.md    生成与检查经验
templates/                       模板：每个文件夹一套外观
kit/                             与模板无关的页面部件和示例
scripts/                         生成、检查、对比、导出、登记模板
```

示例中的内容和数据均为虚构，仓库不含任何未发表的研究内容。

## 许可证

[MIT](LICENSE)：可以自由使用、修改和分享，保留署名即可。
