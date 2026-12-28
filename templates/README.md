# 模板

模板只决定外观：配色、字体、背景、装饰线、封面和致谢的版面。标题写法、讲述顺序、数据呈现方式和检查规则都在 `SKILL.md` 与 `references/` 中，换模板时不变。

## 现有模板

| 名称 | 外观 | 适用 | 状态 |
|---|---|---|---|
| [violet](violet/template.md) | 白底，紫色为主，橙色标注 | 学术会议、组会 | 配色用过并认可，默认 |
| [navy-amber](navy-amber/template.md) | 白底，深蓝为主，琥珀标注 | 结题、答辩、评审 | 配色认可，版面未实际用过 |

![violet](violet/preview.png)

![navy-amber](navy-amber/preview.png)

## 只换配色

复制一个现有文件夹，改 `template.json`，再改 `template.md` 里的说明。

| 字段 | 含义 |
|---|---|
| `font`、`numberFont` | 中文字体、数字字体 |
| `colors.dk1`、`lt1` | 正文颜色、背景色 |
| `colors.dk2` | 页标题颜色 |
| `colors.accent1` | 主色：小标题、标签、色条 |
| `colors.accent2` | 强调色：箭头、标注 |
| `colors.accent3` | 辅助色 |
| `colors.accent5`、`accent6` | 图题颜色、细线颜色 |
| `style.tint` | 底部条和图片区的浅底 |
| `style.chart` | 图表柱子的颜色 |
| `style.titleRule` | 标题下的横线：`double`、`single`、`none` |
| `style.coverPanel` | 封面图片区：`tint` 浅底，`main` 主色 |

深色背景的模板：`dk1` 填浅色、`lt1` 填深色，主色和细线要比白底时更亮，否则小标题和页码看不清。

改完后运行：

```
python scripts/build.py kit/deck.js demo.pptx --template 新名称
```

用同一份示例页面生成，便于和现有模板对比。

## 从现成的PPT登记

单位或会议提供了模板文件时：

```
python scripts/register_template.py 模板.pptx 新名称
```

脚本提取配色、字体和版式清单，写好 `template.json` 和 `template.md`。之后打开原文件看一遍，补全适用场合、每个版式的用途和注意事项。

原文件不放进仓库，里面可能有单位标志、姓名或未发表内容。制作PPT时直接在用户给的原文件上填内容，以保留它的背景和版式；`kit/` 只用于没有原文件、从头生成的情况。

## 收录要求

- 只收录用户认可过的模板，在表中注明状态。用户否定过的配色不收录，原因写进 `references/page-rules.md`。
- 生成一张预览图 `preview.png`，用示例页面，不用真实报告的截图。
- 用 `scripts/check_deck.py` 检查示例，结果应为 0 处必须改。
