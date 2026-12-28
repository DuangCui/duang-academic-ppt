# 生成与检查（Windows＋PowerPoint）

以下是实际踩过的坑，适用于用 pptxgenjs 从零生成。改用户已有的文件时，在原文件上就地修改，不要重新生成，以免丢掉用户的手动调整。

## 生成

- pptxgenjs 若是全局安装，运行时加 `NODE_PATH="$(npm root -g)"`。
- **版式名不能用中文。** `defineSlideMaster` 的 `title` 会被用作包内文件名，出现中文后 PowerPoint 报错打不开，而结构检查和 LibreOffice 都发现不了。先用英文名生成，再由 `postprocess.py` 改成中文显示名。
- **中文字体。** 主题里 `script="Hans"` 的字体也要设为微软雅黑，否则标题会显示成等线，加粗无效。`postprocess.py` 会处理。
- 占位符的边距和垂直对齐会被库丢掉，同样由 `postprocess.py` 补上。
- 一段文字里有多个文本块时，库会重复写段落属性，导致项目符号消失，`postprocess.py` 只保留第一个。
- 每次调用 `add*` 都新建选项对象，库会就地修改传入的对象。
- 颜色写 6 位十六进制，不带 `#`，不带透明度位。
- 图片先读实际像素尺寸，再按比例放置，不要拉伸。
- 动画视频用内嵌 mp4 并设封面图；告诉用户哪几页需要点击播放。

## 检查顺序

1. `python scripts/check_deck.py deck.pptx --author 姓名 --affil 单位`
2. 用本机 PowerPoint 导出图片：
   `powershell -NoProfile -ExecutionPolicy Bypass -File scripts/export_slides.ps1 <pptx完整路径> <输出文件夹> "3,5,8"`
   第三个参数省略时导出全部页面。脚本以只读方式打开，不会关掉用户正在使用的 PowerPoint。
3. 逐页看图，重点看：
   - 结论条、文献行与上下内容是否贴在一起
   - 坐标轴标题与刻度是否重叠
   - 小标题是否换行，数字与单位是否拆开
   - 同一行照片是否等高、标尺是否完整
4. 改完只重新导出改动过的页面，直到没有问题。

脚本只能查规则类问题。图选得好不好、逻辑是否连贯，要看图判断。

## 版本对比

`python scripts/compare_decks.py 旧版.pptx 新版.pptx` 会逐页列出增加、删除、移动的对象，以及文字、字体、下划线和备注的变化。用在两处：

- 用户说“我改了一些细节”时，找出具体改了什么，并把新的习惯补进本技能。
- 自己改完以后，确认只动了应该动的页面。

## 发布前

运行 Python 脚本需要 `python-pptx`；Windows 中文环境下加 `PYTHONUTF8=1`，避免编码错误。
