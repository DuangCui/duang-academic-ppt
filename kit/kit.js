// 常用页面部件。与模板无关：颜色、字体、装饰都从 templates/<名称>/template.json 读取。
// 尺寸单位为英寸，画布 13.33 × 7.5。模板由环境变量 PPT_TEMPLATE 指定（名称或文件夹路径），默认 violet。
const fs = require("fs"), path = require("path");
const pptxgen = require("pptxgenjs");
const want = process.env.PPT_TEMPLATE || "violet";
const dir = [want, path.join(__dirname, "..", "templates", want)].find(d => fs.existsSync(path.join(d, "template.json")));
if (!dir) throw new Error("找不到模板：" + want);
const TH = JSON.parse(fs.readFileSync(path.join(dir, "template.json"), "utf8"));
const ST = Object.assign({ tint: TH.colors.lt2, chart: TH.colors.accent1, titleRule: "single", coverPanel: "tint" }, TH.style);
const pres = new pptxgen();
pres.layout = "LAYOUT_WIDE";
pres.theme = { headFontFace: TH.font, bodyFontFace: TH.font };
const K = pres.SchemeColor, SH = pres.shapes;
const C = { text: K.text1, title: K.text2, main: K.accent1, point: K.accent2, blue: K.accent3, cap: K.accent5, line: K.accent6, white: K.background1, tint: ST.tint };
// 主色块上的文字：背景色与主色反差够就用背景色，否则（深色模板）用白色
const lum = h => [0.2126, 0.7152, 0.0722].reduce((a, k, i) => { const c = parseInt(h.substr(i * 2, 2), 16) / 255; return a + k * (c <= 0.03928 ? c / 12.92 : ((c + 0.055) / 1.055) ** 2.4); }, 0);
const ratio = (a, b) => (Math.max(lum(a), lum(b)) + 0.05) / (Math.min(lum(a), lum(b)) + 0.05);
const ON_MAIN = ratio(TH.colors.lt1, TH.colors.accent1) >= 4.5 ? K.background1 : "FFFFFF";
const NUM = TH.numberFont || TH.font, X0 = 0.6, W0 = 12.13;

// ---------- 版式（title 必须用英文，显示名由 postprocess.py 改成中文） ----------
const ph = (name, type, x, y, w, h, o) => ({ placeholder: { options: Object.assign({ name, type, x, y, w, h, align: "left", valign: "middle", margin: 0 }, o), text: "" } });
const head = () => ph("title", "title", X0, 0.44, W0, 0.68, { fontSize: 28, bold: true, color: C.title });
const rules = () => ST.titleRule === "none" ? [] : [
  { rect: { x: X0, y: 1.2, w: W0, h: ST.titleRule === "double" ? 0.025 : 0.012, fill: { color: C.main } } },
  ...(ST.titleRule === "double" ? [{ rect: { x: X0, y: 1.25, w: W0, h: 0.008, fill: { color: C.line } } }] : [])];
const pageNo = () => ({ x: 12.13, y: 6.97, w: 0.6, h: 0.24, fontFace: NUM, fontSize: 12, color: C.main, align: "right", valign: "middle", margin: 0 });
const panel = () => ({ rect: { x: 9.6, y: 0, w: 3.733, h: 7.5, fill: { color: ST.coverPanel === "main" ? C.main : C.tint } } }); // 封面图位置，有专门的封面图时替换
pres.defineSlideMaster({ title: "cover", background: { color: TH.colors.lt1 }, objects: [panel(), ph("title", "title", 0.75, 1.55, 8.6, 1.75, { fontSize: 40, bold: true, color: C.title }), ph("sub", "body", 0.75, 3.5, 7.2, 0.5, { fontSize: 19, color: C.main })] });
pres.defineSlideMaster({ title: "agenda", background: { color: TH.colors.lt1 }, objects: [...rules(), head()], slideNumber: pageNo() });
pres.defineSlideMaster({ title: "content", background: { color: TH.colors.lt1 }, objects: [...rules(), head()], slideNumber: pageNo() });
pres.defineSlideMaster({ title: "closing", background: { color: TH.colors.lt1 }, objects: [panel(), ph("title", "title", 0.75, 1.95, 8.6, 0.95, { fontSize: 42, bold: true, color: C.title })] });

// ---------- 基本部件 ----------
const nbsp = t => typeof t === "string" ? t.replace(/(\d) (?=(°C|nm|MPa|GPa|dpa|eV|keV|ns|ps|K|h|μm)(?![A-Za-z]))/g, "$1\u00A0") : t; // 数字与单位不拆行
const nameOf = t => (typeof t === "string" ? t : t.map(r => r.text).join("")).replace(/\s+/g, "").slice(0, 16);
const T = (s, t, x, y, w, h, o = {}) => s.addText(nbsp(t), Object.assign({ x, y, w, h, margin: 0, isTextBox: true, fontSize: 16, color: C.text, align: "left", valign: "top", lineSpacingMultiple: 1.12, objectName: nameOf(t) }, o));
const rule = (s, x, y, w) => s.addShape(SH.LINE, { x, y, w, h: 0, line: { color: C.line, width: 1 }, objectName: "分隔线" });
const arrow = (s, x1, y1, x2, y2) => s.addShape(SH.LINE, { x: Math.min(x1, x2), y: Math.min(y1, y2), w: Math.abs(x2 - x1), h: Math.abs(y2 - y1), flipH: x2 < x1, flipV: y2 < y1, line: { color: C.point, width: 2, endArrowType: "triangle" }, objectName: "箭头" });
// 图片：file 为路径，size 为 [像素宽, 像素高]，按比例放进给定的框内居中
function pic(s, file, size, x, y, w, h, alt) { const k = Math.min(w / size[0], h / size[1]), pw = size[0] * k, p = size[1] * k; s.addImage({ path: file, x: x + (w - pw) / 2, y: y + (h - p) / 2, w: pw, h: p, altText: alt, objectName: alt.slice(0, 20) }); }
const figTitle = (s, t, x, y, w) => T(s, t, x, y, w, 0.34, { fontSize: 15, bold: true, color: C.main, valign: "middle" });
const caption = (s, t, x, y, w) => T(s, t, x, y, w, 0.32, { fontSize: 13, color: C.cap, align: "center" });
// 条目：细线 + 小标题 + 正文
function entry(s, h, body, x, y, w, ht) { rule(s, x, y, w); T(s, h, x, y + 0.09, w, 0.34, { fontSize: 17, bold: true, color: C.main, valign: "middle" }); T(s, body, x, y + 0.48, w, ht - 0.5); }
const entries3 = (s, list, y, h) => list.forEach(([t, b], i) => entry(s, t, b, X0 + i * 4.165, y, 3.8, h));
// 底部条：结论 / 科学问题 / 研究内容
function bar(s, tag, t, y = 6.18, h = 0.52) { const w = tag.length > 2 ? 1.35 : 0.95; s.addShape(SH.RECTANGLE, { x: X0, y, w: W0, h, fill: { color: C.tint }, objectName: "底部条" }); s.addText(tag, { shape: SH.RECTANGLE, x: X0, y, w, h, fill: { color: C.main }, margin: 0, fontSize: 16, bold: true, color: ON_MAIN, align: "center", valign: "middle", objectName: tag }); T(s, t, X0 + w + 0.2, y, W0 - w - 0.3, h, { fontSize: 18, bold: true, color: C.title, valign: "middle" }); }
// 文献行：Times New Roman 11 pt 加下划线。parts 可为字符串，或 [{t, i, b}]（i 斜体期刊名，b 粗体状态）
function cite(s, parts, y = 6.8) { const L = (typeof parts === "string" ? [{ t: parts }] : parts); s.addText(L.map(p => ({ text: p.t, options: { italic: !!p.i, bold: !!p.b, underline: { style: "sng" }, fontFace: "Times New Roman" } })), { x: X0, y, w: 11.4, h: 0.26, margin: 0, isTextBox: true, fontSize: 11, color: C.text, align: "left", valign: "middle", objectName: "文献" }); }
function columns(s, name, labels, values, x, y, w, h, o = {}) { s.addChart(pres.charts.BAR, [{ name, labels, values }], Object.assign({ x, y, w, h, barDir: "col", barGapWidthPct: 70, chartColors: [ST.chart], showValue: true, dataLabelPosition: "outEnd", dataLabelFormatCode: "0", dataLabelFontSize: 14, dataLabelColor: TH.colors.dk1, dataLabelFontFace: "+mn-lt", valAxisHidden: true, valAxisMinVal: 0, valGridLine: { style: "none" }, catGridLine: { style: "none" }, catAxisLabelFontSize: 14, catAxisLabelColor: TH.colors.dk1, catAxisLabelFontFace: "+mn-lt", showLegend: false, objectName: name, altText: name }, o)); }
const speaker = (s, who, org, when) => { T(s, "汇报人：" + who, 0.75, 4.95, 6.5, 0.42, { fontSize: 20, bold: true, color: C.title, valign: "middle" }); T(s, org, 0.75, 5.45, 6.5, 0.36, { fontSize: 17, valign: "middle" }); T(s, when, 0.75, 5.9, 6.5, 0.34, { fontSize: 15, valign: "middle" }); };

// ---------- 页面 ----------
const page = (layout, sec, title, notes) => { const s = pres.addSlide({ masterName: layout, sectionTitle: sec }); s.addText(title, { placeholder: "title" }); if (notes) s.addNotes(notes); return s; };
function cover(info) { pres.title = info.title.replace(/\n/g, ""); pres.author = info.who; pres.addSection({ title: "封面与提纲" }); const s = page("cover", "封面与提纲", info.title, info.notes); s.addText(info.sub, { placeholder: "sub" }); speaker(s, info.who, info.org, info.when); }
function agenda(list, notes) { const s = page("agenda", "封面与提纲", "报告提纲", notes), d = Math.min(0.85, 5.1 / list.length); list.forEach((h, i) => { const y = 1.55 + i * d; T(s, String(i + 1), 0.75, y, 0.6, 0.62, { fontFace: NUM, fontSize: 30, bold: true, color: C.main, valign: "middle" }); T(s, h, 1.45, y, 5.9, 0.62, { fontSize: 24, bold: true, color: C.title, valign: "middle" }); if (i < list.length - 1) rule(s, 0.75, y + d - 0.11, 6.6); }); return s; }
function closing(info) { pres.addSection({ title: "致谢" }); speaker(page("closing", "致谢", "请各位专家批评指正！", info.notes), info.who, info.org, info.when); }
const section = t => { pres.addSection({ title: t }); return (title, notes) => page("content", t, title, notes); };
module.exports = { pres, C, SH, T, rule, arrow, pic, figTitle, caption, entry, entries3, bar, cite, columns, cover, agenda, closing, section };
