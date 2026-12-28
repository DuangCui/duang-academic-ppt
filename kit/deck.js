// 示例：演示页面组成，内容和数据均为虚构，使用时全部替换。更换模板不需要改这个文件。
const { pres, C, SH, T, entry, entries3, bar, cite, columns, figTitle, caption, cover, agenda, closing, section } = require("./kit.js");
const who = "汇报人姓名", org = "单位名称", when = "年月日　地点";
const holder = (s, x, y, w, h, t) => s.addText(t, { shape: SH.RECTANGLE, x, y, w, h, fill: { color: C.tint }, line: { color: C.line, width: 0.75 }, fontSize: 14, color: C.cap, align: "center", valign: "middle", objectName: t });

cover({ title: "报告题目第一行\n报告题目第二行", sub: "副标题", who, org, when, notes: "开场：问候、姓名、题目，用两句话说明报告讨论的问题。" });
agenda(["研究背景与方法", "第一项研究", "第二项研究"], "依次说明各部分。");

let page = section("1 研究背景与方法");
let s = page("1.1　研究对象的类型", "先介绍研究对象有哪些类型，每类有什么影响，再引出研究内容。");
["类型一", "类型二", "类型三", "类型四"].forEach((n, i) => { const x = 0.6 + i * 3.1; holder(s, x, 1.5, 2.83, 2.6, "照片（保留标尺）"); T(s, n, x, 4.2, 2.83, 0.3, { bold: true, color: C.title, align: "center", valign: "middle" }); T(s, "对材料的影响", x, 4.54, 2.83, 0.3, { fontSize: 14, align: "center", valign: "middle" }); });
bar(s, "研究内容", "用一句话概括本报告的研究内容");
cite(s, "类型一：引自 作者 等，期刊缩写 1 (2020) 100001");

page = section("2 第一项研究");
s = page("2.1　研究对象的特征与研究意义", "是什么，为什么重要，怎么研究，要回答什么问题。");
holder(s, 0.6, 1.5, 5.95, 3.1, "代表性照片 (a)"); holder(s, 6.78, 1.5, 5.95, 3.1, "代表性照片 (b)");
entries3(s, [["特征", "用一两句话说明它的形貌与基本性质。"], ["研究意义", "说明它影响材料的哪些性能，已有认识还缺少哪一部分。"], ["研究方法", "实验与计算各做什么，两者如何对应。"]], 4.8, 1.3);
bar(s, "科学问题", "温度对研究对象尺寸与数量的影响规律");
s = page("2.2　温度对尺寸的影响", "先说明图中横纵轴，再说明变化趋势，最后给出结论。");
figTitle(s, "(a) 不同温度下的平均尺寸（nm，示例数据）", 0.6, 1.44, 7.3);
columns(s, "平均尺寸", ["600 °C", "700 °C", "800 °C"], [20, 45, 90], 0.6, 1.85, 7.3, 4.0);
entry(s, "变化趋势", "温度由600 °C升高到800 °C，平均尺寸由20 nm增加到90 nm。", 8.4, 1.5, 4.33, 1.7);
entry(s, "原因", "温度升高使点缺陷扩散加快，单位时间内的吸收量增加。", 8.4, 3.5, 4.33, 1.7);
bar(s, "结论", "平均尺寸随温度升高而增大，600–800 °C范围内增大到4.5倍。");
cite(s, [{ t: "期刊名", i: 1 }, { t: ". 202601. " }, { t: "Under Review", b: 1 }, { t: "." }]);

page = section("3 第二项研究");
s = page("3.1　研究对象的特征与研究意义", "同样按特征、意义、方法、问题的顺序。");
holder(s, 0.6, 1.5, 12.13, 3.1, "代表性照片");
entries3(s, [["特征", "……"], ["研究意义", "……"], ["研究方法", "……"]], 4.8, 1.3);
bar(s, "科学问题", "成分对研究对象稳定性的影响");

closing({ who, org, when, notes: "感谢导师、合作者和资助项目，口头说明即可。" });
pres.writeFile({ fileName: process.argv[2] || "raw.pptx" }).then(f => console.log("written", f));
