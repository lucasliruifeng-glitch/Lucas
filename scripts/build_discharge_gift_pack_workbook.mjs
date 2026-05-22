import fs from "node:fs/promises";
import { SpreadsheetFile, Workbook } from "@oai/artifact-tool";

const outputDir = "outputs/discharge_gift_pack";
const outputPath = `${outputDir}/纽贝出院大礼包物料表.xlsx`;

const workbook = Workbook.create();

const colors = {
  navy: "#17324D",
  teal: "#2E8F8A",
  mint: "#E8F5F2",
  paleBlue: "#EAF2FA",
  warm: "#FFF4E6",
  gray: "#F6F7F9",
  line: "#D9E2EC",
  white: "#FFFFFF",
  text: "#243447",
};

const materialRows = [
  ["安心指导", "指导类", "新生儿回家第一周护理指南", "纸质折页/手册", "解决喂养、洗澡、黄疸、脐带、大小便观察等核心焦虑", "高"],
  ["安心指导", "指导类", "0-1月龄宝宝喂养记录卡", "纸质记录卡", "帮助记录吃奶、尿布、大便情况，便于后续随访", "高"],
  ["安心指导", "指导类", "宝宝皮肤护理小手册", "纸质折页", "承接护臀霜、胎脂霜、润肤乳等产品使用场景", "中"],
  ["安心指导", "指导类", "妈妈产后恢复观察卡", "纸质记录卡", "关注恶露、伤口、乳房胀痛、情绪和睡眠", "中"],
  ["安心指导", "指导类", "产后42天复查提醒卡", "提醒卡", "强化医学关怀，引导复查和后续咨询", "中"],
  ["安心指导", "指导类", "宝宝异常信号就医提示卡", "提醒卡", "提醒发热、精神差、吃奶减少、黄疸加重等就医信号", "高"],
  ["服务转化", "服务类", "纽贝医生 APP 注册引导卡", "二维码卡片", "引导建立宝宝健康档案、成长记录和育儿知识查看", "高"],
  ["服务转化", "服务类", "新生儿在线问诊体验券", "电子券/纸质券", "承接出院后1-2周高频咨询需求", "高"],
  ["服务转化", "服务类", "育儿课堂体验券", "电子券/纸质券", "承接新生儿护理、母乳喂养、皮肤护理课程", "中"],
  ["服务转化", "服务类", "宝宝成长评估体验券", "电子券", "引导发育评估、成长记录和风险筛查", "中"],
  ["服务转化", "服务类", "纽贝甄选商城优惠券", "优惠券", "转化护肤、营养、护理、智能硬件等产品", "高"],
  ["服务转化", "服务类", "互联网医院复诊/咨询优惠券", "优惠券", "承接黄疸、湿疹、喂养、便便、用药咨询等场景", "中"],
  ["产品体验", "护肤小样", "舒润护臀霜小样", "小样", "针对尿布区泛红、红屁屁、摩擦不适等高频场景", "高"],
  ["产品体验", "护肤小样", "舒润仿生胎脂霜小样", "小样", "针对皮肤屏障脆弱、干燥、泛红、湿疹易感等护理场景", "高"],
  ["产品体验", "护肤小样", "新生儿润肤乳小样", "小样", "承接洗澡后、换季、空调房等日常保湿场景", "中"],
  ["产品体验", "护肤小样", "抚触油小样", "小样", "承接洗澡后抚触、按摩和亲子互动场景", "中"],
  ["即时刚需", "清洁护理", "便携棉柔巾", "实物", "换尿布、擦口水、擦手脸，高频实用", "中"],
  ["即时刚需", "清洁护理", "新生儿湿巾小包", "实物", "出院路上和回家第一晚即可使用", "中"],
  ["即时刚需", "清洁护理", "一次性隔尿垫", "实物", "换尿布、检查、外出时使用", "中"],
  ["即时刚需", "清洁护理", "新生儿纸尿裤试用装", "实物", "与护臀霜形成尿布区护理组合", "高"],
  ["即时刚需", "清洁护理", "婴幼儿抑菌洗手液小样/体验装", "小样", "对应抱宝宝、换尿布、喂奶前的手部清洁", "中"],
  ["安心指导", "工具类", "洗澡水温卡", "卡片", "解决新手爸妈不知道洗澡水温的问题", "中"],
  ["安心指导", "工具类", "体温记录卡", "记录卡", "帮助记录体温变化，便于医生咨询", "中"],
  ["服务转化", "工具类", "无线电子体温计优惠券/体验券", "优惠券", "导流智能硬件，承接家庭体温监测需求", "中"],
  ["安心指导", "工具类", "脐带护理提示卡", "提醒卡", "提醒保持干燥、避免摩擦、观察红肿异味", "高"],
  ["即时刚需", "妈妈用品", "产妇卫生巾试用装", "实物", "解决出院及回家初期恶露护理需求", "中"],
  ["即时刚需", "妈妈用品", "一次性内裤", "实物", "适合产后初期清洗不便场景", "中"],
  ["即时刚需", "妈妈用品", "防溢乳垫试用装", "实物", "对应母乳喂养初期漏奶问题", "中"],
  ["安心指导", "妈妈用品", "母乳储存标签贴", "标签贴", "记录挤奶时间、容量和储存日期", "低"],
  ["产品体验", "妈妈用品", "乳头护理霜小样/优惠券", "小样/优惠券", "对应母乳喂养初期乳头干裂、疼痛不适", "低"],
  ["服务转化", "营养/健康类", "婴儿益生菌科普卡/优惠券", "科普卡+优惠券", "先科普后转化，更符合专业调性", "中"],
  ["安心指导", "营养/健康类", "维生素D3/AD科普卡", "科普卡", "科普新生儿营养补充，提示遵医嘱或专业指导", "中"],
  ["安心指导", "营养/健康类", "维生素K1科普卡", "科普卡", "用于新生儿关键营养防护宣教", "低"],
  ["服务转化", "私域转化", "妈妈社群入群卡", "二维码卡片", "建立0-42天陪伴群，承接直播、提醒、试用", "中"],
  ["服务转化", "私域转化", "满月礼包领取券", "领取券", "引导持续留存，延长用户生命周期", "中"],
  ["服务转化", "私域转化", "复购优惠券组合", "优惠券包", "承接护臀霜、胎脂霜、润肤乳、抚触油、体温计复购", "中"],
];

const moduleRows = [
  ["第一层：安心指导", "新生儿护理指南、妈妈恢复观察卡、异常就医提示卡、喂养记录卡", "建立专业信任，降低新手爸妈焦虑"],
  ["第二层：即时刚需", "纸尿裤、棉柔巾、湿巾、隔尿垫、产妇卫生巾、防溢乳垫", "让礼包拿到就能用，提升实际价值感"],
  ["第三层：纽贝产品体验", "舒润护臀霜、舒润仿生胎脂霜、润肤乳、抚触油", "用高频皮肤护理场景承接家庭护理产品"],
  ["第四层：服务转化", "APP注册卡、问诊券、育儿课堂券、商城券、满月礼包券", "从一次性礼包转化为长期儿童健康管理关系"],
];

const priorityRows = [
  [1, "舒润护臀霜小样", "红屁屁是新生儿家庭高频痛点，使用场景明确"],
  [2, "舒润仿生胎脂霜小样", "体现产品科技感和专业感，适合作为明星体验品"],
  [3, "新生儿回家第一周护理指南", "强化纽贝专业医疗智库定位"],
  [4, "喂养/排便记录卡", "实用、低成本、高专业感"],
  [5, "APP注册引导卡", "后续服务和转化的核心入口"],
  [6, "新生儿在线问诊体验券", "承接出院后高频问题，快速建立信任"],
  [7, "纽贝甄选商城优惠券", "承接护肤、营养、智能硬件等复购场景"],
  [8, "棉柔巾/纸尿裤/隔尿垫基础套装", "提升礼包体积感和实用感"],
];

const wordingRows = [
  ["舒润护臀霜", "舒缓尿布区泛红不适，帮助减少摩擦刺激，形成肌肤保护屏障，适合红屁屁日常护理。", "治疗湿疹、快速治好红屁股、药膏级修复。"],
  ["舒润仿生胎脂霜", "仿生胎脂灵感，帮助舒缓干燥、干痒、泛红等不适，强化宝宝肌肤保湿与屏障护理。", "治疗湿疹、根治干痒、医学级治愈。"],
];

function applyBase(sheet) {
  sheet.showGridLines = false;
  sheet.freezePanes.freezeRows(2);
  sheet.getRange("A1:K1").format.fill = { color: colors.navy };
  sheet.getRange("A1:K1").format.font = { color: colors.white, bold: true, size: 14 };
  sheet.getRange("A1:K1").format.rowHeightPx = 34;
}

function styleHeader(range) {
  range.format.fill = { color: colors.teal };
  range.format.font = { color: colors.white, bold: true };
  range.format.wrapText = true;
  range.format.verticalAlignment = "center";
  range.format.horizontalAlignment = "center";
}

function styleBody(range) {
  range.format.font = { color: colors.text, size: 10 };
  range.format.wrapText = true;
  range.format.verticalAlignment = "top";
}

function styleNote(range) {
  range.format.fill = { color: colors.warm };
  range.format.font = { color: colors.text, italic: true };
  range.format.wrapText = true;
}

const main = workbook.worksheets.add("物料清单");
main.getRange("A1:F1").merge();
main.getRange("A1").values = [["纽贝出院大礼包物料清单建议"]];
main.getRange("A2:F2").values = [["模块", "类别", "产品/物料", "建议形式", "核心作用", "优先级"]];
main.getRange(`A3:F${materialRows.length + 2}`).values = materialRows;
main.tables.add(`A2:F${materialRows.length + 2}`, true, "MaterialsTable");
applyBase(main);
styleHeader(main.getRange("A2:F2"));
styleBody(main.getRange(`A3:F${materialRows.length + 2}`));
main.getRange("A:A").format.columnWidthPx = 110;
main.getRange("B:B").format.columnWidthPx = 110;
main.getRange("C:C").format.columnWidthPx = 190;
main.getRange("D:D").format.columnWidthPx = 130;
main.getRange("E:E").format.columnWidthPx = 440;
main.getRange("F:F").format.columnWidthPx = 80;
main.getRange(`A3:F${materialRows.length + 2}`).format.rowHeightPx = 45;
main.getRange(`F3:F${materialRows.length + 2}`).format.horizontalAlignment = "center";
main.getRange(`F3:F${materialRows.length + 2}`).conditionalFormats.add("containsText", {
  text: "高",
  format: { fill: { color: "#DFF3EA" }, font: { bold: true, color: "#156C4C" } },
});

const modules = workbook.worksheets.add("打包模块");
modules.getRange("A1:C1").merge();
modules.getRange("A1").values = [["建议打包成4个模块"]];
modules.getRange("A2:C2").values = [["模块", "内容组合", "作用"]];
modules.getRange("A3:C6").values = moduleRows;
modules.tables.add("A2:C6", true, "ModulesTable");
applyBase(modules);
styleHeader(modules.getRange("A2:C2"));
styleBody(modules.getRange("A3:C6"));
modules.getRange("A:A").format.columnWidthPx = 180;
modules.getRange("B:B").format.columnWidthPx = 430;
modules.getRange("C:C").format.columnWidthPx = 330;
modules.getRange("A3:C6").format.rowHeightPx = 60;

const priority = workbook.worksheets.add("核心推荐");
priority.getRange("A1:C1").merge();
priority.getRange("A1").values = [["预算有限时优先放入的8项"]];
priority.getRange("A2:C2").values = [["优先级", "产品/物料", "推荐理由"]];
priority.getRange("A3:C10").values = priorityRows;
priority.tables.add("A2:C10", true, "PriorityTable");
applyBase(priority);
styleHeader(priority.getRange("A2:C2"));
styleBody(priority.getRange("A3:C10"));
priority.getRange("A:A").format.columnWidthPx = 90;
priority.getRange("B:B").format.columnWidthPx = 260;
priority.getRange("C:C").format.columnWidthPx = 470;
priority.getRange("A3:C10").format.rowHeightPx = 42;
priority.getRange("A3:A10").format.horizontalAlignment = "center";

const wording = workbook.worksheets.add("功效表述");
wording.getRange("A1:C1").merge();
wording.getRange("A1").values = [["护肤品功效表述建议"]];
wording.getRange("A2:C2").values = [["产品", "建议表述", "不建议表述"]];
wording.getRange("A3:C4").values = wordingRows;
wording.tables.add("A2:C4", true, "WordingTable");
applyBase(wording);
styleHeader(wording.getRange("A2:C2"));
styleBody(wording.getRange("A3:C4"));
styleNote(wording.getRange("C3:C4"));
wording.getRange("A:A").format.columnWidthPx = 170;
wording.getRange("B:B").format.columnWidthPx = 500;
wording.getRange("C:C").format.columnWidthPx = 310;
wording.getRange("A3:C4").format.rowHeightPx = 75;

const summary = workbook.worksheets.add("说明");
summary.getRange("A1:D1").merge();
summary.getRange("A1").values = [["出院大礼包定位"]];
summary.getRange("A2:D2").merge();
summary.getRange("A2").values = [["以“新生儿回家第一周”为核心场景，用指导内容建立专业信任，用护肤小样解决高频护理痛点，用优惠券和 APP 服务完成长期健康管理转化。"]];
summary.getRange("A4:B8").values = [
  ["品牌调性", "医学为盾、专业守护成长；专业、严谨、有温度"],
  ["核心入口", "纽贝医生 APP：宝宝健康档案、育儿知识、成长记录、在线咨询"],
  ["产品承接", "纽贝甄选：润肤乳、抚触油、护臀膏、抑菌洗手液、无线电子体温计等"],
  ["礼包逻辑", "安心指导 + 即时刚需 + 产品体验 + 服务转化"],
  ["合规提醒", "护肤产品以舒缓、保湿、屏障护理为主，避免治疗、根治、药膏级等医疗化表述"],
];
applyBase(summary);
summary.getRange("A1:D1").format.fill = { color: colors.navy };
summary.getRange("A1:D1").format.font = { color: colors.white, bold: true, size: 15 };
summary.getRange("A2:D2").format.fill = { color: colors.mint };
summary.getRange("A2:D2").format.font = { color: colors.text, bold: true };
summary.getRange("A2:D2").format.wrapText = true;
summary.getRange("A2:D2").format.rowHeightPx = 70;
summary.getRange("A4:B8").format.wrapText = true;
summary.getRange("A4:A8").format.fill = { color: colors.teal };
summary.getRange("A4:A8").format.font = { color: colors.white, bold: true };
summary.getRange("B4:B8").format.fill = { color: colors.gray };
summary.getRange("A:A").format.columnWidthPx = 140;
summary.getRange("B:B").format.columnWidthPx = 650;
summary.getRange("A4:B8").format.rowHeightPx = 48;

await fs.mkdir(outputDir, { recursive: true });

const overview = await workbook.inspect({
  kind: "workbook,sheet,table",
  maxChars: 6000,
  tableMaxRows: 4,
  tableMaxCols: 6,
});
console.log(overview.ndjson);

const errors = await workbook.inspect({
  kind: "match",
  searchTerm: "#REF!|#DIV/0!|#VALUE!|#NAME\\?|#N/A",
  options: { useRegex: true, maxResults: 50 },
  summary: "final formula error scan",
});
console.log(errors.ndjson);

for (const sheetName of ["说明", "物料清单", "打包模块", "核心推荐", "功效表述"]) {
  const preview = await workbook.render({ sheetName, autoCrop: "all", scale: 1, format: "png" });
  const previewBytes = new Uint8Array(await preview.arrayBuffer());
  await fs.writeFile(`${outputDir}/${sheetName}.png`, previewBytes);
}

const xlsx = await SpreadsheetFile.exportXlsx(workbook);
await xlsx.save(outputPath);
console.log(`Saved ${outputPath}`);
