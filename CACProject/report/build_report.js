// =====================================================================================
//  build_report.js - builds the project report (.docx) from report/build/report_data.json
//  Every number comes from the data files; page numbers for the TOC / LOF / LOT come from
//  report/build/pages.json, written by verify_pages.py after rendering the PDF.
//  Run: node report/build_report.js
// =====================================================================================
const fs = require("fs");
const path = require("path");
const {
  Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell, ImageRun, Header, Footer,
  AlignmentType, WidthType, ShadingType, BorderStyle, VerticalAlign, PageNumber, NumberFormat,
  LevelFormat, HeadingLevel, TabStopType,
} = require("docx");

const ROOT = path.resolve(__dirname, "..");
const D = JSON.parse(fs.readFileSync(path.join(__dirname, "build", "report_data.json"), "utf8"));
const PAGES_FILE = path.join(__dirname, "build", "pages.json");
const PG = fs.existsSync(PAGES_FILE) ? JSON.parse(fs.readFileSync(PAGES_FILE, "utf8")) : {};
const M = D.M, O = M.overall;
const FONT = "Times New Roman", MONO = "Courier New";
const CW = 8666; // content width in twips (A4 11906 - 1800 - 1440)
const TITLE = "CUSTOMER ACQUISITION COST AND ROI ANALYSIS";
const HEADER_TEXT = "Customer Acquisition Cost and ROI Analysis – Data Analytics Project";

// ---------------------------------------------------------------- number formats
const n0 = (v) => Math.round(v).toLocaleString("en-US");
const inr = (v, dec = 2) => {
  const a = Math.abs(v), s = v < 0 ? "−" : "";
  if (a >= 1e7) return `${s}₹${(a / 1e7).toFixed(dec)} Cr`;
  if (a >= 1e5) return `${s}₹${(a / 1e5).toFixed(1)} L`;
  return `${s}₹${Math.round(a).toLocaleString("en-US")}`;
};
const inrK = (v) => `₹${(v / 1000).toFixed(1)}K`;
const p = (v, d = 1) => `${(v * 100).toFixed(d)}%`;
const pg = (v) => `${Math.round(v * 100).toLocaleString("en-US")}%`;
const sp = (v, d = 1) => `${v >= 0 ? "+" : "−"}${Math.abs(v * 100).toFixed(d)}%`;
const by = (k, name) => M[k][name];
const Y = (y) => M.by_year[String(y)];
const growth = (a, b) => b / a - 1;

// ---------------------------------------------------------------- registries for TOC / LOF / LOT
const toc = [], lof = [], lot = [];
let pendingBreak = false;
const takeBreak = () => { const b = pendingBreak; pendingBreak = false; return b; };
const pageOf = (key) => (PG[key] !== undefined ? String(PG[key]) : "?");

// ---------------------------------------------------------------- run / paragraph helpers
function runs(text, base = {}) {
  // **bold** markup inside strings
  const parts = String(text).split("**");
  return parts.map((t, i) => new TextRun({ text: t, font: FONT, size: base.size || 24, bold: base.bold || i % 2 === 1,
    italics: base.italics || false, color: base.color }));
}
function P(text, o = {}) {
  return new Paragraph({
    children: runs(text, o), alignment: o.align || AlignmentType.JUSTIFIED, pageBreakBefore: o.pb || takeBreak(),
    spacing: { before: o.before || 0, after: o.after !== undefined ? o.after : 200, line: o.line || 360 },
    keepNext: o.keepNext || false, indent: o.indent,
  });
}
const C = (text, o = {}) => P(text, { align: AlignmentType.CENTER, ...o });
function H2(text) {
  toc.push({ key: "S:" + text, text, level: 2 });
  return new Paragraph({ heading: HeadingLevel.HEADING_2, pageBreakBefore: takeBreak(),
    children: [new TextRun({ text, font: FONT, size: 28, bold: true, color: "000000" })] });
}
function H3(text) {
  return new Paragraph({ keepNext: true, spacing: { before: 160, after: 80 },
    children: [new TextRun({ text, font: FONT, size: 24, bold: true })] });
}
function chapter(n, title) {
  toc.push({ key: "CH" + n, text: `CHAPTER ${n}: ${title}`, level: 1, ch: n, title });
  pendingBreak = true;
  return [
    new Paragraph({ alignment: AlignmentType.CENTER, pageBreakBefore: true, spacing: { before: 4200, after: 120 },
      children: [new TextRun({ text: `CHAPTER ${n}`, font: FONT, size: 36, bold: true })] }),
    new Paragraph({ alignment: AlignmentType.CENTER, spacing: { before: 0, after: 120 },
      children: [new TextRun({ text: title, font: FONT, size: 36, bold: true })] }),
  ];
}
function backTitle(text, key) { // References / Appendix headings (own page)
  toc.push({ key, text, level: 1, exact: text });
  return new Paragraph({ alignment: AlignmentType.CENTER, pageBreakBefore: true, spacing: { before: 0, after: 240 },
    children: [new TextRun({ text, font: FONT, size: 28, bold: true })] });
}
function frontTitle(text, color) {
  return new Paragraph({ alignment: AlignmentType.CENTER, pageBreakBefore: true, spacing: { before: 0, after: 300 },
    children: [new TextRun({ text, font: FONT, size: 28, bold: true, color })] });
}
let listInstance = 0;
function bullets(items) {
  return items.map((t) => new Paragraph({ numbering: { reference: "bullets", level: 0 }, alignment: AlignmentType.JUSTIFIED,
    spacing: { after: 100, line: 300 }, children: runs(t) }));
}
function numbered(items) {
  listInstance += 1; const inst = listInstance;
  return items.map((t) => new Paragraph({ numbering: { reference: "numbers", level: 0, instance: inst },
    alignment: AlignmentType.LEFT, spacing: { after: 80, line: 300 }, children: runs(t) }));
}
function code(text) {
  return String(text).replace(/\t/g, "    ").replace(/\s+$/, "").split("\n").map((line) => new Paragraph({
    shading: { fill: "F2F3F5", type: ShadingType.CLEAR, color: "auto" }, spacing: { before: 0, after: 0, line: 240 },
    indent: { left: 120, right: 120 },
    children: [new TextRun({ text: line.length ? line : " ", font: MONO, size: 15 })],
  })).concat([new Paragraph({ spacing: { after: 120 }, children: [] })]);
}

// ---------------------------------------------------------------- tables
const BORDER = { style: BorderStyle.SINGLE, size: 4, color: "808080" };
const NOB = { style: BorderStyle.NONE, size: 0, color: "FFFFFF" };
function cell(text, w, o = {}) {
  const paras = String(text).split("\n").map((t) => new Paragraph({
    alignment: o.align || AlignmentType.LEFT, spacing: { before: 0, after: 0, line: 260 },
    children: runs(t, { size: o.size || 20, bold: o.bold, color: o.color }),
  }));
  return new TableCell({
    width: { size: w, type: WidthType.DXA }, verticalAlign: VerticalAlign.CENTER,
    shading: o.fill ? { fill: o.fill, type: ShadingType.CLEAR, color: "auto" } : undefined,
    margins: { top: 40, bottom: 40, left: 90, right: 90 },
    borders: o.noBorder ? { top: NOB, bottom: NOB, left: NOB, right: NOB } : { top: BORDER, bottom: BORDER, left: BORDER, right: BORDER },
    children: paras,
  });
}
function grid(headers, rows, widths, o = {}) {
  const sum = widths.reduce((a, b) => a + b, 0);
  const W = widths.map((w) => Math.round((w * (o.width || CW)) / sum));
  W[W.length - 1] += (o.width || CW) - W.reduce((a, b) => a + b, 0);
  const trs = [];
  if (headers) trs.push(new TableRow({ tableHeader: true, children: headers.map((h, i) => cell(h, W[i], { bold: true, fill: "D9E2F3", size: o.size })) }));
  rows.forEach((r) => trs.push(new TableRow({ cantSplit: true, children: r.map((v, i) => cell(v, W[i], {
    size: o.size, bold: o.boldRows && o.boldRows(r), align: o.align && o.align[i], noBorder: o.noBorder })) })));
  return new Table({ width: { size: o.width || CW, type: WidthType.DXA }, columnWidths: W, rows: trs,
    alignment: o.center ? AlignmentType.CENTER : undefined });
}
function tableBlock(num, title, headers, rows, widths, o = {}) {
  lot.push({ key: "T:" + num, num, title });
  return [new Paragraph({ keepNext: true, pageBreakBefore: takeBreak(), spacing: { before: 160, after: 100 },
    children: [new TextRun({ text: `Table ${num}: ${title}`, font: FONT, size: 22, bold: true })] }),
  grid(headers, rows, widths, o), new Paragraph({ spacing: { after: 160 }, children: [] })];
}

// ---------------------------------------------------------------- figures
function pngSize(file) { const b = fs.readFileSync(file); return [b.readUInt32BE(16), b.readUInt32BE(20)]; }
function figure(num, title, file, widthIn = 5.9) {
  lof.push({ key: "F:" + num, num, title });
  const [w, h] = pngSize(file); const wpx = Math.round(widthIn * 96); const hpx = Math.round((wpx * h) / w);
  return [
    new Paragraph({ alignment: AlignmentType.CENTER, keepNext: true, pageBreakBefore: takeBreak(), spacing: { before: 120, after: 80 },
      children: [new ImageRun({ type: "png", data: fs.readFileSync(file), transformation: { width: wpx, height: hpx },
        altText: { title: `Fig ${num}`, description: title, name: `Fig ${num}` } })] }),
    new Paragraph({ alignment: AlignmentType.CENTER, spacing: { after: 240 },
      children: [new TextRun({ text: `Fig ${num} ${title}`, font: FONT, size: 20, bold: true, italics: true })] }),
  ];
}
const EDA = (f) => path.join(ROOT, "eda", f), RF = (f) => path.join(ROOT, "report", "figures", f), SCR = (f) => path.join(ROOT, "screens", f);

// =====================================================================================
//  FRONT MATTER
// =====================================================================================
const front = [];
const coverLine = (t, o = {}) => C(t, { after: o.after ?? 60, line: 360, size: o.size, bold: o.bold, italics: o.italics, before: o.before });
front.push(
  coverLine("A MINI PROJECT REPORT ON", { bold: true, before: 600 }),
  coverLine(TITLE, { bold: true, size: 32 }),
  coverLine("(A Data Analytics Project using Microsoft Excel and Power BI)", { italics: true, size: 22, after: 400 }),
  coverLine("[COLLEGE NAME]", { bold: true, size: 28 }),
  coverLine("(Approved by AICTE, New Delhi & Affiliated to [UNIVERSITY NAME], [City])", { size: 20 }),
  coverLine("Accredited by NBA and NAAC with '[Grade]' Grade", { size: 20 }),
  coverLine("[College Address, District – PIN Code]", { size: 20, after: 240 }),
);
front.push(new Table({ alignment: AlignmentType.CENTER, width: { size: 2600, type: WidthType.DXA }, columnWidths: [2600],
  rows: [new TableRow({ height: { value: 1300, rule: "atLeast" }, children: [new TableCell({ width: { size: 2600, type: WidthType.DXA }, verticalAlign: VerticalAlign.CENTER,
    borders: ["top", "bottom", "left", "right"].reduce((a, k) => ({ ...a, [k]: { style: BorderStyle.DASHED, size: 6, color: "999999" } }), {}),
    children: [new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ text: "[College Logo]", font: FONT, size: 20, color: "999999" })] })] })] })] }));
front.push(
  coverLine("(Submitted in partial fulfilment of the academic requirements of B.Tech in", { size: 22, before: 300 }),
  coverLine("DEPARTMENT OF [BRANCH NAME])", { size: 22, bold: true, after: 200 }),
  coverLine("By", { size: 22, after: 120 }),
);
front.push(grid(["Student Name", "Roll Number"], [1, 2, 3, 4, 5].map((i) => [`[STUDENT NAME ${i}]`, `[ROLL NO ${i}]`]), [1, 1],
  { width: 4400, center: true, noBorder: true, size: 22 }));
front.push(
  coverLine("Under the Esteemed Guidance of", { size: 22, before: 300 }),
  coverLine("**[GUIDE NAME]**, [Designation]", { size: 22 }),
  coverLine("[ACADEMIC YEAR]", { size: 22, bold: true, before: 120 }),
);

// Certificate
front.push(frontTitle("[COLLEGE NAME]"));
front.push(C("(Approved by AICTE, Affiliated to [UNIVERSITY NAME], Accredited by NAAC)", { size: 20, after: 40 }),
  C("[College Address]", { size: 20, after: 300 }), C("CERTIFICATE", { bold: true, size: 28, color: "C00000", after: 300 }));
front.push(P(`This is to certify that the mini project report entitled **"${TITLE}"** being submitted by [STUDENT NAME 1] ([ROLL NO 1]), [STUDENT NAME 2] ([ROLL NO 2]), [STUDENT NAME 3] ([ROLL NO 3]), [STUDENT NAME 4] ([ROLL NO 4]) and [STUDENT NAME 5] ([ROLL NO 5]) in partial fulfilment for the award of the degree of Bachelor of Technology in [BRANCH NAME], [UNIVERSITY NAME], is a record of bonafide work carried out under my guidance and supervision. The results embodied in this project report have not been submitted to any other University or Institute for the award of any Degree or Diploma.`));
front.push(new Paragraph({ spacing: { after: 300 }, children: [] }));
front.push(grid(null, [["**Internal Guide**", "**Project Co-ordinator**", "**Head of the Department**"],
  ["[GUIDE NAME]", "[CO-ORDINATOR NAME]", "[HOD NAME]"], ["Department of [Branch]", "Department of [Branch]", "Department of [Branch]"],
  [" ", " ", " "], ["Signature:", "Signature:", "Signature:"]], [1, 1, 1], { noBorder: true, align: [AlignmentType.CENTER, AlignmentType.CENTER, AlignmentType.CENTER] }));
front.push(new Paragraph({ spacing: { after: 400 }, children: [] }));
front.push(grid(null, [["**Internal Examiner**", "**External Examiner**"], [" ", " "], [" ", " "], ["Signature:", "Signature:"]], [1, 1],
  { noBorder: true, width: 6000, center: true, align: [AlignmentType.CENTER, AlignmentType.CENTER] }));

// Declaration
front.push(frontTitle("DECLARATION"));
front.push(P(`We declare that this project report titled **${TITLE}** submitted in partial fulfilment of the degree of B.Tech in [BRANCH NAME] is a record of original work carried out by us under the supervision of [GUIDE NAME], and has not formed the basis for the award of any other degree or diploma, in this or any other Institute or University. In keeping with the ethical practice in reporting scientific information, due acknowledgements have been made wherever the findings of others have been cited. The dataset used in this project is synthetic and was generated for teaching purposes.`));
front.push(P("By", { after: 120 }));
front.push(grid(["Student Name", "Roll Number", "Signature"], [1, 2, 3, 4, 5].map((i) => [`[STUDENT NAME ${i}]`, `[ROLL NO ${i}]`, ""]), [3, 2, 2], { width: 5600 }));
front.push(P(" ", { after: 200 }), P("DATE:", { after: 200 }), P("PLACE:"));

// Acknowledgement
front.push(frontTitle("ACKNOWLEDGEMENT"));
[
  "We would like to express our sincere gratitude to **[COLLEGE NAME]** for providing us with the platform and resources to complete our project successfully. The institution has played a significant role in shaping us into competent engineering graduates.",
  "Our deepest thanks go to **[PRINCIPAL NAME]**, Principal of [College Short Name], for providing a conducive learning environment and for his/her constant support throughout our academic journey.",
  "We are extremely grateful to **[HOD NAME]**, Head of the Department of [BRANCH NAME], for the cooperation and encouragement extended to us. Their support was invaluable in completing our project.",
  "Our sincere thanks to **[CO-ORDINATOR NAME]**, Project Co-ordinator, Department of [BRANCH NAME], who served as our project in-charge. The expert advice, constructive feedback during review sessions and constant monitoring were instrumental in the completion of this project.",
  "We express our heartfelt gratitude to our guide, **[GUIDE NAME]**, [Designation], Department of [BRANCH NAME], for constant motivation, intellectual suggestions and guidance throughout the duration of the project.",
  "We also thank the trainers of **Teks Academy** for the hands-on sessions on Microsoft Excel, Power Query, data modelling, DAX and Power BI report design that made this project possible.",
  "Finally, we would like to thank all the faculty members, the Project Review Committee (PRC) members and the supporting staff of the Department of [BRANCH NAME] for their valuable help and assistance throughout.",
].forEach((t) => front.push(P(t, { line: 300, after: 160 })));

// Vision & mission
front.push(frontTitle("VISION AND MISSION OF THE DEPARTMENT"));
front.push(P("**Vision of the Department:** [To be a recognized centre of Computer Science education with values and quality research.]"));
front.push(P("**Mission of the Department:**", { after: 120 }));
front.push(grid(["Mission", "Statement"], [["DM1", "[Impart high quality professional training with an emphasis on basic principles of Computer Science and allied engineering.]"],
  ["DM2", "[Imbibe social awareness and responsibility to serve the society.]"],
  ["DM3", "[Provide academic facilities, organize collaborated activities to enable overall development of stakeholders.]"]], [1, 6], { width: 6400 }));
front.push(P(" ", { after: 120 }), P("**Programme Educational Objectives (PEO):**", { after: 120 }));
front.push(...bullets([
  "**PEO1:** [Graduates will be able to synthesize mathematics, science, engineering fundamentals, laboratory and work-based experiences to formulate and solve problems proficiently in Computer Science and Engineering and related domains.]",
  "**PEO2:** [Graduates will be prepared to communicate effectively and work in multidisciplinary engineering projects following the ethics in their profession.]",
  "**PEO3:** [Graduates will recognize the importance of and acquire the skill of independent learning to shine as experts in the field with a sound knowledge.]",
]));




// Abstract
const y23 = Y(2023), y24 = Y(2024), y25 = Y(2025);
const gC24 = growth(y23.Customers, y24.Customers), gC25 = growth(y24.Customers, y25.Customers), gS24 = growth(y23["Marketing Spend"], y24["Marketing Spend"]), gS25 = growth(y24["Marketing Spend"], y25["Marketing Spend"]);
const chn = M.by_channel, pc = M.paid_cac, ac = M.activation, ob = M.onboarding, cp = M.coupon, pa = M.pareto, plan = M.by_plan, seg = M.by_segment;
const achC = M.achievement_by_channel, achY = M.achievement_by_year, cr = M.cohort_roi, CS = D.coupon_survival;
const ev = chn["Events & Trade Shows"], meta = chn["Meta Ads"], goo = chn["Google Search"], yt = chn["YouTube Ads"], cap = chn["CA Partner Referrals"], ref = chn["Customer Referrals"], fld = chn["Field Sales"], org = chn["Organic / SEO"];
const x1 = (v) => `${Number(v).toFixed(1)}`, x2 = (v) => `${Number(v).toFixed(2)}`;
const rs = (v) => `₹${n0(v)}`;
const xx = (v) => `${Number(v).toFixed(1)}x`;
const bn = M.by_month_no_coupon; const bnAvg = Object.values(bn).reduce((a, b) => a + b, 0) / 12;
const idx = (mo) => Math.round(bn[String(mo)] / bnAvg * 100);
const chO = Object.entries(chn).sort((a, b) => b[1]["LTV:CAC"] - a[1]["LTV:CAC"]);
const acO = Object.entries(achC).sort((a, b) => b[1].ach - a[1].ach);
const roiY = (y) => cr[y].gp / cr[y].spend - 1;

front.push(frontTitle("ABSTRACT"));
front.push(P("Software-as-a-service (SaaS) companies in India spend heavily to win small-business customers through online ads, sales agents, partners, referrals and events. Each channel reports how many customers it brought, but not whether those customers are worth what they cost. Two numbers answer that question: customer acquisition cost (CAC), the marketing spend per new customer, and lifetime value (LTV), the gross profit a customer brings before they leave. This project applies an end-to-end data analytics process to the acquisition data of a fictional Pune-based billing-software company, Khata Cloud, to measure CAC, LTV, payback and return on investment (ROI) by channel, plan, segment and city, and presents the answers in an interactive Power BI dashboard.", { line: 330 }));
front.push(P(`The study uses a dataset of ${n0(D.rows.fact)} paying customers acquired from January 2023 to December 2025 through ${D.rows.channels} channels, in ${D.rows.segments} business segments and ${D.cities} Indian cities, together with monthly spend, leads, trials, targets and budgets per channel, prepared in Microsoft Excel as eight related tables. The work follows the CRISP-DM methodology: eight business questions were defined; the data passed ${D.dq.length} data-quality checks; Power Query was used to clean and enrich it, including gross profit, activation bands and a six-month survival flag; a star-schema model with a Date table and ${D.measures.length} DAX measures was built; exploratory data analysis (EDA) answered the questions; and a five-page dashboard was designed. Every key figure was reconciled against ${D.validation_total} Excel control totals and ${D.tests.length} DAX unit tests.`, { line: 330 }));
front.push(P(`New customers grew by ${p(gC24)} in 2024 and ${p(gC25)} in 2025 while spend grew by ${p(gS24)} and ${p(gS25)}. Over three years the company spent ${inr(O["Marketing Spend"])} at a blended CAC of ${rs(O.CAC)}, against an LTV of ${rs(O.LTV)} (LTV:CAC ${x2(O["LTV:CAC"])}), with a payback of ${x1(O["CAC Payback (months)"])} months. The analysis finds that Events & Trade Shows is the only channel whose customers are worth less than they cost (LTV:CAC ${x2(ev["LTV:CAC"])}); that Meta Ads has the lowest paid CAC but the highest churn; that customers who send their first invoice within a day are far more likely to survive six months than those who take a month (r = ${ac.r.toFixed(2)}); that WhatsApp onboarding halved early churn; that the top 20% of customers bring ${p(pa.top20_share, 0)} of revenue; and that a Diwali discount coupon brought customers who mostly left when the discount ended. The report ends with recommendations based on these findings.`, { line: 330 }));
front.push(P("**Keywords:** Data Analytics, Customer Acquisition Cost, Lifetime Value, LTV:CAC, Payback, Marketing ROI, Churn, SaaS, CRISP-DM, Exploratory Data Analysis, Power BI, Power Query, DAX, Star Schema, Microsoft Excel", { line: 330 }));

// =====================================================================================
//  BODY
// =====================================================================================
const body = [];

// ---------------------------------------------------------------- Chapter 1
body.push(...chapter(1, "INTRODUCTION"));
body.push(H2("1.1 Background"));
body.push(P("Data analytics is the process of examining data to find patterns, answer questions and support decisions. For a subscription business, the most important analytical question is whether growth is profitable. Every new customer has a price, paid through advertising, sales salaries, partner commissions or event stalls, and every customer pays back that price only slowly, month by month, until they cancel. Marketing data therefore has to be joined with billing data before anyone can say whether a channel creates or destroys value."));
body.push(P("Subscription analytics uses a small set of measures. Customer acquisition cost (CAC) is marketing spend divided by the number of new paying customers. Average revenue per user (ARPU) is revenue per customer per month, and monthly churn is the share of customers who cancel in an average month. Lifetime value (LTV) is the gross profit a customer is expected to bring before they leave; with a constant churn rate it equals ARPU x gross margin / monthly churn. The LTV:CAC ratio compares what a customer is worth with what they cost (a ratio of 3 or more is the common SaaS benchmark), and CAC payback is the number of months of gross profit needed to recover CAC. Analytics is usually described at four levels: descriptive (\"what happened?\"), diagnostic (\"why did it happen?\"), predictive (\"what will happen?\") and prescriptive (\"what should we do?\"). This project concentrates on descriptive and diagnostic analytics and ends with prescriptive recommendations."));
body.push(H2("1.2 Problem Statement"));
body.push(P(`Khata Cloud sells GST billing, inventory and accounting software to small Indian businesses (kirana stores, pharmacies, restaurants, apparel and electronics shops and service businesses) on three monthly plans. It acquires customers through ${D.rows.channels} channels: Google, Meta and YouTube ads, a field sales team, chartered-accountant (CA) partners, customer referrals, events and trade shows, and organic search. The marketing team reports leads and sign-ups by channel, the sales team tracks agent costs, and the finance team tracks subscription revenue, but nobody links what a customer cost to what that customer has paid. Management cannot answer basic questions with confidence: what a customer costs in each channel, which channels bring customers worth more than they cost, how long spend takes to pay back, why customers churn, whether the 2024 onboarding programme worked, how concentrated revenue is, whether targets and budgets are met, and whether discount campaigns bring good customers.`));
body.push(P("The problem is to analyse three years of acquisition and billing data systematically, answer these questions with evidence, and deliver the answers as an interactive dashboard that the marketing, sales and finance teams can explore and refresh themselves."));
body.push(H2("1.3 Objectives"));
body.push(...numbered([
  `To prepare and document a realistic customer-acquisition dataset of ${n0(D.rows.fact)} customers in Microsoft Excel.`,
  "To profile the data, assess its quality and describe it with summary statistics.",
  "To clean and enrich the data in Power Query, including gross profit, activation bands and a six-month survival flag, and build a star-schema data model in Power BI.",
  "To define the key performance indicators (KPIs) of acquisition efficiency, retention and return and implement them as DAX measures.",
  "To perform exploratory data analysis that answers eight business questions.",
  "To design and build an interactive five-page Power BI dashboard.",
  "To validate all results against independent Excel and Python control totals.",
  "To present findings and recommendations for the marketing budget and customer onboarding.",
]));
body.push(H2("1.4 Business Questions"));
body.push(P("The analysis is guided by the following questions, agreed with the business before the data work started. Each is answered in Chapter 7 and summarised in Chapter 9."));
const BQ = [
  ["BQ1", "How are new customers, marketing spend and CAC trending, and how seasonal are sign-ups?", "Chief Executive Officer"],
  ["BQ2", "Which channels bring customers worth more than they cost (LTV:CAC, payback, realised ROI)?", "Chief Marketing Officer / Finance"],
  ["BQ3", "Does a cheap CAC mean a good channel, or do cheap customers churn faster?", "Growth Team"],
  ["BQ4", "How does activation speed (days to the first invoice) affect retention?", "Customer Success"],
  ["BQ5", "Did the WhatsApp onboarding programme launched in July 2024 improve activation and early churn?", "Product / Customer Success"],
  ["BQ6", "How concentrated is revenue across customers, and which plans and store counts drive it?", "Head of Sales"],
  ["BQ7", "Are new-customer targets and budgets met by channel, and how do cities and regions compare?", "Finance / Regional Managers"],
  ["BQ8", "Did the DIWALI70 discount coupon bring customers who stay?", "Marketing"],
];
body.push(...tableBlock("1.1", "Business questions addressed by the project", ["No.", "Business Question", "Stakeholder"], BQ, [0.7, 5.3, 2]));
body.push(H2("1.5 Scope and Limitations"));
body.push(P(`The project covers descriptive and diagnostic analysis of customers acquired from ${D.date_min} to ${D.date_max}, their revenue up to 31 December 2025, and the monthly spend, leads, trials, targets and budgets of ${D.rows.channels} channels, for customers in ${D.cities} cities across ${D.states} states. The dataset is synthetic: it was generated with realistic business rules for teaching, so the findings describe this dataset and not a real company. Each customer is credited to one channel (last touch before sign-up); spend is recorded by channel and month only, so CAC cannot be split by plan, segment or city; LTV uses the observed churn rate and assumes it stays constant. Upgrades, downgrades, add-on sales, taxes, overheads and multi-touch attribution are outside the scope and listed as future work.`));
body.push(H2("1.6 Organisation of the Report"));
body.push(P("Chapter 2 reviews the literature on business intelligence, analytics methods, dashboard design and customer-acquisition economics. Chapter 3 describes the methodology and tools. Chapter 4 describes the dataset and its quality, Chapter 5 the data preparation, and Chapter 6 the data model and KPIs. Chapter 7 presents the exploratory data analysis, Chapter 8 the dashboard, and Chapter 9 the validation, findings and recommendations. Chapter 10 concludes the report. The appendices contain the full Power Query code, DAX measures, unit tests and run instructions."));

// ---------------------------------------------------------------- Chapter 2
body.push(...chapter(2, "LITERATURE REVIEW"));
body.push(H2("2.1 Business Intelligence and Data Analytics"));
body.push(P("Business Intelligence (BI) is the set of processes and technologies that turn operational data into information for decisions. Early BI produced fixed monthly reports from central databases; spreadsheets then moved analysis to business users; and today self-service BI tools such as Microsoft Power BI, Tableau and Qlik connect to data directly, combine several tables in one model and publish interactive dashboards that update when the data changes. Subscription companies use BI to join marketing, sales and billing data, because each system on its own shows only part of the customer's economics."));
body.push(H2("2.2 Types of Analytics"));
body.push(P("Analytics is commonly classified as descriptive, diagnostic, predictive and prescriptive. Descriptive analytics summarises historical data with totals, averages and trends. Diagnostic analytics explains results by breaking them down by dimensions such as channel, plan or segment. Predictive analytics uses statistical or machine-learning models to forecast, for example which customers will churn, and prescriptive analytics recommends actions such as moving budget between channels. Most acquisition dashboards, including this project, combine descriptive and diagnostic analytics and use them to support prescriptive recommendations."));
body.push(H2("2.3 Analytics Process Models"));
body.push(P("The Cross-Industry Standard Process for Data Mining (CRISP-DM) is the most widely used process model for analytics projects [1]. It has six phases: Business Understanding, Data Understanding, Data Preparation, Modelling, Evaluation and Deployment. The phases are iterative: findings in a later phase often send the analyst back to an earlier one. Other process models include KDD (Knowledge Discovery in Databases), SEMMA (Sample, Explore, Modify, Model, Assess) and Microsoft's Team Data Science Process. This project follows CRISP-DM because it is tool-neutral and starts from business questions."));
body.push(H2("2.4 Exploratory Data Analysis"));
body.push(P("Exploratory Data Analysis (EDA), introduced by John Tukey, is the practice of studying data with summary statistics and visualisations before drawing conclusions [2]. EDA reveals distributions, outliers, trends and relationships, and checks assumptions. Typical techniques include descriptive statistics, time-series plots, grouped bar charts, scatter plots and correlation analysis. In customer data, EDA also includes cohort analysis, which follows groups of customers who joined at the same time and compares how many are still active after each month."));
body.push(H2("2.5 Dimensional Modelling"));
body.push(P("Ralph Kimball's dimensional modelling organises analytical data into fact tables, which record measurable events such as a customer's sign-up and revenue, and dimension tables, which describe the context: channel, plan, segment, location and date [3]. The star schema, with one fact table linked to its dimensions by one-to-many relationships, is simple and fast to query. Microsoft recommends the star schema as the preferred design for Power BI models [11], and DAX measures written on a star schema are shorter and easier to test [6]."));
body.push(H2("2.6 Dashboard Design"));
body.push(P("Stephen Few defines a dashboard as a visual display of the most important information needed to achieve one or more objectives, arranged on a single screen so it can be monitored at a glance [4]. Good practice includes placing key numbers first, choosing the chart type by the comparison being made (bars for ranking, lines for trends, scatter plots for relationships), using few colours and using colour only to highlight exceptions such as losses or missed targets. Knaflic adds that every chart should state its message in the title so that the reader knows what to look for [5]."));
body.push(H2("2.7 Customer Acquisition Economics and Related Work"));
body.push(P("Gupta, Lehmann and Stuart showed that the value of a firm's customers can be estimated from acquisition cost, margin and retention, and that a one-point improvement in retention is worth far more than the same improvement in margin or acquisition cost [7]. Fader and Hardie explained how retention curves and survival measures describe how long subscription customers stay, and warned that customers acquired recently have not yet had the chance to churn, so cohorts must be compared on equal time windows [8]. Reichheld and Sasser found that small increases in retention raise profits sharply in service businesses [9]. Farris and colleagues define the standard marketing metrics used in this project, including CAC, customer lifetime value and return on marketing investment [10]. Skok's widely used SaaS guidance proposes an LTV:CAC ratio above 3 and a CAC payback under 12 months as signs of a healthy business [12]. Most public Power BI marketing projects stop at spend and sign-ups by channel. This project joins acquisition spend with billing, churn and activation data for an Indian small-business SaaS company and documents the full process from business questions to validated results."));

// ---------------------------------------------------------------- Chapter 3
body.push(...chapter(3, "METHODOLOGY AND TOOLS"));
body.push(H2("3.1 Methodology: CRISP-DM"));
body.push(P("The project follows the six CRISP-DM phases. Figure 3.1 shows what was done in each phase and Table 3.1 lists the activities, outputs and the chapter that describes them."));
body.push(...figure("3.1", "CRISP-DM Methodology Applied to the Project", RF("fig3_1_crisp_dm.png"), 5.6));
body.push(...tableBlock("3.1", "CRISP-DM phases and project activities", ["Phase", "Activities in this project", "Output", "Chapter"], [
  ["Business Understanding", "Interview stakeholders, define 8 business questions and the KPIs that answer them", "BQ table, KPI list", "1, 6"],
  ["Data Understanding", `Load the workbook, document every column, run ${D.dq.length} data-quality checks, summary statistics`, "Data dictionary, DQ results", "4"],
  ["Data Preparation", "Power Query: data types, trimming, plan-margin merge, gross profit, activation, tenure and store bands, survival flag", "Clean, typed tables", "5"],
  ["Modelling", `Star schema, relationships, Date table, calculated columns, ${D.measures.length} DAX measures`, "Power BI data model", "6"],
  ["Evaluation", `EDA for each BQ; reconcile Excel, Python and Power BI; ${D.tests.length} DAX unit tests`, "Findings, validation table", "7, 9"],
  ["Deployment", "Five-page interactive dashboard, report and recommendations", "Dashboard, report", "8, 9"],
], [2, 4.2, 1.9, 1.2]));
body.push(H2("3.2 Project Workflow"));
body.push(P("Data flows from a Python generator into the Excel workbook, through Power Query into the in-memory data model, where DAX measures calculate the KPIs that the report pages display. The same figures are computed independently in Excel formulas and in Python, so every number on the dashboard can be checked (Figure 3.2)."));
body.push(...figure("3.2", "Project Workflow and Architecture", RF("fig3_2_workflow.png"), 5.9));
body.push(H2("3.3 Tools and Technologies"));
body.push(...tableBlock("3.2", "Tools used in the project", ["Tool", "Purpose in this project"], [
  ["Microsoft Excel", "Stores the eight source tables as named Excel Tables; Data Dictionary; Validation sheet with live control-total formulas"],
  ["Power Query (M)", "Loads the tables through a FilePath parameter, sets data types, merges the plan margin, adds gross profit, bands and the six-month survival flag"],
  ["Power BI Desktop", "Data model (star schema), relationships, report pages, slicers, drill-through and tooltip pages"],
  ["DAX", `Date table, calculated columns and ${D.measures.length} measures for KPIs, unit economics, time intelligence, target vs actual, ranking and dynamic formatting`],
  ["DAX query view", `Creates all measures in one step and runs the ${D.tests.length} unit tests`],
  ["Python (pandas, NumPy, matplotlib, openpyxl)", "Generates the synthetic data, builds the workbook, computes independent check values and draws the EDA charts (trainer scripts)"],
  ["Microsoft Word", "Project report"],
], [2.2, 6]));
body.push(H2("3.4 Hardware and Software Requirements"));
body.push(...tableBlock("3.3", "Hardware requirements", ["Component", "Minimum Specification"], [
  ["Processor", "Intel Core i3 / AMD Ryzen 3 or better (64-bit)"], ["RAM", "8 GB (16 GB recommended)"],
  ["Storage", "2 GB free disk space"], ["Display", "1366 x 768 (1920 x 1080 recommended for dashboard design)"],
], [2, 6]));
body.push(...tableBlock("3.4", "Software requirements", ["Component", "Specification"], [
  ["Operating system", "Windows 10 or 11, 64-bit (Power BI Desktop runs on Windows only)"],
  ["Spreadsheet", "Microsoft Excel 2016 or later / Microsoft 365"],
  ["BI tool", "Power BI Desktop, latest version (free download from Microsoft)"],
  ["Optional (trainers)", "Python 3.10 or later with pandas, NumPy, matplotlib and openpyxl"],
  ["Documentation", "Microsoft Word 2016 or later"],
], [2, 6]));

// ---------------------------------------------------------------- Chapter 4
body.push(...chapter(4, "DATA UNDERSTANDING"));
body.push(H2("4.1 Data Source"));
body.push(P("The dataset represents a fictional Pune-based SaaS company, Khata Cloud, that sells GST billing, inventory and accounting software to small Indian businesses. It imitates an export from the company's subscription-billing system joined to its marketing records: each row of the fact table is one paying customer (after a 14-day free trial), with their channel, plan, business segment, city, activation and revenue up to 31 December 2025, and a separate table holds monthly spend, leads and trials by channel. The data was generated with a Python script using a fixed random seed, so it can be reproduced exactly, and it follows realistic business rules:"));
body.push(...bullets([
  "Sign-ups grow every year and follow the Indian business calendar: high at the financial-year turn (March-April), low during the festive season (October-November).",
  "Each channel has its own cost per customer, trial-to-paid conversion, plan mix and churn; paid digital ads get more expensive every year.",
  "Plans are priced at ₹399, ₹899 and ₹1,799 a month, with a charge for each extra store; bigger plans and multi-store customers churn less.",
  "Customers who send their first invoice quickly stay longer; restaurants churn most and pharmacies least.",
  "WhatsApp-guided onboarding started on 1 July 2024 for every new customer.",
  "A DIWALI70 coupon (70% off the first three months) ran from 15 October to 30 November 2024.",
]));
body.push(H2("4.2 Dataset Overview"));
body.push(...tableBlock("4.1", "Tables in the dataset", ["Table", "Type", "Rows", "Columns", "Grain (one row is…)"], [
  ["Customers", "Fact", n0(D.rows.fact), D.cols.fact, "One paying customer"],
  ["Channels", "Dimension", D.rows.channels, D.cols.channels, "One acquisition channel"],
  ["Plans", "Dimension", D.rows.plans, D.cols.plans, "One subscription plan"],
  ["Segments", "Dimension", D.rows.segments, D.cols.segments, "One type of business"],
  ["Geography", "Dimension", D.rows.geo, D.cols.geo, "One city"],
  ["ChannelSpend", "Lookup", D.rows.spend, D.cols.spend, "One channel in one month (spend, leads, trials)"],
  ["Targets", "Lookup", D.rows.targets, D.cols.targets, "One channel in one month (target customers, budget)"],
  ["KPIThresholds", "Lookup", D.rows.kpi, D.cols.kpi, "One KPI threshold"],
], [2, 1.3, 0.9, 1, 3.4]));
body.push(P(`The Customers table holds ${n0(O.Customers)} customers who signed up from ${D.date_min} to ${D.date_max}: ${n0(O["Active Customers"])} were still active on 31 December 2025 and ${n0(O["Churned Customers"])} had churned. Together they were billed for ${n0(O["Customer-Months"])} months and paid ${inr(O["Revenue to Date"])}. The ChannelSpend table records ${inr(O["Marketing Spend"])} of spend, ${n0(O.Leads)} leads and ${n0(O.Trials)} free trials. Tables 4.2 and 4.3 list the channels, plans and segments.`));
body.push(...tableBlock("4.2", "Channels", ["ID", "Channel", "Group", "Cost Model", "Paid Media"], D.chan_tbl, [0.7, 2.3, 1.5, 2.8, 1.0], { size: 18 }));
body.push(...tableBlock("4.3", "Plans and segments", ["ID", "Name", "Details"],
  [...D.plan_tbl.map((r) => [r[0], r[1], `₹${n0(+r[2])} per month, ₹${n0(+r[3])} per extra store above ${r[5]} included; gross margin ${p(+r[4], 0)}`]),
   ...D.seg_tbl.map((r) => [r[0], r[1], r[2]])], [0.7, 2.4, 5.4], { size: 18 }));
body.push(H2("4.3 Data Dictionary"));
const dictFor = (t) => D.dict.filter((r) => r[0] === t).map((r) => [r[1], r[2], r[3]]);
body.push(...tableBlock("4.4", "Customers (fact table)", ["Column", "Data Type", "Description"], dictFor("Customers"), [2.1, 1.4, 4.9], { size: 18 }));
body.push(...tableBlock("4.5", "Channels, Plans, Segments and Geography", ["Column", "Data Type", "Description"],
  [...dictFor("Channels").map((r) => ["Channels: " + r[0], r[1], r[2]]), ...dictFor("Plans").map((r) => ["Plans: " + r[0], r[1], r[2]]),
   ...dictFor("Segments").map((r) => ["Segments: " + r[0], r[1], r[2]]), ...dictFor("Geography").map((r) => ["Geography: " + r[0], r[1], r[2]])], [2.6, 1.4, 4.4], { size: 18 }));
body.push(...tableBlock("4.6", "ChannelSpend, Targets and KPIThresholds", ["Column", "Data Type", "Description"],
  [...dictFor("ChannelSpend").map((r) => ["ChannelSpend: " + r[0], r[1], r[2]]), ...dictFor("Targets").map((r) => ["Targets: " + r[0], r[1], r[2]]),
   ...dictFor("KPI_Thresholds").map((r) => ["KPIThresholds: " + r[0], r[1], r[2]])], [2.6, 1.4, 4.4], { size: 18 }));
body.push(P("Columns created during data preparation (gross profit, churn flag, bands and survival flag) are described in Chapter 5. The workbook's Data_Dictionary sheet also lists an example value for every column."));
const kpiFmt = (k, v) => (k.includes("%") ? p(+v, 1) : String(+v));
body.push(...tableBlock("4.7", "KPI thresholds used for traffic-light colours", ["KPI", "Direction", "Good", "Warning", "Basis"],
  D.kpi_tbl.map((r) => [r[0], r[1], kpiFmt(r[0], r[2]), kpiFmt(r[0], r[3]), r[4]]), [1.8, 1.5, 0.8, 0.9, 3.8], { size: 18 }));
body.push(H2("4.4 Data Quality Assessment"));
body.push(P(`Before analysis, the dataset was checked for completeness, uniqueness, referential integrity, consistency of the billing rules, funnel logic and coverage. Eleven checks passed with no exceptions; the only blank cells are the Churn Dates of active customers, which is correct. The twelfth check flags the ${n0(cp.customers)} customers who signed up with the 70% DIWALI70 coupon: they are real customers and are kept, but the Coupon Code column lets every analysis compare them separately (Section 7.8). The same rules are written as live formulas in the workbook's Validation sheet, so they are re-run whenever the data changes.`));
body.push(...tableBlock("4.8", "Data quality checks", ["Check", "Rule", "Result"], D.dq, [2.1, 4.3, 2.3], { size: 19 }));
body.push(H2("4.5 Descriptive Statistics"));
const descRows = D.desc.map((r) => {
  const money = r[0].includes("INR");
  const dec = r[0].startsWith("Stores") || r[0].startsWith("Days") || r[0].startsWith("Months");
  const f2 = (v) => (money ? rs(v) : (dec ? Number(v).toLocaleString("en-US", { maximumFractionDigits: 1 }) : n0(v)));
  return [r[0], f2(r[1]), f2(r[2]), f2(r[3]), f2(r[4]), f2(r[5])];
});
body.push(...tableBlock("4.9", "Summary statistics of numeric columns", ["Column", "Mean", "Median", "Std. Dev.", "Min", "Max"], descRows, [2.7, 1.1, 1.1, 1.2, 0.9, 1.3], { size: 18 }));
const dS = (n) => D.desc.find((r) => r[0] === n);
const rD = dS("Revenue to Date (INR)"), mD = dS("Months Active"), aD = dS("Days to First Invoice");
body.push(P(`Revenue to date is strongly right-skewed: the median customer has paid ${rs(rD[2])} against a mean of ${rs(rD[1])}, and the largest account ${rs(rD[5])}, because a few multi-store customers on bigger plans pay many times the price of a single-store Starter plan. Months Active has a median of ${n0(mD[2])}, but it depends heavily on when a customer joined: a customer who signed up in December 2025 can have been billed for only one month. For that reason churn is measured per customer-month, not as a share of customers, and six-month survival is judged only for customers who signed up by June 2025. The median customer sent their first invoice ${n0(aD[2])} days after signing up.`));
body.push(...tableBlock("4.10", "Profile of categorical columns (number of customers)", ["Column", "Distinct", "Values (count of customers)"],
  D.cat_profile.map((r) => [r[0], r[1], r[2]]), [2.0, 0.9, 5.8], { size: 17 }));

// ---------------------------------------------------------------- Chapter 5
body.push(...chapter(5, "DATA PREPARATION"));
body.push(H2("5.1 Data Loading"));
body.push(P("The eight Excel Tables are loaded into Power BI through Power Query. A text parameter, FilePath, holds the location of the workbook, so the project can be moved to another computer by changing one value (Home > Transform data > Edit parameters). A helper query, Source_Workbook, reads the file once; every table query starts from it and picks its Excel Table by name, which is more robust than reading sheet ranges because the table grows automatically when rows are added."));
body.push(...code(`// FilePath (parameter)
"C:\\CACProject\\data\\CAC_ROI_Data.xlsx" meta [IsParameterQuery = true, Type = "Text", IsParameterQueryRequired = true]

// Source_Workbook (helper query, load disabled)
let
    Source = Excel.Workbook(File.Contents(FilePath), true, true)
in
    Source`));
body.push(H2("5.2 Data Cleaning"));
body.push(...tableBlock("5.1", "Data cleaning steps in Power Query", ["Step", "M Function", "Reason"], [
  ["Set data types", "Table.TransformColumnTypes", "Counts as whole numbers, money as Currency, margin as Percentage, dates as Date, so sums and time intelligence work"],
  ["Keep blank Churn Dates", "(no replacement)", "A blank Churn Date means the customer is still active; filling it would create false churn"],
  ["Trim key columns", "Table.TransformColumns + Text.Trim", "A trailing space in an ID would break a relationship silently"],
  ["Remove blank rows", "Table.SelectRows", "Drops empty rows typed below the Excel Table by mistake"],
  ["Remove duplicate keys", "Table.Distinct", "The one side of every relationship must be unique"],
  ["Sort the fact table", "Table.Sort", "Rows in Customer ID (sign-up) order for easier checking"],
  ["Disable load of helpers", "Query > Enable load (off)", "Source_Workbook is not loaded, which keeps the model small"],
], [2.1, 2.5, 4]));
body.push(H2("5.3 Feature Engineering"));
body.push(P("New columns were derived to make the analysis easier. They are calculated during refresh, so they stay correct when new data arrives."));
body.push(...tableBlock("5.2", "Derived columns", ["Column", "Table", "Formula / Rule", "Used For"], [
  ["Gross Profit to Date (INR)", "Customers", "Revenue to Date x Gross Margin % of the plan (merged from Plans)", "BQ2, BQ3"],
  ["Is Churned", "Customers", "1 if Status = Churned, else 0 (so churn can be summed)", "BQ2-BQ5, BQ8"],
  ["Activation Band", "Customers", "Days to First Invoice: 0-1, 2-3, 4-7, 8-14, 15-30, 31-45 days", "BQ4"],
  ["Tenure Band", "Customers", "Months Active: 1-3, 4-6, 7-12, 13-24, 25-36 months", "Profiling"],
  ["Store Band", "Customers", "Stores: 1, 2-3, 4-10, 11+", "BQ6"],
  ["6M Survival", "Customers", "\"Not yet eligible\" if signed up after 30-Jun-2025; else \"Survived\" if Months Active >= 6, otherwise \"Churned before 6 months\"", "BQ4, BQ5, BQ8"],
  ["Location", "Geography", "City & \", \" & State & \", India\"", "Map visual"],
], [1.9, 1.3, 4.2, 1.2], { size: 19 }));
body.push(H2("5.4 Merging the Plan Margin and the Survival Flag"));
body.push(P(`Gross profit depends on the plan: hosting, payment-gateway and support costs take a bigger share of the cheap Starter plan than of the Pro plan. The Customers query therefore merges the Gross Margin % from the Plans query with a left-outer join, multiplies it by revenue and removes the helper column. Over three years the customers generated ${inr(O["Gross Profit to Date"])} of gross profit from ${inr(O["Revenue to Date"])} of revenue, a blended gross margin of ${p(O["Gross Margin %"])}. The 6M Survival column handles a common trap in customer data, called right-censoring: customers who joined in the second half of 2025 cannot yet have stayed six months, so they are labelled "Not yet eligible" instead of being counted as churned. ${n0(ac.eligible)} customers are eligible.`));
const mcode = D.code["01_PowerQuery_M_Code.pq"];
const factStart = mcode.indexOf("let", mcode.indexOf("// 10. Customers"));
body.push(...code(mcode.slice(factStart)));

// ---------------------------------------------------------------- Chapter 6
body.push(...chapter(6, "DATA MODELLING AND KPI DESIGN"));
body.push(H2("6.1 Star Schema"));
body.push(P("The prepared tables are organised as a star schema with Customers as the fact table and Channels, Plans, Segments, Geography and Date as dimensions (Figure 6.1). ChannelSpend and Targets have a different grain (month x channel), so they have no relationship and are reached with the TREATAS function; KPIThresholds is a small lookup read with LOOKUPVALUE. Because spend is only known by channel and month, the spend-based measures (Marketing Spend, CAC, LTV:CAC, payback and ROI) respond to the Channel and Date slicers but not to the plan, segment or city slicers."));
body.push(...figure("6.1", "Star Schema Data Model", RF("fig6_1_star_schema.png"), 5.9));
body.push(...tableBlock("6.1", "Relationships in the data model", ["From (Many side)", "To (One side)", "Cardinality", "Cross-filter", "Active"], [
  ["Customers[Channel ID]", "Channels[Channel ID]", "Many-to-one", "Single", "Yes"],
  ["Customers[Plan ID]", "Plans[Plan ID]", "Many-to-one", "Single", "Yes"],
  ["Customers[Segment ID]", "Segments[Segment ID]", "Many-to-one", "Single", "Yes"],
  ["Customers[Geo ID]", "Geography[Geo ID]", "Many-to-one", "Single", "Yes"],
  ["Customers[Signup Date]", "Date[Date]", "Many-to-one", "Single", "Yes"],
  ["ChannelSpend, Targets, KPIThresholds", "(none)", "-", "-", "Used through TREATAS / LOOKUPVALUE"],
], [2.9, 2.3, 1.3, 1.1, 1.5], { size: 19 }));
body.push(H2("6.2 Date Table"));
body.push(P("Time-intelligence functions such as SAMEPERIODLASTYEAR and TOTALYTD need a continuous calendar. The Date table is created in DAX from the first to the last year in the data, marked as a date table, and related to Customers[Signup Date]. A Season column marks the financial-year turn and the festive months, and an Onboarding Period column separates customers who joined before and after the WhatsApp onboarding programme began on 1 July 2024."));
const dcode = D.code["02_Date_Table_and_Calculated_Columns.dax"];
const dStart = dcode.indexOf("\nDate =\n") + 1;
body.push(...code(dcode.slice(dStart, dcode.indexOf("// ----", dStart)).trim()));
body.push(H2("6.3 KPI Definitions"));
body.push(...tableBlock("6.2", "Key performance indicators", ["KPI", "Definition (DAX logic)", "Business Meaning"], [
  ["Marketing Spend", "SUM of ChannelSpend (TREATAS on Channel and Month)", "Money spent to acquire customers"],
  ["CAC", "Marketing Spend / Customers", "Cost of one new paying customer"],
  ["ARPU", "Revenue to Date / Customer-Months", "Revenue per customer per month"],
  ["Monthly Churn %", "Churned Customers / Customer-Months", "Share of customers who cancel in an average month"],
  ["Gross Margin %", "Gross Profit / Revenue", "Share of revenue left after service costs"],
  ["LTV", "ARPU x Gross Margin % / Monthly Churn %", "Gross profit a customer brings before leaving"],
  ["LTV:CAC", "LTV / CAC", "What a customer is worth per rupee of acquisition cost"],
  ["CAC Payback (months)", "CAC / (ARPU x Gross Margin %)", "Months needed to earn back CAC"],
  ["Realised ROI %", "(Gross Profit to Date - Spend) / Spend", "Return already collected, without projections"],
  ["Trial-to-Paid %", "Customers / Trials", "Conversion of free trials into paying customers"],
  ["6-Month Survival %", "Survived / eligible customers (6M Survival column)", "Retention after six months, censoring handled"],
  ["Target Achievement %, Budget Utilisation %", "Customers / Target; Spend / Budget (TREATAS)", "Performance against the monthly plan"],
], [2.1, 3.4, 3.1], { size: 19 }));
body.push(H2("6.4 DAX Measures"));
const folders = [...new Set(D.measures.map((m) => m.folder))];
body.push(P(`All ${D.measures.length} measures are stored in a dedicated _Measures table and grouped into ${folders.length} display folders: ${folders.map((f) => f.replace(/^\d\. /, "")).join(", ")}. They can be created in one step from DAX query view with the script in Appendix B and the "Update model with changes" button. The key measures are shown below; the full list with format strings is in Appendix B.`));
const pick = ["Marketing Spend", "CAC", "ARPU", "Monthly Churn %", "LTV", "LTV:CAC", "CAC Payback (months)", "6-Month Survival %", "CAC YoY %", "LTV:CAC Colour"];
body.push(...code(pick.map((n) => { const m = D.measures.find((x) => x.name === n); return `${n} =\n    ${m.expr.split("\n").join("\n    ")}`; }).join("\n\n")));
body.push(P("Monthly churn is measured per customer-month rather than as the share of customers who have churned, so that customers who joined recently are not treated as loyal simply because they have had less time to leave; LTV then follows from the standard constant-churn formula [7]. Four calculated columns support the analysis: Channels[Channel LTV:CAC] and Channels[Channel Status], which labels each channel as losing money (LTV:CAC below 1), below the 3x benchmark or healthy; Customers[Revenue Rank]; and Customers[Pareto Class], which places each customer in class A (the customers who together bring the first 80% of revenue), B (the next 15%) or C (the tail)."));

// ---------------------------------------------------------------- Chapter 7
body.push(...chapter(7, "EXPLORATORY DATA ANALYSIS"));
body.push(P(`This chapter answers the business questions in Table 1.1. Each section shows the analysis, the chart and the key observation. All figures are computed from the ${n0(D.rows.fact)} customers and the monthly spend table, and match the Power BI measures (Chapter 9).`));
// 7.1
body.push(H2("7.1 Growth, Spend and CAC (BQ1)"));
body.push(...figure("7.1", "New Customers, Marketing Spend and Paid Digital CAC by Year", EDA("fig7_1_growth.png")));
body.push(P(`New paying customers rose from ${n0(y23.Customers)} in 2023 to ${n0(y24.Customers)} in 2024 (${sp(gC24)}) and ${n0(y25.Customers)} in 2025 (${sp(gC25)}), and marketing spend from ${inr(y23["Marketing Spend"])} to ${inr(y24["Marketing Spend"])} (${sp(gS24)}) and ${inr(y25["Marketing Spend"])} (${sp(gS25)}). Blended CAC was ${rs(y23.CAC)} in 2023, fell to ${rs(y24.CAC)} in 2024 and rose to ${rs(y25.CAC)} in 2025. The 2024 dip is misleading: it comes from the ${n0(cp.customers)} DIWALI70 coupon sign-ups, which cost almost no media spend (Section 7.8). Looking at the paid digital channels (Google, Meta and YouTube) without the coupon sign-ups, CAC rose every year, from ${rs(pc["2023"].without_coupon)} to ${rs(pc["2024"].without_coupon)} and ${rs(pc["2025"].without_coupon)}: online advertising becomes more expensive as the company buys more of it. Even so, LTV:CAC improved from ${x2(y23["LTV:CAC"])} in 2023 to ${x2(y25["LTV:CAC"])} in 2025, because customers who joined after the July 2024 onboarding programme churn less (monthly churn ${p(y23["Monthly Churn %"], 2)} for 2023 sign-ups against ${p(y25["Monthly Churn %"], 2)} for 2025 sign-ups).`));
// 7.2
body.push(H2("7.2 Seasonality of Sign-ups (BQ1)"));
body.push(...figure("7.2", "Monthly New Customers by Year and Seasonal Index (Coupon Sign-ups Excluded)", EDA("fig7_2_seasonality.png")));
body.push(P(`Sign-ups follow the Indian business calendar. With the coupon sign-ups excluded, March is ${idx(3)}% of an average month and April ${idx(4)}%: at the end of the financial year small businesses tidy their books for GST returns and many start the new year with new software. October (${idx(10)}%) and November (${idx(11)}%) are the weakest months, because shop owners are busy with festive-season trade and postpone administrative decisions. The pattern repeats in all three years. For planning, this means the cheapest time to win customers is the March-April window, and festive-season campaigns face the weakest demand of the year (the discount coupon of October-November 2024 tried to fight this, with the results in Section 7.8).`));
// 7.3
body.push(H2("7.3 Channel Economics (BQ2)"));
body.push(...figure("7.3", "LTV:CAC and Realised ROI to Date by Channel", EDA("fig7_3_channel_ltv_cac.png")));
body.push(P(`Customer Referrals (${xx(ref["LTV:CAC"])}) and CA Partner Referrals (${xx(cap["LTV:CAC"])}) are by far the best channels: referred customers cost little (${rs(ref.CAC)} and ${rs(cap.CAC)}) and stay longest (monthly churn ${p(ref["Monthly Churn %"], 2)} and ${p(cap["Monthly Churn %"], 2)}). Field Sales (${xx(fld["LTV:CAC"])}), Organic / SEO (${xx(org["LTV:CAC"])}) and Google Search (${xx(goo["LTV:CAC"])}) all clear the 3x benchmark. YouTube Ads (${xx(yt["LTV:CAC"])}) and Meta Ads (${xx(meta["LTV:CAC"])}) are profitable but below the benchmark. Events & Trade Shows is the only channel whose customers are worth less than they cost: its CAC of ${rs(ev.CAC)} is four times the blended average, its LTV is ${rs(ev.LTV)} (LTV:CAC ${x2(ev["LTV:CAC"])}), and it takes ${x1(ev["CAC Payback (months)"])} months of gross profit to recover the CAC. On money actually collected so far, Events has a realised ROI of ${p(ev["Realised ROI %"], 0)}: it has spent ${inr(ev["Marketing Spend"])} and earned back ${inr(ev["Gross Profit to Date"])} of gross profit. It is the only channel with Channel Status = "Loses money (LTV < CAC)".`));
// 7.4
body.push(H2("7.4 Cheap CAC versus Customer Quality (BQ3)"));
body.push(...figure("7.4", "CAC against Monthly Churn by Channel, and CAC and LTV of Selected Channels", EDA("fig7_4_cac_vs_churn.png")));
body.push(P(`Meta Ads looks like the most efficient paid channel on CAC alone: ${rs(meta.CAC)} per customer against ${rs(goo.CAC)} for Google Search and ${rs(yt.CAC)} for YouTube. But Meta customers churn at ${p(meta["Monthly Churn %"], 2)} a month, the highest of any channel and more than twice Google's ${p(goo["Monthly Churn %"], 2)}, and ${p(M.starter_share_by_channel["Meta Ads"], 0)} of them choose the cheapest Starter plan (against ${p(plan.Starter.Customers / O.Customers, 0)} of all customers), so their ARPU is only ${rs(meta.ARPU)}. Their LTV is therefore ${rs(meta.LTV)}, and Meta's LTV:CAC (${x2(meta["LTV:CAC"])}) is the worst of the paid digital channels. CA Partner Referrals cost more per customer than Meta (${rs(cap.CAC)}) but bring customers worth ${rs(cap.LTV)}, more than twelve times as much. Meta's free-trial conversion is also the weakest (${p(meta["Trial-to-Paid %"])} against ${p(cap["Trial-to-Paid %"])} for CA partners). The lesson is that CAC must always be read next to retention: the cheapest customers can be the most expensive ones.`));
// 7.5
body.push(H2("7.5 Activation and Retention (BQ4)"));
body.push(...figure("7.5", "Six-Month Survival by Days to First Invoice and by Activation Band", EDA("fig7_5_activation.png")));
const bsv = ac.band_survival;
body.push(P(`Sending the first GST invoice is the moment a customer starts to depend on the software. Among the ${n0(ac.eligible)} customers who signed up by June 2025 (and so could have stayed six months), ${p(bsv["1. 0-1 days"], 0)} of those who invoiced within a day were still paying after six months, against ${p(bsv["4. 8-14 days"], 0)} of those who took 8-14 days and ${p(bsv["6. 31-45 days"], 0)} of those who took more than a month. For each day value from ${ac.min_days} to ${ac.max_days} with at least 30 customers, six-month survival has a very strong negative correlation with days to first invoice (r = ${ac.r.toFixed(2)}, n = ${ac.n}); the fitted line loses about ${Math.abs(ac.slope * 100).toFixed(1)} percentage points of survival per extra day. Activation speed is therefore an early warning signal that customer success can act on within the first week, long before a customer cancels.`));
// 7.6
const oB = ob.before, oA = ob.after;
body.push(H2("7.6 WhatsApp Onboarding (BQ5)"));
body.push(...figure("7.6", "Median Days to First Invoice and Share Churned within 3 Months, by Sign-up Quarter", EDA("fig7_6_onboarding.png")));
body.push(P(`On 1 July 2024 the company started guiding every new customer through set-up on WhatsApp. To measure the change fairly, customers who signed up in the twelve months before (July 2023 to June 2024) are compared with those in the twelve months after (July 2024 to June 2025), with coupon sign-ups excluded; every customer in both windows had at least six months in which to churn by December 2025. The median time to the first invoice fell from ${n0(oB["Median Days to First Invoice"])} days to ${n0(oA["Median Days to First Invoice"])} (average ${x1(oB["Avg Days to First Invoice"])} to ${x1(oA["Avg Days to First Invoice"])}), the share of customers who churned within three months fell from ${p(oB["Churned within 3 Months %"])} to ${p(oA["Churned within 3 Months %"])}, six-month survival rose from ${p(oB["6-Month Survival %"])} to ${p(oA["6-Month Survival %"])}, and monthly churn fell from ${p(oB["Monthly Churn %"], 2)} to ${p(oA["Monthly Churn %"], 2)}. The step is sudden and lines up with the launch date in both charts, which makes the programme the most likely cause, although there was no control group that did not receive it.`));
// 7.7
body.push(H2("7.7 Revenue Concentration (BQ6)"));
body.push(...figure("7.7", "Cumulative Share of Revenue, and Customers and Revenue by Plan", EDA("fig7_7_pareto.png")));
body.push(P(`Revenue is concentrated in a minority of customers. The top 20% of customers (${n0(pa.top20_n)}) brought ${p(pa.top20_share)} of revenue to date, while the bottom half brought only ${p(pa.bottom50_share)}. ${n0(D.class_a)} customers (Pareto class A) together bring just under 80% of revenue. The top customers are those on bigger plans who have stayed longer: ${p(pa.top20_pro_growth, 0)} of the top 20% are on the Growth or Pro plan, against ${p(pa.all_pro_growth, 0)} of all customers. By plan, Starter customers are ${p(plan.Starter.Customers / O.Customers, 0)} of the base but bring ${p(plan.Starter["Revenue to Date"] / O["Revenue to Date"], 0)} of revenue, with the highest churn (${p(plan.Starter["Monthly Churn %"], 2)} a month) and an LTV of only ${rs(plan.Starter.LTV)}; Pro customers are ${p(plan.Pro.Customers / O.Customers, 0)} of the base, bring ${p(plan.Pro["Revenue to Date"] / O["Revenue to Date"], 0)} of revenue and have an LTV of ${rs(plan.Pro.LTV)}. Customers with 4 or more stores churn at about ${p(M.by_store_band["3. 4-10 stores"]["Monthly Churn %"], 1)} a month against ${p(M.by_store_band["1. 1 store"]["Monthly Churn %"], 1)} for single-store customers.`));
// 7.8
body.push(H2("7.8 The DIWALI70 Coupon Cohort (BQ8)"));
body.push(...figure("7.8", "Share of Customers Still Paying by Month since Sign-up, and Meta Ads CAC in October-November", EDA("fig7_8_coupon.png")));
body.push(P(`From 15 October to 30 November 2024 the company offered 70% off the first three months with the code DIWALI70, mostly through Meta (${p(cp.share_meta, 0)} of coupon sign-ups) and Google. It brought ${n0(cp.customers)} customers and cost ${inr(cp.discount)} in discounts. On the marketing dashboard the campaign looked like a success: Meta's CAC in October-November 2024 was ${rs(cp.meta_oct_nov_2024.cac)}, against ${rs(cp.meta_oct_nov_2023.cac)} in the same months of 2023 and ${rs(cp.meta_oct_nov_2025.cac)} in 2025. The billing data tells a different story. ${p(cp.starter_share, 0)} of coupon customers chose the Starter plan (against ${p(cp.starter_share_others, 0)} of other Google and Meta customers), and ${p(cp.churn_month4)} of them left in the fourth month, exactly when the full price started. After five months only ${p(CS.coupon[4], 0)} were still paying, against ${p(CS.reference[4], 0)} of Google and Meta customers who joined without a coupon. Their six-month survival was ${p(cp.coupon["6-Month Survival %"], 0)} against ${p(cp.same_channels["6-Month Survival %"], 0)}, and their monthly churn ${p(cp.coupon["Monthly Churn %"], 1)} against ${p(cp.same_channels["Monthly Churn %"], 1)}. A deep discount attracted bargain hunters rather than businesses that needed the software.`));
// 7.9
body.push(H2("7.9 Targets, Budgets and Cities (BQ7)"));
body.push(...figure("7.9", "New Customers against Target and Spend against Budget by Channel", EDA("fig7_9_targets.png")));
body.push(P(`Over three years the company acquired ${p(O["Target Achievement %"])} of its new-customer target and spent ${p(O["Budget Utilisation %"])} of its budget. 2024 beat the target by the widest margin (${p(achY["2024"].ach, 0)}) because the coupon sign-ups were not in the plan. By channel, Meta (${p(achC["Meta Ads"].ach, 0)}), Google (${p(achC["Google Search"].ach, 0)}) and Organic (${p(achC["Organic / SEO"].ach, 0)}) beat their targets, while Field Sales (${p(achC["Field Sales"].ach, 0)}), Events (${p(achC["Events & Trade Shows"].ach, 0)}) and Customer Referrals (${p(achC["Customer Referrals"].ach, 0)}) fell slightly short. Hitting a volume target is not the same as creating value: Meta beat its target by the widest margin but has the weakest customers of any paid channel (Section 7.4). Spend stayed close to budget; CA Partner Referrals (${p(achC["CA Partner Referrals"].util, 0)}) and Field Sales (${p(achC["Field Sales"].util, 0)}) overspent most. The new-customer target was met in ${M.months_target_met} of 36 months, and monthly spend was within 5% of budget in ${M.months_budget_ok} of 36 months. Across regions, LTV ranges only from ${rs(Math.min(...Object.values(M.by_region).map((v) => v.LTV)))} to ${rs(Math.max(...Object.values(M.by_region).map((v) => v.LTV)))}; Tier 1 cities bring the most customers (${n0(M.by_city_tier["Tier 1"].Customers)}) but churn slightly more (${p(M.by_city_tier["Tier 1"]["Monthly Churn %"], 2)} a month) than Tier 2 (${p(M.by_city_tier["Tier 2"]["Monthly Churn %"], 2)}).`));
// 7.10
body.push(H2("7.10 Payback and Cohort Return (BQ2)"));
body.push(...figure("7.10", "Spend against Gross Profit to Date by Sign-up Year, and CAC Payback by Channel", EDA("fig7_10_payback.png")));
body.push(P(`Realised ROI depends strongly on how long customers have had to pay. The ${inr(cr["2023"].spend)} spent in 2023 has already returned ${inr(cr["2023"].gp)} of gross profit (ROI ${sp(roiY("2023"), 0)}), the 2024 spend ${sp(roiY("2024"), 0)}, while the 2025 spend is still ${p(Math.abs(roiY("2025")), 0)} short of break-even because most 2025 customers have paid for only a few months. This is why the projected measures (LTV and payback) are needed alongside realised ROI. On a payback basis, Customer Referrals recover their CAC in ${x1(ref["CAC Payback (months)"])} months and CA Partner Referrals in ${x1(cap["CAC Payback (months)"])}, most channels within 6-10 months, and Events & Trade Shows only after ${x1(ev["CAC Payback (months)"])} months, by which time the typical Events customer has a good chance of having churned. The blended payback is ${x1(O["CAC Payback (months)"])} months, well inside the 12-month benchmark [12].`));

// ---------------------------------------------------------------- Chapter 8
body.push(...chapter(8, "DASHBOARD DEVELOPMENT"));
body.push(H2("8.1 Dashboard Design"));
body.push(P("The dashboard is the deployment phase of the project. It turns the analysis in Chapter 7 into five interactive pages, one for each group of business questions. Every page follows the same layout so users always know where to look (Figure 8.1)."));
body.push(...figure("8.1", "Dashboard Page Layout (Wireframe)", RF("fig8_1_wireframe.png"), 5.6));
body.push(...tableBlock("8.1", "Design choices", ["Design Element", "Choice", "Reason"], [
  ["Theme colours", "Blue #257DE0, orange #F47230, aqua #00B894, amber #F2A600 (in this order)", "Colour-blind-safe order, checked for contrast; navy #1F3864 for headers"],
  ["Good / Warning / Bad", "Green #2E7D32, Amber #F9A825, Red #C62828", "Traffic-light meaning reserved for LTV:CAC, payback, targets and losses, always with a label"],
  ["Customers vs spend", "Customers always blue, spend always orange", "The same meaning on every page"],
  ["Font", "Segoe UI", "Power BI default, clear on screen"],
  ["Page background", "Light grey #F4F6F9 with white visual cards", "Separates visuals without heavy borders"],
  ["Number format", "₹ with Indian units (L = lakh, Cr = crore)", "Familiar to Indian business users"],
  ["Axes", "One value axis per chart; no dual-axis charts", "Two scales on one chart are easy to misread"],
], [1.8, 3.6, 3.2], { size: 19 }));
body.push(...tableBlock("8.2", "Dashboard pages and the questions they answer", ["Page", "Business Questions", "Main Visuals"],
  D.pages.map((pg_) => [`${pg_.no}. ${pg_.name}`, pg_.bqs, pg_.visuals.map((v) => v[0]).join("; ")]), [2.4, 1.3, 5], { size: 19 }));
body.push(H2("8.2 Dashboard Pages"));
body.push(P("The figures below are reference renders of the five pages, drawn from the same dataset with the same theme. Students should replace them with screenshots of their own Power BI report and check that the numbers match."));
const shots = ["page1_executive_overview.png", "page2_channel_economics.png", "page3_activation_retention.png", "page4_revenue_plans.png", "page5_targets_cities_coupons.png"];
D.pages.forEach((pg_, i) => {
  const ttl = i === 0 ? `${pg_.name} Page (Year = 2025)` : `${pg_.name} Page`;
  body.push(...figure(`8.${i + 2}`, ttl, SCR(shots[i]), 6.0));
  body.push(P(`**Page ${pg_.no} (${pg_.bqs}).** ${pg_.purpose} Slicers: ${pg_.slicers.join(", ")}.`));
  body.push(...tableBlock(`8.${i + 3}`, `Page ${pg_.no} visuals`, ["#", "Visual", "Fields", "Formatting"],
    pg_.visuals.map((v, j) => [String(j + 1), v[0], v[1], v[2]]), [0.4, 2, 3.6, 2.8], { size: 18 }));
});
body.push(H2("8.3 Interactivity"));
body.push(...numbered([
  "**Sync slicers** (View > Sync slicers): sync Year, Channel, Plan and Region across all five pages.",
  "**Edit interactions** (Format > Edit interactions): make the KPI cards filter-only, and set the \"by year\" charts to ignore the Year slicer.",
  "**Coupon Code slicer:** on Page 5, compare DIWALI70 with No coupon.",
  `**Drill-through:** ${D.drill[0][1]}`,
  `**Report-page tooltip:** ${D.drill[1][1]}`,
  "**Conditional formatting:** use the LTV:CAC Colour and Payback Colour measures as field values for card and bar colours, and a rule (red below 0) on Realised ROI % in the channel visuals.",
]));

// ---------------------------------------------------------------- Chapter 9
body.push(...chapter(9, "RESULTS, VALIDATION AND RECOMMENDATIONS"));
body.push(H2("9.1 Validation of Results"));
body.push(P(`An analysis is only useful if its numbers are right. Every KPI was calculated in two independent ways before the dashboard was built: with live formulas (SUM, SUMIFS, COUNTIF, COUNTIFS and SUMPRODUCT) in the workbook's Validation sheet, and with a separate Python script that reads the workbook. All ${D.validation_total} Excel checks agree with Python. Table 9.1 shows the main figures; the Power BI column is left blank for students to fill in.`));
const fmtR = (v, f) => ({ n: n0(v), inr: rs(v), inr2: `₹${Number(v).toLocaleString("en-US", { minimumFractionDigits: 2, maximumFractionDigits: 2 })}`,
  p2: p(v, 2), p3: p(v, 3), d4: Number(v).toFixed(4) }[f]);
body.push(...tableBlock("9.1", "Reconciliation of key figures", ["KPI", "Excel Validation Sheet", "Python (independent)", "Power BI Result", "Unit Test"],
  D.recon.map((r) => [r.kpi, fmtR(r.excel, r.fmt), fmtR(r.python, r.fmt), "", r.test]), [2.3, 1.9, 1.9, 1.4, 1.1], { size: 19 }));
body.push(P(`The Power BI Result column is filled in by running the ${D.tests.length} DAX unit tests in Appendix C, which compare each measure with the expected value calculated in Python and return PASS or FAIL. A FAIL usually points to a wrong data type, a missing relationship or a typing error in a measure.`));
body.push(H2("9.2 Answers to the Business Questions"));
body.push(...tableBlock("9.2", "Summary of findings", ["No.", "Finding", "Evidence"], [
  ["BQ1", `Customers grew ${sp(gC24)} and ${sp(gC25)}; paid digital CAC (excl. coupon) rose from ${rs(pc["2023"].without_coupon)} to ${rs(pc["2025"].without_coupon)}; sign-ups peak in Mar-Apr and dip in Oct-Nov.`, "Fig 7.1, Fig 7.2"],
  ["BQ2", `Blended LTV:CAC ${x2(O["LTV:CAC"])} and payback ${x1(O["CAC Payback (months)"])} months; referrals are best; Events & Trade Shows loses money (LTV:CAC ${x2(ev["LTV:CAC"])}, realised ROI ${p(ev["Realised ROI %"], 0)}).`, "Fig 7.3, Fig 7.10"],
  ["BQ3", `Meta has the lowest paid CAC (${rs(meta.CAC)}) but the highest churn (${p(meta["Monthly Churn %"], 1)}) and the worst paid LTV:CAC (${x2(meta["LTV:CAC"])}).`, "Fig 7.4"],
  ["BQ4", `6-month survival falls from ${p(bsv["1. 0-1 days"], 0)} (first invoice within a day) to ${p(bsv["6. 31-45 days"], 0)} (over a month); r = ${ac.r.toFixed(2)}.`, "Fig 7.5"],
  ["BQ5", `After WhatsApp onboarding, median days to first invoice fell from ${n0(oB["Median Days to First Invoice"])} to ${n0(oA["Median Days to First Invoice"])} and 3-month churn from ${p(oB["Churned within 3 Months %"], 0)} to ${p(oA["Churned within 3 Months %"], 0)}.`, "Fig 7.6"],
  ["BQ6", `The top 20% of customers bring ${p(pa.top20_share, 0)} of revenue; Pro customers have ten times the LTV of Starter customers (${rs(plan.Pro.LTV)} vs ${rs(plan.Starter.LTV)}).`, "Fig 7.7"],
  ["BQ7", `${p(O["Target Achievement %"], 0)} of the customer target and ${p(O["Budget Utilisation %"], 0)} of budget; Meta beat its target most but has the weakest retention.`, "Fig 7.9"],
  ["BQ8", `DIWALI70 brought ${n0(cp.customers)} customers at low CAC, but only ${p(cp.coupon["6-Month Survival %"], 0)} survived six months (vs ${p(cp.same_channels["6-Month Survival %"], 0)}).`, "Fig 7.8"],
], [0.7, 6, 1.6], { size: 19 }));
body.push(H2("9.3 Recommendations"));
body.push(P("Each recommendation follows from a finding above. Where a recommendation uses a threshold or an estimate that is not in the data, it is labelled as a business judgement."));
const evShift = ev["Marketing Spend"] / 2 / cap.CAC;
body.push(P(`For example, half of the three-year Events budget (${inr(ev["Marketing Spend"] / 2)}) would have paid for about ${n0(evShift)} CA-partner customers at that channel's average CAC of ${rs(cap.CAC)}, against the ${n0(ev.Customers / 2)} customers that half of the Events budget actually bought (an estimate that assumes the partner channel could absorb the extra budget at the same cost).`));
body.push(...tableBlock("9.3", "Recommendations to management", ["No.", "Recommendation", "Based On", "Expected Benefit"], [
  ["R1", "Cut Events & Trade Shows to the few shows that bring partners rather than customers, and move the budget to CA-partner and customer-referral programmes.", "BQ2",
   `Events LTV:CAC ${x2(ev["LTV:CAC"])} vs CA partners ${xx(cap["LTV:CAC"])} and referrals ${xx(ref["LTV:CAC"])}`],
  ["R2", "Judge every channel on LTV:CAC and payback, not on CAC or volume; report both on the marketing dashboard.", "BQ2, BQ3, BQ7",
   `Meta: lowest paid CAC (${rs(meta.CAC)}) but worst paid LTV:CAC (${x2(meta["LTV:CAC"])})`],
  ["R3", "Re-target Meta campaigns at multi-store and Growth-plan prospects, and cap Meta spend until its LTV:CAC reaches 3x (business judgement).", "BQ3",
   `Meta churn ${p(meta["Monthly Churn %"], 1)} a month vs ${p(goo["Monthly Churn %"], 1)} for Google`],
  ["R4", "Make \"first invoice within 2 days\" the main customer-success target, and call every customer who has not invoiced by day 3 (thresholds are business judgements).", "BQ4",
   `6-month survival ${p(bsv["1. 0-1 days"], 0)} at 0-1 days vs ${p(bsv["4. 8-14 days"], 0)} at 8-14 days`],
  ["R5", "Keep and extend WhatsApp onboarding, for example with a set-up visit for multi-store customers.", "BQ5",
   `3-month churn ${p(oB["Churned within 3 Months %"], 0)} to ${p(oA["Churned within 3 Months %"], 0)} after the launch`],
  ["R6", "Replace deep first-months discounts with smaller annual-prepayment discounts, and judge any promotion on six-month survival, not sign-ups.", "BQ8",
   `DIWALI70 6-month survival ${p(cp.coupon["6-Month Survival %"], 0)} vs ${p(cp.same_channels["6-Month Survival %"], 0)}`],
  ["R7", "Concentrate acquisition budget in March-April and plan lighter campaigns for October-November.", "BQ1",
   `Sign-up index ${idx(3)} in March vs ${idx(10)} in October`],
  ["R8", "Build an upgrade path from Starter to Growth (for example when a second store is added) and give class A customers an account manager.", "BQ6",
   `Pro LTV ${rs(plan.Pro.LTV)} vs Starter ${rs(plan.Starter.LTV)}; top 20% bring ${p(pa.top20_share, 0)} of revenue`],
], [0.6, 3.6, 1.1, 3.3], { size: 19 }));

// ---------------------------------------------------------------- Chapter 10
body.push(...chapter(10, "CONCLUSION AND FUTURE SCOPE"));
body.push(H2("10.1 Conclusion"));
body.push(P(`This project applied the CRISP-DM methodology to three years of customer-acquisition and billing data from an Indian small-business SaaS company. A ${n0(D.rows.fact)}-customer star-schema dataset was prepared and documented in Excel, checked for quality, cleaned and enriched in Power Query, modelled in Power BI with ${D.measures.length} DAX measures, explored to answer eight business questions, and presented in a five-page interactive dashboard. Every key figure was reconciled between Excel, Python and Power BI.`));
body.push(P("Joining marketing spend with billing data turned channel sign-up reports into clear findings: strong growth with rising paid-ad costs, a seasonal calendar driven by the financial year, one channel that destroys value, a cheap channel that brings low-quality customers, a powerful link between early activation and retention, a measurable effect of onboarding, revenue concentrated in bigger accounts, and a discount campaign that bought sign-ups rather than customers. Each finding leads to a concrete recommendation for the marketing budget and the customer-success process."));
body.push(P("The project gave the team hands-on experience of the full data analytics life cycle: business questions, data understanding, data preparation, dimensional modelling, KPI design, exploratory analysis, dashboard design, validation and communication of results."));
body.push(H2("10.2 Limitations"));
body.push(...bullets([
  "The dataset is synthetic, so the findings describe this dataset and not a real company.",
  "Each customer is credited to a single channel; customers who saw several channels before signing up are not split between them.",
  "LTV assumes a constant monthly churn rate; in reality churn is higher in the first months, so LTV for young cohorts is uncertain.",
  "Spend is known only by channel and month, so CAC cannot be calculated by plan, segment or city.",
  "Relationships such as activation speed and survival are correlations, and the onboarding comparison has no control group; only controlled experiments prove cause and effect.",
]));
body.push(H2("10.3 Future Scope"));
body.push(...bullets([
  "**Cohort retention curves:** monthly retention tables by sign-up month and channel, to replace the constant-churn LTV.",
  "**Churn prediction:** a model that scores each new customer's risk from activation, plan, segment and channel in the first two weeks.",
  "**Multi-touch attribution:** record every channel a customer touched before signing up.",
  "**Expansion revenue:** add upgrades, extra stores and add-ons to measure net revenue retention.",
  "**Live data:** connect to the billing system and ad platforms and schedule daily refresh in the Power BI Service.",
  "**Row-level security:** each regional manager sees only their own cities.",
]));

// ---------------------------------------------------------------- References
body.push(backTitle("REFERENCES", "REF"));
[
  "P. Chapman, J. Clinton, R. Kerber, T. Khabaza, T. Reinartz, C. Shearer and R. Wirth, CRISP-DM 1.0: Step-by-step Data Mining Guide, SPSS Inc., 2000.",
  "J. W. Tukey, Exploratory Data Analysis, Addison-Wesley, 1977.",
  "R. Kimball and M. Ross, The Data Warehouse Toolkit: The Definitive Guide to Dimensional Modeling, 3rd Edition, Wiley, 2013.",
  "S. Few, Information Dashboard Design: Displaying Data for At-a-Glance Monitoring, 2nd Edition, Analytics Press, 2013.",
  "C. N. Knaflic, Storytelling with Data: A Data Visualization Guide for Business Professionals, Wiley, 2015.",
  "M. Russo and A. Ferrari, The Definitive Guide to DAX, 2nd Edition, Microsoft Press, 2019.",
  "S. Gupta, D. R. Lehmann and J. A. Stuart, \"Valuing Customers\", Journal of Marketing Research, vol. 41, no. 1, pp. 7-18, 2004.",
  "P. S. Fader and B. G. S. Hardie, \"How to Project Customer Retention\", Journal of Interactive Marketing, vol. 21, no. 1, pp. 76-90, 2007.",
  "F. F. Reichheld and W. E. Sasser, \"Zero Defections: Quality Comes to Services\", Harvard Business Review, vol. 68, no. 5, pp. 105-111, 1990.",
  "P. W. Farris, N. T. Bendle, P. E. Pfeifer and D. J. Reibstein, Marketing Metrics: The Manager's Guide to Measuring Marketing Performance, 3rd Edition, Pearson FT Press, 2015.",
  "Microsoft Learn, \"Understand star schema and the importance for Power BI\" — https://learn.microsoft.com/en-us/power-bi/guidance/star-schema, and \"Work with DAX query view\" — https://learn.microsoft.com/en-us/power-bi/transform-model/dax-query-view",
  "D. Skok, \"SaaS Metrics 2.0 – A Guide to Measuring and Improving What Matters\", For Entrepreneurs — https://www.forentrepreneurs.com/saas-metrics-2/",
].forEach((r, i) => body.push(new Paragraph({ alignment: AlignmentType.LEFT, spacing: { after: 140, line: 300 }, indent: { left: 567, hanging: 567 },
  children: [new TextRun({ text: `[${i + 1}]\t${r}`, font: FONT, size: 22 })], tabStops: [{ type: TabStopType.LEFT, position: 567 }] })));

// ---------------------------------------------------------------- Appendices
body.push(backTitle("APPENDIX A: POWER QUERY (M) CODE", "APPA"));
body.push(P("Create the queries in Power Query in the order shown (Home > Transform data > New Source > Blank Query > Advanced Editor) and give each query exactly the name in its heading. The same code is in powerbi/01_PowerQuery_M_Code.pq."));
body.push(...code(mcode));
body.push(backTitle("APPENDIX B: DAX MEASURES AND CALCULATED COLUMNS", "APPB"));
body.push(P("Date table and calculated columns (file powerbi/02_Date_Table_and_Calculated_Columns.dax). Create the measures before the two Channels columns, because those columns use the LTV:CAC measure:", { align: AlignmentType.LEFT }));
body.push(...code(dcode));
body.push(P(`All ${D.measures.length} measures with their format string and display folder (powerbi/03_DAX_Measures.dax). To create them in one step, paste powerbi/04_DAX_Query_View_Create_All_Measures.dax into DAX query view, click Run to test it, then click **Update model with changes**; Power BI adds every measure in the DEFINE block to the model, using the /// comment lines as descriptions. Set format strings and display folders afterwards in Model view.`, { before: 200, align: AlignmentType.LEFT }));
body.push(...code(D.code["03_DAX_Measures.dax"]));
body.push(backTitle("APPENDIX C: DAX UNIT TESTS", "APPC"));
body.push(P(`Each measure is tested like a unit: a DAX query calculates it under a known filter and compares the result with the value calculated independently in Python from the Excel workbook. Paste the query into a new DAX query view tab and click Run; all ${D.tests.length} rows should show PASS. Copy the Actual column into the Power BI Result column of Table 9.1.`));
body.push(...code(D.code["05_DAX_Unit_Tests.dax"]));
body.push(backTitle("APPENDIX D: HOW TO RUN THE PROJECT", "APPD"));
body.push(...numbered([
  "Install Power BI Desktop (free) and copy the project folder to C:\\CACProject.",
  "Open Power BI Desktop and apply the theme: View > Themes > Browse for themes > powerbi\\06_CAC_ROI_Theme.json.",
  "Create the FilePath parameter and the nine queries from Appendix A (Home > Transform data). Create Plans before Customers, because Customers merges it. If the folder is elsewhere, change FilePath.",
  "Close & Apply, then create the Date table from Appendix B and the relationships in Table 6.1. Mark Date as a date table.",
  `Create an empty _Measures table (Home > Enter data), then create all ${D.measures.length} measures with the DAX query view script and set their formats and folders.`,
  "Create the four calculated columns from Appendix B (Channels columns after the measures).",
  "Run the unit tests (Appendix C) and fill in the Power BI column of Table 9.1. All tests must show PASS before you build visuals.",
  "Build the five pages, the drill-through page and the tooltip page using Chapter 8 and powerbi\\07_Dashboard_Page_Design.md. To add data, add rows at the bottom of an Excel Table, save and click Refresh.",
]));
body.push(P("**Project files**", { before: 200, after: 80 }));
body.push(...code(`CACProject/
├── data/
│   └── CAC_ROI_Data.xlsx                      ← 8 Excel Tables + README, Data_Dictionary, Validation
├── powerbi/
│   ├── 01_PowerQuery_M_Code.pq                ← FilePath parameter + 9 queries
│   ├── 02_Date_Table_and_Calculated_Columns.dax
│   ├── 03_DAX_Measures.dax                    ← ${D.measures.length} measures with format and folder
│   ├── 04_DAX_Query_View_Create_All_Measures.dax
│   ├── 05_DAX_Unit_Tests.dax                  ← ${D.tests.length} unit tests
│   ├── 06_CAC_ROI_Theme.json
│   └── 07_Dashboard_Page_Design.md
├── scripts/                                   ← trainers only (Python)
│   ├── 01_generate_data.py  02_build_workbook.py  03_compute_metrics.py
│   ├── 04_build_powerbi_files.py  05_eda_charts.py  06_diagrams_and_mockups.py
│   └── 07_report_data.py  08_trainer_plan.py  09_verify_all.py  chart_style.py  dashboard_spec.py
├── eda/        ← 10 EDA charts (Chapter 7)
├── screens/    ← 5 dashboard reference renders (Chapter 8)
├── report/     ← this report (.docx and .pdf) and its figures
└── trainer_plan/ ← 10-day trainer plan`));

// =====================================================================================
//  TOC / LOF / LOT pages (front matter, after the abstract)
// =====================================================================================
const tocRows = [["ABSTRACT", pageOf("ABS"), false]];
toc.forEach((e) => tocRows.push([e.text, pageOf(e.key), e.level === 1]));
const tocBlock = [frontTitle("TABLE OF CONTENTS"),
  grid(["Description", "Page No."], tocRows.map((r) => [r[2] ? `**${r[0]}**` : r[0], r[1]]), [7266, 1400],
    { size: 20, align: [AlignmentType.LEFT, AlignmentType.CENTER] })];
const lofBlock = [frontTitle("LIST OF FIGURES"),
  grid(["Figure", "Title", "Page No."], lof.map((f) => [`Fig ${f.num}`, f.title, pageOf(f.key)]), [1100, 6166, 1400],
    { size: 20, align: [AlignmentType.LEFT, AlignmentType.LEFT, AlignmentType.CENTER] })];
const lotBlock = [frontTitle("LIST OF TABLES"),
  grid(["Table", "Title", "Page No."], lot.map((t) => [`Table ${t.num}`, t.title, pageOf(t.key)]), [1100, 6166, 1400],
    { size: 20, align: [AlignmentType.LEFT, AlignmentType.LEFT, AlignmentType.CENTER] })];

// entries for the page verifier
fs.writeFileSync(path.join(__dirname, "build", "entries.json"), JSON.stringify({
  toc: [{ key: "ABS", text: "ABSTRACT", front: true }, ...toc], lof, lot }, null, 1));

// =====================================================================================
//  DOCUMENT
// =====================================================================================
const pageProps = (fmt) => ({
  page: { size: { width: 11906, height: 16838 }, margin: { top: 1440, right: 1440, bottom: 1440, left: 1800, header: 708, footer: 708 },
    pageNumbers: { start: 1, formatType: fmt } },
});
const footer = new Footer({ children: [new Paragraph({ alignment: AlignmentType.CENTER,
  children: [new TextRun({ children: [PageNumber.CURRENT], font: FONT, size: 22 })] })] });
const doc = new Document({
  creator: "Teks Academy", title: "Customer Acquisition Cost and ROI Analysis - Data Analytics Project Report",
  styles: {
    default: { document: { run: { font: FONT, size: 24 } } },
    paragraphStyles: [{ id: "Heading2", name: "Heading 2", basedOn: "Normal", next: "Normal", quickFormat: true,
      run: { font: FONT, size: 28, bold: true, color: "000000" }, paragraph: { spacing: { before: 240, after: 140 }, keepNext: true, outlineLevel: 1 } }],
  },
  numbering: { config: [
    { reference: "bullets", levels: [{ level: 0, format: LevelFormat.BULLET, text: "•", alignment: AlignmentType.LEFT,
      style: { paragraph: { indent: { left: 720, hanging: 360 } } } }] },
    { reference: "numbers", levels: [{ level: 0, format: LevelFormat.DECIMAL, text: "%1.", alignment: AlignmentType.LEFT,
      style: { paragraph: { indent: { left: 720, hanging: 360 } } } }] },
  ] },
  sections: [
    { properties: pageProps(NumberFormat.LOWER_ROMAN), headers: { default: new Header({ children: [new Paragraph({ children: [] })] }) },
      footers: { default: footer }, children: [...front, ...tocBlock, ...lofBlock, ...lotBlock] },
    { properties: pageProps(NumberFormat.DECIMAL),
      headers: { default: new Header({ children: [new Paragraph({ alignment: AlignmentType.RIGHT,
        border: { bottom: { style: BorderStyle.SINGLE, size: 4, color: "808080", space: 2 } },
        children: [new TextRun({ text: HEADER_TEXT, font: FONT, size: 18, italics: true, color: "595959" })] })] }) },
      footers: { default: new Footer({ children: [new Paragraph({ alignment: AlignmentType.CENTER,
        children: [new TextRun({ children: [PageNumber.CURRENT], font: FONT, size: 22 })] })] }) },
      children: body },
  ],
});
const OUTF = path.join(ROOT, "report", "CAC_ROI_Analysis_Report.docx");
Packer.toBuffer(doc).then((buf) => { fs.writeFileSync(OUTF, buf); console.log("written", OUTF, "| toc", toc.length, "lof", lof.length, "lot", lot.length); });
