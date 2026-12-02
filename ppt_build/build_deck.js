// Builds DEV_AAT_SDG6_Presentation.pptx (4 presenters, 18 slides)
const path = require("path");
const fs = require("fs");
const pptxgen = require("pptxgenjs");
const React = require("react");
const ReactDOMServer = require("react-dom/server");
const sharp = require("sharp");
const fa = require("react-icons/fa");

const SKILL = "C:/Users/shiva/AppData/Local/Claude-Data/claude_pzs8sxrjxfjjc/local-agent-mode-sessions/skills-plugin/cb45461f-342d-4d21-b50f-12f2ad20f565/0f51239b-564f-4443-a9bc-467347746300/skills/pptx";
const { applyTheme } = require(path.join(SKILL, "scripts/apply_theme.js"));

const DATA = JSON.parse(fs.readFileSync(path.join(__dirname, "data.json"), "utf8"));
const S = DATA.summary;
const OUT = path.join(__dirname, "..", "DEV_AAT_SDG6_Presentation.pptx");

const THEME = {
  name: "SDG6 Water",
  headFontFace: "Cambria",
  bodyFontFace: "Calibri",
  colors: {
    dk1: "0F172A", lt1: "FFFFFF", dk2: "0B3C5D", lt2: "E8F4F6",
    accent1: "0F766E", accent2: "F59E6B", accent3: "6366F1",
    accent4: "22A6C9", accent5: "F2B134", accent6: "64748B",
    hlink: "22A6C9", folHlink: "6366F1",
  },
};
const HEX = THEME.colors;
const MUTED = "475569";
const GRID = "E2E8F0";

const MEMBERS = [
  { n: "Member 1", name: "Shivanshu", first: "Shivanshu", usn: "1WA24CS269", role: "Introduction & Dataset", slides: "Slides 1–5", icon: "FaGlobeAsia" },
  { n: "Member 2", name: "Shreshthaba Gohil", first: "Shreshthaba", usn: "1WA24CS274", role: "Tools & Data Engineering", slides: "Slides 6–9", icon: "FaCode" },
  { n: "Member 3", name: "Shreyansh Agrawal", first: "Shreyansh", usn: "1WA24CS278", role: "Visual Analysis", slides: "Slides 10–14", icon: "FaChartBar" },
  { n: "Member 4", name: "Syed Asgar", first: "Syed", usn: "1WA24CS308", role: "Insights & Conclusion", slides: "Slides 15–18", icon: "FaLightbulb" },
];

async function iconData(name, color = "#FFFFFF") {
  const Icon = fa[name] || fa.FaCircle;
  const svg = ReactDOMServer.renderToStaticMarkup(React.createElement(Icon, { color, size: 256 }));
  const buf = await sharp(Buffer.from(svg)).resize(256, 256).png().toBuffer();
  return "image/png;base64," + buf.toString("base64");
}

(async () => {
  const pres = new pptxgen();
  pres.layout = "LAYOUT_WIDE"; // 13.333 x 7.5
  pres.title = "SDG 6 Clean Water and Sanitation - DEV AAT";
  pres.author = "DEV AAT Team";
  pres.theme = { headFontFace: THEME.headFontFace, bodyFontFace: THEME.bodyFontFace };
  const C = pres.SchemeColor;

  // ---------------- layouts ----------------
  pres.defineSlideMaster({
    title: "TITLE_DARK",
    background: { color: C.text2 },
    objects: [
      { placeholder: { options: { name: "title", type: "title", x: 0.7, y: 1.55, w: 7.9, h: 1.7, fontSize: 44, bold: true, color: C.background1, valign: "bottom", align: "left", margin: 0 }, text: "" } },
      { placeholder: { options: { name: "body", type: "body", x: 0.7, y: 3.4, w: 7.9, h: 0.9, fontSize: 20, color: C.background2, valign: "top", margin: 0 }, text: "" } },
    ],
  });
  pres.defineSlideMaster({
    title: "CONTENT",
    background: { color: C.background1 },
    margin: [0.5, 0.6, 0.6, 0.6],
    objects: [
      { placeholder: { options: { name: "title", type: "title", x: 0.6, y: 0.4, w: 9.4, h: 0.8, fontSize: 36, bold: true, color: C.text2, valign: "middle", align: "left", margin: 0 }, text: "" } },
      { text: { text: "DEV AAT  |  SDG 6 – Clean Water & Sanitation", options: { x: 0.6, y: 6.98, w: 7, h: 0.3, fontSize: 10, color: C.accent6, margin: 0 } } },
    ],
    slideNumber: { x: 12.15, y: 6.98, w: 0.6, h: 0.3, fontSize: 10, color: HEX.accent6, align: "right" },
  });
  pres.defineSlideMaster({
    title: "CLOSING_DARK",
    background: { color: C.text2 },
    objects: [
      { placeholder: { options: { name: "title", type: "title", x: 0.7, y: 0.55, w: 11.9, h: 0.9, fontSize: 40, bold: true, color: C.background1, valign: "middle", align: "left", margin: 0 }, text: "" } },
    ],
  });

  // ---------------- helpers ----------------
  const shadow = () => ({ type: "outer", color: "0F172A", opacity: 0.12, blur: 8, offset: 2, angle: 90 });
  const card = (s, x, y, w, h, fill = C.background2, name = "card", withShadow = false) =>
    s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x, y, w, h, rectRadius: 0.12, fill: { color: fill }, line: { type: "none" }, objectName: name, ...(withShadow ? { shadow: shadow() } : {}) });
  const iconCircle = async (s, icon, x, y, d, fill = C.accent1, name = "icon") => {
    s.addShape(pres.shapes.OVAL, { x, y, w: d, h: d, fill: { color: fill }, line: { type: "none" }, objectName: name + " circle" });
    const pad = d * 0.25;
    s.addImage({ data: await iconData(icon), x: x + pad, y: y + pad, w: d - 2 * pad, h: d - 2 * pad, objectName: name + " glyph", altText: name });
  };
  const text = (s, t, o) => s.addText(t, { isTextBox: true, margin: 0, valign: "top", color: C.text1, fontSize: 15, ...o });
  const presenter = (s, i) => {
    s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: 10.25, y: 0.55, w: 2.48, h: 0.48, rectRadius: 0.24, fill: { color: C.background2 }, line: { type: "none" }, objectName: "presenter pill" });
    s.addText([{ text: "Presenter: ", options: { color: C.accent6 } }, { text: MEMBERS[i].first, options: { bold: true, color: C.accent1 } }],
      { isTextBox: true, x: 10.25, y: 0.55, w: 2.48, h: 0.48, fontSize: 12, align: "center", valign: "middle", margin: 0, objectName: "presenter label" });
  };
  const chartText = (o) => ({
    catAxisLabelColor: MUTED, valAxisLabelColor: MUTED, catAxisLabelFontFace: "+mn-lt", valAxisLabelFontFace: "+mn-lt",
    catAxisLabelFontSize: 12, valAxisLabelFontSize: 11, legendFontFace: "+mn-lt", legendFontSize: 12, legendColor: MUTED,
    titleFontFace: "+mn-lt", titleFontSize: 14, titleColor: HEX.dk2, showTitle: true,
    valGridLine: { color: GRID, size: 0.75 }, catGridLine: { style: "none" }, ...o,
  });
  const notes = (s, t) => s.addNotes(t
    .replace(/Presenter: Member ([1-4])/g, (_, d) => `Presenter: ${MEMBERS[d - 1].name} (Member ${d})`)
    .replace(/(?<!\()Member ([1-4])(?! –)/g, (_, d) => MEMBERS[d - 1].first));
  let n = 0;
  const content = (title, member, section) => {
    const s = pres.addSlide({ masterName: "CONTENT", sectionTitle: section });
    s.addText(title, { placeholder: "title" });
    presenter(s, member);
    n++;
    return s;
  };

  // ======================= SECTION 1: Member 1 =======================
  pres.addSection({ title: "Member 1 – Introduction & Dataset" });

  // 1. Title
  {
    const s = pres.addSlide({ masterName: "TITLE_DARK", sectionTitle: "Member 1 – Introduction & Dataset" });
    text(s, "AAT PRESENTATION  ·  DATA ANALYSIS WITH PYTHON", { x: 0.7, y: 0.85, w: 8, h: 0.4, fontSize: 14, bold: true, color: C.accent4, charSpacing: 2 });
    s.addText("SDG 6: Clean Water & Sanitation", { placeholder: "title" });
    s.addText("Global Water Quality & Waterborne Disease Analysis (2000–2024)", { placeholder: "body" });
    text(s, "Guide: Prof. Rachna M S     |     BMS College of Engineering", { x: 0.7, y: 4.45, w: 8, h: 0.35, fontSize: 14, color: C.background2 });
    s.addShape(pres.shapes.OVAL, { x: 9.55, y: 1.25, w: 3.0, h: 3.0, fill: { color: C.accent4 }, line: { type: "none" }, objectName: "hero circle" });
    s.addImage({ data: await iconData("FaHandHoldingWater"), x: 10.25, y: 1.95, w: 1.6, h: 1.6, objectName: "hero icon", altText: "Hand holding a water drop" });
    MEMBERS.forEach((m, i) => {
      const x = 0.7 + i * 3.03;
      s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x, y: 5.45, w: 2.8, h: 1.2, rectRadius: 0.12, fill: { color: C.background1, transparency: 88 }, line: { type: "none" }, objectName: `member ${i + 1} chip` });
      text(s, [{ text: m.n, options: { bold: true, fontSize: 16, color: C.background1, breakLine: true } },
               { text: m.name, options: { fontSize: 14, color: C.background1, breakLine: true } },
               { text: m.usn, options: { fontSize: 12, color: C.background2 } }],
        { x: x + 0.2, y: 5.55, w: 2.4, h: 1.0, valign: "middle" });
    });
    notes(s, "Presenter: Member 1. Good morning everyone. We are a team of four, and our AAT project is on UN Sustainable Development Goal 6 – Clean Water and Sanitation. We analysed a Kaggle dataset on water quality and waterborne disease across 10 countries from 2000 to 2024 using Python in Google Colab. I will introduce the topic and the dataset, Member 2 will explain our tools and data engineering, Member 3 will walk through the visual analysis, and Member 4 will present our key findings and conclusion.");
    n++;
  }

  // 2. Team & flow
  {
    const s = content("Our Team & Presentation Flow", 0, "Member 1 – Introduction & Dataset");
    const topics = [
      ["SDG 6 & its targets", "Problem & objectives", "Dataset overview"],
      ["Tech stack", "Analysis pipeline", "Loading, reshaping & cleaning"],
      ["Clean water access", "Disease burden & mix", "Trends & radar comparison"],
      ["Access vs disease", "Key findings", "Limitations, future & conclusion"],
    ];
    for (let i = 0; i < 4; i++) {
      const x = 0.6 + i * 3.1;
      card(s, x, 1.55, 2.85, 5.05, C.background2, `member ${i + 1} card`);
      await iconCircle(s, MEMBERS[i].icon, x + 0.3, 1.85, 0.95, [C.accent1, C.accent4, C.accent3, C.accent2][i], `member ${i + 1}`);
      text(s, MEMBERS[i].name, { x: x + 0.3, y: 2.95, w: 2.4, h: 0.4, fontSize: 17, bold: true, color: C.text2 });
      text(s, MEMBERS[i].role, { x: x + 0.3, y: 3.38, w: 2.35, h: 0.65, fontSize: 15, color: C.accent1, bold: true });
      text(s, `${MEMBERS[i].usn} · ${MEMBERS[i].slides}`, { x: x + 0.3, y: 4.05, w: 2.4, h: 0.35, fontSize: 13, color: C.accent6 });
      text(s, topics[i].map((t, k) => ({ text: t, options: { bullet: true, breakLine: k < 2 } })),
        { x: x + 0.3, y: 4.5, w: 2.35, h: 1.9, fontSize: 14, paraSpaceAfter: 6 });
    }
    notes(s, "Presenter: Member 1. This slide shows how we divided the work and the presentation. I cover SDG 6, the problem statement and the dataset. Member 2 covers the tools, the analysis pipeline and how we loaded, reshaped and cleaned the data. Member 3 explains the charts: clean water access, disease burden, trends and the radar comparison. Member 4 tests whether better water access reduces disease, and closes with findings, limitations and the conclusion.");
  }

  // 3. Why SDG 6
  {
    const s = content("Why SDG 6 Matters", 0, "Member 1 – Introduction & Dataset");
    text(s, "Goal 6: Ensure availability and sustainable management of water and sanitation for all by 2030.", { x: 0.6, y: 1.55, w: 5.6, h: 0.95, fontSize: 18, italic: true, color: C.text2 });
    card(s, 0.6, 2.75, 2.7, 2.1, C.text2, "stat card 1");
    text(s, [{ text: "2.2 B", options: { fontSize: 44, bold: true, color: C.background1, breakLine: true } },
             { text: "people lack safely managed drinking water", options: { fontSize: 14, color: C.background2 } }],
      { x: 0.85, y: 2.95, w: 2.25, h: 1.75 });
    card(s, 3.5, 2.75, 2.7, 2.1, C.accent1, "stat card 2");
    text(s, [{ text: "3.5 B", options: { fontSize: 44, bold: true, color: C.background1, breakLine: true } },
             { text: "people lack safely managed sanitation", options: { fontSize: 14, color: C.background2 } }],
      { x: 3.75, y: 2.95, w: 2.25, h: 1.75 });
    text(s, "Unsafe water and poor sanitation spread diarrhea, cholera and typhoid, which hit children hardest.", { x: 0.6, y: 5.1, w: 5.6, h: 0.75, fontSize: 15 });
    text(s, "Source: WHO/UNICEF JMP progress report (2023), data for 2022", { x: 0.6, y: 6.3, w: 5.6, h: 0.45, fontSize: 10, color: C.accent6 });
    const targets = [
      ["FaTint", "Target 6.1", "Safe & affordable drinking water for all", "→ Clean Water Access (%)"],
      ["FaToilet", "Target 6.2", "Adequate sanitation & hygiene, end open defecation", "→ Sanitation Coverage (%)"],
      ["FaFlask", "Target 6.3", "Improve water quality, reduce pollution", "→ pH, turbidity, nitrate, lead, bacteria"],
    ];
    for (let i = 0; i < 3; i++) {
      const y = 1.55 + i * 1.8;
      card(s, 6.75, y, 6.0, 1.42, C.background2, `target ${i + 1} card`);
      await iconCircle(s, targets[i][0], 7.0, y + 0.26, 0.9, [C.accent4, C.accent1, C.accent3][i], `target ${i + 1}`);
      text(s, [{ text: targets[i][1], options: { bold: true, fontSize: 17, color: C.text2, breakLine: true } },
               { text: targets[i][2], options: { fontSize: 14, breakLine: true } },
               { text: targets[i][3], options: { fontSize: 13, color: C.accent1, italic: true } }],
        { x: 8.15, y: y + 0.11, w: 4.4, h: 1.2, valign: "middle" });
    }
    notes(s, "Presenter: Member 1. SDG 6 aims to ensure water and sanitation for everyone by 2030. According to the WHO/UNICEF Joint Monitoring Programme, about 2.2 billion people still lack safely managed drinking water and 3.5 billion lack safely managed sanitation. Our project connects to three targets: 6.1 safe drinking water, which we measure with clean water access; 6.2 sanitation, measured by sanitation coverage; and 6.3 water quality, measured by contaminants such as nitrate, lead and bacteria.");
  }

  // 4. Problem & objectives
  {
    const s = content("Problem Statement & Objectives", 0, "Member 1 – Introduction & Dataset");
    card(s, 0.6, 1.55, 5.0, 5.05, C.text2, "problem card");
    await iconCircle(s, "FaExclamationTriangle", 0.95, 1.9, 0.9, C.accent2, "problem");
    text(s, "Problem", { x: 0.95, y: 3.0, w: 4.3, h: 0.5, fontSize: 22, bold: true, color: C.background1 });
    text(s, "Countries report water quality, access, sanitation and disease separately. Without combining them it is hard to see where people are most at risk and whether better water access really reduces waterborne disease.",
      { x: 0.95, y: 3.55, w: 4.3, h: 2.8, fontSize: 16, color: C.background2 });
    const objs = [
      "Load and clean the Kaggle water & disease data",
      "Reshape the data (wide → long) for analysis",
      "Compare 10 countries on access, sanitation & disease",
      "Study 25-year trends (2000–2024)",
      "Test if better water access means less disease",
    ];
    objs.forEach((o, i) => {
      const y = 1.6 + i * 1.0;
      s.addShape(pres.shapes.OVAL, { x: 6.1, y, w: 0.62, h: 0.62, fill: { color: C.accent1 }, line: { type: "none" }, objectName: `objective ${i + 1} badge` });
      text(s, String(i + 1), { x: 6.1, y, w: 0.62, h: 0.62, fontSize: 18, bold: true, color: C.background1, align: "center", valign: "middle" });
      text(s, o, { x: 6.95, y: y - 0.04, w: 5.8, h: 0.7, fontSize: 17, valign: "middle" });
    });
    notes(s, "Presenter: Member 1. The problem is that water quality, access, sanitation and disease data are usually looked at separately, so it is hard to see where risk is highest and whether better access actually reduces disease. Our five objectives were: load and clean the data, reshape it, compare the 10 countries, study the 25-year trend, and test the link between water access and disease.");
  }

  // 5. Dataset
  {
    const s = content("The Dataset at a Glance", 0, "Member 1 – Introduction & Dataset");
    const stats = [["3,000", "records"], ["24", "columns"], ["10", "countries"], ["25", "years (2000–2024)"]];
    stats.forEach(([v, l], i) => {
      const x = 0.6 + i * 3.1;
      card(s, x, 1.55, 2.85, 1.6, i === 0 ? C.text2 : C.background2, `stat ${i + 1}`);
      text(s, [{ text: v, options: { fontSize: 44, bold: true, color: i === 0 ? C.background1 : C.accent1, breakLine: true } },
               { text: l, options: { fontSize: 15, color: i === 0 ? C.background2 : C.accent6 } }],
        { x: x + 0.25, y: 1.7, w: 2.4, h: 1.35, valign: "middle" });
    });
    const groups = [
      ["FaMapMarkedAlt", "Location & time", "Country, Region, Year"],
      ["FaWater", "Source & treatment", "River, Well, Tap, Lake, Spring, Pond · Chlorination, Filtration, Boiling, None"],
      ["FaFlask", "Water quality (7)", "Contaminant, pH, Turbidity, Dissolved O₂, Nitrate, Lead, Bacteria"],
      ["FaTint", "SDG 6 access (2)", "Clean Water Access %, Sanitation %"],
      ["FaVirus", "Health (4)", "Diarrhea, Cholera, Typhoid per 100k, Infant Mortality"],
      ["FaCity", "Socio-economic & climate (6)", "GDP, Healthcare Index, Urbanisation, Rainfall, Temperature, Density"],
    ];
    for (let i = 0; i < 6; i++) {
      const col = i % 3, row = Math.floor(i / 3);
      const x = 0.6 + col * 4.13, y = 3.45 + row * 1.5;
      await iconCircle(s, groups[i][0], x, y + 0.1, 0.7, C.accent4, `group ${i + 1}`);
      text(s, [{ text: groups[i][1], options: { bold: true, fontSize: 15, color: C.text2, breakLine: true } },
               { text: groups[i][2], options: { fontSize: 12, color: MUTED } }],
        { x: x + 0.9, y: y, w: 3.0, h: 1.3 });
    }
    text(s, "Kaggle: “Water Pollution & Disease” by Khushi Yadav · MIT licence · kaggle.com/datasets/khushikyad001/water-pollution-and-disease", { x: 0.6, y: 6.5, w: 12, h: 0.35, fontSize: 11, color: C.accent6 });
    notes(s, "Presenter: Member 1. Our dataset is 'Water Pollution and Disease' from Kaggle, MIT licensed. It has 3,000 records and 24 columns covering 10 countries, 5 regions each, from 2000 to 2024. The columns fall into six groups: location and time, water source and treatment, seven water-quality measures, the two SDG 6 access indicators, four health indicators, and six socio-economic and climate variables. Now I hand over to Member 2.");
  }

  // ======================= SECTION 2: Member 2 =======================
  const sec2 = "Member 2 – Tools & Data Engineering";
  pres.addSection({ title: sec2 });

  // 6. Tech stack
  {
    const s = content("Tech Stack", 1, sec2);
    const tools = [
      ["FaCloud", "Google Colab", "Cloud Jupyter notebook – nothing to install, free runtime"],
      ["FaTable", "Pandas & NumPy", "Load CSV, clean, group, melt, pivot, normalise"],
      ["FaChartBar", "Matplotlib & Seaborn", "Static charts: box, line, heatmap, KDE, violin"],
      ["FaChartPie", "Plotly", "Interactive charts: stacked bar, donut, radar"],
      ["FaCloudDownloadAlt", "kagglehub", "Downloads the Kaggle dataset straight into Colab"],
      ["FaFilePdf", "pypdf", "Reads our slide PDF to cross-check code shown"],
    ];
    const fills = [C.accent3, C.accent1, C.accent4, C.accent2, C.text2, C.accent6];
    for (let i = 0; i < 6; i++) {
      const col = i % 3, row = Math.floor(i / 3);
      const x = 0.6 + col * 4.13, y = 1.6 + row * 2.55;
      card(s, x, y, 3.9, 2.3, C.background2, `tool ${i + 1} card`);
      await iconCircle(s, tools[i][0], x + 0.3, y + 0.3, 0.85, fills[i], `tool ${i + 1}`);
      text(s, tools[i][1], { x: x + 1.35, y: y + 0.4, w: 2.35, h: 0.65, fontSize: 17, bold: true, color: C.text2, valign: "middle" });
      text(s, tools[i][2], { x: x + 0.3, y: y + 1.3, w: 3.35, h: 0.85, fontSize: 14, color: MUTED });
    }
    notes(s, "Presenter: Member 2. We built the project in Google Colab, so no installation was needed. Pandas and NumPy handle loading, cleaning and reshaping. Matplotlib and Seaborn create the static charts, and Plotly creates the interactive ones like the stacked bar, donut and radar chart. kagglehub downloads the dataset directly from Kaggle, and pypdf reads our presentation PDF to check that the code in the slides matches the notebook.");
  }

  // 7. Pipeline
  {
    const s = content("Our Analysis Pipeline", 1, sec2);
    const steps = [
      ["FaPython", "Import", "Libraries & chart style"],
      ["FaCloudDownloadAlt", "Download", "kagglehub → CSV"],
      ["FaFileAlt", "Load", "Read & rename columns"],
      ["FaExchangeAlt", "Reshape", "Wide → long (melt)"],
      ["FaBroom", "Clean", "Duplicates, gaps, types"],
      ["FaChartLine", "Visualise", "9 charts → insights"],
    ];
    for (let i = 0; i < 6; i++) {
      const x = 0.75 + i * 2.07;
      await iconCircle(s, steps[i][0], x + 0.35, 2.0, 1.15, i % 2 ? C.accent4 : C.accent1, `step ${i + 1}`);
      if (i < 5) s.addShape(pres.shapes.RIGHT_ARROW, { x: x + 1.68, y: 2.42, w: 0.5, h: 0.32, fill: { color: GRID }, line: { type: "none" }, objectName: `arrow ${i + 1}` });
      text(s, `${i + 1}. ${steps[i][1]}`, { x: x - 0.05, y: 3.35, w: 1.95, h: 0.45, fontSize: 18, bold: true, color: C.text2, align: "center" });
      text(s, steps[i][2], { x: x - 0.05, y: 3.82, w: 1.95, h: 0.7, fontSize: 14, color: MUTED, align: "center" });
    }
    card(s, 0.6, 5.0, 12.15, 1.6, C.background2, "pipeline summary");
    const facts = [["15", "notebook steps"], ["32", "cells (markdown + code)"], ["0", "errors on a full Colab run"], ["9,000", "rows after reshaping"]];
    facts.forEach(([v, l], i) => {
      text(s, [{ text: v, options: { fontSize: 30, bold: true, color: C.accent1, breakLine: true } }, { text: l, options: { fontSize: 14, color: MUTED } }],
        { x: 0.9 + i * 2.9, y: 5.12, w: 2.65, h: 1.36, align: "center", valign: "middle" });
    });
    notes(s, "Presenter: Member 2. Our notebook follows a simple six-stage pipeline: import the libraries, download the data from Kaggle, load it and rename long column names, reshape from wide to long, clean it, and finally visualise and interpret. The notebook has 15 steps in 32 cells, and it runs end to end in Colab with no errors.");
  }

  // 8. Loading code
  {
    const s = content("Loading Data from Kaggle", 1, sec2);
    card(s, 0.6, 1.55, 6.9, 5.05, C.text1, "code panel");
    const code = [
      "import kagglehub, pandas as pd",
      "",
      "path = kagglehub.dataset_download(",
      "    \"khushikyad001/water-pollution-and-disease\")",
      "",
      "df = pd.read_csv(\"water_pollution_disease.csv\",",
      "                 keep_default_na=False,",
      "                 na_values=[\"\"])",
      "",
      "df = df.rename(columns={",
      "  \"Access to Clean Water (% of Population)\":",
      "      \"Clean Water Access (%)\", ... })",
      "",
      "df.shape        # (3000, 24)",
    ];
    s.addText(code.map((l, i) => ({ text: l || " ", options: { breakLine: i < code.length - 1, color: l.trim().startsWith("df.shape") ? HEX.accent5 : "E2E8F0" } })),
      { isTextBox: true, x: 0.9, y: 1.8, w: 6.4, h: 4.6, fontFace: "Courier New", fontSize: 15, valign: "top", margin: 0, objectName: "code text" });
    const pts = [
      ["FaCloudDownloadAlt", "One-line download", "kagglehub fetches the public dataset – no API key needed"],
      ["FaShieldAlt", "“None” is kept", "keep_default_na=False stops the treatment value “None” being read as missing"],
      ["FaTag", "Short column names", "Long Kaggle names become readable chart labels"],
      ["FaLifeRing", "Always runnable", "If the CSV is missing, a same-schema fallback dataset is generated"],
    ];
    for (let i = 0; i < 4; i++) {
      const y = 1.6 + i * 1.27;
      await iconCircle(s, pts[i][0], 7.85, y + 0.08, 0.72, C.accent1, `point ${i + 1}`);
      text(s, [{ text: pts[i][1], options: { bold: true, fontSize: 16, color: C.text2, breakLine: true } }, { text: pts[i][2], options: { fontSize: 13, color: MUTED } }],
        { x: 8.8, y, w: 3.95, h: 1.15 });
    }
    notes(s, "Presenter: Member 2. This is the core loading code. kagglehub downloads the public dataset in one line without an API key. While reading the CSV we set keep_default_na to False, because the treatment method 'None' is a real category and pandas would otherwise treat it as missing. We then rename the long Kaggle column names to short labels, and if the file is ever missing, the notebook generates a dataset with the same 24-column schema so it always runs.");
  }

  // 9. Reshape & clean
  {
    const s = content("Reshaping & Cleaning the Data", 1, sec2);
    const chips = (x0, y0, w, names, hl, dark) => {
      const gap = 0.1, cw = (w - gap * (names.length - 1)) / names.length;
      names.forEach((nm, k) => {
        const on = hl.includes(nm);
        s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: x0 + k * (cw + gap), y: y0, w: cw, h: 0.5, rectRadius: 0.08,
          fill: { color: on ? C.accent1 : (dark ? C.accent6 : C.background1) }, line: { type: "none" }, objectName: `column chip ${nm}` });
        text(s, nm, { x: x0 + k * (cw + gap), y: y0, w: cw, h: 0.5, fontSize: 13, bold: on, align: "center", valign: "middle",
          color: on || dark ? C.background1 : C.text2 });
      });
    };
    card(s, 0.6, 1.6, 5.3, 2.3, C.background2, "wide box");
    text(s, "WIDE  ·  3,000 rows", { x: 0.9, y: 1.82, w: 4.7, h: 0.45, fontSize: 18, bold: true, color: C.text2 });
    chips(0.9, 2.45, 4.7, ["Country", "Year", "Diarrhea", "Cholera", "Typhoid"], ["Diarrhea", "Cholera", "Typhoid"], false);
    text(s, "one column per disease", { x: 0.9, y: 3.15, w: 4.7, h: 0.4, fontSize: 13, italic: true, color: C.accent6 });
    s.addShape(pres.shapes.RIGHT_ARROW, { x: 6.15, y: 2.4, w: 1.1, h: 0.6, fill: { color: C.accent1 }, line: { type: "none" }, objectName: "melt arrow" });
    text(s, "df.melt()", { x: 5.95, y: 3.1, w: 1.5, h: 0.4, fontSize: 14, fontFace: "Courier New", bold: true, color: C.accent1, align: "center" });
    card(s, 7.45, 1.6, 5.3, 2.3, C.text2, "long box");
    text(s, "LONG  ·  9,000 rows", { x: 7.75, y: 1.82, w: 4.7, h: 0.45, fontSize: 18, bold: true, color: C.background1 });
    chips(7.75, 2.45, 4.7, ["Country", "Year", "Disease", "Cases"], ["Disease", "Cases"], true);
    text(s, "3,000 × 3 diseases → colour charts by Disease", { x: 7.75, y: 3.15, w: 4.7, h: 0.4, fontSize: 13, italic: true, color: C.accent4 });
    const checks = [
      ["Duplicates removed", "drop_duplicates() and rows without Country/Year dropped"],
      ["Gaps filled with median", "median resists outliers → 0 missing values left"],
      ["Types fixed & sorted", "Year → integer, records sorted chronologically"],
      ["Range confirmed", "25 years, 2000–2024, 10 countries, 6 water sources"],
    ];
    for (let i = 0; i < 4; i++) {
      const col = i % 2, row = Math.floor(i / 2);
      const x = 0.6 + col * 6.2, y = 4.4 + row * 1.15;
      await iconCircle(s, "FaCheck", x, y + 0.08, 0.6, C.accent1, `check ${i + 1}`);
      text(s, [{ text: checks[i][0], options: { bold: true, fontSize: 16, color: C.text2, breakLine: true } }, { text: checks[i][1], options: { fontSize: 13, color: MUTED } }],
        { x: x + 0.8, y, w: 5.2, h: 1.0 });
    }
    notes(s, "Presenter: Member 2. The original table is wide, with a separate column for each disease. Using pandas melt, we convert it into a long table with one Disease column and one Cases column, so 3,000 rows become 9,000. This lets the plotting libraries colour lines and bars by disease automatically. For cleaning, we removed duplicates, filled any numeric gaps with the median because it is not affected by outliers, converted Year to integers and sorted the data. After cleaning, zero missing values remain. Now Member 3 will present the visual analysis.");
  }

  // ======================= SECTION 3: Member 3 =======================
  const sec3 = "Member 3 – Visual Analysis";
  pres.addSection({ title: sec3 });

  // 10. Box plot
  {
    const s = content("Clean Water Access by Country", 2, sec3);
    s.addImage({ path: path.join(__dirname, "img", "boxplot_access.png"), x: 0.6, y: 1.5, w: 8.2, h: 4.26, objectName: "box plot", altText: "Box plot of clean water access by country, ordered by median" });
    text(s, "Box = middle 50% · line = median · white dot = mean", { x: 0.6, y: 5.9, w: 8.2, h: 0.35, fontSize: 12, color: C.accent6, italic: true });
    card(s, 9.15, 1.55, 3.6, 2.2, C.text2, "range card");
    text(s, [{ text: "63.4% → 66.5%", options: { fontSize: 30, bold: true, color: C.background1, breakLine: true } },
             { text: "lowest (Pakistan) to highest (China) country average", options: { fontSize: 14, color: C.background2 } }],
      { x: 9.4, y: 1.75, w: 3.15, h: 1.8, valign: "middle" });
    text(s, [{ text: "Every country spans roughly 30% to 100% access", options: { bullet: true, breakLine: true } },
             { text: "Inequality inside countries is far bigger than the gap between them", options: { bullet: true, breakLine: true } },
             { text: `Overall average access: ${S.access_mean}%`, options: { bullet: true } }],
      { x: 9.15, y: 4.0, w: 3.6, h: 2.6, fontSize: 15, paraSpaceAfter: 8 });
    notes(s, "Presenter: Member 3. This box plot shows the distribution of clean water access for each country, ordered from lowest to highest median. The box covers the middle 50 percent of records, the line is the median and the white dot is the mean. Country averages are close, from 63.4 percent in Pakistan to 66.5 percent in China, but inside every country access ranges from about 30 to 100 percent. So inequality within countries is much larger than the difference between countries.");
  }

  // 11. Stacked bar
  {
    const s = content("Waterborne Disease Burden", 2, sec3);
    const st = DATA.stacked;
    s.addChart(pres.charts.BAR, ["Diarrhea", "Cholera", "Typhoid"].map(d => ({ name: d, labels: st.countries, values: st.series[d] })),
      chartText({ x: 0.6, y: 1.5, w: 8.4, h: 5.2, barDir: "col", barGrouping: "stacked", chartColors: [HEX.accent1, HEX.accent2, HEX.accent3],
        title: "Average cases per 100,000 people (2000–2024)", showLegend: true, legendPos: "t", barGapWidthPct: 60,
        valAxisMinVal: 0, catAxisLabelFontSize: 11, objectName: "stacked disease chart" }));
    card(s, 9.35, 1.55, 3.4, 2.15, C.accent2, "brazil card");
    text(s, [{ text: String(st.totals[0]), options: { fontSize: 40, bold: true, color: C.text1, breakLine: true } },
             { text: `cases per 100k in ${st.countries[0]} – the highest total burden`, options: { fontSize: 14, color: C.text1 } }],
      { x: 9.6, y: 1.75, w: 2.95, h: 1.8, valign: "middle" });
    text(s, [{ text: `Lowest burden: ${st.countries[st.countries.length - 1]} (${st.totals[st.totals.length - 1]})`, options: { bullet: true, breakLine: true } },
             { text: "Diarrhea dominates every bar", options: { bullet: true, breakLine: true } },
             { text: "Totals vary only ~8%", options: { bullet: true } }],
      { x: 9.35, y: 4.0, w: 3.4, h: 2.6, fontSize: 15, paraSpaceAfter: 8 });
    notes(s, `Presenter: Member 3. This stacked bar chart adds up the average diarrhea, cholera and typhoid cases per 100,000 people for each country. ${st.countries[0]} has the highest total burden at ${st.totals[0]} cases, and ${st.countries[st.countries.length - 1]} the lowest at ${st.totals[st.totals.length - 1]}. In every country diarrhea is by far the largest segment.`);
  }

  // 12. Doughnut
  {
    const s = content("Which Disease Dominates?", 2, sec3);
    const dm = S.disease_mean, sh = S.disease_share;
    s.addChart(pres.charts.DOUGHNUT, [{ name: "Share of cases", labels: ["Diarrhea", "Typhoid", "Cholera"], values: [dm.Diarrhea, dm.Typhoid, dm.Cholera] }],
      { x: 0.6, y: 1.5, w: 6.0, h: 5.2, holeSize: 58, chartColors: [HEX.accent1, HEX.accent3, HEX.accent2], showPercent: false, showValue: false, showLabel: false,
        showLegend: true, legendPos: "b", legendFontFace: "+mn-lt", legendFontSize: 13, legendColor: MUTED,
        dataLabelColor: "FFFFFF", dataLabelFontSize: 14, dataLabelFontFace: "+mn-lt", dataLabelFontBold: true,
        showTitle: true, title: "Share of average waterborne disease cases", titleFontFace: "+mn-lt", titleFontSize: 14, titleColor: HEX.dk2, objectName: "disease doughnut" });
    const rows = [["Diarrhea", sh.Diarrhea, dm.Diarrhea, C.accent1], ["Typhoid", sh.Typhoid, dm.Typhoid, C.accent3], ["Cholera", sh.Cholera, dm.Cholera, C.accent2]];
    rows.forEach(([name, pct, avg, col], i) => {
      const y = 1.6 + i * 1.32;
      card(s, 7.0, y, 5.75, 1.15, C.background2, `${name} row`);
      s.addShape(pres.shapes.OVAL, { x: 7.25, y: y + 0.38, w: 0.4, h: 0.4, fill: { color: col }, line: { type: "none" }, objectName: `${name} swatch` });
      text(s, name, { x: 7.85, y: y + 0.2, w: 2.0, h: 0.75, fontSize: 19, bold: true, color: C.text2, valign: "middle" });
      text(s, `${pct}%`, { x: 9.7, y: y + 0.15, w: 1.5, h: 0.85, fontSize: 30, bold: true, color: name === "Cholera" ? "C2410C" : col, valign: "middle" });
      text(s, `avg ${avg} per 100k`, { x: 11.15, y: y + 0.2, w: 1.5, h: 0.75, fontSize: 13, color: MUTED, valign: "middle" });
    });
    card(s, 7.0, 5.65, 5.75, 0.95, C.text2, "takeaway");
    text(s, "Diarrhea causes about 3 of every 4 cases – it should be the first target of WASH programmes.", { x: 7.25, y: 5.7, w: 5.3, h: 0.85, fontSize: 14, color: C.background1, valign: "middle" });
    notes(s, `Presenter: Member 3. The donut chart shows the share of each disease. Diarrhea accounts for about ${sh.Diarrhea} percent of average cases, typhoid ${sh.Typhoid} percent and cholera ${sh.Cholera} percent. This matches WHO findings that diarrhea is the main disease linked to unsafe water and poor sanitation, so it should be the first priority for water, sanitation and hygiene programmes.`);
  }

  // 13. Trends
  {
    const s = content("Trends from 2000 to 2024", 2, sec3);
    const y = DATA.yearly;
    s.addChart(pres.charts.LINE, [{ name: "Clean water access", labels: y.years, values: y.access }, { name: "Sanitation coverage", labels: y.years, values: y.sanitation }],
      chartText({ x: 0.6, y: 1.5, w: 6.9, h: 4.4, chartColors: [HEX.accent4, HEX.accent1], lineSize: 2.5, lineDataSymbol: "circle", lineDataSymbolSize: 6,
        title: "Yearly average across all 10 countries (%)", showLegend: true, legendPos: "t", valAxisMinVal: 40, valAxisMaxVal: 80, valAxisMajorUnit: 10,
        catAxisLabelFontSize: 10, catAxisLabelRotate: -45, objectName: "yearly trend chart" }));
    s.addImage({ path: path.join(__dirname, "img", "heatmap_access.png"), x: 7.85, y: 1.5, w: 4.9, h: 4.29, objectName: "heatmap", altText: "Heatmap of average clean water access by country and five-year period" });
    card(s, 0.6, 6.05, 12.15, 0.65, C.background2, "trend takeaway");
    text(s, "No steady upward trend: averages move between roughly 55% and 70%, so progress towards SDG 6 is uneven, not continuous.", { x: 0.85, y: 6.08, w: 11.7, h: 0.6, fontSize: 14, color: C.text2, valign: "middle" });
    notes(s, "Presenter: Member 3. On the left is the yearly average of clean water access and sanitation coverage across all countries. On the right, the heatmap shows each country's average access in five-year periods. Neither view shows a steady upward trend: values rise and fall between roughly 55 and 70 percent. This suggests progress towards SDG 6 is uneven and needs continuous investment.");
  }

  // 14. Radar
  {
    const s = content("Country Comparison Radar", 2, sec3);
    const r = DATA.radar;
    const cs = Object.keys(r.series);
    s.addChart(pres.charts.RADAR, cs.map(c => ({ name: c, labels: r.labels, values: r.series[c] })),
      { x: 0.6, y: 1.5, w: 7.2, h: 5.2, radarStyle: "marker", chartColors: [HEX.accent4, HEX.accent5, HEX.accent3, HEX.accent1], lineSize: 2,
        valAxisMinVal: 0, valAxisMaxVal: 100, valAxisMajorUnit: 25, valAxisHidden: true, showLegend: true, legendPos: "b", legendFontFace: "+mn-lt", legendFontSize: 13, legendColor: MUTED,
        catAxisLabelColor: MUTED, catAxisLabelFontFace: "+mn-lt", catAxisLabelFontSize: 12, valAxisLabelColor: MUTED, valAxisLabelFontFace: "+mn-lt", valAxisLabelFontSize: 10,
        showTitle: true, title: "Normalised score (0 = lowest, 100 = highest of 10 countries)", titleFontFace: "+mn-lt", titleFontSize: 14, titleColor: HEX.dk2, objectName: "radar chart" });
    card(s, 8.15, 1.55, 4.6, 1.45, C.text2, "formula card");
    text(s, [{ text: "Min-max normalisation", options: { bold: true, fontSize: 16, color: C.background1, breakLine: true } },
             { text: "score = (v − min) / (max − min) × 100", options: { fontSize: 13, fontFace: "Courier New", color: C.accent4 } }],
      { x: 8.4, y: 1.65, w: 4.2, h: 1.25, valign: "middle" });
    text(s, [{ text: "One 0–100 scale for %, ppm, CFU/mL & cases", options: { bullet: true, breakLine: true } },
             { text: "Bigger area on access & healthcare = better", options: { bullet: true, breakLine: true } },
             { text: "Bigger contaminant, bacteria & diarrhea = worse", options: { bullet: true, breakLine: true } },
             { text: "India, Nigeria, Bangladesh & USA at a glance", options: { bullet: true } }],
      { x: 8.15, y: 3.3, w: 4.6, h: 3.0, fontSize: 15, paraSpaceAfter: 8 });
    notes(s, "Presenter: Member 3. The radar chart compares India, Nigeria, Bangladesh and the USA on six indicators. Because the indicators have different units, we use min-max normalisation to convert each into a score from 0 to 100 relative to all ten countries. A larger area on access and healthcare is good, while a larger area on contamination, bacteria and diarrhea is bad. Now Member 4 will test the link between water access and disease and share our findings.");
  }

  // ======================= SECTION 4: Member 4 =======================
  const sec4 = "Member 4 – Insights & Conclusion";
  pres.addSection({ title: sec4 });

  // 15. Access vs disease
  {
    const s = content("Does Water Access Reduce Disease?", 3, sec4);
    const p = DATA.profile;
    s.addChart(pres.charts.LINE, ["Diarrhea", "Typhoid", "Cholera"].map(d => ({ name: d, labels: p.bands, values: p.series[d] })),
      chartText({ x: 0.6, y: 1.5, w: 7.4, h: 5.2, chartColors: [HEX.accent1, HEX.accent3, HEX.accent2], lineSize: 2.5, lineDataSymbol: "circle", lineDataSymbolSize: 7,
        title: "Average cases per 100,000 by clean water access band", showLegend: true, legendPos: "t", valAxisMinVal: 0, valAxisMaxVal: 300, valAxisMajorUnit: 50,
        showCatAxisTitle: true, catAxisTitle: "Population with clean water access", catAxisTitleColor: MUTED, catAxisTitleFontSize: 12, catAxisTitleFontFace: "+mn-lt",
        objectName: "access vs disease chart" }));
    const rs = [["Diarrhea", S.corr.Diarrhea, C.accent1], ["Cholera", S.corr.Cholera, "C2410C"], ["Typhoid", S.corr.Typhoid, C.accent3]];
    text(s, "Pearson correlation with access", { x: 8.35, y: 1.55, w: 4.4, h: 0.4, fontSize: 15, bold: true, color: C.text2 });
    rs.forEach(([d, r, col], i) => {
      const x = 8.35 + i * 1.5085;
      card(s, x, 2.05, 1.383, 1.45, C.background2, `${d} r card`);
      text(s, [{ text: (r >= 0 ? "+" : "−") + Math.abs(r).toFixed(3), options: { fontSize: 20, bold: true, color: col, breakLine: true } }, { text: d, options: { fontSize: 13, color: MUTED } }],
        { x: x + 0.05, y: 2.15, w: 1.25, h: 1.25, align: "center", valign: "middle" });
    });
    text(s, "r ≈ 0 → no linear link in this dataset: disease lines stay flat as access rises.", { x: 8.35, y: 3.7, w: 4.4, h: 0.8, fontSize: 15 });
    card(s, 8.35, 4.7, 4.4, 1.95, C.accent5, "limitation card");
    await iconCircle(s, "FaExclamationTriangle", 8.6, 5.375, 0.6, C.text2, "warning");
    text(s, "The Kaggle data looks simulated. Real WHO/UNICEF data shows clearly fewer diarrheal deaths where safe water access is higher.",
      { x: 9.55, y: 4.85, w: 3.05, h: 1.7, fontSize: 13, color: C.text1, valign: "middle" });
    notes(s, "Presenter: Member 4. To test our main question, we grouped records into 10-point bands of clean water access and plotted the average cases of each disease. The lines are almost flat, and the Pearson correlations are close to zero: plus 0.009 for diarrhea, plus 0.023 for cholera and minus 0.015 for typhoid. This tells us the Kaggle dataset is most likely simulated. In real WHO/UNICEF data, higher access to safe water is strongly linked to fewer diarrheal deaths. Checking a dataset like this before trusting it is an important lesson from our project.");
  }

  // 16. Key findings
  {
    const s = content("Key Findings", 3, sec4);
    const f = [
      ["FaTint", `${(100 - S.access_mean).toFixed(0)}%`, "lack clean water", `Average access is only ${S.access_mean}% – SDG 6.1 is far from met`],
      ["FaToilet", `${(100 - S.sanitation_mean).toFixed(0)}%`, "lack sanitation", `Average sanitation coverage is ${S.sanitation_mean}% (SDG 6.2)`],
      ["FaVirus", `${S.disease_share.Diarrhea}%`, "of cases are diarrhea", "Typhoid 15% and cholera 8% follow"],
      ["FaBalanceScale", "30–100%", "access inside each country", "Inequality within countries beats gaps between them"],
      ["FaWater", "River", "most common source", `${S.source_counts.River} of 3,000 records – untreated surface water is risky`],
      ["FaSearch", "r ≈ 0", "access vs disease", "Dataset is illustrative – verify with official data"],
    ];
    for (let i = 0; i < 6; i++) {
      const col = i % 3, row = Math.floor(i / 3);
      const x = 0.6 + col * 4.13, y = 1.55 + row * 2.6;
      card(s, x, y, 3.9, 2.35, i === 2 ? C.text2 : C.background2, `finding ${i + 1}`);
      const dark = i === 2;
      await iconCircle(s, f[i][0], x + 0.3, y + 0.3, 0.7, dark ? C.accent4 : C.accent1, `finding ${i + 1}`);
      text(s, f[i][1], { x: x + 1.2, y: y + 0.22, w: 2.55, h: 0.6, fontSize: 28, bold: true, color: dark ? C.background1 : C.accent1, valign: "middle" });
      text(s, f[i][2], { x: x + 1.2, y: y + 0.8, w: 2.55, h: 0.35, fontSize: 13, color: dark ? C.background2 : C.accent6 });
      text(s, f[i][3], { x: x + 0.3, y: y + 1.35, w: 3.35, h: 0.85, fontSize: 14, color: dark ? C.background1 : C.text1 });
    }
    notes(s, `Presenter: Member 4. Here are our six key findings. About ${(100 - S.access_mean).toFixed(0)} percent of people lack clean water and about ${(100 - S.sanitation_mean).toFixed(0)} percent lack sanitation, so SDG 6 is far from achieved. Diarrhea makes up about 77 percent of waterborne disease cases. Access ranges from 30 to 100 percent inside every country, so inequality within countries matters more than differences between them. Rivers are the most common water source, which is a risk when water is untreated. And the near-zero correlation shows this dataset is illustrative and should be verified with official data.`);
  }

  // 17. Limitations & future scope
  {
    const s = content("Limitations & Future Scope", 3, sec4);
    card(s, 0.6, 1.55, 5.9, 4.6, C.background2, "limitations card");
    await iconCircle(s, "FaExclamationTriangle", 0.9, 1.85, 0.8, C.accent2, "limitations");
    text(s, "Limitations", { x: 1.9, y: 1.95, w: 4.3, h: 0.6, fontSize: 22, bold: true, color: C.text2, valign: "middle" });
    text(s, [{ text: "Dataset appears synthetic: values are evenly spread and links between columns are weak", options: { bullet: true, breakLine: true } },
             { text: "Records are regional samples, not official national statistics", options: { bullet: true, breakLine: true } },
             { text: "Correlation only – no causal analysis was done", options: { bullet: true } }],
      { x: 0.9, y: 2.95, w: 5.3, h: 3.0, fontSize: 18, paraSpaceAfter: 16 });
    card(s, 6.85, 1.55, 5.9, 4.6, C.text2, "future card");
    await iconCircle(s, "FaRocket", 7.15, 1.85, 0.8, C.accent4, "future");
    text(s, "Future Scope", { x: 8.15, y: 1.95, w: 4.3, h: 0.6, fontSize: 22, bold: true, color: C.background1, valign: "middle" });
    text(s, [{ text: "Use official WHO/UNICEF JMP and World Bank WASH data", options: { bullet: true, breakLine: true } },
             { text: "Machine learning (e.g. Random Forest) to predict disease outbreaks from water quality", options: { bullet: true, breakLine: true } },
             { text: "Interactive dashboard (Streamlit / Plotly Dash) for policy makers", options: { bullet: true, breakLine: true } },
             { text: "Choropleth maps to show access geographically", options: { bullet: true } }],
      { x: 7.15, y: 2.95, w: 5.3, h: 3.0, fontSize: 17, color: C.background1, paraSpaceAfter: 12 });
    notes(s, "Presenter: Member 4. Our main limitation is that the dataset appears synthetic, because values are evenly spread and relationships between columns are weak. The records are regional samples rather than official statistics, and we only measured correlation, not causation. In future we would use official WHO/UNICEF and World Bank data, build a machine learning model to predict outbreaks, create an interactive dashboard for policy makers, and add maps to show access geographically.");
  }

  // 18. Conclusion
  {
    const s = pres.addSlide({ masterName: "CLOSING_DARK", sectionTitle: sec4 });
    s.addText("Conclusion", { placeholder: "title" });
    const pts = [
      ["FaChartLine", "Python turned 3,000 water records from 10 countries into clear SDG 6 insights"],
      ["FaTint", "Clean water and sanitation access is still incomplete and very unequal"],
      ["FaVirus", "Diarrhea is the dominant waterborne disease – about 77% of cases"],
      ["FaHandsHelping", "Reaching SDG 6 by 2030 needs safe sources, treatment, sanitation and data-driven planning"],
    ];
    for (let i = 0; i < 4; i++) {
      const y = 1.75 + i * 0.95;
      await iconCircle(s, pts[i][0], 0.7, y, 0.65, [C.accent4, C.accent1, C.accent2, C.accent3][i], `conclusion ${i + 1}`);
      text(s, pts[i][1], { x: 1.6, y: y - 0.02, w: 7.3, h: 0.7, fontSize: 18, color: C.background1, valign: "middle" });
    }
    s.addShape(pres.shapes.OVAL, { x: 9.65, y: 1.75, w: 2.9, h: 2.9, fill: { color: C.accent4 }, line: { type: "none" }, objectName: "thanks circle" });
    text(s, [{ text: "Thank You", options: { fontSize: 30, bold: true, color: C.background1, breakLine: true, fontFace: "Cambria" } }, { text: "Questions?", options: { fontSize: 18, color: C.background1 } }],
      { x: 9.65, y: 1.75, w: 2.9, h: 2.9, align: "center", valign: "middle" });
    MEMBERS.forEach((m, i) => {
      const x = 0.7 + i * 3.03;
      s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x, y: 5.8, w: 2.8, h: 0.9, rectRadius: 0.12, fill: { color: C.background1, transparency: 88 }, line: { type: "none" }, objectName: `closing member ${i + 1}` });
      text(s, [{ text: m.name, options: { bold: true, fontSize: 15, color: C.background1, breakLine: true } }, { text: m.role, options: { fontSize: 12, color: C.background2 } }],
        { x: x + 0.2, y: 5.85, w: 2.45, h: 0.8, valign: "middle" });
    });
    notes(s, "Presenter: Member 4. To conclude: using Python we turned 3,000 water records from 10 countries into clear insights for SDG 6. Access to clean water and sanitation is still incomplete and unequal, and diarrhea is the main waterborne disease. Achieving SDG 6 by 2030 needs safe water sources, proper treatment, better sanitation and data-driven planning. Thank you – we are happy to take your questions.");
    n++;
  }

  await pres.writeFile({ fileName: OUT });
  await applyTheme(OUT, THEME);
  console.log("wrote", OUT, "slides:", n);
})().catch(e => { console.error(e); process.exit(1); });
